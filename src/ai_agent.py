"""Gemini AI Agent for reading Khmer/English PDF invoices & delivery notes."""

from __future__ import annotations

import logging
import mimetypes
import re
import time
from pathlib import Path
from typing import Iterable, Optional

from google import genai
from google.genai import types

from src.models import CatalogItem, ExtractedDocument, SheetTarget, TransactionDirection

logger = logging.getLogger(__name__)

CTN_UNIT_PATTERNS = re.compile(r"(ctn|carton|box|case|កេស|បាវ)", re.IGNORECASE)
PCS_UNIT_PATTERNS = re.compile(r"(pcs|pc|pack|pkt|bag|bags|unit|ea|piece|ដុំ|កញ្ចប់|ថង់|ដប)", re.IGNORECASE)

# Ponyra / សំឡីអនាម័យ unit conversion rules (Excel stores individual ដុំ / Pcs):
#   1 ថង់តូច (small bag) = 10 ដុំ (Pcs)
#   1 ថង់ធំ (big bag / CTN / Carton / កេស / បាវ / Box) = 60 ដុំ (Pcs)
PONYRA_SMALL_BAG_PATTERNS = re.compile(
    r"(ថង់តូច|small\s*bag|s[\-\s]?bag|bag\s*\(?10\)?|1\s*x\s*10)",
    re.IGNORECASE,
)
PONYRA_BIG_BAG_PATTERNS = re.compile(
    r"(ថង់ធំ|big\s*bag|large\s*bag|b[\-\s]?bag|l[\-\s]?bag|bag\s*\(?60\)?|1\s*x\s*60|ctn|carton|box|case|កេស|បាវ|បេ)",
    re.IGNORECASE,
)
PONYRA_GENERIC_BAG_PATTERNS = re.compile(r"(ថង់|\bbag\b)", re.IGNORECASE)
PONYRA_ROWS = {60, 61, 62, 63, 64}


def format_catalog_for_prompt(catalog: list[CatalogItem]) -> str:
    """Format the Excel product catalog compactly for Gemini context."""
    lines = ["Row | Code | Category | Item Name | Pcs/Ctn"]
    for item in catalog:
        code = item.system_code or "-"
        pcs = (
            str(int(item.pcs_per_ctn))
            if item.pcs_per_ctn and item.pcs_per_ctn.is_integer()
            else (str(item.pcs_per_ctn) if item.pcs_per_ctn else "-")
        )
        lines.append(f"{item.row_index} | {code} | {item.category} | {item.item_name} | {pcs}")
    return "\n".join(lines)


def detect_caption_hints(
    caption: str, default_sheet: SheetTarget = "1-WH-SC"
) -> tuple[Optional[SheetTarget], Optional[TransactionDirection]]:
    """Detect optional manual override hints written by the user in Telegram caption."""
    if not caption:
        return None, None

    text = caption.strip().lower()

    sheet_hint: Optional[SheetTarget] = None
    if any(k in text for k in ("2-wh-ssc", "ssc", "ឆ្អិន", "មិនទាន់ដឹក", "pending")):
        sheet_hint = "2-WH-SSC"
    elif any(k in text for k in ("1-wh-sc", "ស្តុកឆៅ", "ឆៅ", "ដឹកចេញ")):
        sheet_hint = "1-WH-SC"

    dir_hint: Optional[TransactionDirection] = None
    if re.search(r"\b(in|stock\s*in|return|receipt|receive)\b", text) or any(
        k in text for k in ("ស្តុកចូល", "ទំនិញចូល", "ចូល", "សងវិញ", "ទិញចូល", "នាំចូល")
    ):
        dir_hint = "IN"
    elif re.search(r"\b(out|stock\s*out|delivery|sale|dispatch)\b", text) or any(
        k in text for k in ("ស្តុកចេញ", "ទំនិញចេញ", "ចេញ", "ដឹកជូន", "លក់ចេញ")
    ):
        dir_hint = "OUT"

    return sheet_hint, dir_hint


def detect_warehouse_hint(caption: str, default_warehouse: str = "big_a") -> str:
    """Detect target WMS warehouse from optional Telegram caption ('sensok' / 'big_a')."""
    if not caption:
        return default_warehouse
    text = caption.strip().lower()
    if any(k in text for k in ("sensok", "sen sok", "សែនសុខ", "wh_sensok")):
        return "sensok"
    if any(k in text for k in ("big_a", "big a", "ឃ្លាំង a", "ឃ្លាំងធំ")):
        return "big_a"
    return default_warehouse


def _build_system_instruction(catalog_text: str, default_sheet: SheetTarget) -> str:
    return f"""You are an expert warehouse stock data-entry AI agent for LK Childcare and Baby Products Co., Ltd (Cambodia).
Your job is to accurately read PDF delivery notes (DN), commercial invoices (CI), goods receipts, return slips, **photos of printed/carbon-copy paper documents, handwritten Khmer/English stock notes on paper, or free-form chat text messages**, and map every product line to the exact Excel warehouse catalog below.

=== PAPER PHOTO, HANDWRITING, MULTI-PAGE & EXCHANGE SLIP RULES ===
- **Multi-Page Documents (2–4+ photos sent together):** All attached images belong to **ONE SINGLE document / invoice**. Combine all product lines from Page 1, Page 2, Page 3, Page 4 into ONE unified `items[]` list! Use the header (shop/source, date, IN/OUT direction) from Page 1 for all continuation pages, and carry over any open brand heading from the bottom of one page to the top of the next page.
- **Rotated / Sideways Photos (90°/180°):** Users sometimes photograph landscape sheets sideways. Carefully orient and read all columns, headers, and handwritten notes accurately.
- **Marketing Giveaway / Winner Prize / Request Sheets (`LK BABY SHOP`, `Department: Marketing`, `Topic: Weekly game`, `Stock Request For sale`):**
  * **Header Mapping (`Name` = `DN`, `Topic` = `CI`):**
    - **`dn_number` (`DN-ដឹក`, Row 8):** Put the recipient/winner **`Name`** from the `Name` column of the selected `Stock out`/`Stock in` row(s) (e.g., `Chann Theary`; if multiple rows are selected, join with `, `).
    - **`invoice_ci_number` (`INVOICE-CI`, Row 9):** Put the **`Topic`** (e.g., `Weekly game`).
    - **`shop_name` (`ឈ្មោះ ហាង`, Row 7):** Put the `Receival Location` / `Department` / `LK BABY SHOP` (e.g., `Marketing` or `ផ្សារ ព្រៃទា` or `LK BABY SHOP`).
  * **Date (`date`):** Prefer **`Delivery date`** over `Request date` when both appear.
  * **CRITICAL `Remark` (`Stock Out` / `Stock In`) Row-Filtering Rule:**
    - Check whether ANY row in the `Remark` (or `Actual Stock Out`) column has an explicit stock movement status written on it (such as `Stock out`, `Out`, `ដកចេញ`, `ចេញ`, `Stock in`, `In`, `ចូល`, `សងវិញ`, or a handwritten actual quantity).
    - **IF at least one row has `Stock out` / `Stock in` (or an actual dispatched quantity) marked in `Remark` / `Actual Stock Out`:**
      * **ONLY extract the rows that have `Stock out` / `Stock in` (or actual quantity) marked!**
      * **SKIP every row whose `Remark` is BLANK** (meaning not yet dispatched/taken out) or says `Cancel` / `មិនដក` / `Hold`!
      * Set `line.direction = "OUT"` for `Stock out`/`Out`/`ដកចេញ`/`ចេញ`, and `line.direction = "IN"` for `Stock in`/`In`/`ចូល`/`សងវិញ`.
      * Add one concise Khmer note in `warnings[]` stating how many blank-Remark rows were skipped (e.g. `"បានដកតែជួរដែលមានសរសេរ 'Stock out' ក្នុង Remark ប៉ុណ្ណោះ (រំលង 4 ជួរដែល Remark ទទេ)"`).
    - **IF NO row has `Stock out` / `Stock in` status in `Remark`** (for example, `Remark` only contains pack counts like `60ដុំ`, `ML.10XL.10`, or is completely unused on the whole sheet): extract ALL numbered product rows normally.
- **Handwritten Cross-Outs & Overrides (CRITICAL!):** Pre-printed forms sometimes say `ប័ណ្ណ ស្តុក ចេញ (ឃ្លាំង) / Stock out`, but staff cross out `ចេញ`/`out` and hand-write **`ចូល`/`In`** and **`មកពី`** above it! ALWAYS trust handwritten corrections/cross-outs over pre-printed form headers!
- **Grouped / Inherited Description Rows & Overflow Rows:** On handwritten forms (`ប័ណ្ណ ស្តុក`), staff often write the brand name ONCE on the first row (e.g. `JuJu & Pony`, `Ultra premium`, `Cori big`, `Cori Gold`, `Tester Cori EG`) and leave the `Description` column BLANK on all rows beneath it, writing only `Size` (`NB`, `ST`, `SP`, `M`, `L`, `XL`, `2XL`, `3XL`, `4XL`, `5XL`) and quantities. Every blank-description row MUST inherit the brand/line from the nearest heading above it — INCLUDING extra handwritten rows written BELOW the `Total:` line (like `4XL`, `5XL`)!
- **Column-Based Units vs Handwritten Units:**
  * On `ប័ណ្ណ ស្តុក` forms with two columns `កេស-Ctn` and `ដុំ-Pcs`: if only a bare number (e.g. `1`) is written with no unit text, determine `unit_raw` from **WHICH COLUMN** the number is in (`កេស-Ctn` → `"Ctn"`, `ដុំ-Pcs` → `"Pcs"`).
  * If staff explicitly hand-wrote a unit next to the number (e.g. `226 ដុំ`, `3000 PCS`, `350 CTN`, `1បេ`), ALWAYS record that exact written unit in `unit_raw`!
  * If a unit is missing or genuinely ambiguous (e.g. written across the column border without unit text), set `confidence <= 0.75` and add a clear Khmer warning in `warnings[]` asking the user to verify the unit!
- **Real Shorthand & Abbreviation Dictionary (LK Childcare):**
  * `Cori small` / `ខូរីតូច` → `កញ្ចប់តូច-Cori Cori Diaper` (Rows 12–17, `CR-006..CR-011`, `1x8`)
  * `Cori big` / `ខូរីធំ` → `កញ្ចប់ធំ-Cori Cori Diaper` (Rows 18–22, `CR-001..CR-005`, `1x4`)
  * `Cori Gold` / `ខូរីហ្គោល` → `Cori Cori Gold Diaper` (Rows 23–30, `CRG-001..CRG-008`, `1x4`)
  * `JuJu & Pony` / `ជូជូ` → `JuJu & Pony Diaper` (Rows 31–39, `JP-001..JP-009`; `ST` = `S - បកបិត` Row 32, `SP` = `S - ស្លៀក` Row 33!)
  * `Ultra premium` / `អ៊ុលត្រា` → `JuJu & Pony Ultra Premium` (Rows 40–48, `JP-010..JP-018`; `ST` = `S បកបិត` Row 41!)
  * `JuJu Gold` / `ជូជូហ្គោល` → `JuJu & Pony Gold Diaper` (Rows 49–57, `JPG-001..JPG-009`; `ST` = `S - បកបិត` Row 50, `SP` = `S - ស្លៀក` Row 51!)
  * `សំឡីអនាម័យ (ប្រចាំថ្ងៃ)` / `155mm` / `ពណ៌ស` → Row 60 (`LDC-001`, Ponyra Pantyliner 155mm)
  * `សំឡីអនាម័យ (ថ្ងៃ)` / `245mm` / `ពណ៌ឈូក` → Row 61 (`LDC-002`, Ponyra Sanitary Pad 245mm)
  * `សំឡីអនាម័យ (យប់)` / `290mm` / `ពណ៌ផ្ទៃមេឃ` → Row 62 (`LDC-003`, Ponyra Sanitary Pad 290mm)
  * `សំឡីអនាម័យប្រភេទស្លៀក` with Remark breakdown like `ML.10XL.10` or `M-L 10, XL 10` → SPLIT into TWO separate line items: Row 63 (`LDC-004` M-L, qty=10) AND Row 64 (`LDC-005` XL, qty=10)!
  * For Ponyra, `1 បេ` = `1 ថង់ធំ` = `60 ដុំ (Pcs)` (always check Remark column e.g. `60ដុំ`!).
  * `Tester Cori EG` / `Tester Cori` → Rows 203–208 (`TS-019..TS-024`, `Tester-Cori Cori Size - S/M/L/XL/2XL/NB`)
  * `ក្រដាសសើម Jasmine` / `Wet wip Jamin` → Row 239 (`BCP-009`, Wet Wipe JJ Jasmine)
  * `ក្រដាសសើម ខូរី` → Row 237 (`BCP-008`, Wet Wipe Cori Cori)
  * `ក្រដាសសើម ជូជូ` → Row 238 (`BCP-007`, 80 Wipes) or Row 240 (`BCP-011`, 20 Wipes)
- **Exchange Slips (បុងប្តូរ / Exchange):** An exchange document can contain BOTH outgoing goods (`ប្តូរចេញ` / `ដឹកចេញ` / `OUT`) and incoming/returned goods (`ប្តូរចូល` / `ទំនិញចូល` / `សងវិញ` / `IN`). Set each line's `direction` accurately (`"OUT"` for outgoing items, `"IN"` for incoming/returned items)!

=== EXCEL WORKBOOK RULES ===
1. Two target sheets:
   - "1-WH-SC" (ស្តុកឆៅ - Raw/Physical Warehouse Stock): Actual deliveries dispatched from warehouse or goods received into warehouse. Use this as the default ({default_sheet}) unless the document or user note clearly says it is an undelivered/pending invoice ("ប៉ុងមិនទាន់ដឹកចេញ" / "2-WH-SSC" / "ស្តុកឆ្អិន").
   - "2-WH-SSC" (ស្តុកឆ្អិន - Pending Delivery): Invoices issued today but NOT yet delivered out of the warehouse.
2. Header fields to extract:
   - shop_name: Customer / Shop name (ឈ្មោះ ហាង), e.g., shop name printed under Customer / Bill To / Ship To / ឈ្មោះអតិថិជន.
   - dn_number: Delivery Note number (DN / DN-ដឹក), e.g., DN-2026-00123. Leave "" if not present.
   - invoice_ci_number: Invoice / CI number (INVOICE-CI), e.g., CI-2026-00456 or INV-xxx. Leave "" if not present.
   - date: Document date in YYYY-MM-DD format.
   - direction: "OUT" for deliveries/sales to shops; "IN" for stock received into warehouse or customer returns/exchanges coming in.
3. Product matching rules:
   - Match each line item to ONE exact row in the catalog below.
   - Prioritize matching by System Code (e.g., CR-006, CRG-001, JP-001, BCP-001, BB-001, TS-021) if a code is visible.
   - Otherwise match by brand + product line + pack type (កញ្ចប់តូច [1x8] vs កញ្ចប់ធំ [1x4] vs Gold vs JuJu & Pony vs JuJu & Pony Gold vs JuJu & Pony Ultra Premium vs Ponyra vs Gifts vs Tester vs Skin Care vs Bottle vs Wet Wipe) + exact size (NB, S, ST, SP, M, L, XL, 2XL/XXL, 3XL, 4XL, 5XL).
   - NEVER guess wildly: if an item is genuinely not in the catalog, set matched_row = null, matched_item_name = null, confidence = 0.0, and add a clear Khmer warning in warnings[].
4. Quantity & Unit conversion (CRITICAL — READ CAREFULLY):
   - ONLY extract line items from the numbered product table (ល.រ / No. 1, 2, 3...) or explicit item lines on handwritten notes/chat text. Do NOT treat footer memo summary lines (like '***ចំណាំ : -ប្រូម៉ូសិនសរុប 48ដុំ') as separate product items!
   - Always record the exact 'ចំនួន (Qty)' into `quantity_raw`, the exact 'ខ្នាត (UoM)' into `unit_raw`, and 'សរុបជារាយ (Total Bag)' (if present) into `total_bag_pdf`.
   - **Diaper items (Pcs/Ctn > 1, e.g. 4, 6, 8):**
     * Excel stores Diapers in Cartons (`CTN` / `បាវ` / `កេស`).
     * If `unit_raw` is `CTN`, `Carton`, `កេស`, or `បាវ` (or unspecified default for diaper cartons), set `quantity_ctn = quantity_raw` (do NOT use `Total Bag`).
     * If `unit_raw` is `Pcs`, `Pack`, `Bag`, `កញ្ចប់`, `ថង់`, or `ដុំ` (e.g. `Cori Big XL = 4 bag` or `4 pcs`), divide `quantity_ctn = quantity_raw / Pcs/Ctn` (rounded to 4 decimals, e.g. `4 ÷ 4 = 1 Ctn`) and note the conversion in `note`.
   - **Ponyra / សំឡីអនាម័យ items (Category = Ponyra, Rows 60–64, Codes LDC-001..LDC-005):**
     * Excel stores Ponyra in individual pieces/packs (`ដុំ` / `Pcs`)!
     * **1 ថង់តូច (Small Bag / S-Bag / 1x10) = 10 ដុំ (Pcs)** → MUST multiply `quantity_ctn = quantity_raw * 10`!
     * **1 ថង់ធំ (Big Bag / Large Bag / B-Bag / CTN / Carton / កេស / បាវ / Box / 1x60) = 60 ដុំ (Pcs)** → MUST multiply `quantity_ctn = quantity_raw * 60`!
     * **1 Pcs / ដុំ** → `quantity_ctn = quantity_raw`.
     * Double-check against the `សរុបជារាយ (Total Bag)` column on the PDF: for Ponyra, `Total Bag` usually equals the exact quantity in `ដុំ` (e.g. `2 ថង់តូច` → `Total Bag = 20`, `1 ថង់ធំ` → `Total Bag = 60`).
     * Explain the unit multiplication clearly in `note` (e.g. "2 ថង់តូច × 10 = 20 ដុំ").
   - **Other items with Pcs/Ctn = 1 (Gifts, Testers, Skin Care, Bottles, Wet Wipes):**
     * Set `quantity_ctn = quantity_raw`.
   - Include free goods / bonus items / gifts shown inside the numbered table (`Gift - ...`).
5. Write `summary_kh` in natural, concise Khmer (1 sentence).

=== EXCEL PRODUCT CATALOG (Row | Code | Category | Item Name | Pcs/Ctn) ===
{catalog_text}
"""


DEFAULT_FALLBACK_MODELS: tuple[str, ...] = ("gemini-3.5-flash", "gemini-3.1-flash-lite")


def _is_transient_error(exc: Exception) -> bool:
    msg = str(exc).lower()
    return any(
        token in msg
        for token in (
            "503",
            "unavailable",
            "high demand",
            "overloaded",
            "429",
            "resource_exhausted",
            "rate limit",
            "temporarily",
            "timeout",
            "timed out",
            "deadline",
        )
    )


def _is_model_not_found(exc: Exception) -> bool:
    msg = str(exc).lower()
    return "404" in msg or "not_found" in msg or "no longer available" in msg


class StockAIAgent:
    """Multimodal Gemini agent that parses invoice PDFs/images into structured Excel entries."""

    def __init__(
        self,
        api_key: str,
        model: str = "gemini-3.5-flash-lite",
        default_sheet: SheetTarget = "1-WH-SC",
        fallback_models: Optional[Iterable[str]] = None,
        max_retries_per_model: int = 3,
        base_retry_delay: float = 2.0,
        force_out_only: bool = True,
        photo_model: str = "gemini-3.5-flash",
    ) -> None:
        if not api_key:
            raise ValueError("សូមកំណត់ GEMINI_API_KEY នៅក្នុងឯកសារ .env ជាមុនសិន!")
        self.client = genai.Client(api_key=api_key)
        self.model = model
        self.photo_model = (photo_model or "gemini-3.5-flash").strip()
        self.default_sheet: SheetTarget = default_sheet
        self.force_out_only = force_out_only
        raw_fallbacks = list(fallback_models) if fallback_models is not None else list(DEFAULT_FALLBACK_MODELS)
        self.fallback_models = [m for m in raw_fallbacks if m and m != model]
        self.max_retries_per_model = max(1, max_retries_per_model)
        self.base_retry_delay = max(0.0, base_retry_delay)

    def _call_with_retry_and_fallback(
        self,
        contents: list[object],
        config: types.GenerateContentConfig,
        preferred_model: Optional[str] = None,
    ):
        """Call Gemini with exponential backoff on 503/429 and automatic fallback models."""
        primary = preferred_model or self.model
        candidate_models: list[str] = []
        for m in [primary, self.model, *self.fallback_models]:
            if m and m not in candidate_models:
                candidate_models.append(m)
        last_exc: Optional[Exception] = None

        for model_name in candidate_models:
            for attempt in range(1, self.max_retries_per_model + 1):
                try:
                    response = self.client.models.generate_content(
                        model=model_name,
                        contents=contents,
                        config=config,
                    )
                    if model_name != primary:
                        logger.info("Succeeded using fallback Gemini model: %s", model_name)
                    return response
                except Exception as exc:
                    last_exc = exc
                    if _is_model_not_found(exc):
                        logger.warning("Model %s not available (404); trying next fallback...", model_name)
                        break
                    if _is_transient_error(exc):
                        if attempt < self.max_retries_per_model:
                            delay = self.base_retry_delay * (2 ** (attempt - 1))
                            logger.warning(
                                "Model %s busy (attempt %d/%d): %s — retrying in %.1fs",
                                model_name,
                                attempt,
                                self.max_retries_per_model,
                                str(exc)[:120],
                                delay,
                            )
                            time.sleep(delay)
                            continue
                        logger.warning(
                            "Model %s still busy after %d attempts; switching to next fallback model...",
                            model_name,
                            self.max_retries_per_model,
                        )
                        break
                    # Non-transient error (e.g. invalid API key / bad request): fail immediately
                    raise

        if last_exc and _is_transient_error(last_exc):
            raise RuntimeError(
                "ម៉ាស៊ីនមេ Google Gemini កំពុងមានអ្នកប្រើប្រាស់ច្រើនបណ្តោះអាសន្ន (503/Busy) "
                "ទោះបីបានព្យាយាមឡើងវិញដោយស្វ័យប្រវត្តិរួចហើយក៏ដោយ។ សូមរង់ចាំ ១០–៣០ វិនាទី រួចទម្លាក់ឯកសារម្តងទៀត!"
            ) from last_exc
        if last_exc:
            raise last_exc
        raise RuntimeError("មិនអាចភ្ជាប់ទៅកាន់ Gemini AI បានទេ។")

    def analyze_document(
        self,
        file_path: Path,
        catalog: list[CatalogItem],
        user_caption: str = "",
    ) -> ExtractedDocument:
        """Analyze a single PDF or image file and return a validated ExtractedDocument."""
        return self.analyze_documents([file_path], catalog, user_caption=user_caption)

    def analyze_documents(
        self,
        file_paths: list[Path],
        catalog: list[CatalogItem],
        user_caption: str = "",
    ) -> ExtractedDocument:
        """Analyze 1 or multiple pages (e.g., 2–4 photos of ONE invoice) together in a single AI pass."""
        paths = [Path(p) for p in file_paths]
        if not paths:
            raise ValueError("No document files provided")
        for fp in paths:
            if not fp.exists():
                raise FileNotFoundError(f"Document not found: {fp}")

        parts: list[object] = []
        has_image = False
        for fp in paths:
            mime_type, _ = mimetypes.guess_type(str(fp))
            if not mime_type:
                mime_type = "application/pdf" if fp.suffix.lower() == ".pdf" else "image/jpeg"
            if mime_type.startswith("image/"):
                has_image = True
            parts.append(types.Part.from_bytes(data=fp.read_bytes(), mime_type=mime_type))

        catalog_text = format_catalog_for_prompt(catalog)
        system_instruction = _build_system_instruction(catalog_text, self.default_sheet)

        if len(paths) > 1:
            user_prompt = (
                f"ឯកសារទាំង {len(paths)} សន្លឹកនេះគឺជា **បុងតែមួយ** (ទំព័រទី 1 ដល់ទំព័រទី {len(paths)})។ "
                "សូមអានគ្រប់សន្លឹកទាំងអស់រួមបញ្ចូលគ្នា ទាញយកឈ្មោះហាង/ប្រភព, ថ្ងៃខែ, ប្រភេទចេញ/ចូល (ពិនិត្យស្នាមគូសកែដោយដៃលើចំណងជើងផង!), "
                "DN/CI, និងបញ្ជីទំនិញទាំងអស់ឱ្យបានត្រឹមត្រូវបំផុតតាមតារាង Catalog។"
            )
        else:
            user_prompt = (
                "សូមអានឯកសារនេះ (ពិនិត្យទាំងអក្សរព្រីន អក្សរសរសេរដៃ ស្នាមគូសកែ ចំណងជើងជួរឈរ កេស-Ctn / ដុំ-Pcs និងជួរ Remark) "
                "រួចទាញយកទិន្នន័យហាង/ប្រភព, DN, CI, និងបញ្ជីទំនិញទាំងអស់ឱ្យបានត្រឹមត្រូវបំផុតតាមតារាង Catalog។"
            )
        if user_caption.strip():
            user_prompt += f"\n\nកំណត់ចំណាំពីអ្នកប្រើប្រាស់ (Telegram caption): {user_caption.strip()}"

        parts.append(user_prompt)

        # Use the stronger multimodal model (gemini-3.5-flash) for photos/handwritten images
        preferred = getattr(self, "photo_model", None) if has_image else self.model
        response = self._call_with_retry_and_fallback(
            contents=parts,
            config=types.GenerateContentConfig(
                system_instruction=system_instruction,
                temperature=0.1,
                response_mime_type="application/json",
                response_schema=ExtractedDocument,
            ),
            preferred_model=preferred,
        )

        raw_json = response.text
        if not raw_json:
            raise RuntimeError("AI មិនបានឆ្លើយតបទិន្នន័យត្រឡប់មកវិញទេ។ សូមព្យាយាមម្តងទៀត។")

        doc = ExtractedDocument.model_validate_json(raw_json)
        return self._post_validate(doc, catalog, user_caption, is_photo_input=has_image)

    def analyze_text_entry(
        self,
        raw_text: str,
        catalog: list[CatalogItem],
        forced_direction: TransactionDirection = "IN",
        context_shop: str = "",
        context_dn: str = "",
        context_ci: str = "",
    ) -> ExtractedDocument:
        """Parse free-form Khmer/English stock text typed directly in Telegram chat into catalog items."""
        cleaned = (raw_text or "").strip()
        if not cleaned:
            raise ValueError("សូមវាយឈ្មោះទំនិញ និងចំនួនជាមុនសិន!")

        catalog_text = format_catalog_for_prompt(catalog)
        system_instruction = _build_system_instruction(catalog_text, self.default_sheet)

        ctx_lines: list[str] = []
        if context_shop:
            ctx_lines.append(f"- ហាងភ្ជាប់ពីបុងប្តូរ (Default Shop): {context_shop}")
        if context_dn:
            ctx_lines.append(f"- DN ភ្ជាប់ពីបុងប្តូរ (Default DN): {context_dn}")
        if context_ci:
            ctx_lines.append(f"- CI ភ្ជាប់ពីបុងប្តូរ (Default CI): {context_ci}")
        ctx_block = ("\n" + "\n".join(ctx_lines)) if ctx_lines else ""

        dir_desc = "IN (ស្តុកចូល / ទំនិញប្តូរចូល / សងវិញ)" if forced_direction == "IN" else "OUT (ស្តុកចេញ)"
        user_prompt = (
            f"អ្នកប្រើប្រាស់បានវាយបញ្ចូលទិន្នន័យស្តុកដោយផ្ទាល់លើ Telegram Chatbot សម្រាប់ប្រតិបត្តិការ **{dir_desc}**។\n"
            f"សូមបំបែករាល់មុខទំនិញក្នុងសារខាងក្រោម ហើយចាត់ចូលទៅក្នុងជួរ Row / SKU / ប្រភេទ (Category) ឱ្យបានត្រឹមត្រូវបំផុតតាម Catalog "
            f"រួមទាំងបំប្លែងខ្នាត (កេស / ដុំ / ថង់តូច / ថង់ធំ) តាមច្បាប់។\n"
            f"កំណត់ `direction = \"{forced_direction}\"` និង `target_sheet = \"1-WH-SC\"`។{ctx_block}\n\n"
            f"សារពីអ្នកប្រើប្រាស់៖\n{cleaned}"
        )

        response = self._call_with_retry_and_fallback(
            contents=[user_prompt],
            config=types.GenerateContentConfig(
                system_instruction=system_instruction,
                temperature=0.1,
                response_mime_type="application/json",
                response_schema=ExtractedDocument,
            ),
        )

        raw_json = response.text
        if not raw_json:
            raise RuntimeError("AI មិនបានឆ្លើយតបទិន្នន័យត្រឡប់មកវិញទេ។ សូមព្យាយាមម្តងទៀត។")

        doc = ExtractedDocument.model_validate_json(raw_json)
        doc.target_sheet = "1-WH-SC"
        doc.direction = forced_direction
        if not doc.shop_name.strip() and context_shop:
            doc.shop_name = context_shop
        if not doc.dn_number.strip() and context_dn:
            doc.dn_number = context_dn
        if not doc.invoice_ci_number.strip() and context_ci:
            doc.invoice_ci_number = context_ci
        if forced_direction == "IN" and doc.document_type not in ("GOODS_RECEIPT", "RETURN"):
            doc.document_type = "RETURN" if (context_shop or context_dn) else "GOODS_RECEIPT"

        # Validate against catalog with forced direction (never overridden by force_out_only)
        validated = self._post_validate(
            doc,
            catalog,
            user_caption="",
            explicit_direction_override=forced_direction,
        )
        return validated

    def _post_validate(
        self,
        doc: ExtractedDocument,
        catalog: list[CatalogItem],
        user_caption: str,
        explicit_direction_override: Optional[TransactionDirection] = None,
        is_photo_input: bool = False,
    ) -> ExtractedDocument:
        """Sanitize and double-check AI output against the true Excel catalog and caption hints."""
        by_row = {item.row_index: item for item in catalog}
        by_code = {
            item.system_code.strip().upper(): item
            for item in catalog
            if item.system_code
        }

        sheet_hint, dir_hint = detect_caption_hints(user_caption, self.default_sheet)
        if sheet_hint:
            doc.target_sheet = sheet_hint

        # Preserve AI-detected IN / Return / Goods Receipt / mixed Exchange lines on photos & exchange slips
        ai_line_dirs = {ln.direction for ln in doc.items if ln.direction in ("IN", "OUT")}
        has_explicit_in_or_exchange = (
            is_photo_input
            or doc.document_type in ("RETURN", "GOODS_RECEIPT")
            or doc.direction == "IN"
            or len(ai_line_dirs) > 1
        )
        force_out = (
            getattr(self, "force_out_only", False)
            and explicit_direction_override is None
            and not has_explicit_in_or_exchange
        )
        if explicit_direction_override is not None:
            doc.direction = explicit_direction_override
        elif force_out:
            doc.direction = "OUT"
        elif dir_hint:
            doc.direction = dir_hint

        for line in doc.items:
            if explicit_direction_override is not None:
                line.direction = explicit_direction_override
            elif force_out:
                line.direction = "OUT"
            elif dir_hint:
                line.direction = dir_hint

            # 1. Cross-verify matched_row & system_code against real catalog
            matched_item: Optional[CatalogItem] = None
            if line.matched_row in by_row:
                matched_item = by_row[line.matched_row]
            elif line.matched_system_code and line.matched_system_code.strip().upper() in by_code:
                matched_item = by_code[line.matched_system_code.strip().upper()]

            if matched_item is not None:
                line.matched_row = matched_item.row_index
                line.matched_item_name = matched_item.item_name
                line.matched_system_code = matched_item.system_code

                is_ponyra = (
                    matched_item.row_index in PONYRA_ROWS
                    or matched_item.category.strip().lower() == "ponyra"
                )

                if is_ponyra:
                    # Enforce Ponyra unit conversion deterministically:
                    #   1 ថង់តូច = 10 ដុំ (Pcs)
                    #   1 ថង់ធំ / CTN / Carton / កេស / បាវ / Box = 60 ដុំ (Pcs)
                    unit_text = (line.unit_raw or "").strip()
                    item_text = (line.pdf_item_text or "").strip()
                    multiplier: Optional[int] = None
                    unit_label_kh = unit_text

                    if PONYRA_BIG_BAG_PATTERNS.search(unit_text) or (
                        not PCS_UNIT_PATTERNS.search(unit_text)
                        and re.search(r"(ថង់ធំ|big\s*bag|large\s*bag)", item_text, re.IGNORECASE)
                    ):
                        multiplier = 60
                        unit_label_kh = unit_text or "ថង់ធំ"
                    elif PONYRA_SMALL_BAG_PATTERNS.search(unit_text) or (
                        not PCS_UNIT_PATTERNS.search(unit_text)
                        and re.search(r"(ថង់តូច|small\s*bag)", item_text, re.IGNORECASE)
                    ):
                        multiplier = 10
                        unit_label_kh = unit_text or "ថង់តូច"
                    elif (
                        line.total_bag_pdf is not None
                        and line.quantity_raw > 0
                        and line.total_bag_pdf > line.quantity_raw
                    ):
                        ratio = round(line.total_bag_pdf / line.quantity_raw, 4)
                        if abs(ratio - 60.0) < 1e-3:
                            multiplier = 60
                            unit_label_kh = unit_text or "ថង់ធំ"
                        elif abs(ratio - 10.0) < 1e-3:
                            multiplier = 10
                            unit_label_kh = unit_text or "ថង់តូច"
                        elif PONYRA_GENERIC_BAG_PATTERNS.search(unit_text):
                            # Trust explicit Total Bag column on PDF when unit is generic Bag/ថង់
                            line.quantity_ctn = round(float(line.total_bag_pdf), 4)
                            note_msg = f"បំប្លែង {line.quantity_raw:g} {unit_text} → {line.quantity_ctn:g} ដុំ (តាម Total Bag)"
                            line.note = f"{line.note}; {note_msg}" if line.note else note_msg

                    if multiplier is not None:
                        expected_pcs = round(float(line.quantity_raw) * multiplier, 4)
                        if abs(line.quantity_ctn - expected_pcs) > 1e-6:
                            line.quantity_ctn = expected_pcs
                        note_msg = f"បំប្លែង {line.quantity_raw:g} {unit_label_kh} × {multiplier} = {expected_pcs:g} ដុំ"
                        if not line.note or f"× {multiplier}" not in line.note:
                            line.note = note_msg
                elif (
                    matched_item.pcs_per_ctn
                    and matched_item.pcs_per_ctn > 1
                    and PCS_UNIT_PATTERNS.search(line.unit_raw or "")
                    and not CTN_UNIT_PATTERNS.search(line.unit_raw or "")
                    and abs(line.quantity_ctn - line.quantity_raw) < 1e-6
                ):
                    converted = round(line.quantity_raw / matched_item.pcs_per_ctn, 4)
                    line.quantity_ctn = converted
                    note_msg = f"បំប្លែង {line.quantity_raw:g} {line.unit_raw} ÷ {matched_item.pcs_per_ctn:g} = {converted:g} Ctn"
                    line.note = f"{line.note}; {note_msg}" if line.note else note_msg
            else:
                if line.matched_row is not None:
                    doc.warnings.append(
                        f"ជួរ Row {line.matched_row} សម្រាប់ '{line.pdf_item_text}' មិនត្រឹមត្រូវក្នុង Excel — ត្រូវបានដកចេញ។"
                    )
                line.matched_row = None
                line.matched_item_name = None

        return doc
