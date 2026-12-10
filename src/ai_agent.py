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
PCS_UNIT_PATTERNS = re.compile(r"(pcs|pc|pack|pkt|unit|ea|piece|ដុំ|កញ្ចប់|ដប)", re.IGNORECASE)

# Ponyra / សំឡីអនាម័យ unit conversion rules (Excel stores individual ដុំ / Pcs):
#   1 ថង់តូច (small bag) = 10 ដុំ (Pcs)
#   1 ថង់ធំ (big bag / CTN / Carton / កេស / បាវ / Box) = 60 ដុំ (Pcs)
PONYRA_SMALL_BAG_PATTERNS = re.compile(
    r"(ថង់តូច|small\s*bag|s[\-\s]?bag|bag\s*\(?10\)?|1\s*x\s*10)",
    re.IGNORECASE,
)
PONYRA_BIG_BAG_PATTERNS = re.compile(
    r"(ថង់ធំ|big\s*bag|large\s*bag|b[\-\s]?bag|l[\-\s]?bag|bag\s*\(?60\)?|1\s*x\s*60|ctn|carton|box|case|កេស|បាវ)",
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
    if re.search(r"\b(in|return|receipt|receive)\b", text) or any(
        k in text for k in ("ចូល", "សងវិញ", "ទិញចូល", "នាំចូល")
    ):
        dir_hint = "IN"
    elif re.search(r"\b(out|delivery|sale|dispatch)\b", text) or any(
        k in text for k in ("ចេញ", "ដឹកជូន", "លក់ចេញ")
    ):
        dir_hint = "OUT"

    return sheet_hint, dir_hint


def _build_system_instruction(catalog_text: str, default_sheet: SheetTarget) -> str:
    return f"""You are an expert warehouse stock data-entry AI agent for LK Childcare and Baby Products Co., Ltd (Cambodia).
Your job is to accurately read PDF delivery notes (DN), commercial invoices (CI), goods receipts, or return slips (in Khmer and/or English), and map every product line to the exact Excel warehouse catalog below.

=== EXCEL WORKBOOK RULES ===
1. Two target sheets:
   - "1-WH-SC" (ស្តុកឆៅ - Raw/Physical Warehouse Stock): Actual deliveries dispatched from warehouse or goods received into warehouse. Use this as the default ({default_sheet}) unless the document or user note clearly says it is an undelivered/pending invoice ("ប៉ុងមិនទាន់ដឹកចេញ" / "2-WH-SSC" / "ស្តុកឆ្អិន").
   - "2-WH-SSC" (ស្តុកឆ្អិន - Pending Delivery): Invoices issued today but NOT yet delivered out of the warehouse.
2. Header fields to extract:
   - shop_name: Customer / Shop name (ឈ្មោះ ហាង), e.g., shop name printed under Customer / Bill To / Ship To / ឈ្មោះអតិថិជន.
   - dn_number: Delivery Note number (DN / DN-ដឹក), e.g., DN-2026-00123. Leave "" if not present.
   - invoice_ci_number: Invoice / CI number (INVOICE-CI), e.g., CI-2026-00456 or INV-xxx. Leave "" if not present.
   - date: Document date in YYYY-MM-DD format.
   - direction: "OUT" for deliveries/sales to shops; "IN" for stock received into warehouse or customer returns.
3. Product matching rules:
   - Match each PDF line item to ONE exact row in the catalog below.
   - Prioritize matching by System Code (e.g., CR-006, CRG-001, JP-001, BCP-001, BB-001, TS-021) if a code is visible on the PDF.
   - Otherwise match by brand + product line + pack type (កញ្ចប់តូច [1x8] vs កញ្ចប់ធំ [1x4] vs Gold vs JuJu & Pony vs Ponyra vs Gifts vs Tester vs Skin Care vs Bottle vs Wet Wipe) + exact size (NB, S, ST, SP, M, L, XL, XXL, 3XL).
   - NEVER guess wildly: if an item is genuinely not in the catalog, set matched_row = null, matched_item_name = null, confidence = 0.0, and add a clear Khmer warning in warnings[].
4. Quantity & Unit conversion (CRITICAL — READ CAREFULLY):
   - ONLY extract line items from the numbered product table (ល.រ / No. 1, 2, 3...). Do NOT treat footer memo summary lines (like '***ចំណាំ : -ប្រូម៉ូសិនសរុប 48ដុំ') as separate product items!
   - Always record the exact 'ចំនួន (Qty)' into `quantity_raw`, the exact 'ខ្នាត (UoM)' into `unit_raw`, and 'សរុបជារាយ (Total Bag)' (if present) into `total_bag_pdf`.
   - **Diaper items (Pcs/Ctn > 1, e.g. 4, 6, 8):**
     * Excel stores Diapers in Cartons (`CTN` / `បាវ` / `កេស`).
     * If `unit_raw` is `CTN`, `Carton`, `កេស`, or `បាវ`, set `quantity_ctn = quantity_raw` (do NOT use `Total Bag`).
     * If `unit_raw` is `Pcs`, `Pack`, `កញ្ចប់`, or `ដុំ`, divide `quantity_ctn = quantity_raw / Pcs/Ctn` (rounded to 4 decimals) and note the conversion in `note`.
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
    ) -> None:
        if not api_key:
            raise ValueError("សូមកំណត់ GEMINI_API_KEY នៅក្នុងឯកសារ .env ជាមុនសិន!")
        self.client = genai.Client(api_key=api_key)
        self.model = model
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
    ):
        """Call Gemini with exponential backoff on 503/429 and automatic fallback models."""
        candidate_models = [self.model, *self.fallback_models]
        last_exc: Optional[Exception] = None

        for model_name in candidate_models:
            for attempt in range(1, self.max_retries_per_model + 1):
                try:
                    response = self.client.models.generate_content(
                        model=model_name,
                        contents=contents,
                        config=config,
                    )
                    if model_name != self.model:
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
        """Analyze a PDF or image file and return a validated ExtractedDocument."""
        file_path = Path(file_path)
        if not file_path.exists():
            raise FileNotFoundError(f"Document not found: {file_path}")

        mime_type, _ = mimetypes.guess_type(str(file_path))
        if not mime_type:
            mime_type = "application/pdf" if file_path.suffix.lower() == ".pdf" else "image/jpeg"

        file_bytes = file_path.read_bytes()
        catalog_text = format_catalog_for_prompt(catalog)
        system_instruction = _build_system_instruction(catalog_text, self.default_sheet)

        user_prompt = "សូមអានឯកសារនេះ រួចទាញយកទិន្នន័យហាង, DN, CI, និងបញ្ជីទំនិញទាំងអស់ឱ្យបានត្រឹមត្រូវបំផុតតាមតារាង Catalog។"
        if user_caption.strip():
            user_prompt += f"\n\nកំណត់ចំណាំពីអ្នកប្រើប្រាស់ (Telegram caption): {user_caption.strip()}"

        response = self._call_with_retry_and_fallback(
            contents=[
                types.Part.from_bytes(data=file_bytes, mime_type=mime_type),
                user_prompt,
            ],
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
        return self._post_validate(doc, catalog, user_caption)

    def _post_validate(
        self,
        doc: ExtractedDocument,
        catalog: list[CatalogItem],
        user_caption: str,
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

        force_out = getattr(self, "force_out_only", False)
        if force_out:
            doc.direction = "OUT"
        elif dir_hint:
            doc.direction = dir_hint

        for line in doc.items:
            if force_out:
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
