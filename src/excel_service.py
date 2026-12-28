"""Excel service tailored for ទិន្ន័យស្តុក_ឆៅ+ឆ្អិន_ឃ្លាំង_A_.xlsx.

Workbook structure:
- Sheet '1-WH-SC': ស្តុកឆៅ (actual dispatched/received warehouse stock)
    - Date in B4
    - 98 invoice slots starting at D/E (slot 1) through GP/GQ (slot 98)
    - Row 6: Slot number (int)
    - Row 7: ឈ្មោះ ហាង (Shop name, merged across In/Out pair)
    - Row 8: DN-ដឹក (Delivery Note, merged across In/Out pair)
    - Row 9: INVOICE-CI (Commercial Invoice, merged across In/Out pair)
    - Rows 12..241: Product catalog rows (Col A = No., Col B = Item name, subtotal rows have =SUM formulas)
- Sheet '2-WH-SSC': ស្តុកឆ្អិន (Compare Stock with System + ប៉ុងមិនទាន់ដឹកចេញក្នុងថ្ងៃ)
    - 32 invoice slots starting at G/H (slot 1) through BQ/BR (slot 33)
    - Same rows 6..9 and 12..241 layout
    - Col CJ (88): System Code (e.g. CR-006, CRG-001, JP-001)
    - Col CK (89): Pcs per Ctn (ដុំ/កេស)
"""

from __future__ import annotations

import datetime as dt
import logging
import shutil
from copy import copy
from dataclasses import dataclass
from pathlib import Path
from typing import Optional

import openpyxl
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from src.models import CatalogItem, ExtractedDocument, SheetTarget, TransactionDirection, WriteResult

logger = logging.getLogger(__name__)

SHEET_SC: SheetTarget = "1-WH-SC"
SHEET_SSC: SheetTarget = "2-WH-SSC"

ROW_DATE = 4
ROW_SLOT_NUM = 6
ROW_SHOP_NAME = 7
ROW_DN_NUM = 8
ROW_CI_NUM = 9
ROW_FIRST_ITEM = 12

COL_NO = 1
COL_ITEM_NAME = 2
COL_SSC_SYSTEM_CODE = 88  # CJ
COL_SSC_PCS_PER_CTN = 89  # CK


class ExcelFileLockedError(RuntimeError):
    """Raised when the Excel file is open in another program (e.g. Microsoft Excel)."""


class ExcelSlotFullError(RuntimeError):
    """Raised when no empty invoice slots remain in the target sheet."""


@dataclass
class BatchWriteRequest:
    doc: ExtractedDocument
    target_sheet: SheetTarget
    direction: Optional[TransactionDirection] = None
    check_duplicates: bool = True
    target_slot_number: Optional[int] = None


@dataclass
class BatchWriteOutcome:
    result: Optional[WriteResult] = None
    duplicates: list["ExistingSlotInfo"] = None  # type: ignore[assignment]
    error: Optional[Exception] = None

    def __post_init__(self) -> None:
        if self.duplicates is None:
            self.duplicates = []


@dataclass(frozen=True)
class InvoiceSlot:
    slot_number: int
    in_col: int
    out_col: int

    @property
    def in_letter(self) -> str:
        return get_column_letter(self.in_col)

    @property
    def out_letter(self) -> str:
        return get_column_letter(self.out_col)


@dataclass(frozen=True)
class ExistingSlotInfo:
    sheet_name: SheetTarget
    slot_number: int
    in_col_letter: str
    out_col_letter: str
    shop_name: str
    dn_number: str
    invoice_ci_number: str
    item_count: int


def _resolve_top_left_cell(ws: Worksheet, row: int, col: int):
    """Return the writable top-left cell if (row, col) belongs to a merged range."""
    for merged_range in ws.merged_cells.ranges:
        if (
            merged_range.min_row <= row <= merged_range.max_row
            and merged_range.min_col <= col <= merged_range.max_col
        ):
            return ws.cell(merged_range.min_row, merged_range.min_col)
    return ws.cell(row, col)


def _norm_text(val: object) -> str:
    if val is None:
        return ""
    return str(val).strip()


def _is_formula(val: object) -> bool:
    return isinstance(val, str) and val.strip().startswith("=")


class ExcelStockService:
    """Reads catalog metadata and writes daily invoice slots safely into the stock workbook."""

    def __init__(self, excel_path: Path, backup_dir: Path, max_backups: int = 50) -> None:
        self.excel_path = Path(excel_path)
        self.backup_dir = Path(backup_dir)
        self.max_backups = max_backups
        self._catalog_cache: Optional[list[CatalogItem]] = None

    def clear_catalog_cache(self) -> None:
        self._catalog_cache = None

    def _check_exists(self) -> None:
        if not self.excel_path.exists():
            raise FileNotFoundError(
                f"រកមិនឃើញឯកសារ Excel ទេ៖ {self.excel_path}"
            )

    def _check_writable(self) -> None:
        """Fail fast with a friendly message if Microsoft Excel currently holds a lock."""
        self._check_exists()
        try:
            with open(self.excel_path, "r+b"):
                pass
        except PermissionError as exc:
            raise ExcelFileLockedError(
                f"មិនអាចរក្សាទុកចូល Excel បានទេ ព្រោះឯកសារ '{self.excel_path.name}' "
                "កំពុងបើកនៅក្នុង Microsoft Excel។ សូមបិទ Excel សិន រួចចុចប៊ូតុងយល់ព្រមម្តងទៀត!"
            ) from exc

    def create_backup(self) -> Path:
        """Copy the workbook into backup_dir with a timestamp before any write."""
        self._check_exists()
        self.backup_dir.mkdir(parents=True, exist_ok=True)
        stamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
        backup_name = f"{self.excel_path.stem}_backup_{stamp}{self.excel_path.suffix}"
        backup_path = self.backup_dir / backup_name
        shutil.copy2(self.excel_path, backup_path)
        self._prune_old_backups()
        return backup_path

    def _prune_old_backups(self) -> None:
        backups = sorted(
            self.backup_dir.glob(f"{self.excel_path.stem}_backup_*{self.excel_path.suffix}"),
            key=lambda p: p.stat().st_mtime,
            reverse=True,
        )
        for old in backups[self.max_backups :]:
            try:
                old.unlink()
            except OSError:
                logger.warning("Failed to delete old backup: %s", old)

    def _extract_slots(self, ws: Worksheet) -> list[InvoiceSlot]:
        """Detect all invoice (In, Out) column pairs robustly (int, float, string, formula, or In/Out headers)."""
        slots: list[InvoiceSlot] = []
        max_col = ws.max_column
        is_ssc = (ws.title or "").strip().upper() == SHEET_SSC
        start_col = 7 if is_ssc else 4  # On 2-WH-SSC, Cols D/E are 'Total 1-ឃ្លាំង SC'

        def _parse_slot_int(val: object) -> Optional[int]:
            if isinstance(val, bool) or val is None:
                return None
            if isinstance(val, int) and val > 0:
                return val
            if isinstance(val, float) and val.is_integer() and val > 0:
                return int(val)
            if isinstance(val, str):
                s = val.strip()
                if s.isdigit() and int(s) > 0:
                    return int(s)
            return None

        def _is_in_out_pair(col_idx: int) -> bool:
            for hdr_r in (10, 9, 11, 8):
                v1 = _norm_text(ws.cell(hdr_r, col_idx).value).lower()
                v2 = _norm_text(ws.cell(hdr_r, col_idx + 1).value).lower()
                if v1 == "in" and v2 == "out":
                    return True
            return False

        # Pass 1: Read Row 6 slot numbers (supports int, float 1.0, digit strings, and formulas like =D6+1)
        col = start_col
        next_num = 1
        while col < max_col:
            slot_val = ws.cell(ROW_SLOT_NUM, col).value
            parsed = _parse_slot_int(slot_val)
            if parsed is not None:
                slots.append(InvoiceSlot(slot_number=parsed, in_col=col, out_col=col + 1))
                next_num = parsed + 1
                col += 2
            elif _is_formula(slot_val) and _is_in_out_pair(col):
                slots.append(InvoiceSlot(slot_number=next_num, in_col=col, out_col=col + 1))
                next_num += 1
                col += 2
            else:
                col += 1

        if slots:
            return slots

        # Pass 2 (Fallback): Detect every ("In", "Out") column pair directly from header rows (Rows 8..12)
        col = start_col
        slot_idx = 1
        while col < max_col:
            if _is_in_out_pair(col):
                slots.append(InvoiceSlot(slot_number=slot_idx, in_col=col, out_col=col + 1))
                slot_idx += 1
                col += 2
            else:
                col += 1

        return slots

    def _extract_catalog_from_wb(self, wb: openpyxl.Workbook) -> list[CatalogItem]:
        """Read all valid product rows and cross-reference System Code + Pcs/Ctn from 2-WH-SSC."""
        ws_sc = wb[SHEET_SC]
        ws_ssc = wb[SHEET_SSC] if SHEET_SSC in wb.sheetnames else None

        catalog: list[CatalogItem] = []
        current_category = _norm_text(ws_sc.cell(11, COL_ITEM_NAME).value) or "Diaper"

        for r in range(ROW_FIRST_ITEM, ws_sc.max_row + 1):
            col_a = ws_sc.cell(r, COL_NO).value
            col_b = _norm_text(ws_sc.cell(r, COL_ITEM_NAME).value)
            col_d = ws_sc.cell(r, 4).value

            if not col_b:
                continue

            # Subtotal / Grand Total rows are never writable item rows
            if _is_formula(col_d) or col_b.lower().startswith("total") or col_b.lower().startswith("grand total"):
                continue

            # Category heading rows have empty Col A
            if col_a is None:
                current_category = col_b
                continue

            sys_code: Optional[str] = None
            pcs_per_ctn: Optional[float] = None
            if ws_ssc is not None:
                raw_code = _norm_text(ws_ssc.cell(r, COL_SSC_SYSTEM_CODE).value)
                sys_code = raw_code or None
                raw_pcs = ws_ssc.cell(r, COL_SSC_PCS_PER_CTN).value
                if isinstance(raw_pcs, (int, float)) and raw_pcs > 0:
                    pcs_per_ctn = float(raw_pcs)

            catalog.append(
                CatalogItem(
                    row_index=r,
                    category=current_category,
                    item_name=col_b,
                    system_code=sys_code,
                    pcs_per_ctn=pcs_per_ctn,
                )
            )

        return catalog

    def load_catalog(self, force_refresh: bool = False) -> list[CatalogItem]:
        """Load the full product catalog from the Excel workbook (cached in memory for speed)."""
        if not force_refresh and self._catalog_cache is not None:
            return list(self._catalog_cache)
        self._check_exists()
        wb = openpyxl.load_workbook(self.excel_path, data_only=False)
        try:
            catalog = self._extract_catalog_from_wb(wb)
            self._catalog_cache = catalog
            return list(catalog)
        finally:
            wb.close()

    def search_catalog(self, keyword: str, limit: int = 15) -> list[CatalogItem]:
        """Search items by System Code or partial Khmer/English name."""
        kw = keyword.strip().lower()
        if not kw:
            return []
        catalog = self.load_catalog()
        matches = [
            item
            for item in catalog
            if kw in item.item_name.lower()
            or (item.system_code and kw in item.system_code.lower())
            or kw in item.category.lower()
        ]
        return matches[:limit]

    def _slot_is_occupied(
        self, ws: Worksheet, slot: InvoiceSlot, valid_rows: set[int]
    ) -> tuple[bool, int]:
        """Return (is_occupied, non_empty_item_count) for a given slot."""
        shop = _norm_text(_resolve_top_left_cell(ws, ROW_SHOP_NAME, slot.in_col).value)
        dn = _norm_text(_resolve_top_left_cell(ws, ROW_DN_NUM, slot.in_col).value)
        ci = _norm_text(_resolve_top_left_cell(ws, ROW_CI_NUM, slot.in_col).value)

        item_count = 0
        for r in valid_rows:
            v_in = ws.cell(r, slot.in_col).value
            v_out = ws.cell(r, slot.out_col).value
            if (v_in is not None and v_in != "") or (v_out is not None and v_out != ""):
                item_count += 1

        occupied = bool(shop or dn or ci or item_count > 0)
        return occupied, item_count

    def _find_duplicates_in_loaded_wb(
        self,
        wb: openpyxl.Workbook,
        valid_rows: set[int],
        dn_number: str = "",
        invoice_ci_number: str = "",
    ) -> list[ExistingSlotInfo]:
        dn_clean = dn_number.strip().lower()
        ci_clean = invoice_ci_number.strip().lower()
        if not dn_clean and not ci_clean:
            return []

        duplicates: list[ExistingSlotInfo] = []
        for sname in (SHEET_SC, SHEET_SSC):
            if sname not in wb.sheetnames:
                continue
            ws = wb[sname]
            for slot in self._extract_slots(ws):
                shop = _norm_text(_resolve_top_left_cell(ws, ROW_SHOP_NAME, slot.in_col).value)
                dn = _norm_text(_resolve_top_left_cell(ws, ROW_DN_NUM, slot.in_col).value)
                ci = _norm_text(_resolve_top_left_cell(ws, ROW_CI_NUM, slot.in_col).value)
                dn_match = bool(dn_clean and dn and dn.lower() == dn_clean)
                ci_match = bool(ci_clean and ci and ci.lower() == ci_clean)
                if dn_match or ci_match:
                    _, count = self._slot_is_occupied(ws, slot, valid_rows)
                    duplicates.append(
                        ExistingSlotInfo(
                            sheet_name=sname,
                            slot_number=slot.slot_number,
                            in_col_letter=slot.in_letter,
                            out_col_letter=slot.out_letter,
                            shop_name=shop,
                            dn_number=dn,
                            invoice_ci_number=ci,
                            item_count=count,
                        )
                    )
        return duplicates

    def find_duplicates_in_workbook(
        self, dn_number: str = "", invoice_ci_number: str = ""
    ) -> list[ExistingSlotInfo]:
        """Check both 1-WH-SC and 2-WH-SSC for matching DN or Invoice-CI numbers."""
        dn_clean = dn_number.strip().lower()
        ci_clean = invoice_ci_number.strip().lower()
        if not dn_clean and not ci_clean:
            return []

        self._check_exists()
        wb = openpyxl.load_workbook(self.excel_path, data_only=False)
        try:
            catalog = self._extract_catalog_from_wb(wb)
            valid_rows = {item.row_index for item in catalog}
            return self._find_duplicates_in_loaded_wb(wb, valid_rows, dn_number, invoice_ci_number)
        finally:
            wb.close()

    def get_daily_status(self) -> dict[str, object]:
        """Summarize workbook date and all currently filled slots in 1-WH-SC and 2-WH-SSC."""
        self._check_exists()
        wb = openpyxl.load_workbook(self.excel_path, data_only=False)
        try:
            catalog = self._extract_catalog_from_wb(wb)
            valid_rows = {item.row_index for item in catalog}
            ws_sc = wb[SHEET_SC]
            raw_date = ws_sc.cell(ROW_DATE, 2).value
            if isinstance(raw_date, (dt.datetime, dt.date)):
                date_str = raw_date.strftime("%Y-%m-%d")
            else:
                date_str = _norm_text(raw_date)

            sheets_summary: dict[str, dict[str, object]] = {}
            for sname in (SHEET_SC, SHEET_SSC):
                if sname not in wb.sheetnames:
                    continue
                ws = wb[sname]
                slots = self._extract_slots(ws)
                filled: list[ExistingSlotInfo] = []
                for slot in slots:
                    occupied, item_count = self._slot_is_occupied(ws, slot, valid_rows)
                    if occupied:
                        filled.append(
                            ExistingSlotInfo(
                                sheet_name=sname,
                                slot_number=slot.slot_number,
                                in_col_letter=slot.in_letter,
                                out_col_letter=slot.out_letter,
                                shop_name=_norm_text(_resolve_top_left_cell(ws, ROW_SHOP_NAME, slot.in_col).value),
                                dn_number=_norm_text(_resolve_top_left_cell(ws, ROW_DN_NUM, slot.in_col).value),
                                invoice_ci_number=_norm_text(_resolve_top_left_cell(ws, ROW_CI_NUM, slot.in_col).value),
                                item_count=item_count,
                            )
                        )
                sheets_summary[sname] = {
                    "total_slots": len(slots),
                    "used_slots": len(filled),
                    "entries": filled,
                }

            return {
                "excel_file": self.excel_path.name,
                "workbook_date": date_str,
                "catalog_count": len(catalog),
                "sheets": sheets_summary,
            }
        finally:
            wb.close()

    def _write_one_into_loaded_wb(
        self,
        wb: openpyxl.Workbook,
        valid_rows: dict[int, CatalogItem],
        doc: ExtractedDocument,
        sheet_name: SheetTarget,
        direction_override: Optional[TransactionDirection],
        backup_path: Optional[Path],
        target_slot_number: Optional[int] = None,
    ) -> WriteResult:
        if sheet_name not in wb.sheetnames:
            raise ValueError(f"រកមិនឃើញ Sheet '{sheet_name}' នៅក្នុង Excel ទេ។")

        ws = wb[sheet_name]
        slots = self._extract_slots(ws)

        chosen_slot: Optional[InvoiceSlot] = None
        valid_row_set = set(valid_rows.keys())
        appending_existing_slot = False
        if target_slot_number is not None:
            chosen_slot = next((s for s in slots if s.slot_number == target_slot_number), None)
            if chosen_slot is not None:
                appending_existing_slot = True

        if chosen_slot is None:
            for slot in slots:
                occupied, _ = self._slot_is_occupied(ws, slot, valid_row_set)
                if not occupied:
                    chosen_slot = slot
                    break

        if chosen_slot is None:
            raise ExcelSlotFullError(
                f"Sheet '{sheet_name}' ពេញប្រអប់ Invoice ទាំង {len(slots)} ហើយ!"
            )

        if appending_existing_slot:
            # Preserve existing shop/DN/CI header on the original exchange slot; only fill if blank
            if not _norm_text(_resolve_top_left_cell(ws, ROW_SHOP_NAME, chosen_slot.in_col).value) and doc.shop_name.strip():
                _resolve_top_left_cell(ws, ROW_SHOP_NAME, chosen_slot.in_col).value = doc.shop_name.strip()
            if not _norm_text(_resolve_top_left_cell(ws, ROW_DN_NUM, chosen_slot.in_col).value) and doc.dn_number.strip():
                _resolve_top_left_cell(ws, ROW_DN_NUM, chosen_slot.in_col).value = doc.dn_number.strip()
            if not _norm_text(_resolve_top_left_cell(ws, ROW_CI_NUM, chosen_slot.in_col).value) and doc.invoice_ci_number.strip():
                _resolve_top_left_cell(ws, ROW_CI_NUM, chosen_slot.in_col).value = doc.invoice_ci_number.strip()
        else:
            if doc.shop_name.strip():
                _resolve_top_left_cell(ws, ROW_SHOP_NAME, chosen_slot.in_col).value = doc.shop_name.strip()
            if doc.dn_number.strip():
                _resolve_top_left_cell(ws, ROW_DN_NUM, chosen_slot.in_col).value = doc.dn_number.strip()
            if doc.invoice_ci_number.strip():
                _resolve_top_left_cell(ws, ROW_CI_NUM, chosen_slot.in_col).value = doc.invoice_ci_number.strip()

        aggregates: dict[tuple[int, TransactionDirection], float] = {}
        skipped: list[str] = []

        for line in doc.items:
            if line.matched_row is None or line.matched_row not in valid_rows:
                skipped.append(f"{line.pdf_item_text} ({line.quantity_raw} {line.unit_raw})")
                continue
            if line.quantity_ctn <= 0:
                skipped.append(f"{line.pdf_item_text} (qty <= 0)")
                continue

            effective_dir: TransactionDirection = direction_override or line.direction or doc.direction
            key = (line.matched_row, effective_dir)
            aggregates[key] = round(aggregates.get(key, 0.0) + float(line.quantity_ctn), 4)

        for (row_idx, direction), qty_ctn in aggregates.items():
            target_col = chosen_slot.out_col if direction == "OUT" else chosen_slot.in_col
            cell = ws.cell(row_idx, target_col)
            if _is_formula(cell.value):
                skipped.append(f"Row {row_idx} contains formula — skipped for safety")
                continue
            final_qty = float(qty_ctn)
            if appending_existing_slot and isinstance(cell.value, (int, float)):
                final_qty = round(float(cell.value) + final_qty, 4)
            cell.value = int(final_qty) if final_qty.is_integer() else final_qty
            if direction == "IN":
                # Highlight IN values in red font (matching LK warehouse sheet convention)
                base_font = copy(cell.font) if cell.font else Font()
                cell.font = Font(
                    name=base_font.name,
                    size=base_font.size,
                    bold=base_font.bold,
                    italic=base_font.italic,
                    color="DC2626",
                )

        existing_shop = _norm_text(_resolve_top_left_cell(ws, ROW_SHOP_NAME, chosen_slot.in_col).value)
        existing_dn = _norm_text(_resolve_top_left_cell(ws, ROW_DN_NUM, chosen_slot.in_col).value)
        existing_ci = _norm_text(_resolve_top_left_cell(ws, ROW_CI_NUM, chosen_slot.in_col).value)

        return WriteResult(
            sheet_name=sheet_name,
            slot_number=chosen_slot.slot_number,
            in_col_letter=chosen_slot.in_letter,
            out_col_letter=chosen_slot.out_letter,
            shop_name=existing_shop or doc.shop_name.strip(),
            dn_number=existing_dn or doc.dn_number.strip(),
            invoice_ci_number=existing_ci or doc.invoice_ci_number.strip(),
            written_rows=len(aggregates),
            skipped_rows=skipped,
            backup_path=str(backup_path) if backup_path else None,
        )

    def write_documents_batch(
        self,
        requests: list[BatchWriteRequest],
        create_backup: bool = True,
    ) -> list[BatchWriteOutcome]:
        """Check duplicates and write 1..N invoices in ONE single workbook load + save."""
        if not requests:
            return []
        self._check_writable()

        outcomes: list[BatchWriteOutcome] = []
        wb = openpyxl.load_workbook(self.excel_path, data_only=False)
        any_written = False
        backup_path: Optional[Path] = None
        try:
            catalog = self._extract_catalog_from_wb(wb)
            self._catalog_cache = catalog
            valid_rows = {item.row_index: item for item in catalog}
            valid_row_set = set(valid_rows.keys())

            for req in requests:
                if req.check_duplicates:
                    dups = self._find_duplicates_in_loaded_wb(
                        wb, valid_row_set, req.doc.dn_number, req.doc.invoice_ci_number
                    )
                    if dups:
                        outcomes.append(BatchWriteOutcome(duplicates=dups))
                        continue

                if not any_written and create_backup:
                    backup_path = self.create_backup()

                try:
                    res = self._write_one_into_loaded_wb(
                        wb=wb,
                        valid_rows=valid_rows,
                        doc=req.doc,
                        sheet_name=req.target_sheet,
                        direction_override=req.direction,
                        backup_path=backup_path,
                        target_slot_number=req.target_slot_number,
                    )
                    any_written = True
                    outcomes.append(BatchWriteOutcome(result=res))
                except Exception as exc:
                    outcomes.append(BatchWriteOutcome(error=exc))

            if any_written:
                wb.save(self.excel_path)
            return outcomes
        finally:
            wb.close()

    def write_document(
        self,
        doc: ExtractedDocument,
        target_sheet: Optional[SheetTarget] = None,
        direction_override: Optional[TransactionDirection] = None,
        create_backup: bool = True,
        target_slot_number: Optional[int] = None,
    ) -> WriteResult:
        """Write an extracted invoice/DN into the next free slot (or existing slot for exchange IN)."""
        sheet_name: SheetTarget = target_sheet or doc.target_sheet
        outcomes = self.write_documents_batch(
            [
                BatchWriteRequest(
                    doc=doc,
                    target_sheet=sheet_name,
                    direction=direction_override,
                    check_duplicates=False,
                    target_slot_number=target_slot_number,
                )
            ],
            create_backup=create_backup,
        )
        outcome = outcomes[0]
        if outcome.error is not None:
            raise outcome.error
        assert outcome.result is not None
        return outcome.result

    def clear_slot(self, sheet_name: SheetTarget, slot_number: int, create_backup: bool = True) -> bool:
        """Clear a previously written invoice slot (used by /undo). Preserves all subtotal formulas."""
        self._check_writable()
        if create_backup:
            self.create_backup()

        wb = openpyxl.load_workbook(self.excel_path, data_only=False)
        try:
            if sheet_name not in wb.sheetnames:
                return False
            catalog = self._extract_catalog_from_wb(wb)
            valid_rows = {item.row_index for item in catalog}

            ws = wb[sheet_name]
            target_slot = next((s for s in self._extract_slots(ws) if s.slot_number == slot_number), None)
            if target_slot is None:
                return False

            for hdr_row in (ROW_SHOP_NAME, ROW_DN_NUM, ROW_CI_NUM):
                _resolve_top_left_cell(ws, hdr_row, target_slot.in_col).value = None

            for r in valid_rows:
                for col in (target_slot.in_col, target_slot.out_col):
                    cell = ws.cell(r, col)
                    if not _is_formula(cell.value):
                        cell.value = None

            wb.save(self.excel_path)
            return True
        finally:
            wb.close()

    def clear_slot_direction(
        self,
        sheet_name: SheetTarget,
        slot_number: int,
        direction: TransactionDirection = "IN",
        create_backup: bool = True,
    ) -> bool:
        """Clear ONLY the In or Out column of a shared exchange slot, preserving the header and the other column."""
        self._check_writable()
        if create_backup:
            self.create_backup()

        wb = openpyxl.load_workbook(self.excel_path, data_only=False)
        try:
            if sheet_name not in wb.sheetnames:
                return False
            catalog = self._extract_catalog_from_wb(wb)
            valid_rows = {item.row_index for item in catalog}

            ws = wb[sheet_name]
            target_slot = next((s for s in self._extract_slots(ws) if s.slot_number == slot_number), None)
            if target_slot is None:
                return False

            col = target_slot.in_col if direction == "IN" else target_slot.out_col
            for r in valid_rows:
                cell = ws.cell(r, col)
                if not _is_formula(cell.value):
                    cell.value = None

            wb.save(self.excel_path)
            return True
        finally:
            wb.close()

    def reset_all_slots_for_date(self, report_date: str) -> None:
        """Clear all invoice slots on 1-WH-SC & 2-WH-SSC and set B4 to report_date (DD-MM-YYYY).

        Preserves every formula, formatting rule, beginning balance, and product catalog row.
        """
        self._check_writable()
        wb = openpyxl.load_workbook(self.excel_path, data_only=False)
        try:
            catalog = self._extract_catalog_from_wb(wb)
            valid_rows = {item.row_index for item in catalog}

            # Set workbook date in 1-WH-SC!B4 (2-WH-SSC!B4 links to ='1-WH-SC'!B4)
            try:
                parsed_date = dt.datetime.strptime(report_date, "%d-%m-%Y")
                wb[SHEET_SC].cell(ROW_DATE, 2).value = parsed_date
            except ValueError:
                wb[SHEET_SC].cell(ROW_DATE, 2).value = report_date

            for sname in (SHEET_SC, SHEET_SSC):
                if sname not in wb.sheetnames:
                    continue
                ws = wb[sname]
                for slot in self._extract_slots(ws):
                    for hdr_row in (ROW_SHOP_NAME, ROW_DN_NUM, ROW_CI_NUM):
                        _resolve_top_left_cell(ws, hdr_row, slot.in_col).value = None
                    for r in valid_rows:
                        for col in (slot.in_col, slot.out_col):
                            cell = ws.cell(r, col)
                            if not _is_formula(cell.value):
                                cell.value = None

            wb.save(self.excel_path)
        finally:
            wb.close()


class DailyStockManager:
    """Manages per-day stock workbooks (DD-MM-YYYY_ទិន្ន័យស្តុក_ឆៅ+ឆ្អិន_ឃ្លាំង_A_.xlsx)."""

    def __init__(
        self,
        template_path: Path,
        daily_stocks_dir: Path,
        backup_dir: Path,
        enabled: bool = True,
        single_file_path: Optional[Path] = None,
    ) -> None:
        self.template_path = Path(template_path)
        self.daily_stocks_dir = Path(daily_stocks_dir)
        self.backup_dir = Path(backup_dir)
        self.enabled = enabled
        self.single_file_path = Path(single_file_path) if single_file_path else self.template_path
        self.daily_stocks_dir.mkdir(parents=True, exist_ok=True)
        self._catalog_cache: Optional[list[CatalogItem]] = None
        self._services: dict[str, ExcelStockService] = {}

    def get_file_path_for_date(self, report_date: str) -> Path:
        if not self.enabled:
            return self.single_file_path
        clean_date = report_date.strip().replace("/", "-")
        return self.daily_stocks_dir / f"{clean_date}_{self.template_path.name}"

    def ensure_file_for_date(self, report_date: str) -> Path:
        """Create a fresh, empty-slot stock workbook for report_date if it doesn't exist yet."""
        target_path = self.get_file_path_for_date(report_date)
        if not self.enabled or target_path.exists():
            return target_path

        if not self.template_path.exists():
            raise FileNotFoundError(f"រកមិនឃើញឯកសារគំរូ Excel ទេ៖ {self.template_path}")

        self.daily_stocks_dir.mkdir(parents=True, exist_ok=True)
        shutil.copy2(self.template_path, target_path)
        svc = ExcelStockService(target_path, self.backup_dir)
        svc.reset_all_slots_for_date(report_date)
        logger.info("Created new daily stock workbook for %s: %s", report_date, target_path.name)
        return target_path

    def get_service(self, report_date: str, create_if_missing: bool = True) -> ExcelStockService:
        """Return an ExcelStockService for report_date, sharing the cached catalog."""
        key = report_date if self.enabled else "__SINGLE__"
        if create_if_missing:
            path = self.ensure_file_for_date(report_date)
        else:
            path = self.get_file_path_for_date(report_date)

        svc = self._services.get(key)
        if svc is None or svc.excel_path != path:
            svc = ExcelStockService(path, self.backup_dir)
            if self._catalog_cache is not None:
                svc._catalog_cache = list(self._catalog_cache)
            self._services[key] = svc
        return svc

    def load_catalog(self, force_refresh: bool = False) -> list[CatalogItem]:
        """Load the product catalog once from the template and share across all daily services."""
        if not force_refresh and self._catalog_cache is not None:
            return list(self._catalog_cache)
        source = self.template_path if self.template_path.exists() else self.single_file_path
        svc = ExcelStockService(source, self.backup_dir)
        catalog = svc.load_catalog(force_refresh=True)
        self._catalog_cache = catalog
        for cached_svc in self._services.values():
            cached_svc._catalog_cache = list(catalog)
        return list(catalog)

    def search_catalog(self, keyword: str, limit: int = 15) -> list[CatalogItem]:
        kw = keyword.strip().lower()
        if not kw:
            return []
        catalog = self.load_catalog()
        return [
            item
            for item in catalog
            if kw in item.item_name.lower()
            or (item.system_code and kw in item.system_code.lower())
            or kw in item.category.lower()
        ][:limit]

    def list_stock_dates(self, limit: int = 30) -> list[tuple[str, Path]]:
        """List all existing daily stock files as (DD-MM-YYYY, Path), newest first."""
        if not self.enabled:
            if self.single_file_path.exists():
                return [("បច្ចុប្បន្ន", self.single_file_path)]
            return []

        suffix = f"_{self.template_path.name}"
        found: list[tuple[str, Path]] = []
        for p in self.daily_stocks_dir.glob(f"*{suffix}"):
            if p.name.startswith("~$"):
                continue
            date_part = p.name[: -len(suffix)]
            if len(date_part) == 10 and date_part[2] == "-" and date_part[5] == "-":
                found.append((date_part, p))

        def _sort_key(item: tuple[str, Path]) -> tuple[str, str, str]:
            d = item[0]  # DD-MM-YYYY -> (YYYY, MM, DD)
            return (d[6:10], d[3:5], d[0:2])

        found.sort(key=_sort_key, reverse=True)
        return found[:limit]
