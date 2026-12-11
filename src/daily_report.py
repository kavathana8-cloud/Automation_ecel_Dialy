"""Daily aggregated item-list Excel report generator with category % and size breakdown.

Generates:
1. Per-day workbook:   daily_reports/Daily_Items_DD-MM-YYYY.xlsx
   - Sheet 1: 'សរុបទំនិញប្រចាំថ្ងៃ'
       * Table 1: Grouped by Category with per-item % of category total (=E_row/$E$subtotal)
                  and category subtotal rows (ខោទឹកនោម, សំឡីអនាម័យ, ប្រូម៉ូសិន, ស្គីនឃែរ, ...)
       * Table 2: Diaper breakdown aggregated by Size (NB, S, M, L, XL, 2XL, 3XL, 4XL, 5XL...)
                  with quantity and % of total diapers
   - Sheet 2: 'លម្អិតតាមបុង' (per-invoice item breakdown for that date)
2. Multi-day workbook: daily_reports/Daily_Items_All_Days.xlsx
   - Sheet 1: 'សង្ខេបតាមថ្ងៃ' (overview of all dates)
   - Sheet per date: '09-12-2026', '08-12-2026', ...
"""

from __future__ import annotations

import datetime as dt
import html
import logging
import os
import re
from collections import OrderedDict
from pathlib import Path
from typing import Optional

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from src.storage import DailyItemRecord, DailyItemTotal, HistoryStore

logger = logging.getLogger(__name__)

FONT_NAME = "Khmer OS Battambang"

CATEGORY_KH_LABELS: dict[str, str] = {
    "diaper": "ខោទឹកនោម (Diaper)",
    "ponyra": "សំឡីអនាម័យ (Ponyra)",
    "gifts": "ប្រូម៉ូសិន (Gifts)",
    "skin care": "ស្គីនឃែរ (Skin Care)",
    "wet wipe": "ក្រដាសសើម (Wet Wipe)",
    "ដកទឹកដោះគោ": "ដបទឹកដោះគោ",
}

SIZE_ORDER: list[str] = ["NB", "S", "ST", "SP", "M", "L", "XL", "2XL", "3XL", "4XL", "5XL", "6XL"]
_SIZE_REGEX = re.compile(
    r"(?:^|[\s\-/(])(NB|ST|SP|6XL|5XL|4XL|3XL|2XL|XXL|XL|S|M|L)(?=$|[\s\-/)\[])",
    re.IGNORECASE,
)


def _category_label(category: str) -> str:
    key = category.strip().lower()
    return CATEGORY_KH_LABELS.get(key, category.strip() or "ផ្សេងៗ")


def extract_diaper_size(item_name: str) -> str:
    """Extract normalized diaper size token (NB, S, ST, SP, M, L, XL, 2XL, 3XL, 4XL, 5XL)."""
    m = _SIZE_REGEX.search(item_name or "")
    if not m:
        return "ផ្សេងៗ"
    size = m.group(1).upper()
    if size == "XXL":
        return "2XL"
    return size


def _size_sort_key(size: str) -> tuple[int, str]:
    try:
        return (SIZE_ORDER.index(size), size)
    except ValueError:
        return (999, size)


def _now_local() -> dt.datetime:
    """Return current time respecting optional TZ_OFFSET_HOURS (e.g. 7 for Cambodia on Render)."""
    raw = os.getenv("TZ_OFFSET_HOURS", "").strip()
    if raw:
        try:
            offset_h = float(raw)
            tz = dt.timezone(dt.timedelta(hours=offset_h))
            return dt.datetime.now(tz)
        except ValueError:
            pass
    return dt.datetime.now()


def today_report_date() -> str:
    """Return today's date formatted as DD-MM-YYYY."""
    return _now_local().strftime("%d-%m-%Y")


def _fmt_qty(val: float) -> str:
    return str(int(val)) if float(val).is_integer() else f"{val:g}"


def _clean_num(val: float):
    return int(val) if float(val).is_integer() else round(float(val), 4)


def _group_by_category(totals: list[DailyItemTotal]) -> OrderedDict[str, list[DailyItemTotal]]:
    groups: OrderedDict[str, list[DailyItemTotal]] = OrderedDict()
    for item in totals:
        cat_key = item.category.strip() or "ផ្សេងៗ"
        groups.setdefault(cat_key, []).append(item)
    return groups


def compute_diaper_size_breakdown(totals: list[DailyItemTotal]) -> list[tuple[str, float, float]]:
    """Return list of (size, total_ctn, pct_0_to_100) for all Diaper items."""
    size_totals: dict[str, float] = {}
    for item in totals:
        if item.category.strip().lower() != "diaper":
            continue
        sz = extract_diaper_size(item.item_name)
        size_totals[sz] = round(size_totals.get(sz, 0.0) + float(item.total_qty), 4)

    grand = sum(size_totals.values())
    result: list[tuple[str, float, float]] = []
    for sz in sorted(size_totals.keys(), key=_size_sort_key):
        qty = size_totals[sz]
        pct = round((qty / grand) * 100.0, 2) if grand > 0 else 0.0
        result.append((sz, qty, pct))
    return result


def _make_styles():
    thin_side = Side(border_style="thin", color="CBD5E1")
    border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    return {
        "border": border,
        "title_font": Font(name=FONT_NAME, size=14, bold=True, color="0F172A"),
        "section_font": Font(name=FONT_NAME, size=12, bold=True, color="1E3A8A"),
        "subtitle_font": Font(name=FONT_NAME, size=10, italic=True, color="475569"),
        "header_font": Font(name=FONT_NAME, size=11, bold=True, color="FFFFFF"),
        "header_fill": PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid"),
        "size_header_fill": PatternFill(start_color="0F766E", end_color="0F766E", fill_type="solid"),
        "cat_header_fill": PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid"),
        "subtotal_fill": PatternFill(start_color="DBEAFE", end_color="DBEAFE", fill_type="solid"),
        "size_total_fill": PatternFill(start_color="CCFBF1", end_color="CCFBF1", fill_type="solid"),
        "zebra_fill": PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid"),
        "body_font": Font(name=FONT_NAME, size=10, color="0F172A"),
        "bold_font": Font(name=FONT_NAME, size=10, bold=True, color="0F172A"),
        "qty_font": Font(name=FONT_NAME, size=11, bold=True, color="1D4ED8"),
        "pct_font": Font(name=FONT_NAME, size=10, bold=True, color="0F766E"),
    }


def _populate_summary_sheet(
    ws: Worksheet,
    rdate: str,
    totals: list[DailyItemTotal],
    invoice_count: int,
    styles: dict,
) -> None:
    ws.merge_cells("A1:H1")
    ws["A1"] = f"បញ្ជីសរុបចំនួនទំនិញប្រចាំថ្ងៃ (បែងចែកតាមប្រភេទ សាយ និងភាគរយ) — ថ្ងៃទី {rdate}"
    ws["A1"].font = styles["title_font"]
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 28

    ws.merge_cells("A2:H2")
    ws["A2"] = (
        f"LK Childcare and Baby Products Co., Ltd | "
        f"ចំនួនបុងសរុប៖ {invoice_count} បុង | "
        f"ចំនួនមុខទំនិញ៖ {len(totals)} មុខ | "
        f"Update ចុងក្រោយ៖ {_now_local().strftime('%Y-%m-%d %H:%M:%S')}"
    )
    ws["A2"].font = styles["subtitle_font"]
    ws.row_dimensions[2].height = 20

    # =====================================================================
    # TABLE 1: Item Summary Grouped by Category with % of Category Total
    # =====================================================================
    headers = [
        "ល.រ",
        "ប្រភេទ (Category)",
        "System Code",
        "ឈ្មោះទំនិញ (Item Name)",
        "ចំនួនសរុប (Total)",
        "ភាគរយ (%)",
        "ឯកតា (Unit)",
        "ចំនួនបុង",
    ]
    header_row = 4
    ws.row_dimensions[header_row].height = 26
    for col_idx, text in enumerate(headers, start=1):
        cell = ws.cell(header_row, col_idx, text)
        cell.font = styles["header_font"]
        cell.fill = styles["header_fill"]
        cell.border = styles["border"]
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    groups = _group_by_category(totals)
    cur_row = header_row + 1
    item_no = 0

    for cat_name, items in groups.items():
        cat_label = _category_label(cat_name)
        unit_label = items[0].unit if items else ""
        cat_total = sum(float(it.total_qty) for it in items)

        for idx_in_cat, item in enumerate(items, start=1):
            item_no += 1
            r = cur_row
            ws.row_dimensions[r].height = 22

            # Write exact numeric ratio (0.0..1.0) formatted as 0.0% so it renders on
            # Desktop Excel, Mobile/Telegram preview, Google Sheets, and WPS alike!
            pct_val = round(float(item.total_qty) / cat_total, 6) if cat_total > 0 else 0.0
            vals = [
                item_no,
                cat_label,
                item.system_code or "-",
                item.item_name,
                _clean_num(item.total_qty),
                pct_val,
                item.unit,
                item.invoice_count,
            ]
            for c_idx, val in enumerate(vals, start=1):
                cell = ws.cell(r, c_idx, val)
                cell.border = styles["border"]
                if idx_in_cat % 2 == 0:
                    cell.fill = styles["zebra_fill"]
                if c_idx == 5:
                    cell.font = styles["qty_font"]
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                elif c_idx == 6:
                    cell.font = styles["pct_font"]
                    cell.number_format = "0.0%"
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                elif c_idx in (1, 3, 7, 8):
                    cell.font = styles["body_font"]
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                else:
                    cell.font = styles["body_font"]
                    cell.alignment = Alignment(horizontal="left", vertical="center")
            cur_row += 1

        # Category Subtotal row (exact numeric totals + 100.0%)
        r_sub = cur_row
        ws.row_dimensions[r_sub].height = 24
        ws.merge_cells(start_row=r_sub, start_column=1, end_row=r_sub, end_column=4)
        ws.cell(r_sub, 1, f"សរុប {cat_label}").alignment = Alignment(
            horizontal="right", vertical="center"
        )
        ws.cell(r_sub, 5, _clean_num(cat_total))
        pct_sum_cell = ws.cell(r_sub, 6, 1.0 if cat_total > 0 else 0.0)
        pct_sum_cell.number_format = "0.0%"
        ws.cell(r_sub, 7, unit_label)
        ws.cell(r_sub, 8, "")

        for c_idx in range(1, 9):
            cell = ws.cell(r_sub, c_idx)
            cell.font = styles["bold_font"]
            cell.fill = styles["subtotal_fill"]
            cell.border = styles["border"]
            if c_idx in (5, 6):
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif c_idx in (7, 8):
                cell.alignment = Alignment(horizontal="center", vertical="center")
        cur_row += 1

    # =====================================================================
    # TABLE 2: Diaper Summary Broken Down by Size (NB, S, M, L, XL, 2XL...)
    # =====================================================================
    size_rows = compute_diaper_size_breakdown(totals)
    if size_rows:
        cur_row += 1  # Blank spacer row
        ws.merge_cells(start_row=cur_row, start_column=1, end_row=cur_row, end_column=6)
        sec_cell = ws.cell(cur_row, 1, "📊 បែងចែកចំនួនខោទឹកនោមតាមសាយនីមួយៗ (Diaper Breakdown by Size)")
        sec_cell.font = styles["section_font"]
        sec_cell.alignment = Alignment(horizontal="left", vertical="center")
        ws.row_dimensions[cur_row].height = 26
        cur_row += 1

        ws.row_dimensions[cur_row].height = 24
        # Columns: A=No., B:D=Size label, E=Qty (Ctn), F=Percentage (%), G=Unit
        ws.cell(cur_row, 1, "ល.រ")
        ws.merge_cells(start_row=cur_row, start_column=2, end_row=cur_row, end_column=4)
        ws.cell(cur_row, 2, "សាយខោទឹកនោម (Diaper Size)")
        ws.cell(cur_row, 5, "ចំនួនសរុប")
        ws.cell(cur_row, 6, "ភាគរយ (%)")
        ws.cell(cur_row, 7, "ឯកតា")
        for c_idx in range(1, 8):
            cell = ws.cell(cur_row, c_idx)
            cell.font = styles["header_font"]
            cell.fill = styles["size_header_fill"]
            cell.border = styles["border"]
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cur_row += 1

        size_grand_total = sum(q for _, q, _ in size_rows)

        for s_idx, (sz, qty, _pct) in enumerate(size_rows, start=1):
            r = cur_row
            ws.row_dimensions[r].height = 22
            ws.cell(r, 1, s_idx)
            ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
            ws.cell(r, 2, f"Size {sz}")
            ws.cell(r, 5, _clean_num(qty))
            sz_pct_val = round(float(qty) / size_grand_total, 6) if size_grand_total > 0 else 0.0
            pct_cell = ws.cell(r, 6, sz_pct_val)
            pct_cell.number_format = "0.0%"
            ws.cell(r, 7, "Ctn")

            for c_idx in range(1, 8):
                cell = ws.cell(r, c_idx)
                cell.border = styles["border"]
                if s_idx % 2 == 0:
                    cell.fill = styles["zebra_fill"]
                if c_idx == 5:
                    cell.font = styles["qty_font"]
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                elif c_idx == 6:
                    cell.font = styles["pct_font"]
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                elif c_idx in (1, 7):
                    cell.font = styles["body_font"]
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                else:
                    cell.font = styles["bold_font"]
                    cell.alignment = Alignment(horizontal="left", vertical="center")
            cur_row += 1

        # Size Total row (exact numeric total + 100.0%)
        ws.row_dimensions[cur_row].height = 24
        ws.merge_cells(start_row=cur_row, start_column=1, end_row=cur_row, end_column=4)
        ws.cell(cur_row, 1, "សរុបខោទឹកនោមគ្រប់សាយ (Total Diapers)").alignment = Alignment(
            horizontal="right", vertical="center"
        )
        ws.cell(cur_row, 5, _clean_num(size_grand_total))
        sz_pct_sum = ws.cell(cur_row, 6, 1.0 if size_grand_total > 0 else 0.0)
        sz_pct_sum.number_format = "0.0%"
        ws.cell(cur_row, 7, "Ctn")

        for c_idx in range(1, 8):
            cell = ws.cell(cur_row, c_idx)
            cell.font = styles["bold_font"]
            cell.fill = styles["size_total_fill"]
            cell.border = styles["border"]
            if c_idx in (5, 6):
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif c_idx == 7:
                cell.alignment = Alignment(horizontal="center", vertical="center")

    ws.freeze_panes = "A5"
    for c_idx, width in enumerate([7, 24, 15, 52, 16, 14, 12, 11], start=1):
        ws.column_dimensions[get_column_letter(c_idx)].width = width


def _populate_detail_sheet(
    ws_det: Worksheet,
    rdate: str,
    details: list[DailyItemRecord],
    styles: dict,
) -> None:
    ws_det.merge_cells("A1:K1")
    ws_det["A1"] = f"ព័ត៌មានលម្អិតទំនិញតាមបុងនីមួយៗ — ថ្ងៃទី {rdate}"
    ws_det["A1"].font = styles["title_font"]
    ws_det.row_dimensions[1].height = 26

    det_headers = [
        "ល.រ",
        "ម៉ោង",
        "ឈ្មោះហាង",
        "DN-ដឹក",
        "INVOICE-CI",
        "ប្រភេទ",
        "System Code",
        "ឈ្មោះទំនិញ",
        "ចំនួន",
        "ឯកតា",
        "ឈ្មោះឯកសារ PDF",
    ]
    ws_det.row_dimensions[3].height = 24
    for c_idx, text in enumerate(det_headers, start=1):
        cell = ws_det.cell(3, c_idx, text)
        cell.font = styles["header_font"]
        cell.fill = styles["header_fill"]
        cell.border = styles["border"]
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for idx, rec in enumerate(details, start=1):
        r = 3 + idx
        ws_det.row_dimensions[r].height = 20
        time_part = rec.created_at.split("T")[-1] if "T" in rec.created_at else rec.created_at
        vals = [
            idx,
            time_part,
            rec.shop_name,
            rec.dn_number,
            rec.invoice_ci_number,
            rec.category,
            rec.system_code or "-",
            rec.item_name,
            _clean_num(rec.quantity),
            rec.unit,
            rec.file_name,
        ]
        for c_idx, val in enumerate(vals, start=1):
            cell = ws_det.cell(r, c_idx, val)
            cell.font = styles["body_font"]
            cell.border = styles["border"]
            if idx % 2 == 0:
                cell.fill = styles["zebra_fill"]
            if c_idx == 9:
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif c_idx in (1, 2, 7, 10):
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

    ws_det.freeze_panes = "A4"
    for c_idx, width in enumerate([6, 11, 28, 16, 16, 18, 14, 48, 12, 10, 34], start=1):
        ws_det.column_dimensions[get_column_letter(c_idx)].width = width


class DailyReportService:
    """Builds per-day Daily_Items_DD-MM-YYYY.xlsx and combined Daily_Items_All_Days.xlsx."""

    def __init__(self, reports_dir: Path, store: HistoryStore) -> None:
        self.reports_dir = Path(reports_dir)
        self.reports_dir.mkdir(parents=True, exist_ok=True)
        self.store = store

    def get_report_path(self, report_date: str) -> Path:
        return self.reports_dir / f"Daily_Items_{report_date}.xlsx"

    def get_all_days_path(self) -> Path:
        return self.reports_dir / "Daily_Items_All_Days.xlsx"

    def regenerate_daily_excel(
        self, report_date: Optional[str] = None
    ) -> tuple[Path, list[DailyItemTotal], int]:
        """Generate Daily_Items_DD-MM-YYYY.xlsx for one specific date."""
        rdate = report_date or today_report_date()
        totals, invoice_count = self.store.get_daily_totals_for_date(rdate)
        details = self.store.get_daily_items_for_date(rdate)

        wb = openpyxl.Workbook()
        styles = _make_styles()

        ws = wb.active
        ws.title = "សរុបទំនិញប្រចាំថ្ងៃ"
        _populate_summary_sheet(ws, rdate, totals, invoice_count, styles)

        ws_det = wb.create_sheet(title="លម្អិតតាមបុង")
        _populate_detail_sheet(ws_det, rdate, details, styles)

        out_path = self.get_report_path(rdate)
        try:
            wb.save(out_path)
        except PermissionError as exc:
            raise PermissionError(
                f"មិនអាច Update ឯកសារ '{out_path.name}' បានទេ ព្រោះវាកំពុងបើកក្នុង Excel។ "
                "សូមបិទឯកសារនោះ រួចវាយ /daily ដើម្បីបង្កើតម្តងទៀត។"
            ) from exc
        finally:
            wb.close()

        return out_path, totals, invoice_count

    def regenerate_all_days_excel(self) -> tuple[Path, list[tuple[str, int, int]]]:
        """Generate Daily_Items_All_Days.xlsx with one Sheet tab per date (07-12-2026, 08-12-2026...)."""
        date_rows = self.store.list_report_dates(limit=60)
        wb = openpyxl.Workbook()
        styles = _make_styles()

        ws_ov = wb.active
        ws_ov.title = "សង្ខេបតាមថ្ងៃ"
        ws_ov.merge_cells("A1:E1")
        ws_ov["A1"] = "សង្ខេបបញ្ជីទំនិញប្រចាំថ្ងៃទាំងអស់ (Daily Items Overview)"
        ws_ov["A1"].font = styles["title_font"]
        ws_ov.row_dimensions[1].height = 28

        ov_headers = ["ល.រ", "ថ្ងៃខែ (Date)", "ចំនួនបុង (Invoices)", "ចំនួនមុខទំនិញ (Items)", "ឈ្មោះ Sheet"]
        ws_ov.row_dimensions[3].height = 24
        for c_idx, text in enumerate(ov_headers, start=1):
            cell = ws_ov.cell(3, c_idx, text)
            cell.font = styles["header_font"]
            cell.fill = styles["header_fill"]
            cell.border = styles["border"]
            cell.alignment = Alignment(horizontal="center", vertical="center")

        for idx, (rdate, inv_count, item_count) in enumerate(date_rows, start=1):
            r = 3 + idx
            ws_ov.row_dimensions[r].height = 22
            sheet_title = rdate[:31]
            for c_idx, val in enumerate([idx, rdate, inv_count, item_count, sheet_title], start=1):
                cell = ws_ov.cell(r, c_idx, val)
                cell.font = styles["body_font"]
                cell.border = styles["border"]
                cell.alignment = Alignment(horizontal="center", vertical="center")
                if idx % 2 == 0:
                    cell.fill = styles["zebra_fill"]

            totals, inv_c = self.store.get_daily_totals_for_date(rdate)
            ws_day = wb.create_sheet(title=sheet_title)
            _populate_summary_sheet(ws_day, rdate, totals, inv_c, styles)

        ws_ov.freeze_panes = "A4"
        for c_idx, width in enumerate([7, 18, 20, 22, 18], start=1):
            ws_ov.column_dimensions[get_column_letter(c_idx)].width = width

        out_path = self.get_all_days_path()
        try:
            wb.save(out_path)
        except PermissionError as exc:
            raise PermissionError(
                f"មិនអាច Update ឯកសារ '{out_path.name}' បានទេ ព្រោះវាកំពុងបើកក្នុង Excel។"
            ) from exc
        finally:
            wb.close()

        return out_path, date_rows


def format_daily_summary_html(
    report_date: str,
    totals: list[DailyItemTotal],
    invoice_count: int,
    file_name: str,
) -> str:
    """Format a clean Khmer Telegram message grouped by category with percentages + diaper size totals."""
    if not totals:
        return f"📭 មិនទាន់មានទិន្នន័យទំនិញសម្រាប់ថ្ងៃទី <b>{html.escape(report_date)}</b> នៅឡើយទេ។"

    lines = [
        f"📋 <b>បញ្ជីសរុបទំនិញប្រចាំថ្ងៃ ({html.escape(report_date)})</b>",
        f"🧾 ចំនួនបុងសរុប៖ <b>{invoice_count}</b> បុង | 📦 ទំនិញសរុប៖ <b>{len(totals)}</b> មុខ",
        "━━━━━━━━━━━━━━━━━━━━",
    ]

    groups = _group_by_category(totals)
    shown_count = 0
    for cat_name, items in groups.items():
        cat_label = _category_label(cat_name)
        cat_total = sum(it.total_qty for it in items)
        unit = items[0].unit if items else ""
        lines.append(f"🔹 <b>{html.escape(cat_label)}</b> (សរុប <b>{_fmt_qty(cat_total)} {html.escape(unit)}</b>)៖")
        for it in items:
            if shown_count >= 45:
                break
            shown_count += 1
            pct = (it.total_qty / cat_total * 100.0) if cat_total > 0 else 0.0
            code = f"[{html.escape(it.system_code)}] " if it.system_code else ""
            lines.append(
                f"  • {code}{html.escape(it.item_name)} = <b>{_fmt_qty(it.total_qty)} {html.escape(it.unit)}</b> (<code>{pct:.1f}%</code>)"
            )
        if shown_count >= 45:
            break

    if len(totals) > shown_count:
        lines.append(f"... និង {len(totals) - shown_count} មុខទៀត (សូមមើលក្នុងឯកសារ Excel ខាងក្រោម)")

    size_rows = compute_diaper_size_breakdown(totals)
    if size_rows:
        diaper_grand = sum(q for _, q, _ in size_rows)
        lines.append("")
        lines.append(f"📊 <b>សរុបខោទឹកនោមតាមសាយ (សរុប {_fmt_qty(diaper_grand)} Ctn)៖</b>")
        size_parts = [f"<b>{sz}</b>: {_fmt_qty(qty)} (<code>{pct:.1f}%</code>)" for sz, qty, pct in size_rows]
        lines.append("  " + " | ".join(size_parts))

    lines.append("")
    lines.append(f"📎 ឯកសារ Excel៖ <code>{html.escape(file_name)}</code>")
    return "\n".join(lines)
