"""Daily aggregated item-list Excel report generator.

Generates:
1. Per-day workbook:   daily_reports/Daily_Items_DD-MM-YYYY.xlsx
   - Sheet 1: 'សរុបទំនិញប្រចាំថ្ងៃ' (aggregated item totals for that date)
   - Sheet 2: 'លម្អិតតាមបុង'       (per-invoice item breakdown for that date)
2. Multi-day workbook: daily_reports/Daily_Items_All_Days.xlsx
   - Sheet 1: 'សង្ខេបតាមថ្ងៃ'      (overview of all dates)
   - Sheet per date: '07-12-2026', '08-12-2026', ...
"""

from __future__ import annotations

import datetime as dt
import html
import logging
import os
from pathlib import Path
from typing import Optional

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from src.storage import DailyItemRecord, DailyItemTotal, HistoryStore

logger = logging.getLogger(__name__)

FONT_NAME = "Khmer OS Battambang"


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


def _make_styles():
    thin_side = Side(border_style="thin", color="CBD5E1")
    border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    return {
        "border": border,
        "title_font": Font(name=FONT_NAME, size=14, bold=True, color="0F172A"),
        "subtitle_font": Font(name=FONT_NAME, size=10, italic=True, color="475569"),
        "header_font": Font(name=FONT_NAME, size=11, bold=True, color="FFFFFF"),
        "header_fill": PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid"),
        "zebra_fill": PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid"),
        "total_fill": PatternFill(start_color="DBEAFE", end_color="DBEAFE", fill_type="solid"),
        "body_font": Font(name=FONT_NAME, size=10, color="0F172A"),
        "bold_font": Font(name=FONT_NAME, size=11, bold=True, color="0F172A"),
        "qty_font": Font(name=FONT_NAME, size=11, bold=True, color="1D4ED8"),
    }


def _populate_summary_sheet(
    ws: Worksheet,
    rdate: str,
    totals: list[DailyItemTotal],
    invoice_count: int,
    styles: dict,
) -> None:
    ws.merge_cells("A1:G1")
    ws["A1"] = f"បញ្ជីសរុបចំនួនទំនិញប្រចាំថ្ងៃ — ថ្ងៃទី {rdate}"
    ws["A1"].font = styles["title_font"]
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 28

    ws.merge_cells("A2:G2")
    ws["A2"] = (
        f"LK Childcare and Baby Products Co., Ltd | "
        f"ចំនួនបុងសរុប៖ {invoice_count} បុង | "
        f"ចំនួនមុខទំនិញ៖ {len(totals)} មុខ | "
        f"Update ចុងក្រោយ៖ {_now_local().strftime('%Y-%m-%d %H:%M:%S')}"
    )
    ws["A2"].font = styles["subtitle_font"]
    ws.row_dimensions[2].height = 20

    headers = [
        "ល.រ",
        "ប្រភេទ (Category)",
        "System Code",
        "ឈ្មោះទំនិញ (Item Name)",
        "ចំនួនសរុប (Total)",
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

    data_start = header_row + 1
    for idx, item in enumerate(totals, start=1):
        r = data_start + idx - 1
        ws.row_dimensions[r].height = 22
        vals = [
            idx,
            item.category,
            item.system_code or "-",
            item.item_name,
            _clean_num(item.total_qty),
            item.unit,
            item.invoice_count,
        ]
        for c_idx, val in enumerate(vals, start=1):
            cell = ws.cell(r, c_idx, val)
            cell.border = styles["border"]
            if idx % 2 == 0:
                cell.fill = styles["zebra_fill"]
            if c_idx == 5:
                cell.font = styles["qty_font"]
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif c_idx in (1, 3, 6, 7):
                cell.font = styles["body_font"]
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.font = styles["body_font"]
                cell.alignment = Alignment(horizontal="left", vertical="center")

    total_row = data_start + len(totals)
    ws.row_dimensions[total_row].height = 25
    ws.merge_cells(start_row=total_row, start_column=1, end_row=total_row, end_column=4)
    ws.cell(total_row, 1, "សរុបរួម (Grand Total)").alignment = Alignment(
        horizontal="right", vertical="center"
    )
    ws.cell(total_row, 5, f"=SUM(E{data_start}:E{total_row - 1})" if totals else 0)
    ws.cell(total_row, 6, "")
    ws.cell(total_row, 7, invoice_count)

    for c_idx in range(1, 8):
        cell = ws.cell(total_row, c_idx)
        cell.font = styles["bold_font"]
        cell.fill = styles["total_fill"]
        cell.border = styles["border"]
        if c_idx == 5:
            cell.alignment = Alignment(horizontal="right", vertical="center")
        elif c_idx in (6, 7):
            cell.alignment = Alignment(horizontal="center", vertical="center")

    ws.freeze_panes = "A5"
    for c_idx, width in enumerate([7, 22, 15, 52, 18, 13, 12], start=1):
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

        # Sheet 1: Overview of all days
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

            # Create dedicated Sheet tab for this date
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
    """Format a clean Khmer Telegram message listing all items and their daily total quantities."""
    if not totals:
        return f"📭 មិនទាន់មានទិន្នន័យទំនិញសម្រាប់ថ្ងៃទី <b>{html.escape(report_date)}</b> នៅឡើយទេ។"

    lines = [
        f"📋 <b>បញ្ជីសរុបទំនិញប្រចាំថ្ងៃ ({html.escape(report_date)})</b>",
        f"🧾 ចំនួនបុងសរុប៖ <b>{invoice_count}</b> បុង | 📦 ទំនិញសរុប៖ <b>{len(totals)}</b> មុខ",
        "━━━━━━━━━━━━━━━━━━━━",
    ]
    for idx, it in enumerate(totals[:45], start=1):
        code = f"[{html.escape(it.system_code)}] " if it.system_code else ""
        lines.append(
            f"{idx}. {code}{html.escape(it.item_name)} = <b>{_fmt_qty(it.total_qty)} {html.escape(it.unit)}</b>"
        )
    if len(totals) > 45:
        lines.append(f"... និង {len(totals) - 45} មុខទៀត (សូមមើលក្នុងឯកសារ Excel ខាងក្រោម)")

    lines.append("")
    lines.append(f"📎 ឯកសារ Excel៖ <code>{html.escape(file_name)}</code>")
    return "\n".join(lines)
