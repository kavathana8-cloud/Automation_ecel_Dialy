"""Telegram Bot application connecting Telegram Group/Chat -> Gemini AI Agent -> Excel."""

from __future__ import annotations

import asyncio
import datetime as dt
import hashlib
import html
import logging
import shutil
import sqlite3
import tempfile
import uuid
import zipfile
from dataclasses import dataclass, field
from pathlib import Path

from telegram import InlineKeyboardButton, InlineKeyboardMarkup, Message, Update
from telegram.constants import ParseMode
from telegram.error import BadRequest, Conflict, NetworkError, RetryAfter, TimedOut
from telegram.ext import (
    Application,
    CallbackQueryHandler,
    CommandHandler,
    ContextTypes,
    MessageHandler,
    filters,
)

from src.ai_agent import StockAIAgent, detect_warehouse_hint
from src.config import Settings
from src.daily_report import DailyReportService, format_daily_summary_html, today_report_date
from src.excel_service import (
    SHEET_SC,
    SHEET_SSC,
    BatchWriteOutcome,
    BatchWriteRequest,
    DailyStockManager,
    ExcelFileLockedError,
    ExcelSlotFullError,
    ExistingSlotInfo,
)
from src.models import CatalogItem, ExtractedDocument, SheetTarget, WriteResult
from src.storage import HistoryStore, ProcessedRecord, compute_file_hash
from src.wms_client import WMSClient, WMSSyncResult, WMSUndoResult

logger = logging.getLogger(__name__)


def _fmt_qty(val: float) -> str:
    return str(int(val)) if float(val).is_integer() else f"{val:g}"


async def _tg_retry(fn, max_attempts: int = 4):
    """Retry transient Telegram network/timeout/rate-limit errors automatically."""
    last_exc: Exception | None = None
    for attempt in range(1, max_attempts + 1):
        try:
            return await fn()
        except BadRequest:
            # Never retry permanent BadRequest errors (e.g. message not modified / too long)
            raise
        except RetryAfter as exc:
            last_exc = exc
            wait_s = float(exc.retry_after) + 1.0
            logger.warning("Telegram RetryAfter (attempt %d/%d): waiting %.1fs", attempt, max_attempts, wait_s)
            await asyncio.sleep(wait_s)
        except (TimedOut, NetworkError) as exc:
            last_exc = exc
            if attempt >= max_attempts:
                break
            wait_s = 2.0 * attempt
            logger.warning("Telegram %s (attempt %d/%d): retrying in %.1fs", type(exc).__name__, attempt, max_attempts, wait_s)
            await asyncio.sleep(wait_s)
    if last_exc:
        raise last_exc


def _truncate_telegram_html(text: str, max_len: int = 3900) -> str:
    """Safely trim long HTML messages line-by-line so Telegram never rejects with 'Message is too long'."""
    if len(text) <= max_len:
        return text
    suffix = "\n\n<i>... (កាត់ខ្លីសម្រាប់ Telegram — ទិន្នន័យពេញលេញនៅក្នុង Excel ១០០%)</i>"
    budget = max_len - len(suffix)
    kept: list[str] = []
    cur = 0
    for line in text.splitlines():
        add_len = len(line) + (1 if kept else 0)
        if cur + add_len > budget:
            break
        kept.append(line)
        cur += add_len
    return "\n".join(kept) + suffix


async def _safe_edit_html(
    status_msg: Message,
    text: str,
    reply_markup: InlineKeyboardMarkup | None = None,
    fallback_message: Message | None = None,
) -> None:
    """Edit a Telegram status message with 4096-char protection, auto-retry, and reply fallback."""
    safe_text = _truncate_telegram_html(text)
    try:
        await _tg_retry(
            lambda: status_msg.edit_text(
                safe_text, parse_mode=ParseMode.HTML, reply_markup=reply_markup
            )
        )
    except BadRequest as exc:
        if "message is not modified" in str(exc).lower():
            return
        if fallback_message is not None:
            await _tg_retry(
                lambda: fallback_message.reply_text(
                    safe_text, parse_mode=ParseMode.HTML, reply_markup=reply_markup
                )
            )
        else:
            raise
    except (TimedOut, NetworkError):
        if fallback_message is not None:
            await _tg_retry(
                lambda: fallback_message.reply_text(
                    safe_text, parse_mode=ParseMode.HTML, reply_markup=reply_markup
                )
            )
        else:
            raise


def _format_items_section(
    doc: ExtractedDocument,
    catalog_by_row: dict[int, CatalogItem] | None = None,
    show_unit_check: bool = False,
) -> list[str]:
    matched_items = [it for it in doc.items if it.matched_row is not None]
    unmatched_items = [it for it in doc.items if it.matched_row is None]
    total_ctn = sum(it.quantity_ctn for it in matched_items)
    dirs_present = {it.direction for it in matched_items}
    show_line_dir = len(dirs_present) > 1 or "IN" in dirs_present

    lines = [
        f"📦 <b>បញ្ជីទំនិញ ({len(matched_items)} មុខ | សរុប {_fmt_qty(total_ctn)})៖</b>"
    ]
    max_show = 30 if show_unit_check else 25
    for idx, it in enumerate(matched_items[:max_show], start=1):
        code_part = f"[{html.escape(it.matched_system_code)}] " if it.matched_system_code else ""
        cat_part = ""
        if catalog_by_row and it.matched_row in catalog_by_row:
            cat_name = catalog_by_row[it.matched_row].category
            if cat_name:
                cat_part = f"<i>({html.escape(cat_name)})</i> "
        item_label = html.escape(it.matched_item_name or it.pdf_item_text)
        dir_prefix = ""
        if show_line_dir:
            dir_prefix = "📥+ " if it.direction == "IN" else "📤- "
        note_part = f" <i>({html.escape(it.note)})</i>" if it.note else ""
        conf_flag = " ⚠️" if (show_unit_check and it.confidence < 0.85) else ""
        lines.append(
            f"  {idx}. <code>R{it.matched_row}</code> {dir_prefix}{code_part}{cat_part}{item_label} → <b>{_fmt_qty(it.quantity_ctn)}</b>{conf_flag}{note_part}"
        )
        if show_unit_check:
            raw_txt = html.escape((it.pdf_item_text or "").strip()[:48])
            raw_unit = html.escape((it.unit_raw or "—").strip())
            lines.append(
                f"      <i>↳ អានបាន៖ «{raw_txt}» | ដើម៖ {_fmt_qty(it.quantity_raw)} {raw_unit}</i>"
            )
    if len(matched_items) > max_show:
        lines.append(f"  ... និង {len(matched_items) - max_show} មុខទៀត")

    if unmatched_items:
        lines.append("")
        lines.append(f"⚠️ <b>ទំនិញរកមិនឃើញក្នុង Excel ({len(unmatched_items)} មុខ - បានរំលង)៖</b>")
        for it in unmatched_items[:10]:
            lines.append(
                f"  • {html.escape(it.pdf_item_text)} ({_fmt_qty(it.quantity_raw)} {html.escape(it.unit_raw)})"
            )
    return lines


def format_saved_html(
    doc: ExtractedDocument,
    file_name: str,
    result: WriteResult,
    user_name: str,
    auto_saved: bool = True,
    stock_date: str = "",
    wms_result: WMSSyncResult | None = None,
    catalog_by_row: dict[int, CatalogItem] | None = None,
) -> str:
    """Build concise Khmer confirmation message after writing an invoice into Excel (+ WMS)."""
    matched_dirs = {it.direction for it in doc.items if it.matched_row is not None}
    if len(matched_dirs) > 1:
        dir_kh = "ប្តូរទំនិញ (OUT + IN)"
        dir_badge = "OUT + IN"
    elif doc.direction == "IN" or matched_dirs == {"IN"}:
        dir_kh = "ស្តុកចូល (IN)"
        dir_badge = "IN"
    else:
        dir_kh = "ស្តុកចេញ (OUT)"
        dir_badge = "OUT"

    header = (
        f"✅ <b>បានបញ្ចូលទិន្នន័យ{dir_kh} ចូល Excel រួចរាល់!</b>"
        if auto_saved
        else f"✅ <b>បានបញ្ចូលទិន្នន័យ{dir_kh} ចូល Excel ដោយជោគជ័យ!</b>"
    )
    sheet_label = (
        "1-WH-SC (ស្តុកឆៅ)"
        if result.sheet_name == SHEET_SC
        else "2-WH-SSC (ស្តុកឆ្អិន/មិនទាន់ដឹក)"
    )
    lines: list[str] = [
        header,
        f"📄 <code>{html.escape(file_name)}</code>",
        "━━━━━━━━━━━━━━━━━━━━",
    ]
    if stock_date:
        lines.append(f"📆 <b>ឯកសារស្តុកថ្ងៃទី៖</b> <code>{html.escape(stock_date)}</code>")
    lines.extend(
        [
            f"📂 <b>Sheet៖</b> {sheet_label}",
            f"🔢 <b>ប្រអប់ Invoice៖</b> #{result.slot_number} (ជួរឈរ <code>{result.in_col_letter}/{result.out_col_letter}</code> | <b>{dir_badge}</b>)",
            f"🏪 <b>ឈ្មោះហាង៖</b> {html.escape(result.shop_name or '—')}",
            f"🚚 <b>DN-ដឹក៖</b> <code>{html.escape(result.dn_number or '—')}</code>",
            f"🧾 <b>INVOICE-CI៖</b> <code>{html.escape(result.invoice_ci_number or '—')}</code>",
            f"📅 <b>ថ្ងៃខែបុង៖</b> {html.escape(doc.date or '—')}",
            "",
        ]
    )
    lines.extend(_format_items_section(doc, catalog_by_row=catalog_by_row))
    if wms_result is not None:
        lines.append("")
        if wms_result.skipped:
            lines.append(f"🏭 <b>WMS៖</b> ⏳ {html.escape(wms_result.reason or 'បានរំលងការ Update ស្តុក')}")
        elif wms_result.ok:
            wh_lbl = html.escape(wms_result.warehouse_name or wms_result.warehouse)
            if wms_result.already_synced:
                lines.append(f"🏭 <b>WMS ({wh_lbl})៖</b> ✅ បាន Update ស្តុករួចហើយ ({wms_result.synced_count} មុខ)")
            else:
                lines.append(
                    f"🏭 <b>WMS ({wh_lbl})៖</b> ✅ បាន Update ស្តុក <b>{dir_badge}</b> ដោយស្វ័យប្រវត្តិ (<b>{wms_result.synced_count} មុខ</b>)"
                )
                if wms_result.skipped_items:
                    lines.append(
                        f"   <i>(រំលង {len(wms_result.skipped_items)} មុខដែលមិនមានក្នុង WMS ឧ. Tester)</i>"
                    )
        else:
            err_short = html.escape((wms_result.error or "មិនអាចភ្ជាប់បាន")[:140])
            lines.append(
                f"🏭 <b>WMS Auto-Sync៖</b> ⚠️ មិនទាន់ភ្ជាប់ WMS បានទេ (<code>{err_short}</code>)\n"
                "   💡 <i>សូមបើក WMS (<code>start_wms.bat</code>) រួចវាយ <code>/wms_sync</code> ដើម្បី Update ស្តុក!</i>"
            )
    if doc.warnings:
        lines.append("")
        lines.append("ℹ️ <b>កំណត់សម្គាល់៖</b> " + html.escape("; ".join(doc.warnings[:3])))
    lines.append("")
    lines.append(f"👤 <i>ផ្ញើដោយ៖ {html.escape(user_name)}</i>")
    return "\n".join(lines)


def _warehouse_label_kh(warehouse: str) -> str:
    return "🏪 Sensok Warehouse" if (warehouse or "").strip().lower() == "sensok" else "🏭 Big Warehouse A"


def format_preview_html(
    doc: ExtractedDocument,
    file_name: str,
    dup_excel: list[ExistingSlotInfo],
    dup_history: list[ProcessedRecord],
    reason: str = "",
    warehouse: str = "big_a",
    page_count: int = 1,
    catalog_by_row: dict[int, CatalogItem] | None = None,
    show_unit_check: bool = False,
) -> str:
    """Build a Khmer HTML verification preview message before writing to Excel & WMS."""
    sheet_label = (
        "1-WH-SC (ស្តុកឆៅ)"
        if doc.target_sheet == SHEET_SC
        else "2-WH-SSC (ស្តុកឆ្អិន - មិនទាន់ដឹក)"
    )
    matched_dirs = {it.direction for it in doc.items if it.matched_row is not None}
    if len(matched_dirs) > 1:
        dir_label = "🔄 ប្តូរទំនិញ (មានទាំង OUT និង IN)"
    elif doc.direction == "IN" or matched_dirs == {"IN"}:
        dir_label = "📥 In (ស្តុកចូលឃ្លាំង)"
    else:
        dir_label = "📤 Out (ស្តុកចេញពីឃ្លាំង)"

    lines: list[str] = [
        f"🔎 <b>សូមពិនិត្យផ្ទៀងផ្ទាត់មុនបញ្ចូល៖</b> <code>{html.escape(file_name)}</code>",
        "━━━━━━━━━━━━━━━━━━━━",
    ]
    if page_count > 1:
        lines.append(f"📸 <b>រួមបញ្ចូលរូបភាព {page_count} សន្លឹក = ១ បុងតែមួយ</b>")
    if reason:
        lines.append(f"⚠️ <b>{html.escape(reason)}</b>")
        lines.append("")

    lines.extend(
        [
            f"📂 <b>Sheet គោលដៅ៖</b> {html.escape(sheet_label)}",
            f"🏢 <b>ឃ្លាំង WMS៖</b> {_warehouse_label_kh(warehouse)}",
            f"🔀 <b>ប្រភេទចលនា៖</b> {dir_label}",
            f"🏪 <b>ឈ្មោះហាង/ប្រភព (Row 7)៖</b> {html.escape(doc.shop_name or '—')}",
            f"🚚 <b>DN-ដឹក (Row 8)៖</b> <code>{html.escape(doc.dn_number or '—')}</code>",
            f"🧾 <b>INVOICE-CI (Row 9)៖</b> <code>{html.escape(doc.invoice_ci_number or '—')}</code>",
            f"📅 <b>ថ្ងៃខែបុង៖</b> {html.escape(doc.date or '—')}",
            "",
        ]
    )
    lines.extend(
        _format_items_section(
            doc,
            catalog_by_row=catalog_by_row,
            show_unit_check=show_unit_check,
        )
    )

    if dup_excel or dup_history:
        lines.append("")
        lines.append("🚨 <b>ប្រយ័ត្ន៖ រកឃើញបុងជាន់គ្នា (Duplicate)!</b>")
        for d in dup_excel[:3]:
            lines.append(
                f"  • មានរួចហើយក្នុង <b>{d.sheet_name}</b> ប្រអប់ #{d.slot_number} "
                f"({d.in_col_letter}/{d.out_col_letter}): {html.escape(d.shop_name)} | DN={html.escape(d.dn_number)} | CI={html.escape(d.invoice_ci_number)}"
            )
        for h in dup_history[:2]:
            lines.append(
                f"  • ឯកសារដូចគ្នាធ្លាប់បញ្ចូលក្នុង <b>{h.sheet_name}</b> ប្រអប់ #{h.slot_number} ({h.created_at})"
            )

    if doc.warnings:
        lines.append("")
        lines.append("ℹ️ <b>កំណត់សម្គាល់ AI (សូមឆែក)៖</b>")
        for w in doc.warnings[:6]:
            lines.append(f"  • {html.escape(w)}")

    if show_unit_check:
        lines.append("")
        lines.append(
            "💡 <i>សូមពិនិត្យឈ្មោះ ខ្នាត (កេស/ដុំ) ទិសដៅ (IN/OUT) និងឃ្លាំងខាងលើ — បើត្រឹមត្រូវសូមចុច «✅ យល់ព្រម»!</i>"
        )

    return "\n".join(lines)


def build_approval_keyboard(
    pending_id: str,
    doc: ExtractedDocument,
    force_out_only: bool = True,
    warehouse: str = "big_a",
    show_extended_controls: bool = False,
) -> InlineKeyboardMarkup:
    sc_mark = "⭐ " if doc.target_sheet == SHEET_SC else ""
    ssc_mark = "⭐ " if doc.target_sheet == SHEET_SSC else ""

    rows = [
        [
            InlineKeyboardButton(
                f"{sc_mark}✅ យល់ព្រម បញ្ចូល 1-WH-SC (Excel + WMS)"
                if show_extended_controls
                else f"{sc_mark}✅ បញ្ចូល 1-WH-SC (ស្តុកឆៅ)",
                callback_data=f"approve:{SHEET_SC}:{pending_id}",
            )
        ],
        [
            InlineKeyboardButton(
                f"{ssc_mark}⏳ បញ្ចូល 2-WH-SSC (Excel តែប៉ុណ្ណោះ)"
                if show_extended_controls
                else f"{ssc_mark}⏳ បញ្ចូល 2-WH-SSC (មិនទាន់ដឹក)",
                callback_data=f"approve:{SHEET_SSC}:{pending_id}",
            )
        ],
    ]
    if show_extended_controls:
        toggle_label = "🔄 ប្តូរទៅ IN (ចូល)" if doc.direction == "OUT" else "🔄 ប្តូរទៅ OUT (ចេញ)"
        wh_btn_label = "🏢 ប្តូរទៅ Sensok" if (warehouse or "big_a") == "big_a" else "🏢 ប្តូរទៅ Big A"
        rows.append(
            [
                InlineKeyboardButton(toggle_label, callback_data=f"toggle_dir:{pending_id}"),
                InlineKeyboardButton(wh_btn_label, callback_data=f"toggle_wh:{pending_id}"),
            ]
        )
        rows.append(
            [
                InlineKeyboardButton("📐 ប្តូរខ្នាត (ដុំ ⇄ កេស)", callback_data=f"toggle_unit:{pending_id}"),
                InlineKeyboardButton("❌ បោះបង់", callback_data=f"cancel:{pending_id}"),
            ]
        )
    elif force_out_only:
        rows.append([InlineKeyboardButton("❌ បោះបង់", callback_data=f"cancel:{pending_id}")])
    else:
        toggle_label = "🔄 ប្តូរទៅ In (ចូល)" if doc.direction == "OUT" else "🔄 ប្តូរទៅ Out (ចេញ)"
        rows.append(
            [
                InlineKeyboardButton(toggle_label, callback_data=f"toggle_dir:{pending_id}"),
                InlineKeyboardButton("❌ បោះបង់", callback_data=f"cancel:{pending_id}"),
            ]
        )
    return InlineKeyboardMarkup(rows)


def build_saved_keyboard(record_id: int, show_exchange_in_btn: bool = True) -> InlineKeyboardMarkup:
    rows: list[list[InlineKeyboardButton]] = [
        [
            InlineKeyboardButton(
                "↩️ លុបបុងនេះវិញ (Undo)",
                callback_data=f"undo_rec:{record_id}",
            )
        ]
    ]
    if show_exchange_in_btn:
        rows.append(
            [
                InlineKeyboardButton(
                    "📥 បញ្ចូលស្តុកចូល (បុងប្តូរ)",
                    callback_data=f"exchange_in:{record_id}",
                )
            ]
        )
    return InlineKeyboardMarkup(rows)


@dataclass
class _StockInSession:
    chat_id: int
    user_id: int
    shop_name: str = ""
    dn_number: str = ""
    invoice_ci_number: str = ""
    warehouse: str = "big_a"
    source_record_id: int | None = None
    target_slot_number: int | None = None
    expires_at: dt.datetime = None  # type: ignore[assignment]

    def __post_init__(self) -> None:
        if self.expires_at is None:
            self.expires_at = dt.datetime.now() + dt.timedelta(minutes=10)

    def is_expired(self) -> bool:
        return dt.datetime.now() > self.expires_at


@dataclass
class _PhotoBatch:
    batch_key: str
    chat_id: int
    user_id: int
    sender_name: str
    first_message: Message
    status_msg: Message
    pages: list[tuple[int, Path, str]] = field(default_factory=list)  # (message_id, path, name)
    captions: list[str] = field(default_factory=list)
    active_in_session: _StockInSession | None = None
    timer_task: asyncio.Task[None] | None = None

    @property
    def paths(self) -> list[Path]:
        return [p for _, p, _ in sorted(self.pages, key=lambda x: x[0])]

    @property
    def names(self) -> list[str]:
        return [n for _, _, n in sorted(self.pages, key=lambda x: x[0])]


@dataclass
class _QueuedWrite:
    report_date: str
    req: BatchWriteRequest
    future: asyncio.Future[BatchWriteOutcome]


class WarehouseTelegramBot:
    """Encapsulates all Telegram bot handlers and services."""

    def __init__(self, settings: Settings) -> None:
        self.settings = settings
        self.settings.ensure_dirs()
        self.stocks = DailyStockManager(
            template_path=settings.template_excel_path,
            daily_stocks_dir=settings.daily_stocks_dir,
            backup_dir=settings.backup_dir,
            enabled=settings.daily_stock_files,
            single_file_path=settings.excel_file_path,
        )
        self.store = HistoryStore(settings.db_path)
        self.daily_report = DailyReportService(settings.daily_reports_dir, self.store)
        self.agent = StockAIAgent(
            api_key=settings.gemini_api_key,
            model=settings.gemini_model,
            default_sheet=settings.default_target_sheet,  # type: ignore[arg-type]
            fallback_models=settings.gemini_fallback_models,
            force_out_only=settings.force_out_only,
            photo_model=settings.gemini_photo_model,
        )
        self.wms = WMSClient(
            base_url=settings.wms_api_url,
            api_key=settings.wms_api_key,
            default_warehouse=settings.wms_default_warehouse,
            enabled=settings.wms_sync_enabled,
        )
        # Prevent two concurrent PDFs from writing to Excel simultaneously
        self._excel_lock = asyncio.Lock()
        # Allow up to 3 concurrent Gemini requests to avoid 503/429 bursts on bulk drops
        self._ai_semaphore = asyncio.Semaphore(3)
        self._in_flight_ai = 0
        self._write_queue: list[_QueuedWrite] = []
        # Active interactive Stock-IN sessions keyed by (chat_id, user_id)
        self._stock_in_sessions: dict[tuple[int, int], _StockInSession] = {}
        # Multi-page photo album buffers (lock prevents race condition when 2-4 photos arrive simultaneously)
        self._photo_batch_lock = asyncio.Lock()
        self._photo_batches: dict[str, _PhotoBatch] = {}
        self._photo_batch_delay: float = 2.0
        # Pre-load Excel product catalog once on startup so first PDF is fast
        try:
            self.stocks.load_catalog()
        except Exception as exc:
            logger.warning("Could not pre-load Excel catalog on startup: %s", exc)

    async def _enqueue_batch_write(self, report_date: str, req: BatchWriteRequest) -> BatchWriteOutcome:
        """Queue an Excel write so concurrent PDFs coalesce into ONE fast load+save per date."""
        loop = asyncio.get_running_loop()
        fut: asyncio.Future[BatchWriteOutcome] = loop.create_future()
        self._write_queue.append(_QueuedWrite(report_date=report_date, req=req, future=fut))
        asyncio.create_task(self._flush_write_queue())
        return await fut

    async def _flush_write_queue(self) -> None:
        # If other PDFs are still finishing Gemini right now, wait briefly to batch them together
        if self._in_flight_ai > 0:
            await asyncio.sleep(0.5)

        async with self._excel_lock:
            if not self._write_queue:
                return
            batch = self._write_queue[:]
            self._write_queue.clear()

            # Group by report_date so each day's Excel workbook is opened & saved ONCE
            by_date: dict[str, list[_QueuedWrite]] = {}
            for item in batch:
                by_date.setdefault(item.report_date, []).append(item)

            for rdate, group_items in by_date.items():
                try:
                    svc = await asyncio.to_thread(self.stocks.get_service, rdate, True)
                    outcomes = await asyncio.to_thread(
                        svc.write_documents_batch,
                        [item.req for item in group_items],
                        True,
                    )
                except Exception as exc:
                    for item in group_items:
                        if not item.future.done():
                            item.future.set_exception(exc)
                    continue

                for item, outcome in zip(group_items, outcomes):
                    if not item.future.done():
                        item.future.set_result(outcome)

    def _is_chat_allowed(self, chat_id: int) -> bool:
        if not self.settings.allowed_chat_ids:
            return True
        return chat_id in self.settings.allowed_chat_ids

    def _set_stock_in_session(self, session: _StockInSession) -> None:
        self._stock_in_sessions[(session.chat_id, session.user_id)] = session

    def _pop_stock_in_session(self, chat_id: int, user_id: int) -> _StockInSession | None:
        key = (chat_id, user_id)
        sess = self._stock_in_sessions.get(key)
        if sess is None:
            return None
        del self._stock_in_sessions[key]
        if sess.is_expired():
            return None
        return sess

    def _peek_stock_in_session(self, chat_id: int, user_id: int) -> _StockInSession | None:
        key = (chat_id, user_id)
        sess = self._stock_in_sessions.get(key)
        if sess is None:
            return None
        if sess.is_expired():
            del self._stock_in_sessions[key]
            return None
        return sess

    async def _sync_record_to_wms(
        self,
        record_id: int,
        report_date: str,
        file_name: str,
        doc: ExtractedDocument,
        write_result: WriteResult,
        catalog_by_row: dict[int, CatalogItem],
        sender_name: str,
        warehouse: str,
        file_hash: str = "",
    ) -> WMSSyncResult:
        wms_res = await asyncio.to_thread(
            self.wms.sync_invoice,
            record_id=record_id,
            report_date=report_date,
            file_name=file_name,
            doc=doc,
            write_result=write_result,
            catalog_by_row=catalog_by_row,
            sender_name=sender_name,
            warehouse=warehouse,
            file_hash=file_hash,
        )
        if wms_res.skipped:
            status_code = "SKIPPED_SSC" if write_result.sheet_name != SHEET_SC else "SKIPPED"
            self.store.update_wms_sync_status(record_id, status_code, wms_res.reason, warehouse=warehouse)
        elif wms_res.ok:
            detail = f"synced={wms_res.synced_count}, skipped={len(wms_res.skipped_items)}"
            self.store.update_wms_sync_status(record_id, "SYNCED", detail, warehouse=wms_res.warehouse)
        else:
            self.store.update_wms_sync_status(record_id, "FAILED", wms_res.error[:300], warehouse=warehouse)
        return wms_res

    async def _undo_record_from_wms(self, rec: ProcessedRecord) -> WMSUndoResult | None:
        if not self.wms.enabled or rec.sheet_name != SHEET_SC:
            return None
        undo_res = await asyncio.to_thread(
            self.wms.undo_invoice,
            record_id=rec.record_id,
            warehouse=rec.wms_warehouse or self.settings.wms_default_warehouse,
            file_hash=rec.file_hash,
            direction=rec.direction,
        )
        if undo_res.ok:
            self.store.update_wms_sync_status(
                rec.record_id, "UNDONE", f"deleted={undo_res.deleted_count}", warehouse=undo_res.warehouse
            )
        return undo_res

    async def cmd_start(self, update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
        if not update.effective_chat or not update.message:
            return
        if not self._is_chat_allowed(update.effective_chat.id):
            await update.message.reply_text("⛔ Group/Chat នេះមិនទាន់មានសិទ្ធិប្រើប្រាស់ Bot ទេ។")
            return

        mode_note = (
            "⚡ <b>របៀបបញ្ចូលស្វ័យប្រវត្តិ (Auto-Save Excel + WMS)៖</b> ទម្លាក់ PDF មកភ្លាម Bot អាន បញ្ចូល Excel និង Update ស្តុក (<b>OUT/IN</b>) ទៅ WMS ដោយស្វ័យប្រវត្តិ!"
            if self.settings.auto_approve
            else "🔎 <b>របៀបផ្ទៀងផ្ទាត់មុនបញ្ចូល៖</b> Bot នឹងបង្ហាញតារាងឱ្យចុចយល់ព្រមជាមុនសិន។"
        )
        text = (
            "👋 <b>សួស្តី! ខ្ញុំជា AI Agent សម្រាប់បញ្ចូលទិន្នន័យស្តុក Excel &amp; WMS ប្រចាំថ្ងៃ</b>\n\n"
            f"{mode_note}\n\n"
            "📌 <b>របៀបប្រើប្រាស់៖</b>\n"
            "1️⃣ ទម្លាក់ឯកសារ <b>PDF បុងទំនិញ</b> ឬ <b>ថតរូបក្រដាសបុង/សរសេរដៃ</b> (១ ឬច្រើនសន្លឹក) ចូលក្នុង Group នេះ។\n"
            "2️⃣ <b>1-WH-SC (ស្តុកឆៅ)</b> នឹងសរសេរចូល Excel <b>និង Update ស្តុកក្នុង WMS</b> ដោយស្វ័យប្រវត្តិ។\n"
            "   • បើជា <b>បុងប្តូរ</b>៖ ទម្លាក់បុងចេញរួច ចុចប៊ូតុង <b>📥 បញ្ចូលស្តុកចូល (បុងប្តូរ)</b> ឬវាយ <code>/in ...</code> ផ្ទាល់លើ Chat ឱ្យ AI ចាត់ប្រភេទទំនិញចូលស្វ័យប្រវត្តិ!\n"
            "   • បើជាបុង <b>ស្តុកចូល (IN)</b> សរសេរ Caption ថា <code>IN</code> ឬ <code>ចូល</code> (លំនាំដើម <b>OUT</b> / AI សម្គាល់ស្វ័យប្រវត្តិ)។\n"
            "   • បើជា <b>2-WH-SSC (ប៉ុងមិនទាន់ដឹក)</b> សរសេរ Caption ថា <code>ឆ្អិន</code> ឬ <code>មិនទាន់ដឹក</code> (សរសេរតែ Excel មិនកាត់ស្តុក WMS ទេ)។\n"
            "   • បើចង់ Update ទៅ <b>Sensok Warehouse</b> សរសេរ Caption ថា <code>sensok</code> ឬ <code>សែនសុខ</code> (លំនាំដើម Big Warehouse A)។\n"
            "3️⃣ បើច្រឡំបញ្ចូលខុស ចុច <b>↩️ លុបបុងនេះវិញ (Undo)</b> ឬវាយ /undo វានឹងលុបទាំង Excel និង WMS វិញ!\n\n"
            "🛠 <b>ពាក្យបញ្ជា (Commands)៖</b>\n"
            "• /in <i>ទំនិញ ចំនួន</i> — បញ្ចូល <b>ស្តុកចូល (IN)</b> ផ្ទាល់លើ Chatbot ឱ្យ AI ចាត់ប្រភេទចូល Excel &amp; WMS (ឧ. <code>/in ខូរីតូច NB 2 កេស, ជូជូ XL 1 កេស</code>)\n"
            "• /cancel — បោះបង់ការបញ្ចូលស្តុកចូលដែលកំពុងរង់ចាំ\n"
            "• /wms_status — ពិនិត្យស្ថានភាពភ្ជាប់ WMS និងបុងមិនទាន់ Sync\n"
            "• /wms_sync — ផ្ញើបុងដែលមិនទាន់ Sync ទៅ Update ស្តុក WMS ឡើងវិញ\n"
            "• /backup — ទាញយកឯកសារ <code>backup.zip</code> (រក្សាទុកទាំង /excel, /daily និង DB មុន Deploy)\n"
            "• ផ្ញើ file <code>.zip</code> ភ្ជាប់ Caption <code>/restore</code> — ស្តារ /excel, /daily និងប្រវត្តិទាំងអស់មកវិញ 100%\n"
            "• /excel — ទាញយកឯកសារស្តុក Excel ថ្ងៃនេះ និងជ្រើសទាញយកតាមថ្ងៃផ្សេងៗ (ឬ <code>/excel 10-12-2026</code>)\n"
            "• /daily — ទាញយក file <code>Daily_Items_DD-MM-YYYY.xlsx</code> ថ្ងៃនេះ និងជ្រើសមើលថ្ងៃផ្សេងៗ\n"
            "• /daily_all — ទាញយក file Excel រួមគ្រប់ថ្ងៃ (បំបែក Sheet តាមថ្ងៃនីមួយៗ)\n"
            "• /status — មើលចំនួនបុងដែលបានបញ្ចូលថ្ងៃនេះ\n"
            "• /history — មើលប្រវត្តិបុងដែលបានបញ្ចូលថ្មីៗ\n"
            "• /undo — លុបបុងចុងក្រោយដែលទើបបញ្ចូលចេញពី Excel និង WMS\n"
            "• /items <i>ពាក្យស្វែងរក</i> — ស្វែងរកឈ្មោះទំនិញ ឬ Code ក្នុង Excel\n"
            "• ផ្ញើ file <code>.xlsx</code> ភ្ជាប់ Caption <code>/set_excel</code> — ប្តូរឯកសារ Excel ថ្មីលើ Server\n"
            "• /chatid — មើលលេខ Chat ID របស់ Group នេះ\n"
        )
        await update.message.reply_text(text, parse_mode=ParseMode.HTML)

    async def cmd_chatid(self, update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
        if not update.effective_chat or not update.message:
            return
        await update.message.reply_text(
            f"🆔 Chat ID នេះគឺ៖ <code>{update.effective_chat.id}</code>",
            parse_mode=ParseMode.HTML,
        )

    async def cmd_status(self, update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
        if not update.effective_chat or not update.message:
            return
        if not self._is_chat_allowed(update.effective_chat.id):
            return
        rdate = (context.args[0].strip() if context.args else "") or today_report_date()
        svc = self.stocks.get_service(rdate, create_if_missing=False)
        if not svc.excel_path.exists():
            dates = self.stocks.list_stock_dates(limit=10)
            msg = f"📭 មិនទាន់មានឯកសារស្តុកសម្រាប់ថ្ងៃទី <b>{html.escape(rdate)}</b> នៅឡើយទេ (មិនទាន់មានបុងបញ្ចូលថ្ងៃនេះ)។"
            if dates:
                msg += "\n📅 ថ្ងៃដែលមានឯកសារស្តុក៖ " + ", ".join(f"<code>{d}</code>" for d, _ in dates[:7])
            await update.message.reply_text(msg, parse_mode=ParseMode.HTML)
            return

        try:
            info = await asyncio.to_thread(svc.get_daily_status)
        except Exception as exc:
            await update.message.reply_text(f"❌ មិនអាចអាន Excel បានទេ៖ {exc}")
            return

        sheets: dict = info["sheets"]  # type: ignore[assignment]
        lines = [
            f"📊 <b>ស្ថានភាពឯកសារស្តុក ({html.escape(rdate)})៖</b> <code>{html.escape(str(info['excel_file']))}</code>",
            f"📅 <b>ថ្ងៃខែក្នុង Excel (B4)៖</b> {html.escape(str(info['workbook_date'] or '—'))}",
            f"📦 <b>ទំនិញសរុបក្នុង Catalog៖</b> {info['catalog_count']} មុខ",
            "",
        ]
        for sname, label in (
            (SHEET_SC, "1-WH-SC (ស្តុកឆៅ)"),
            (SHEET_SSC, "2-WH-SSC (ស្តុកឆ្អិន/មិនទាន់ដឹក)"),
        ):
            sdata = sheets.get(sname)
            if not sdata:
                continue
            lines.append(
                f"🔹 <b>{label}៖</b> ប្រើអស់ <b>{sdata['used_slots']}/{sdata['total_slots']}</b> ប្រអប់"
            )
            for entry in sdata["entries"][-5:]:
                lines.append(
                    f"   • #{entry.slot_number} ({entry.in_col_letter}/{entry.out_col_letter}): "
                    f"{html.escape(entry.shop_name or '—')} | DN: {html.escape(entry.dn_number or '—')} | {entry.item_count} មុខ"
                )
        await update.message.reply_text("\n".join(lines), parse_mode=ParseMode.HTML)

    async def cmd_history(self, update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
        if not update.effective_chat or not update.message:
            return
        if not self._is_chat_allowed(update.effective_chat.id):
            return
        records = self.store.get_recent_processed(limit=10)
        if not records:
            await update.message.reply_text("📭 មិនទាន់មានប្រវត្តិបញ្ចូលទិន្នន័យនៅឡើយទេ។")
            return

        lines = ["🕘 <b>ប្រវត្តិបញ្ចូលទិន្នន័យថ្មីៗ (១០ ចុងក្រោយ)៖</b>", ""]
        for r in records:
            lines.append(
                f"• <b>{r.sheet_name} #{r.slot_number}</b> ({r.in_col}/{r.out_col}) [{r.direction}] — "
                f"{html.escape(r.shop_name or '—')} | DN: <code>{html.escape(r.dn_number or '—')}</code> | "
                f"CI: <code>{html.escape(r.invoice_ci_number or '—')}</code> ({r.written_rows} មុខ) — <i>{r.created_at}</i>"
            )
        await update.message.reply_text("\n".join(lines), parse_mode=ParseMode.HTML)

    async def cmd_undo(self, update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
        if not update.effective_chat or not update.message:
            return
        if not self._is_chat_allowed(update.effective_chat.id):
            return

        last = self.store.get_last_active()
        if not last:
            await update.message.reply_text("📭 មិនមានទិន្នន័យចុងក្រោយសម្រាប់លុបវិញ (Undo) ទេ។")
            return

        rdate = self.store.get_report_date_for_record(last.record_id) or today_report_date()
        async with self._excel_lock:
            try:
                svc = self.stocks.get_service(rdate, create_if_missing=False)
                if last.is_slot_append:
                    ok = await asyncio.to_thread(
                        svc.clear_slot_direction, last.sheet_name, last.slot_number, last.direction  # type: ignore[arg-type]
                    )
                else:
                    ok = await asyncio.to_thread(svc.clear_slot, last.sheet_name, last.slot_number)
            except ExcelFileLockedError as exc:
                await update.message.reply_text(f"⚠️ {exc}")
                return
            except Exception as exc:
                await update.message.reply_text(f"❌ មានបញ្ហាពេល Undo៖ {exc}")
                return

        if ok:
            self.store.mark_undone(last.record_id)
            wms_undo = await self._undo_record_from_wms(last)
            wms_line = ""
            if wms_undo is not None:
                if wms_undo.ok:
                    wms_line = f"\n🏭 <b>WMS៖</b> ✅ បានដកចលនាស្តុកវិញ (<b>{wms_undo.deleted_count} ជួរ</b>)"
                else:
                    wms_line = f"\n🏭 <b>WMS៖</b> ⚠️ មិនអាច Undo ក្នុង WMS បានទេ (<code>{html.escape(wms_undo.error[:100])}</code>)"
            await update.message.reply_text(
                f"↩️ <b>បានលុបទិន្នន័យចុងក្រោយវិញដោយជោគជ័យ!</b>\n"
                f"📂 Sheet: <b>{last.sheet_name}</b> | ប្រអប់ #{last.slot_number} ({last.in_col}/{last.out_col})\n"
                f"🏪 ហាង: {html.escape(last.shop_name or '—')} | DN: <code>{html.escape(last.dn_number or '—')}</code>"
                f"{wms_line}",
                parse_mode=ParseMode.HTML,
            )
        else:
            await update.message.reply_text("⚠️ រកមិនឃើញប្រអប់ដើម្បីលុបទេ។")

    async def cmd_wms_status(self, update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
        if not update.effective_chat or not update.message:
            return
        if not self._is_chat_allowed(update.effective_chat.id):
            return

        ok, info = await asyncio.to_thread(self.wms.health_check)
        unsynced = self.store.get_unsynced_wms_records(limit=50)
        lines = [
            "🏭 <b>ស្ថានភាពភ្ជាប់ WMS Integration Bridge</b>",
            f"🔗 <b>URL៖</b> <code>{html.escape(self.wms.base_url or '—')}</code>",
            f"🏢 <b>ឃ្លាំងលំនាំដើម៖</b> <code>{html.escape(self.wms.default_warehouse)}</code>",
            "━━━━━━━━━━━━━━━━━━━━",
        ]
        if ok and isinstance(info, dict):
            lines.append("🟢 <b>ស្ថានភាព៖</b> កំពុងភ្ជាប់ជោគជ័យ (Online)")
            for wid, wdata in (info.get("warehouses") or {}).items():
                lines.append(
                    f"  • <b>{html.escape(str(wdata.get('name', wid)))}</b>: "
                    f"{wdata.get('items_count', 0)} មុខទំនិញ | Bot Synced: {wdata.get('bot_movements_count', 0)} ជួរ"
                )
        else:
            lines.append(f"🔴 <b>ស្ថានភាព៖</b> មិនអាចភ្ជាប់ WMS បានទេ (<code>{html.escape(str(info)[:160])}</code>)")
            lines.append("💡 សូមពិនិត្យថា <code>start_wms.bat</code> កំពុងដំណើរការ!")

        lines.append("")
        if unsynced:
            lines.append(f"⏳ <b>បុង 1-WH-SC រង់ចាំ Sync ទៅ WMS៖</b> <b>{len(unsynced)} បុង</b> (វាយ <code>/wms_sync</code> ដើម្បី Sync ភ្លាម)")
        else:
            lines.append("✅ <b>មិនមានបុងរង់ចាំ Sync ទេ (Sync គ្រប់អស់ហើយ!)</b>")

        await update.message.reply_text("\n".join(lines), parse_mode=ParseMode.HTML)

    async def cmd_wms_sync(self, update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
        if not update.effective_chat or not update.message:
            return
        if not self._is_chat_allowed(update.effective_chat.id):
            return

        unsynced = self.store.get_unsynced_wms_records(limit=50)
        if not unsynced:
            await update.message.reply_text("✅ បុង 1-WH-SC ទាំងអស់ត្រូវបាន Sync ទៅ WMS រួចរាល់ហើយ!")
            return

        status_msg = await update.message.reply_text(
            f"🔄 កំពុង Sync បុងចំនួន <b>{len(unsynced)}</b> ទៅកាន់ WMS ...",
            parse_mode=ParseMode.HTML,
        )
        ok_cnt = 0
        fail_cnt = 0
        last_err = ""
        for rec in unsynced:
            rdate = self.store.get_report_date_for_record(rec.record_id) or today_report_date()
            daily_items = self.store.get_daily_items_for_processed(rec.record_id)
            items_payload = [
                {
                    "sku": it.system_code,
                    "item_name": it.item_name,
                    "direction": it.direction or rec.direction or "OUT",
                    "quantity": float(it.quantity),
                    "note": "",
                }
                for it in daily_items
                if it.quantity > 0
            ]
            res = await asyncio.to_thread(
                self.wms.sync_lines,
                record_id=rec.record_id,
                report_date=rdate,
                sheet_name=rec.sheet_name,
                shop_name=rec.shop_name,
                dn_number=rec.dn_number,
                invoice_ci_number=rec.invoice_ci_number,
                file_name=rec.file_name,
                sender_name=rec.user_name,
                items_payload=items_payload,
                warehouse=rec.wms_warehouse or self.settings.wms_default_warehouse,
                file_hash=rec.file_hash,
                direction=rec.direction or "OUT",
            )
            if res.ok:
                ok_cnt += 1
                self.store.update_wms_sync_status(
                    rec.record_id, "SYNCED", f"synced={res.synced_count}", warehouse=res.warehouse
                )
            else:
                fail_cnt += 1
                last_err = res.error
                self.store.update_wms_sync_status(rec.record_id, "FAILED", res.error[:300])

        summary = (
            f"🏭 <b>លទ្ធផល Sync ទៅកាន់ WMS៖</b>\n"
            f"• ✅ ជោគជ័យ៖ <b>{ok_cnt} បុង</b>\n"
            f"• ❌ បរាជ័យ៖ <b>{fail_cnt} បុង</b>"
        )
        if last_err:
            summary += f"\n⚠️ មូលហេតុ៖ <code>{html.escape(last_err[:160])}</code>"
        await _safe_edit_html(status_msg, summary, fallback_message=update.message)

    def _create_backup_zip(self) -> tuple[Path, int, int]:
        """Bundle SQLite history DB + all daily Excel stocks + daily reports into a portable .zip."""
        stamp = dt.datetime.now().strftime("%d-%m-%Y_%H%M%S")
        self.settings.backup_dir.mkdir(parents=True, exist_ok=True)
        zip_path = self.settings.backup_dir / f"Bot_Backup_{stamp}.zip"

        excel_count = 0
        report_count = 0

        with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as td:
            db_snap = Path(td) / "bot_history.db"
            if self.settings.db_path.exists():
                src_conn = sqlite3.connect(self.settings.db_path)
                dst_conn = sqlite3.connect(db_snap)
                try:
                    src_conn.backup(dst_conn)
                finally:
                    dst_conn.close()
                    src_conn.close()

            with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
                if db_snap.exists():
                    zf.write(db_snap, "data/bot_history.db")

                if self.settings.daily_stocks_dir.exists():
                    for fp in sorted(self.settings.daily_stocks_dir.glob("*.xlsx")):
                        if fp.name.startswith("~$"):
                            continue
                        zf.write(fp, f"daily_stocks/{fp.name}")
                        excel_count += 1

                if not self.settings.daily_stock_files and self.settings.excel_file_path.exists():
                    zf.write(self.settings.excel_file_path, f"single_excel/{self.settings.excel_file_path.name}")
                    excel_count += 1

                if self.settings.daily_reports_dir.exists():
                    for fp in sorted(self.settings.daily_reports_dir.glob("*.xlsx")):
                        if fp.name.startswith("~$"):
                            continue
                        zf.write(fp, f"daily_reports/{fp.name}")
                        report_count += 1

        return zip_path, excel_count, report_count

    def _restore_from_backup_zip(self, zip_path: Path) -> tuple[int, int, bool]:
        """Safely restore SQLite history DB + daily_stocks + daily_reports from a /backup .zip."""
        restored_excels = 0
        restored_reports = 0
        restored_db = False

        with zipfile.ZipFile(zip_path, "r") as zf:
            for info in zf.infolist():
                if info.is_dir():
                    continue
                norm = info.filename.replace("\\", "/").lstrip("/")
                if ".." in norm.split("/"):
                    continue

                if norm == "data/bot_history.db":
                    self.settings.db_path.parent.mkdir(parents=True, exist_ok=True)
                    tmp_db = self.settings.db_path.with_suffix(".db.restore_tmp")
                    with zf.open(info, "r") as src, open(tmp_db, "wb") as dst:
                        shutil.copyfileobj(src, dst)
                    src_conn = sqlite3.connect(tmp_db)
                    dst_conn = sqlite3.connect(self.settings.db_path)
                    try:
                        src_conn.backup(dst_conn)
                    finally:
                        dst_conn.close()
                        src_conn.close()
                    try:
                        tmp_db.unlink(missing_ok=True)
                    except OSError:
                        pass
                    restored_db = True
                elif norm.startswith("daily_stocks/") and norm.lower().endswith(".xlsx"):
                    fname = Path(norm).name
                    if not fname or fname.startswith("~$"):
                        continue
                    self.settings.daily_stocks_dir.mkdir(parents=True, exist_ok=True)
                    dest = self.settings.daily_stocks_dir / fname
                    with zf.open(info, "r") as src, open(dest, "wb") as dst:
                        shutil.copyfileobj(src, dst)
                    restored_excels += 1
                elif norm.startswith("single_excel/") and norm.lower().endswith(".xlsx"):
                    self.settings.excel_file_path.parent.mkdir(parents=True, exist_ok=True)
                    with zf.open(info, "r") as src, open(self.settings.excel_file_path, "wb") as dst:
                        shutil.copyfileobj(src, dst)
                    restored_excels += 1
                elif norm.startswith("daily_reports/") and norm.lower().endswith(".xlsx"):
                    fname = Path(norm).name
                    if not fname or fname.startswith("~$"):
                        continue
                    self.settings.daily_reports_dir.mkdir(parents=True, exist_ok=True)
                    dest = self.settings.daily_reports_dir / fname
                    with zf.open(info, "r") as src, open(dest, "wb") as dst:
                        shutil.copyfileobj(src, dst)
                    restored_reports += 1

        # Re-run schema init/migrations and refresh catalog cache
        self.store._init_db()
        try:
            self.stocks.load_catalog(True)
        except Exception:
            pass
        return restored_excels, restored_reports, restored_db

    async def cmd_backup(self, update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
        """Create and send a complete .zip backup (DB + /excel + /daily) to Telegram."""
        if not update.effective_chat or not update.message:
            return
        if not self._is_chat_allowed(update.effective_chat.id):
            return

        status_msg = await _tg_retry(
            lambda: update.message.reply_text("⏳ កំពុងបង្កើតឯកសារ Backup (/excel + /daily + ប្រវត្តិ DB) ...")  # type: ignore[union-attr]
        )
        try:
            async with self._excel_lock:
                zip_path, excel_cnt, rep_cnt = await asyncio.to_thread(self._create_backup_zip)

            recent = self.store.get_recent_processed(limit=500)
            caption = (
                f"💾 <b>Backup ទិន្នន័យពេញលេញរួចរាល់!</b>\n"
                f"• 📊 ឯកសារ /excel ប្រចាំថ្ងៃ៖ <b>{excel_cnt}</b> ឯកសារ\n"
                f"• 📋 ឯកសារ /daily៖ <b>{rep_cnt}</b> ឯកសារ\n"
                f"• 🧾 ប្រវត្តិបុងសកម្ម៖ <b>{len(recent)}</b> បុង\n\n"
                f"💡 <i>ក្រោយ Upload GitHub / Redeploy លើ Render ចប់៖ គ្រាន់តែ Forward ឯកសារ .zip នេះមកវិញ ភ្ជាប់ Caption <code>/restore</code> ដើម្បីស្តារទិន្នន័យទាំងអស់ 100%!</i>"
            )
            with open(zip_path, "rb") as f:
                await _tg_retry(
                    lambda: context.bot.send_document(
                        chat_id=update.effective_chat.id,  # type: ignore[union-attr]
                        document=f,
                        filename=zip_path.name,
                        caption=caption,
                        parse_mode=ParseMode.HTML,
                    )
                )
            await _safe_edit_html(
                status_msg,
                f"✅ <b>បានផ្ញើឯកសារ Backup <code>{html.escape(zip_path.name)}</code> រួចរាល់!</b>",
                fallback_message=update.message,
            )
        except Exception as exc:
            logger.exception("Failed to create backup zip")
            await _safe_edit_html(
                status_msg,
                f"❌ មិនអាចបង្កើត Backup បានទេ៖ <code>{html.escape(str(exc))}</code>",
                fallback_message=update.message,
            )

    async def _process_text_stock_in(
        self,
        message: Message,
        raw_text: str,
        sender_name: str,
        context_shop: str = "",
        context_dn: str = "",
        context_ci: str = "",
        warehouse: str | None = None,
        target_slot_number: int | None = None,
    ) -> None:
        """Analyze free-form Khmer/English Stock-IN text via AI, write to Excel IN col + WMS Stock IN."""
        target_wh = detect_warehouse_hint(raw_text, warehouse or self.settings.wms_default_warehouse)
        status_msg = await _tg_retry(
            lambda: message.reply_text(
                "⏳ AI កំពុងអាន និងចាត់ប្រភេទទំនិញ <b>ស្តុកចូល (IN)</b> ចូល Excel &amp; WMS ...",
                parse_mode=ParseMode.HTML,
            )
        )
        try:
            catalog = await asyncio.to_thread(self.stocks.load_catalog)
            self._in_flight_ai += 1
            try:
                async with self._ai_semaphore:
                    doc = await asyncio.to_thread(
                        self.agent.analyze_text_entry,
                        raw_text,
                        catalog,
                        "IN",
                        context_shop,
                        context_dn,
                        context_ci,
                    )
            finally:
                self._in_flight_ai -= 1

            matched_items = [it for it in doc.items if it.matched_row is not None and it.quantity_ctn > 0]
            if not matched_items:
                warn_txt = "\n".join(f"  • {html.escape(w)}" for w in doc.warnings[:5])
                await _safe_edit_html(
                    status_msg,
                    "⚠️ <b>AI រកមិនឃើញទំនិញត្រូវតាម Catalog ទេ!</b>\n"
                    "សូមពិនិត្យឈ្មោះ/សាយ ឬប្រើកូដទំនិញ (ឧ. <code>/in ខូរីតូច NB 2 កេស, ជូជូ XL 1 កេស</code> ឬ <code>/items ខូរី</code>)។"
                    + (f"\n\n{warn_txt}" if warn_txt else ""),
                    fallback_message=message,
                )
                return

            if not doc.date:
                doc.date = dt.date.today().strftime("%Y-%m-%d")

            synthetic_label = f"Chat_IN_{dt.datetime.now().strftime('%H%M%S')}"
            synthetic_hash = f"chat_in_{uuid.uuid4().hex}"
            catalog_by_row: dict[int, CatalogItem] = {c.row_index: c for c in catalog}

            # Always show detailed Verification Preview before writing chat Stock-IN to Excel & WMS
            pending_id = self.store.save_pending(
                chat_id=message.chat_id,
                file_name=synthetic_label,
                file_hash=synthetic_hash,
                doc=doc,
                wms_warehouse=target_wh,
                page_count=1,
                target_slot_number=target_slot_number,
            )
            slot_note = (
                f" (នឹងបញ្ចូលក្នុងជួរ In នៃប្រអប់ Invoice ដើម #{target_slot_number} — មិនបង្កើតជួរឈរថ្មីទេ!)"
                if target_slot_number is not None
                else ""
            )
            preview = format_preview_html(
                doc,
                synthetic_label,
                [],
                [],
                reason=f"សូមពិនិត្យបញ្ជីទំនិញស្តុកចូល (IN) និងខ្នាតឱ្យត្រឹមត្រូវមុនចុច «✅ យល់ព្រម»{slot_note}",
                warehouse=target_wh,
                page_count=1,
                catalog_by_row=catalog_by_row,
                show_unit_check=True,
            )
            keyboard = build_approval_keyboard(
                pending_id,
                doc,
                force_out_only=False,
                warehouse=target_wh,
                show_extended_controls=True,
            )
            await _safe_edit_html(
                status_msg,
                preview,
                reply_markup=keyboard,
                fallback_message=message,
            )
        except Exception as exc:
            logger.exception("Failed to process direct chat Stock-IN")
            await _safe_edit_html(
                status_msg,
                f"❌ <b>មិនអាចបញ្ចូលស្តុកចូល (IN) បានទេ៖</b>\n<code>{html.escape(str(exc))}</code>",
                fallback_message=message,
            )

    async def cmd_stock_in(self, update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
        """Enter Stock-IN directly via chat text (one-line `/in ...` or interactive session)."""
        if not update.effective_chat or not update.message:
            return
        if not self._is_chat_allowed(update.effective_chat.id):
            return

        sender_name = (update.effective_user.full_name if update.effective_user else "Unknown") or "Unknown"
        user_id = update.effective_user.id if update.effective_user else 0
        raw_text = (update.message.text or "").strip()
        # Strip leading `/in` or `/in@botname`
        parts = raw_text.split(None, 1)
        body = parts[1].strip() if len(parts) > 1 else ""

        if body:
            await self._process_text_stock_in(
                message=update.message,
                raw_text=body,
                sender_name=sender_name,
            )
            return

        self._set_stock_in_session(
            _StockInSession(
                chat_id=update.effective_chat.id,
                user_id=user_id,
                warehouse=self.settings.wms_default_warehouse,
            )
        )
        kb = InlineKeyboardMarkup(
            [[InlineKeyboardButton("❌ បោះបង់ការបញ្ចូលស្តុកចូល", callback_data=f"cancel_in:{user_id}")]]
        )
        await update.message.reply_text(
            "📥 <b>របៀបបញ្ចូលស្តុកចូល (Stock-IN) ផ្ទាល់លើ Chatbot</b>\n"
            "━━━━━━━━━━━━━━━━━━━━\n"
            "សូមវាយបញ្ជីទំនិញចូល (ឬថតរូបក្រដាសផ្ញើមក) ឥឡូវនេះ AI នឹងចាត់ប្រភេទទំនិញដោយស្វ័យប្រវត្តិ និងបញ្ចូលទាំង <b>Excel (ជួរ In)</b> និង <b>WMS</b>!\n\n"
            "💡 <b>ឧទាហរណ៍ការវាយ៖</b>\n"
            "• <code>Cori Big XL = 1 ctn</code> (ឬ <code>4 bag</code> ឬ <code>4 pcs</code>)\n"
            "• <code>ហាង រតនា | ខូរីតូច NB 2 កេស, ជូជូ XL 4 ដុំ</code>\n"
            "• <code>CR-006 2, JP-006 3, ផូនីរ៉ា ឈូក 2 ថង់តូច</code>\n"
            "• <code>sensok | ខូរីហ្គោល L 4 ដុំ</code>\n\n"
            "<i>(វាយ <code>/cancel</code> ឬចុចប៊ូតុងខាងក្រោមដើម្បីបោះបង់)</i>",
            parse_mode=ParseMode.HTML,
            reply_markup=kb,
        )

    async def cmd_cancel(self, update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
        if not update.effective_chat or not update.message:
            return
        user_id = update.effective_user.id if update.effective_user else 0
        sess = self._pop_stock_in_session(update.effective_chat.id, user_id)
        if sess:
            await update.message.reply_text("❌ បានបោះបង់ការបញ្ចូលស្តុកចូល (Stock-IN) រួចហើយ។")
        else:
            await update.message.reply_text("ℹ️ មិនមានការងារកំពុងរង់ចាំដើម្បីបោះបង់ទេ។")

    async def handle_text_message(self, update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
        """Handle plain text replies only when the user has an active Stock-IN session."""
        message = update.message
        chat = update.effective_chat
        user = update.effective_user
        if not message or not chat or not user or not message.text:
            return
        if not self._is_chat_allowed(chat.id):
            return

        sess = self._pop_stock_in_session(chat.id, user.id)
        if not sess:
            return

        sender_name = user.full_name or "Unknown"
        await self._process_text_stock_in(
            message=message,
            raw_text=message.text.strip(),
            sender_name=sender_name,
            context_shop=sess.shop_name,
            context_dn=sess.dn_number,
            context_ci=sess.invoice_ci_number,
            warehouse=sess.warehouse,
            target_slot_number=sess.target_slot_number,
        )

    def _build_daily_dates_keyboard(self) -> InlineKeyboardMarkup | None:
        dates = self.store.list_report_dates(limit=10)
        if not dates:
            return None
        rows: list[list[InlineKeyboardButton]] = []
        row_buf: list[InlineKeyboardButton] = []
        for rdate, inv_count, _ in dates:
            row_buf.append(
                InlineKeyboardButton(
                    f"📅 {rdate} ({inv_count} បុង)",
                    callback_data=f"send_daily:{rdate}",
                )
            )
            if len(row_buf) == 2:
                rows.append(row_buf)
                row_buf = []
        if row_buf:
            rows.append(row_buf)
        if len(dates) >= 1:
            rows.append(
                [
                    InlineKeyboardButton(
                        "📚 ទាញយក File រួមគ្រប់ថ្ងៃ (Sheet តាមថ្ងៃ)",
                        callback_data="send_daily_all",
                    )
                ]
            )
        return InlineKeyboardMarkup(rows)

    async def _send_daily_report_to_chat(self, chat_id: int, report_date: str, context: ContextTypes.DEFAULT_TYPE) -> None:
        """Regenerate Daily_Items_DD-MM-YYYY.xlsx and send text summary, date picker, and .xlsx file."""
        async with self._excel_lock:
            try:
                out_path, totals, inv_count = await asyncio.to_thread(
                    self.daily_report.regenerate_daily_excel, report_date
                )
            except PermissionError as exc:
                await context.bot.send_message(chat_id=chat_id, text=f"⚠️ {exc}")
                return
            except Exception as exc:
                await context.bot.send_message(chat_id=chat_id, text=f"❌ មានបញ្ហាបង្កើតរបាយការណ៍ប្រចាំថ្ងៃ៖ {exc}")
                return

        summary_html = format_daily_summary_html(report_date, totals, inv_count, out_path.name)
        dates_kb = self._build_daily_dates_keyboard()
        await _tg_retry(
            lambda: context.bot.send_message(
                chat_id=chat_id,
                text=summary_html,
                parse_mode=ParseMode.HTML,
                reply_markup=dates_kb,
            )
        )

        if totals and out_path.exists():
            with open(out_path, "rb") as f:
                await _tg_retry(
                    lambda: context.bot.send_document(
                        chat_id=chat_id,
                        document=f,
                        filename=out_path.name,
                        caption=f"📊 បញ្ជីសរុបទំនិញប្រចាំថ្ងៃ {report_date} ({inv_count} បុង | {len(totals)} មុខ)",
                    )
                )

    async def _send_all_days_report_to_chat(self, chat_id: int, context: ContextTypes.DEFAULT_TYPE) -> None:
        """Generate and send Daily_Items_All_Days.xlsx with separate Sheets per date."""
        async with self._excel_lock:
            try:
                out_path, date_rows = await asyncio.to_thread(
                    self.daily_report.regenerate_all_days_excel
                )
            except PermissionError as exc:
                await context.bot.send_message(chat_id=chat_id, text=f"⚠️ {exc}")
                return
            except Exception as exc:
                await context.bot.send_message(chat_id=chat_id, text=f"❌ មានបញ្ហាបង្កើត file រួមគ្រប់ថ្ងៃ៖ {exc}")
                return

        if not date_rows:
            await context.bot.send_message(chat_id=chat_id, text="📭 មិនទាន់មានទិន្នន័យប្រចាំថ្ងៃនៅឡើយទេ។")
            return

        with open(out_path, "rb") as f:
            await _tg_retry(
                lambda: context.bot.send_document(
                    chat_id=chat_id,
                    document=f,
                    filename=out_path.name,
                    caption=f"📚 បញ្ជីសរុបទំនិញគ្រប់ថ្ងៃ ({len(date_rows)} ថ្ងៃ — បំបែក Sheet តាមថ្ងៃនីមួយៗ)",
                )
            )

    async def cmd_daily(self, update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
        if not update.effective_chat or not update.message:
            return
        if not self._is_chat_allowed(update.effective_chat.id):
            return
        rdate = (context.args[0].strip() if context.args else "") or today_report_date()
        await self._send_daily_report_to_chat(update.effective_chat.id, rdate, context)

    async def cmd_daily_all(self, update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
        if not update.effective_chat or not update.message:
            return
        if not self._is_chat_allowed(update.effective_chat.id):
            return
        await self._send_all_days_report_to_chat(update.effective_chat.id, context)

    def _build_excel_dates_keyboard(self) -> InlineKeyboardMarkup | None:
        dates = self.stocks.list_stock_dates(limit=12)
        if not dates:
            return None
        rows: list[list[InlineKeyboardButton]] = []
        row_buf: list[InlineKeyboardButton] = []
        for rdate, _ in dates:
            row_buf.append(
                InlineKeyboardButton(
                    f"📊 ស្តុក {rdate}",
                    callback_data=f"send_excel:{rdate}",
                )
            )
            if len(row_buf) == 2:
                rows.append(row_buf)
                row_buf = []
        if row_buf:
            rows.append(row_buf)
        return InlineKeyboardMarkup(rows)

    async def _send_stock_excel_to_chat(
        self, chat_id: int, report_date: str, context: ContextTypes.DEFAULT_TYPE
    ) -> None:
        """Send the stock Excel file for report_date along with date picker buttons."""
        kb = self._build_excel_dates_keyboard()
        async with self._excel_lock:
            excel_path = self.stocks.get_file_path_for_date(report_date)
            if not excel_path.exists():
                msg = f"📭 មិនទាន់មានឯកសារស្តុកសម្រាប់ថ្ងៃទី <b>{html.escape(report_date)}</b> នៅឡើយទេ។"
                if kb:
                    msg += "\n👇 អ្នកអាចជ្រើសរើសទាញយកស្តុកថ្ងៃផ្សេងៗខាងក្រោម៖"
                await _tg_retry(
                    lambda: context.bot.send_message(
                        chat_id=chat_id,
                        text=msg,
                        parse_mode=ParseMode.HTML,
                        reply_markup=kb,
                    )
                )
                return

            with open(excel_path, "rb") as f:
                await _tg_retry(
                    lambda: context.bot.send_document(
                        chat_id=chat_id,
                        document=f,
                        filename=excel_path.name,
                        caption=f"📊 ឯកសារស្តុក Excel ថ្ងៃទី {report_date}",
                        reply_markup=kb,
                    )
                )

    async def cmd_excel(self, update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
        """Send today's (or specified date's) stock Excel workbook + date selector buttons."""
        if not update.effective_chat or not update.message:
            return
        if not self._is_chat_allowed(update.effective_chat.id):
            return
        rdate = (context.args[0].strip() if context.args else "") or today_report_date()
        await self._send_stock_excel_to_chat(update.effective_chat.id, rdate, context)

    async def cmd_reload(self, update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
        if not update.effective_chat or not update.message:
            return
        if not self._is_chat_allowed(update.effective_chat.id):
            return
        catalog = await asyncio.to_thread(self.stocks.load_catalog, True)
        await update.message.reply_text(f"🔄 បានផ្ទុកបញ្ជីទំនិញ Excel ឡើងវិញ ({len(catalog)} មុខ)។")

    async def cmd_items(self, update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
        if not update.effective_chat or not update.message:
            return
        if not self._is_chat_allowed(update.effective_chat.id):
            return
        keyword = " ".join(context.args or []).strip()
        if not keyword:
            await update.message.reply_text(
                "🔍 របៀបប្រើ៖ <code>/items Cori</code> ឬ <code>/items CR-006</code>",
                parse_mode=ParseMode.HTML,
            )
            return

        matches = await asyncio.to_thread(self.stocks.search_catalog, keyword, 15)
        if not matches:
            await update.message.reply_text(f"រកមិនឃើញទំនិញសម្រាប់ពាក្យ '{keyword}' ទេ។")
            return

        lines = [f"🔎 <b>លទ្ធផលស្វែងរក '{html.escape(keyword)}' ({len(matches)} មុខ)៖</b>"]
        for it in matches:
            code = f"<code>{html.escape(it.system_code)}</code> " if it.system_code else ""
            pcs = f" ({_fmt_qty(it.pcs_per_ctn)} pcs/ctn)" if it.pcs_per_ctn else ""
            lines.append(f"• <code>R{it.row_index}</code> {code}{html.escape(it.item_name)}{pcs}")
        await update.message.reply_text("\n".join(lines), parse_mode=ParseMode.HTML)

    async def _enqueue_photo_for_batch(
        self,
        message: Message,
        local_path: Path,
        original_name: str,
        caption: str,
        sender_name: str,
        user_id: int,
        active_in_sess: _StockInSession | None,
    ) -> None:
        """Group 1..N photos dropped together (same media_group_id or within 2s) safely without race conditions."""
        chat_id = message.chat_id
        mg_id = getattr(message, "media_group_id", None)
        batch_key = f"mg:{chat_id}:{mg_id}" if mg_id else f"burst:{chat_id}:{user_id}"

        async with self._photo_batch_lock:
            batch = self._photo_batches.get(batch_key)
            if batch is None:
                status_msg = await _tg_retry(
                    lambda: message.reply_text(
                        "📸 ទទួលបានរូបភាព <b>1 សន្លឹក</b> — កំពុងរង់ចាំសន្លឹកបន្ថែម ឬចាប់ផ្តើមអានក្នុង 2 វិនាទី...",
                        parse_mode=ParseMode.HTML,
                    )
                )
                batch = _PhotoBatch(
                    batch_key=batch_key,
                    chat_id=chat_id,
                    user_id=user_id,
                    sender_name=sender_name,
                    first_message=message,
                    status_msg=status_msg,
                    active_in_session=active_in_sess,
                )
                self._photo_batches[batch_key] = batch
            else:
                if active_in_sess is not None and batch.active_in_session is None:
                    batch.active_in_session = active_in_sess
                if batch.timer_task and not batch.timer_task.done():
                    batch.timer_task.cancel()

            batch.pages.append((message.message_id, local_path, original_name))
            if caption.strip():
                batch.captions.append(caption.strip())
            page_count = len(batch.pages)
            status_msg_ref = batch.status_msg
            first_msg_ref = batch.first_message
            batch.timer_task = asyncio.create_task(self._delayed_flush_photo_batch(batch_key))

        if page_count > 1:
            await _safe_edit_html(
                status_msg_ref,
                f"📸 ទទួលបានរូបភាព <b>{page_count} សន្លឹក</b> (បុងតែមួយ) — កំពុងរង់ចាំសន្លឹកបន្ថែម ឬចាប់ផ្តើមអានក្នុង 2 វិនាទី...",
                fallback_message=first_msg_ref,
            )

    async def _delayed_flush_photo_batch(self, batch_key: str) -> None:
        try:
            await asyncio.sleep(self._photo_batch_delay)
        except asyncio.CancelledError:
            return
        async with self._photo_batch_lock:
            batch = self._photo_batches.pop(batch_key, None)
        if batch is None or not batch.pages:
            return
        await self._process_photo_batch(batch)

    async def _process_photo_batch(self, batch: _PhotoBatch) -> None:
        """Analyze 1..N grouped photo pages as ONE single invoice and ALWAYS show Verification Preview."""
        page_count = len(batch.paths)
        combined_caption = " ".join(batch.captions).strip()
        active_in_sess = batch.active_in_session

        if active_in_sess is not None:
            if "in" not in combined_caption.lower() and "ចូល" not in combined_caption:
                combined_caption = f"IN {combined_caption}".strip()
            target_warehouse = detect_warehouse_hint(combined_caption, active_in_sess.warehouse)
        else:
            target_warehouse = detect_warehouse_hint(combined_caption, self.settings.wms_default_warehouse)

        display_name = (
            f"Photo_Album_{page_count}pages_{dt.datetime.now().strftime('%H%M%S')}"
            if page_count > 1
            else batch.names[0]
        )

        await _safe_edit_html(
            batch.status_msg,
            f"⏳ AI កំពុងអានរូបភាព <b>{page_count} សន្លឹក</b> រួមគ្នាជា <b>១ បុង</b> <code>{html.escape(display_name)}</code> ...",
            fallback_message=batch.first_message,
        )

        try:
            # Deterministic combined hash of all pages in the album
            h = hashlib.sha256()
            for p in batch.paths:
                h.update((await asyncio.to_thread(compute_file_hash, p)).encode("ascii"))
            combined_hash = h.hexdigest()

            catalog = await asyncio.to_thread(self.stocks.load_catalog)
            catalog_by_row: dict[int, CatalogItem] = {c.row_index: c for c in catalog}

            self._in_flight_ai += 1
            try:
                async with self._ai_semaphore:
                    doc = await asyncio.to_thread(
                        self.agent.analyze_documents, batch.paths, catalog, combined_caption
                    )
            finally:
                self._in_flight_ai -= 1

            if active_in_sess is not None:
                doc.direction = "IN"
                doc.target_sheet = SHEET_SC
                for it in doc.items:
                    it.direction = "IN"
                if not doc.shop_name.strip() and active_in_sess.shop_name:
                    doc.shop_name = active_in_sess.shop_name
                if not doc.dn_number.strip() and active_in_sess.dn_number:
                    doc.dn_number = active_in_sess.dn_number
                if not doc.invoice_ci_number.strip() and active_in_sess.invoice_ci_number:
                    doc.invoice_ci_number = active_in_sess.invoice_ci_number
            # Note: On photos (which always go to Verification Preview), NEVER overwrite
            # AI-detected IN / Return / mixed Exchange directions with force_out_only!

            report_date = today_report_date()
            svc_today = await asyncio.to_thread(self.stocks.get_service, report_date, False)
            dup_excel = (
                await asyncio.to_thread(
                    svc_today.find_duplicates_in_workbook, doc.dn_number, doc.invoice_ci_number
                )
                if svc_today.excel_path.exists()
                else []
            )
            dup_history = self.store.find_by_file_hash(combined_hash)

            target_slot_num = active_in_sess.target_slot_number if active_in_sess is not None else None
            pending_id = self.store.save_pending(
                chat_id=batch.chat_id,
                file_name=display_name,
                file_hash=combined_hash,
                doc=doc,
                wms_warehouse=target_warehouse,
                page_count=page_count,
                target_slot_number=target_slot_num,
            )
            reason = (
                f"ទាញទិន្នន័យពីរូបភាព ({page_count} សន្លឹក = ១ បុង) — សូមផ្ទៀងផ្ទាត់ឈ្មោះទំនិញ ខ្នាត (កេស/ដុំ) និង IN/OUT មុនចុចយល់ព្រម!"
            )
            preview = format_preview_html(
                doc,
                display_name,
                dup_excel,
                dup_history,
                reason=reason,
                warehouse=target_warehouse,
                page_count=page_count,
                catalog_by_row=catalog_by_row,
                show_unit_check=True,
            )
            keyboard = build_approval_keyboard(
                pending_id,
                doc,
                force_out_only=False,
                warehouse=target_warehouse,
                show_extended_controls=True,
            )
            await _safe_edit_html(
                batch.status_msg,
                preview,
                reply_markup=keyboard,
                fallback_message=batch.first_message,
            )
        except Exception as exc:
            logger.exception("Failed to process photo batch %s", display_name)
            await _safe_edit_html(
                batch.status_msg,
                f"❌ <b>មានបញ្ហាក្នុងការអានរូបភាព <code>{html.escape(display_name)}</code>៖</b>\n"
                f"<code>{html.escape(str(exc))}</code>",
                fallback_message=batch.first_message,
            )

    async def handle_document_or_photo(self, update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
        """Download PDF/Photo; photos group into multi-page albums & show Verification Preview; PDFs auto-save."""
        message = update.message
        chat = update.effective_chat
        if not message or not chat or not self._is_chat_allowed(chat.id):
            return

        file_obj = None
        original_name = ""
        is_image_input = False

        if message.document:
            mime = (message.document.mime_type or "").lower()
            fname = message.document.file_name or "document.pdf"
            caption_lower = (message.caption or "").strip().lower()

            # Allow restoring full DB + /excel + /daily from a /backup .zip file
            if fname.lower().endswith(".zip") and "/restore" in caption_lower:
                status_msg = await _tg_retry(
                    lambda: message.reply_text("⏳ កំពុងស្តារទិន្នន័យ (/excel + /daily + ប្រវត្តិ DB) ពីឯកសារ Backup ...")
                )
                try:
                    zip_file = await message.document.get_file()
                    tmp_zip = self.settings.inbox_dir / f"restore_{uuid.uuid4().hex[:8]}.zip"
                    await _tg_retry(lambda: zip_file.download_to_drive(custom_path=str(tmp_zip)))
                    async with self._excel_lock:
                        ex_cnt, rep_cnt, db_ok = await asyncio.to_thread(self._restore_from_backup_zip, tmp_zip)
                    try:
                        tmp_zip.unlink(missing_ok=True)
                    except OSError:
                        pass
                    active_cnt = len(self.store.get_recent_processed(limit=500))
                    await _safe_edit_html(
                        status_msg,
                        "✅ <b>បានស្តារទិន្នន័យពី Backup ដោយជោគជ័យ 100%!</b>\n"
                        "━━━━━━━━━━━━━━━━━━━━\n"
                        f"• 📊 ឯកសារ /excel ប្រចាំថ្ងៃ៖ <b>{ex_cnt}</b> ឯកសារ\n"
                        f"• 📋 ឯកសារ /daily៖ <b>{rep_cnt}</b> ឯកសារ\n"
                        f"• 🗄 ប្រវត្តិ DB៖ <b>{'✅ បានស្តារ' if db_ok else '—'}</b> (<b>{active_cnt}</b> បុងសកម្ម)\n\n"
                        "💡 សាកវាយ <code>/excel</code> ឬ <code>/daily</code> ដើម្បីពិនិត្យទិន្នន័យភ្លាមៗ!",
                        fallback_message=message,
                    )
                except Exception as exc:
                    logger.exception("Failed to restore backup zip via /restore")
                    await _safe_edit_html(
                        status_msg,
                        f"❌ មិនអាចស្តារ Backup បានទេ៖ <code>{html.escape(str(exc))}</code>",
                        fallback_message=message,
                    )
                return

            # Allow replacing today's (or specified date's) stock Excel remotely via Telegram
            if fname.lower().endswith(".xlsx") and "/set_excel" in caption_lower:
                cap_tokens = (message.caption or "").strip().split()
                target_date = cap_tokens[1] if len(cap_tokens) >= 2 and "-" in cap_tokens[1] else today_report_date()
                status_msg = await _tg_retry(
                    lambda: message.reply_text(f"⏳ កំពុងផ្ទុកឯកសារ Excel សម្រាប់ថ្ងៃទី {target_date} ចូល Server ...")
                )
                try:
                    xlsx_file = await message.document.get_file()
                    tmp_xlsx = self.settings.inbox_dir / f"upload_{uuid.uuid4().hex[:8]}.xlsx"
                    await _tg_retry(lambda: xlsx_file.download_to_drive(custom_path=str(tmp_xlsx)))
                    async with self._excel_lock:
                        target_path = self.stocks.get_file_path_for_date(target_date)
                        target_path.parent.mkdir(parents=True, exist_ok=True)
                        if target_path.exists():
                            svc_old = self.stocks.get_service(target_date, create_if_missing=False)
                            await asyncio.to_thread(svc_old.create_backup)
                        tmp_xlsx.replace(target_path)
                        catalog = await asyncio.to_thread(self.stocks.load_catalog, True)
                    await _safe_edit_html(
                        status_msg,
                        f"✅ <b>បានប្តូរឯកសារ Excel សម្រាប់ថ្ងៃទី {html.escape(target_date)} ដោយជោគជ័យ!</b>\n"
                        f"📄 <code>{html.escape(target_path.name)}</code> ({len(catalog)} មុខទំនិញ)",
                        fallback_message=message,
                    )
                except Exception as exc:
                    logger.exception("Failed to replace Excel file via /set_excel")
                    await _safe_edit_html(
                        status_msg,
                        f"❌ មិនអាចប្តូរឯកសារ Excel បានទេ៖ <code>{html.escape(str(exc))}</code>",
                        fallback_message=message,
                    )
                return

            is_pdf = mime == "application/pdf" or fname.lower().endswith(".pdf")
            is_img = mime.startswith("image/")
            if not (is_pdf or is_img):
                return
            is_image_input = is_img
            original_name = fname
            try:
                file_obj = await _tg_retry(lambda: message.document.get_file())  # type: ignore[union-attr]
            except Exception as exc:
                logger.exception("Failed to fetch Telegram file metadata for %s", original_name)
                await _tg_retry(
                    lambda: message.reply_text(
                        f"❌ មិនអាចទាញយកឯកសារ <code>{html.escape(original_name)}</code> ពី Telegram បានទេ៖ "
                        f"<code>{html.escape(str(exc))}</code>\nសូមទម្លាក់ម្តងទៀត!",
                        parse_mode=ParseMode.HTML,
                    )
                )
                return
        elif message.photo:
            is_image_input = True
            original_name = f"photo_{dt.datetime.now().strftime('%Y%m%d_%H%M%S')}.jpg"
            try:
                file_obj = await _tg_retry(lambda: message.photo[-1].get_file())
            except Exception as exc:
                logger.exception("Failed to fetch Telegram photo metadata")
                await _tg_retry(
                    lambda: message.reply_text(
                        f"❌ មិនអាចទាញយករូបភាពពី Telegram បានទេ៖ <code>{html.escape(str(exc))}</code>\nសូមផ្ញើម្តងទៀត!",
                        parse_mode=ParseMode.HTML,
                    )
                )
                return
        else:
            return

        caption = message.caption or ""
        user_id = message.from_user.id if message.from_user else 0
        active_in_sess = self._pop_stock_in_session(chat.id, user_id)
        sender_name = (message.from_user.full_name if message.from_user else "Unknown") or "Unknown"

        stamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
        unique_tag = uuid.uuid4().hex[:6]
        safe_name = f"{stamp}_{unique_tag}_{Path(original_name).name}"
        local_path = self.settings.inbox_dir / safe_name

        # Photos / paper images: download & batch multi-page albums (2–4 photos = 1 invoice) -> Verification Preview
        if is_image_input:
            try:
                await _tg_retry(lambda: file_obj.download_to_drive(custom_path=str(local_path)))
                await self._enqueue_photo_for_batch(
                    message=message,
                    local_path=local_path,
                    original_name=original_name,
                    caption=caption,
                    sender_name=sender_name,
                    user_id=user_id,
                    active_in_sess=active_in_sess,
                )
            except Exception as exc:
                logger.exception("Failed to download photo %s", original_name)
                await message.reply_text(f"❌ មិនអាចទាញយករូបភាពបានទេ៖ {exc}")
            return

        if active_in_sess is not None:
            if "in" not in caption.lower() and "ចូល" not in caption:
                caption = f"IN {caption}".strip()
            target_warehouse = detect_warehouse_hint(caption, active_in_sess.warehouse)
        else:
            target_warehouse = detect_warehouse_hint(caption, self.settings.wms_default_warehouse)

        status_msg = await _tg_retry(
            lambda: message.reply_text(
                f"⏳ កំពុងអាន និងបញ្ចូលឯកសារ <code>{html.escape(original_name)}</code> ...",
                parse_mode=ParseMode.HTML,
            )
        )

        try:
            await _tg_retry(lambda: file_obj.download_to_drive(custom_path=str(local_path)))
            file_hash = await asyncio.to_thread(compute_file_hash, local_path)

            catalog = await asyncio.to_thread(self.stocks.load_catalog)
            catalog_by_row_all: dict[int, CatalogItem] = {c.row_index: c for c in catalog}
            self._in_flight_ai += 1
            try:
                async with self._ai_semaphore:
                    doc = await asyncio.to_thread(
                        self.agent.analyze_document, local_path, catalog, caption
                    )
            finally:
                self._in_flight_ai -= 1

            ai_dirs = {it.direction for it in doc.items if it.matched_row is not None}
            has_in_or_exchange = (
                doc.direction == "IN"
                or doc.document_type in ("RETURN", "GOODS_RECEIPT")
                or len(ai_dirs) > 1
            )
            if active_in_sess is not None:
                doc.direction = "IN"
                doc.target_sheet = SHEET_SC
                for it in doc.items:
                    it.direction = "IN"
                if not doc.shop_name.strip() and active_in_sess.shop_name:
                    doc.shop_name = active_in_sess.shop_name
                if not doc.dn_number.strip() and active_in_sess.dn_number:
                    doc.dn_number = active_in_sess.dn_number
                if not doc.invoice_ci_number.strip() and active_in_sess.invoice_ci_number:
                    doc.invoice_ci_number = active_in_sess.invoice_ci_number
            elif self.settings.force_out_only and not has_in_or_exchange:
                doc.direction = "OUT"
                for it in doc.items:
                    it.direction = "OUT"

            # Exchange PDFs (both OUT & IN lines), Return/IN PDFs, or Stock-IN session pause for Verification Preview
            matched_dirs = {it.direction for it in doc.items if it.matched_row is not None}
            needs_verification = len(matched_dirs) > 1 or doc.direction == "IN" or active_in_sess is not None
            if needs_verification:
                report_date = today_report_date()
                svc_today = await asyncio.to_thread(self.stocks.get_service, report_date, False)
                dup_excel = (
                    await asyncio.to_thread(
                        svc_today.find_duplicates_in_workbook, doc.dn_number, doc.invoice_ci_number
                    )
                    if svc_today.excel_path.exists()
                    else []
                )
                dup_history = self.store.find_by_file_hash(file_hash)
                pending_id = self.store.save_pending(
                    chat_id=chat.id,
                    file_name=original_name,
                    file_hash=file_hash,
                    doc=doc,
                    wms_warehouse=target_warehouse,
                    page_count=1,
                )
                preview = format_preview_html(
                    doc,
                    original_name,
                    dup_excel,
                    dup_history,
                    reason="រកឃើញបុងប្តូរ/ស្តុកចូល — សូមផ្ទៀងផ្ទាត់មុនចុច «✅ យល់ព្រម»!",
                    warehouse=target_warehouse,
                    page_count=1,
                    catalog_by_row=catalog_by_row_all,
                    show_unit_check=True,
                )
                keyboard = build_approval_keyboard(
                    pending_id,
                    doc,
                    force_out_only=False,
                    warehouse=target_warehouse,
                    show_extended_controls=True,
                )
                await _safe_edit_html(
                    status_msg, preview, reply_markup=keyboard, fallback_message=message
                )
                return

            report_date = today_report_date()

            # Auto-approve mode: write directly to today's stock Excel via coalesced fast batch writer
            if self.settings.auto_approve:
                dup_history = self.store.find_by_file_hash(file_hash)
                if dup_history:
                    pending_id = self.store.save_pending(
                        chat_id=chat.id,
                        file_name=original_name,
                        file_hash=file_hash,
                        doc=doc,
                    )
                    preview = format_preview_html(
                        doc,
                        original_name,
                        [],
                        dup_history,
                        reason="បានផ្អាកបញ្ចូលស្វ័យប្រវត្តិ ព្រោះរកឃើញឯកសារ PDF ជាន់គ្នា — សូមពិនិត្យមុនចុចបញ្ចូល!",
                    )
                    keyboard = build_approval_keyboard(
                        pending_id, doc, force_out_only=self.settings.force_out_only
                    )
                    await _safe_edit_html(
                        status_msg, preview, reply_markup=keyboard, fallback_message=message
                    )
                    return

                try:
                    outcome = await self._enqueue_batch_write(
                        report_date,
                        BatchWriteRequest(
                            doc=doc,
                            target_sheet=doc.target_sheet,
                            direction=(
                                "IN"
                                if active_in_sess is not None
                                else ("OUT" if self.settings.force_out_only else None)
                            ),
                            check_duplicates=(active_in_sess is None),
                        ),
                    )
                except ExcelFileLockedError as exc:
                    pending_id = self.store.save_pending(
                        chat_id=chat.id,
                        file_name=original_name,
                        file_hash=file_hash,
                        doc=doc,
                    )
                    preview = format_preview_html(
                        doc, original_name, [], [], reason=str(exc)
                    )
                    keyboard = build_approval_keyboard(
                        pending_id, doc, force_out_only=self.settings.force_out_only
                    )
                    await _safe_edit_html(
                        status_msg, preview, reply_markup=keyboard, fallback_message=message
                    )
                    return

                if outcome.duplicates:
                    pending_id = self.store.save_pending(
                        chat_id=chat.id,
                        file_name=original_name,
                        file_hash=file_hash,
                        doc=doc,
                    )
                    preview = format_preview_html(
                        doc,
                        original_name,
                        outcome.duplicates,
                        [],
                        reason="បានផ្អាកបញ្ចូលស្វ័យប្រវត្តិ ព្រោះរកឃើញបុងជាន់គ្នា — សូមពិនិត្យមុនចុចបញ្ចូល!",
                    )
                    keyboard = build_approval_keyboard(
                        pending_id, doc, force_out_only=self.settings.force_out_only
                    )
                    await _safe_edit_html(
                        status_msg, preview, reply_markup=keyboard, fallback_message=message
                    )
                    return

                if outcome.error is not None:
                    raise outcome.error

                assert outcome.result is not None
                result = outcome.result

                record_id = self.store.record_processed(
                    file_hash=file_hash,
                    file_name=original_name,
                    write_result=result,
                    direction=doc.direction,
                    user_name=sender_name,
                    wms_warehouse=target_warehouse,
                    wms_sync_status="PENDING" if result.sheet_name == SHEET_SC else "SKIPPED_SSC",
                )
                # Fast SQLite-only insert (~2ms); Excel list is generated on-demand via /daily
                catalog_by_row: dict[int, CatalogItem] = {c.row_index: c for c in catalog}
                self.store.record_daily_items(
                    processed_id=record_id,
                    report_date=report_date,
                    file_name=original_name,
                    doc=doc,
                    catalog_by_row=catalog_by_row,
                )

                # Push Stock IN/OUT directly to WarehouseManagerSystem(WMS) for 1-WH-SC
                wms_res = await self._sync_record_to_wms(
                    record_id=record_id,
                    report_date=report_date,
                    file_name=original_name,
                    doc=doc,
                    write_result=result,
                    catalog_by_row=catalog_by_row,
                    sender_name=sender_name,
                    warehouse=target_warehouse,
                    file_hash=file_hash,
                )

                saved_html = format_saved_html(
                    doc,
                    original_name,
                    result,
                    sender_name,
                    auto_saved=True,
                    stock_date=report_date if self.settings.daily_stock_files else "",
                    wms_result=wms_res,
                    catalog_by_row=catalog_by_row,
                )
                await _safe_edit_html(
                    status_msg,
                    saved_html,
                    reply_markup=build_saved_keyboard(
                        record_id,
                        show_exchange_in_btn=(result.sheet_name == SHEET_SC and doc.direction != "IN"),
                    ),
                    fallback_message=message,
                )
                return

            # Manual approval mode (only if AUTO_APPROVE=false in .env)
            svc_today = await asyncio.to_thread(self.stocks.get_service, report_date, False)
            dup_excel = (
                await asyncio.to_thread(
                    svc_today.find_duplicates_in_workbook, doc.dn_number, doc.invoice_ci_number
                )
                if svc_today.excel_path.exists()
                else []
            )
            dup_history = self.store.find_by_file_hash(file_hash)
            pending_id = self.store.save_pending(
                chat_id=chat.id,
                file_name=original_name,
                file_hash=file_hash,
                doc=doc,
            )
            preview = format_preview_html(doc, original_name, dup_excel, dup_history)
            keyboard = build_approval_keyboard(
                pending_id, doc, force_out_only=self.settings.force_out_only
            )
            await _safe_edit_html(
                status_msg, preview, reply_markup=keyboard, fallback_message=message
            )

        except Exception as exc:
            logger.exception("Failed to process document %s", original_name)
            try:
                await _safe_edit_html(
                    status_msg,
                    f"❌ <b>មានបញ្ហាក្នុងការអានឯកសារ <code>{html.escape(original_name)}</code>៖</b>\n"
                    f"<code>{html.escape(str(exc))}</code>",
                    fallback_message=message,
                )
            except Exception:
                logger.exception("Failed to send error notification to Telegram")

    async def handle_callback(self, update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
        """Handle inline button clicks: undo_rec, approve, toggle_dir, or cancel."""
        query = update.callback_query
        if not query or not query.data:
            return
        await query.answer()

        parts = query.data.split(":")
        action = parts[0]

        if action == "send_excel" and len(parts) == 2:
            if query.message and query.message.chat:
                await self._send_stock_excel_to_chat(query.message.chat.id, parts[1], context)
            return

        if action == "send_daily_all":
            if query.message and query.message.chat:
                await self._send_all_days_report_to_chat(query.message.chat.id, context)
            return

        if action == "send_daily" and len(parts) == 2:
            if query.message and query.message.chat:
                await self._send_daily_report_to_chat(query.message.chat.id, parts[1], context)
            return

        if action == "cancel_in" and len(parts) == 2:
            if query.message and query.message.chat:
                uid = query.from_user.id if query.from_user else 0
                self._pop_stock_in_session(query.message.chat.id, uid)
                try:
                    self._pop_stock_in_session(query.message.chat.id, int(parts[1]))
                except ValueError:
                    pass
            await query.edit_message_text("❌ បានបោះបង់ការបញ្ចូលស្តុកចូល (Stock-IN) រួចហើយ។")
            return

        if action == "exchange_in" and len(parts) == 2:
            try:
                rec_id = int(parts[1])
            except ValueError:
                return
            rec = self.store.get_processed_by_id(rec_id)
            if not rec or not query.message or not query.message.chat:
                await query.message.reply_text("⚠️ រកមិនឃើញព័ត៌មានបុងដើមទេ សូមប្រើ /in ផ្ទាល់។")  # type: ignore[union-attr]
                return
            uid = query.from_user.id if query.from_user else 0
            same_slot = rec.slot_number if rec.sheet_name == SHEET_SC else None
            self._set_stock_in_session(
                _StockInSession(
                    chat_id=query.message.chat.id,
                    user_id=uid,
                    shop_name=rec.shop_name,
                    dn_number=rec.dn_number,
                    invoice_ci_number=rec.invoice_ci_number,
                    warehouse=rec.wms_warehouse or self.settings.wms_default_warehouse,
                    source_record_id=rec.record_id,
                    target_slot_number=same_slot,
                )
            )
            kb = InlineKeyboardMarkup(
                [[InlineKeyboardButton("❌ បោះបង់", callback_data=f"cancel_in:{uid}")]]
            )
            slot_hint = (
                f"\n🔢 <b>ប្រអប់ Excel ដើម៖</b> #{rec.slot_number} (ជួរ <code>{rec.in_col}</code> — ដាក់ក្នុងប្រអប់តែមួយជាមួយ Out <code>{rec.out_col}</code>)"
                if same_slot is not None
                else ""
            )
            await query.message.reply_text(
                f"📥 <b>បញ្ចូលទំនិញចូល (បុងប្តូរ — Stock IN)</b>\n"
                f"━━━━━━━━━━━━━━━━━━━━\n"
                f"🏪 <b>ហាង៖</b> {html.escape(rec.shop_name or '—')}\n"
                f"🚚 <b>DN យោង៖</b> <code>{html.escape(rec.dn_number or '—')}</code>{slot_hint}\n\n"
                f"✍️ សូមវាយឈ្មោះទំនិញ &amp; ចំនួនដែល <b>ប្តូរចូល (IN)</b> ឥឡូវនេះ (ឬថតរូបក្រដាសផ្ញើមក) — AI នឹងចាត់ប្រភេទទំនិញ និងបង្ហាញផ្ទាំងផ្ទៀងផ្ទាត់មុនបញ្ចូល <b>Excel (ជួរ In)</b> និង <b>WMS</b>!\n"
                f"💡 <b>ឧទាហរណ៍៖</b>\n"
                f"• <code>Cori Big XL = 1 ctn</code> <i>(ឬ <code>4 bag</code> / <code>4 pcs</code> / <code>4 ដុំ</code>)</i>\n"
                f"• <code>ខូរីតូច NB 2 កេស, ជូជូ XL 4 ដុំ</code>",
                parse_mode=ParseMode.HTML,
                reply_markup=kb,
            )
            return

        if action == "undo_rec" and len(parts) == 2:
            try:
                record_id = int(parts[1])
            except ValueError:
                return
            rec = self.store.get_processed_by_id(record_id)
            if not rec or rec.status != "ACTIVE":
                await query.edit_message_text("↩️ បុងនេះត្រូវបានលុបវិញរួចហើយ។")
                return

            rdate = self.store.get_report_date_for_record(rec.record_id) or today_report_date()
            async with self._excel_lock:
                try:
                    svc = self.stocks.get_service(rdate, create_if_missing=False)
                    if rec.is_slot_append:
                        ok = await asyncio.to_thread(
                            svc.clear_slot_direction, rec.sheet_name, rec.slot_number, rec.direction  # type: ignore[arg-type]
                        )
                    else:
                        ok = await asyncio.to_thread(svc.clear_slot, rec.sheet_name, rec.slot_number)
                except ExcelFileLockedError as exc:
                    await query.message.reply_text(f"⚠️ {exc}")  # type: ignore[union-attr]
                    return
                except Exception as exc:
                    await query.message.reply_text(f"❌ មានបញ្ហាពេល Undo៖ {exc}")  # type: ignore[union-attr]
                    return

                if ok:
                    self.store.mark_undone(rec.record_id)
                    wms_undo = await self._undo_record_from_wms(rec)
                    wms_line = ""
                    if wms_undo is not None:
                        if wms_undo.ok:
                            wms_line = f"\n🏭 <b>WMS៖</b> ✅ បានដកចលនាស្តុកវិញ (<b>{wms_undo.deleted_count} ជួរ</b>)"
                        else:
                            wms_line = f"\n🏭 <b>WMS៖</b> ⚠️ មិនអាច Undo ក្នុង WMS បានទេ (<code>{html.escape(wms_undo.error[:100])}</code>)"
                    await query.edit_message_text(
                        f"↩️ <b>បានលុបបុងនេះចេញពី Excel វិញហើយ!</b>\n"
                        f"📂 Sheet: <b>{rec.sheet_name}</b> | ប្រអប់ #{rec.slot_number} ({rec.in_col}/{rec.out_col})\n"
                        f"🏪 ហាង: {html.escape(rec.shop_name or '—')} | DN: <code>{html.escape(rec.dn_number or '—')}</code>"
                        f"{wms_line}",
                        parse_mode=ParseMode.HTML,
                    )
            return

        if action == "cancel" and len(parts) == 2:
            pending_id = parts[1]
            self.store.delete_pending(pending_id)
            await query.edit_message_text("❌ បានបោះបង់ការបញ្ចូលឯកសារនេះហើយ។")
            return

        if action in ("toggle_dir", "toggle_wh", "toggle_unit") and len(parts) == 2:
            pending_id = parts[1]
            rec = self.store.get_pending(pending_id)
            if not rec:
                await query.edit_message_text("⚠️ ទិន្នន័យរង់ចាំនេះផុតកំណត់ ឬត្រូវបានដំណើរការរួចហើយ។")
                return
            doc = rec.document
            wh = rec.wms_warehouse or self.settings.wms_default_warehouse
            catalog = await asyncio.to_thread(self.stocks.load_catalog)
            catalog_by_row = {c.row_index: c for c in catalog}

            if action == "toggle_dir":
                new_dir = "IN" if doc.direction == "OUT" else "OUT"
                doc.direction = new_dir
                for it in doc.items:
                    it.direction = new_dir
                self.store.update_pending_document(pending_id, doc, wms_warehouse=wh)
            elif action == "toggle_wh":
                wh = "sensok" if wh == "big_a" else "big_a"
                self.store.update_pending_document(pending_id, doc, wms_warehouse=wh)
            elif action == "toggle_unit":
                # Toggle diaper lines between raw-as-Ctn vs divided-by-(Pcs/Ctn)
                diaper_lines = [
                    it
                    for it in doc.items
                    if it.matched_row in catalog_by_row
                    and (catalog_by_row[it.matched_row].pcs_per_ctn or 1) > 1
                ]
                any_divided = any(
                    abs(it.quantity_ctn - it.quantity_raw) > 1e-6 for it in diaper_lines
                )
                for it in diaper_lines:
                    pcs_per_ctn = float(catalog_by_row[it.matched_row].pcs_per_ctn or 1)
                    if any_divided:
                        it.quantity_ctn = round(float(it.quantity_raw), 4)
                        it.unit_raw = "Ctn"
                        it.note = "ប្តូរជា កេស (Ctn)"
                    else:
                        it.quantity_ctn = round(float(it.quantity_raw) / pcs_per_ctn, 4)
                        it.unit_raw = "ដុំ"
                        it.note = f"ប្តូរជា ដុំ ({_fmt_qty(it.quantity_raw)} ÷ {_fmt_qty(pcs_per_ctn)} = {_fmt_qty(it.quantity_ctn)} Ctn)"
                self.store.update_pending_document(pending_id, doc, wms_warehouse=wh)

            rdate_now = today_report_date()
            svc_now = self.stocks.get_service(rdate_now, create_if_missing=False)
            dup_excel = (
                await asyncio.to_thread(
                    svc_now.find_duplicates_in_workbook, doc.dn_number, doc.invoice_ci_number
                )
                if svc_now.excel_path.exists()
                else []
            )
            dup_history = self.store.find_by_file_hash(rec.file_hash)
            preview = format_preview_html(
                doc,
                rec.file_name,
                dup_excel,
                dup_history,
                warehouse=wh,
                page_count=rec.page_count,
                catalog_by_row=catalog_by_row,
                show_unit_check=True,
            )
            keyboard = build_approval_keyboard(
                pending_id,
                doc,
                force_out_only=False,
                warehouse=wh,
                show_extended_controls=True,
            )
            await _safe_edit_html(
                query.message,  # type: ignore[arg-type]
                preview,
                reply_markup=keyboard,
            )
            return

        if action == "approve" and len(parts) == 3:
            target_sheet: SheetTarget = parts[1]  # type: ignore[assignment]
            pending_id = parts[2]
            rec = self.store.get_pending(pending_id)
            if not rec:
                await query.edit_message_text("⚠️ ទិន្នន័យនេះត្រូវបានបញ្ចូល ឬបោះបង់រួចហើយ។")
                return

            user = query.from_user
            user_name = (user.full_name if user else "Unknown") or "Unknown"
            doc = rec.document
            target_wh = rec.wms_warehouse or self.settings.wms_default_warehouse
            line_dirs = {it.direction for it in doc.items if it.matched_row is not None}
            is_mixed_or_in = doc.direction == "IN" or "IN" in line_dirs
            if self.settings.force_out_only and not is_mixed_or_in:
                doc.direction = "OUT"
                for it in doc.items:
                    it.direction = "OUT"

            report_date = today_report_date()
            use_same_slot = rec.target_slot_number if target_sheet == SHEET_SC else None
            async with self._excel_lock:
                try:
                    svc = await asyncio.to_thread(self.stocks.get_service, report_date, True)
                    result = await asyncio.to_thread(
                        svc.write_document,
                        doc,
                        target_sheet,
                        None,
                        True,
                        use_same_slot,
                    )
                except ExcelFileLockedError as exc:
                    await query.message.reply_text(f"⚠️ {exc}")  # type: ignore[union-attr]
                    return
                except ExcelSlotFullError as exc:
                    await query.message.reply_text(f"🚨 {exc}")  # type: ignore[union-attr]
                    return
                except Exception as exc:
                    logger.exception("Error writing to Excel")
                    await query.message.reply_text(f"❌ មានបញ្ហាពេលសរសេរចូល Excel៖ {exc}")  # type: ignore[union-attr]
                    return

                record_id = self.store.record_processed(
                    file_hash=rec.file_hash,
                    file_name=rec.file_name,
                    write_result=result,
                    direction=doc.direction,
                    user_name=user_name,
                    wms_warehouse=target_wh,
                    wms_sync_status="PENDING" if result.sheet_name == SHEET_SC else "SKIPPED_SSC",
                    is_slot_append=(use_same_slot is not None),
                )
                catalog = await asyncio.to_thread(self.stocks.load_catalog)
                catalog_by_row = {c.row_index: c for c in catalog}
                self.store.record_daily_items(
                    processed_id=record_id,
                    report_date=report_date,
                    file_name=rec.file_name,
                    doc=doc,
                    catalog_by_row=catalog_by_row,
                )
                self.store.delete_pending(pending_id)

            wms_res = await self._sync_record_to_wms(
                record_id=record_id,
                report_date=report_date,
                file_name=rec.file_name,
                doc=doc,
                write_result=result,
                catalog_by_row=catalog_by_row,
                sender_name=user_name,
                warehouse=target_wh,
                file_hash=rec.file_hash,
            )

            saved_html = format_saved_html(
                doc,
                rec.file_name,
                result,
                user_name,
                auto_saved=False,
                stock_date=report_date if self.settings.daily_stock_files else "",
                wms_result=wms_res,
                catalog_by_row=catalog_by_row,
            )
            await _safe_edit_html(
                query.message,  # type: ignore[arg-type]
                saved_html,
                reply_markup=build_saved_keyboard(
                    record_id,
                    show_exchange_in_btn=(result.sheet_name == SHEET_SC and doc.direction != "IN"),
                ),
            )

    async def handle_error(self, update: object, context: ContextTypes.DEFAULT_TYPE) -> None:
        err = context.error
        if isinstance(err, Conflict):
            logger.error(
                "Telegram Conflict: Bot កំពុងបើកដំណើរការ ២ កន្លែងព្រមគ្នា! "
                "សូមបិទផ្ទាំង run_bot.bat មួយ (ឬបិទលើ Render/PC) ទុកតែ ១ កន្លែងប៉ុណ្ណោះ។"
            )
            return
        if isinstance(err, (NetworkError, TimedOut)):
            logger.warning(
                "អ៊ីនធឺណិតរអាក់រអួល (%s) — Bot កំពុងភ្ជាប់ Telegram ឡើងវិញដោយស្វ័យប្រវត្តិ...",
                err,
            )
            return
        logger.exception("Unhandled Telegram error", exc_info=err)

    def build_application(self) -> Application:
        if not self.settings.telegram_bot_token:
            raise ValueError("សូមកំណត់ TELEGRAM_BOT_TOKEN នៅក្នុងឯកសារ .env ជាមុនសិន!")

        app = (
            Application.builder()
            .token(self.settings.telegram_bot_token)
            .concurrent_updates(True)
            .connect_timeout(30.0)
            .read_timeout(60.0)
            .write_timeout(60.0)
            .pool_timeout(30.0)
            .connection_pool_size(32)
            .get_updates_connect_timeout(20.0)
            .get_updates_read_timeout(25.0)
            .get_updates_pool_timeout(20.0)
            .build()
        )
        app.add_handler(CommandHandler(["start", "help"], self.cmd_start))
        app.add_handler(CommandHandler(["excel", "download"], self.cmd_excel))
        app.add_handler(CommandHandler("daily", self.cmd_daily))
        app.add_handler(CommandHandler("daily_all", self.cmd_daily_all))
        app.add_handler(CommandHandler("reload", self.cmd_reload))
        app.add_handler(CommandHandler("chatid", self.cmd_chatid))
        app.add_handler(CommandHandler("status", self.cmd_status))
        app.add_handler(CommandHandler("history", self.cmd_history))
        app.add_handler(CommandHandler("undo", self.cmd_undo))
        app.add_handler(CommandHandler("items", self.cmd_items))
        app.add_handler(CommandHandler("wms_status", self.cmd_wms_status))
        app.add_handler(CommandHandler("wms_sync", self.cmd_wms_sync))
        app.add_handler(CommandHandler("backup", self.cmd_backup))
        app.add_handler(CommandHandler(["in", "stock_in"], self.cmd_stock_in))
        app.add_handler(CommandHandler("cancel", self.cmd_cancel))
        app.add_handler(MessageHandler(filters.Document.ALL | filters.PHOTO, self.handle_document_or_photo))
        app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, self.handle_text_message))
        app.add_handler(CallbackQueryHandler(self.handle_callback))
        app.add_error_handler(self.handle_error)
        return app

    def run(self) -> None:
        logger.info(
            "Starting Warehouse Telegram Bot (Excel=%s, auto_approve=%s, force_out_only=%s)",
            self.settings.excel_file_path,
            self.settings.auto_approve,
            self.settings.force_out_only,
        )
        app = self.build_application()
        app.run_polling(allowed_updates=Update.ALL_TYPES, timeout=15, bootstrap_retries=-1)
