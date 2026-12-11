"""Telegram Bot application connecting Telegram Group/Chat -> Gemini AI Agent -> Excel."""

from __future__ import annotations

import asyncio
import datetime as dt
import html
import logging
import uuid
from dataclasses import dataclass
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

from src.ai_agent import StockAIAgent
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

logger = logging.getLogger(__name__)


def _fmt_qty(val: float) -> str:
    return str(int(val)) if float(val).is_integer() else f"{val:g}"


async def _tg_retry(fn, max_attempts: int = 4):
    """Retry transient Telegram network/timeout/rate-limit errors automatically."""
    last_exc: Exception | None = None
    for attempt in range(1, max_attempts + 1):
        try:
            return await fn()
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


async def _safe_edit_html(
    status_msg: Message,
    text: str,
    reply_markup: InlineKeyboardMarkup | None = None,
    fallback_message: Message | None = None,
) -> None:
    """Edit a Telegram status message with auto-retry on timeouts and reply fallback."""
    try:
        await _tg_retry(
            lambda: status_msg.edit_text(
                text, parse_mode=ParseMode.HTML, reply_markup=reply_markup
            )
        )
    except BadRequest as exc:
        if "message is not modified" in str(exc).lower():
            return
        if fallback_message is not None:
            await _tg_retry(
                lambda: fallback_message.reply_text(
                    text, parse_mode=ParseMode.HTML, reply_markup=reply_markup
                )
            )
        else:
            raise
    except (TimedOut, NetworkError):
        if fallback_message is not None:
            await _tg_retry(
                lambda: fallback_message.reply_text(
                    text, parse_mode=ParseMode.HTML, reply_markup=reply_markup
                )
            )
        else:
            raise


def _format_items_section(doc: ExtractedDocument) -> list[str]:
    matched_items = [it for it in doc.items if it.matched_row is not None]
    unmatched_items = [it for it in doc.items if it.matched_row is None]
    total_ctn = sum(it.quantity_ctn for it in matched_items)

    lines = [
        f"📦 <b>បញ្ជីទំនិញ ({len(matched_items)} មុខ | សរុប {_fmt_qty(total_ctn)})៖</b>"
    ]
    for idx, it in enumerate(matched_items[:25], start=1):
        code_part = f"[{html.escape(it.matched_system_code)}] " if it.matched_system_code else ""
        item_label = html.escape(it.matched_item_name or it.pdf_item_text)
        note_part = f" <i>({html.escape(it.note)})</i>" if it.note else ""
        lines.append(
            f"  {idx}. <code>R{it.matched_row}</code> {code_part}{item_label} → <b>{_fmt_qty(it.quantity_ctn)}</b>{note_part}"
        )
    if len(matched_items) > 25:
        lines.append(f"  ... និង {len(matched_items) - 25} មុខទៀត")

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
) -> str:
    """Build concise Khmer confirmation message after writing an invoice into Excel."""
    header = (
        "✅ <b>បានបញ្ចូលទិន្នន័យចេញ (OUT) ចូល Excel រួចរាល់!</b>"
        if auto_saved
        else "✅ <b>បានបញ្ចូលទិន្នន័យចូល Excel ដោយជោគជ័យ!</b>"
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
            f"🔢 <b>ប្រអប់ Invoice៖</b> #{result.slot_number} (ជួរឈរ <code>{result.in_col_letter}/{result.out_col_letter}</code> | <b>{doc.direction}</b>)",
            f"🏪 <b>ឈ្មោះហាង៖</b> {html.escape(result.shop_name or '—')}",
            f"🚚 <b>DN-ដឹក៖</b> <code>{html.escape(result.dn_number or '—')}</code>",
            f"🧾 <b>INVOICE-CI៖</b> <code>{html.escape(result.invoice_ci_number or '—')}</code>",
            f"📅 <b>ថ្ងៃខែបុង៖</b> {html.escape(doc.date or '—')}",
            "",
        ]
    )
    lines.extend(_format_items_section(doc))
    if doc.warnings:
        lines.append("")
        lines.append("ℹ️ <b>កំណត់សម្គាល់៖</b> " + html.escape("; ".join(doc.warnings[:3])))
    lines.append("")
    lines.append(f"👤 <i>ផ្ញើដោយ៖ {html.escape(user_name)}</i>")
    return "\n".join(lines)


def format_preview_html(
    doc: ExtractedDocument,
    file_name: str,
    dup_excel: list[ExistingSlotInfo],
    dup_history: list[ProcessedRecord],
    reason: str = "",
) -> str:
    """Build a Khmer HTML preview message (used for duplicate alerts, lock retries, or manual mode)."""
    sheet_label = (
        "1-WH-SC (ស្តុកឆៅ)"
        if doc.target_sheet == SHEET_SC
        else "2-WH-SSC (ស្តុកឆ្អិន - មិនទាន់ដឹក)"
    )
    dir_label = "📤 Out (ចេញពីឃ្លាំង)" if doc.direction == "OUT" else "📥 In (ចូលឃ្លាំង)"

    lines: list[str] = [
        f"📄 <b>លទ្ធផលវិភាគឯកសារ៖</b> <code>{html.escape(file_name)}</code>",
        "━━━━━━━━━━━━━━━━━━━━",
    ]
    if reason:
        lines.append(f"⚠️ <b>{html.escape(reason)}</b>")
        lines.append("")

    lines.extend(
        [
            f"📂 <b>Sheet គោលដៅ៖</b> {html.escape(sheet_label)}",
            f"🔀 <b>ប្រភេទចលនា៖</b> {dir_label}",
            f"🏪 <b>ឈ្មោះហាង (Row 7)៖</b> {html.escape(doc.shop_name or '—')}",
            f"🚚 <b>DN-ដឹក (Row 8)៖</b> <code>{html.escape(doc.dn_number or '—')}</code>",
            f"🧾 <b>INVOICE-CI (Row 9)៖</b> <code>{html.escape(doc.invoice_ci_number or '—')}</code>",
            f"📅 <b>ថ្ងៃខែបុង៖</b> {html.escape(doc.date or '—')}",
            "",
        ]
    )
    lines.extend(_format_items_section(doc))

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
                f"  • ឯកសារ PDF ដូចគ្នាធ្លាប់បញ្ចូលក្នុង <b>{h.sheet_name}</b> ប្រអប់ #{h.slot_number} ({h.created_at})"
            )

    if doc.warnings:
        lines.append("")
        lines.append("ℹ️ <b>កំណត់សម្គាល់ AI៖</b>")
        for w in doc.warnings[:5]:
            lines.append(f"  • {html.escape(w)}")

    return "\n".join(lines)


def build_approval_keyboard(
    pending_id: str, doc: ExtractedDocument, force_out_only: bool = True
) -> InlineKeyboardMarkup:
    sc_mark = "⭐ " if doc.target_sheet == SHEET_SC else ""
    ssc_mark = "⭐ " if doc.target_sheet == SHEET_SSC else ""

    rows = [
        [
            InlineKeyboardButton(
                f"{sc_mark}✅ បញ្ចូល 1-WH-SC (ស្តុកឆៅ)",
                callback_data=f"approve:{SHEET_SC}:{pending_id}",
            )
        ],
        [
            InlineKeyboardButton(
                f"{ssc_mark}⏳ បញ្ចូល 2-WH-SSC (មិនទាន់ដឹក)",
                callback_data=f"approve:{SHEET_SSC}:{pending_id}",
            )
        ],
    ]
    if force_out_only:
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


def build_saved_keyboard(record_id: int) -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(
        [
            [
                InlineKeyboardButton(
                    "↩️ លុបបុងនេះវិញ (Undo)",
                    callback_data=f"undo_rec:{record_id}",
                )
            ]
        ]
    )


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
        )
        # Prevent two concurrent PDFs from writing to Excel simultaneously
        self._excel_lock = asyncio.Lock()
        # Allow up to 5 PDFs to be analyzed by Gemini concurrently when multiple files are dropped
        self._ai_semaphore = asyncio.Semaphore(5)
        self._in_flight_ai = 0
        self._write_queue: list[_QueuedWrite] = []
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

    async def cmd_start(self, update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
        if not update.effective_chat or not update.message:
            return
        if not self._is_chat_allowed(update.effective_chat.id):
            await update.message.reply_text("⛔ Group/Chat នេះមិនទាន់មានសិទ្ធិប្រើប្រាស់ Bot ទេ។")
            return

        mode_note = (
            "⚡ <b>របៀបបញ្ចូលស្វ័យប្រវត្តិ (Auto-Save OUT)៖</b> ទម្លាក់ PDF មកភ្លាម Bot អាន និងបញ្ចូលជាទិន្នន័យ<b>ចេញ (OUT)</b> ទៅ Excel ភ្លាមៗ មិនចាំបាច់ចុចយល់ព្រមទេ!"
            if self.settings.auto_approve
            else "🔎 <b>របៀបផ្ទៀងផ្ទាត់មុនបញ្ចូល៖</b> Bot នឹងបង្ហាញតារាងឱ្យចុចយល់ព្រមជាមុនសិន។"
        )
        text = (
            "👋 <b>សួស្តី! ខ្ញុំជា AI Agent សម្រាប់បញ្ចូលទិន្នន័យស្តុក Excel ប្រចាំថ្ងៃ</b>\n\n"
            f"{mode_note}\n\n"
            "📌 <b>របៀបប្រើប្រាស់៖</b>\n"
            "1️⃣ ទម្លាក់ឯកសារ <b>PDF បុងទំនិញ</b> (១ ឬច្រើនសន្លឹកក្នុងពេលតែមួយ) ចូលក្នុង Group នេះ។\n"
            "2️⃣ លំនាំដើមនឹងបញ្ចូលចូល <b>1-WH-SC (ស្តុកឆៅ)</b> ជាទិន្នន័យចេញ (<b>OUT</b>)។\n"
            "   • បើចង់ដាក់ចូល <b>2-WH-SSC (ប៉ុងមិនទាន់ដឹក)</b> គ្រាន់តែសរសេរ Caption ថា <code>ឆ្អិន</code> ឬ <code>មិនទាន់ដឹក</code>។\n"
            "3️⃣ បើច្រឡំបញ្ចូលខុស អាចចុចប៊ូតុង <b>↩️ លុបបុងនេះវិញ (Undo)</b> ឬវាយ /undo។\n\n"
            "🛠 <b>ពាក្យបញ្ជា (Commands)៖</b>\n"
            "• /excel — ទាញយកឯកសារស្តុក Excel ថ្ងៃនេះ និងជ្រើសទាញយកតាមថ្ងៃផ្សេងៗ (ឬ <code>/excel 10-12-2026</code>)\n"
            "• /daily — ទាញយក file <code>Daily_Items_DD-MM-YYYY.xlsx</code> ថ្ងៃនេះ និងជ្រើសមើលថ្ងៃផ្សេងៗ\n"
            "• /daily_all — ទាញយក file Excel រួមគ្រប់ថ្ងៃ (បំបែក Sheet តាមថ្ងៃនីមួយៗ)\n"
            "• /status — មើលចំនួនបុងដែលបានបញ្ចូលថ្ងៃនេះ\n"
            "• /history — មើលប្រវត្តិបុងដែលបានបញ្ចូលថ្មីៗ\n"
            "• /undo — លុបបុងចុងក្រោយដែលទើបបញ្ចូលចេញពី Excel\n"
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
                ok = await asyncio.to_thread(svc.clear_slot, last.sheet_name, last.slot_number)
            except ExcelFileLockedError as exc:
                await update.message.reply_text(f"⚠️ {exc}")
                return
            except Exception as exc:
                await update.message.reply_text(f"❌ មានបញ្ហាពេល Undo៖ {exc}")
                return

        if ok:
            self.store.mark_undone(last.record_id)
            await update.message.reply_text(
                f"↩️ <b>បានលុបទិន្នន័យចុងក្រោយវិញដោយជោគជ័យ!</b>\n"
                f"📂 Sheet: <b>{last.sheet_name}</b> | ប្រអប់ #{last.slot_number} ({last.in_col}/{last.out_col})\n"
                f"🏪 ហាង: {html.escape(last.shop_name or '—')} | DN: <code>{html.escape(last.dn_number or '—')}</code>",
                parse_mode=ParseMode.HTML,
            )
        else:
            await update.message.reply_text("⚠️ រកមិនឃើញប្រអប់ដើម្បីលុបទេ។")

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

    async def handle_document_or_photo(self, update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
        """Download PDF/Photo, analyze with Gemini AI, and auto-write OUT data straight to Excel."""
        message = update.message
        chat = update.effective_chat
        if not message or not chat or not self._is_chat_allowed(chat.id):
            return

        file_obj = None
        original_name = ""

        if message.document:
            mime = (message.document.mime_type or "").lower()
            fname = message.document.file_name or "document.pdf"
            caption_lower = (message.caption or "").strip().lower()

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
            file_obj = await message.document.get_file()
            original_name = fname
        elif message.photo:
            file_obj = await message.photo[-1].get_file()
            original_name = f"photo_{dt.datetime.now().strftime('%Y%m%d_%H%M%S')}.jpg"
        else:
            return

        caption = message.caption or ""
        sender_name = (message.from_user.full_name if message.from_user else "Unknown") or "Unknown"

        status_msg = await _tg_retry(
            lambda: message.reply_text(
                f"⏳ កំពុងអាន និងបញ្ចូលឯកសារ <code>{html.escape(original_name)}</code> ...",
                parse_mode=ParseMode.HTML,
            )
        )

        stamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
        unique_tag = uuid.uuid4().hex[:6]
        safe_name = f"{stamp}_{unique_tag}_{Path(original_name).name}"
        local_path = self.settings.inbox_dir / safe_name

        try:
            await _tg_retry(lambda: file_obj.download_to_drive(custom_path=str(local_path)))
            file_hash = await asyncio.to_thread(compute_file_hash, local_path)

            catalog = await asyncio.to_thread(self.stocks.load_catalog)
            self._in_flight_ai += 1
            try:
                async with self._ai_semaphore:
                    doc = await asyncio.to_thread(
                        self.agent.analyze_document, local_path, catalog, caption
                    )
            finally:
                self._in_flight_ai -= 1

            if self.settings.force_out_only:
                doc.direction = "OUT"
                for it in doc.items:
                    it.direction = "OUT"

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
                            direction="OUT" if self.settings.force_out_only else doc.direction,
                            check_duplicates=True,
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

                saved_html = format_saved_html(
                    doc,
                    original_name,
                    result,
                    sender_name,
                    auto_saved=True,
                    stock_date=report_date if self.settings.daily_stock_files else "",
                )
                await _safe_edit_html(
                    status_msg,
                    saved_html,
                    reply_markup=build_saved_keyboard(record_id),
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
                    ok = await asyncio.to_thread(svc.clear_slot, rec.sheet_name, rec.slot_number)
                except ExcelFileLockedError as exc:
                    await query.message.reply_text(f"⚠️ {exc}")  # type: ignore[union-attr]
                    return
                except Exception as exc:
                    await query.message.reply_text(f"❌ មានបញ្ហាពេល Undo៖ {exc}")  # type: ignore[union-attr]
                    return

                if ok:
                    self.store.mark_undone(rec.record_id)
                    await query.edit_message_text(
                        f"↩️ <b>បានលុបបុងនេះចេញពី Excel វិញហើយ!</b>\n"
                        f"📂 Sheet: <b>{rec.sheet_name}</b> | ប្រអប់ #{rec.slot_number} ({rec.in_col}/{rec.out_col})\n"
                        f"🏪 ហាង: {html.escape(rec.shop_name or '—')} | DN: <code>{html.escape(rec.dn_number or '—')}</code>",
                        parse_mode=ParseMode.HTML,
                    )
            return

        if action == "cancel" and len(parts) == 2:
            pending_id = parts[1]
            self.store.delete_pending(pending_id)
            await query.edit_message_text("❌ បានបោះបង់ការបញ្ចូលឯកសារនេះហើយ។")
            return

        if action == "toggle_dir" and len(parts) == 2:
            pending_id = parts[1]
            rec = self.store.get_pending(pending_id)
            if not rec:
                await query.edit_message_text("⚠️ ទិន្នន័យរង់ចាំនេះផុតកំណត់ ឬត្រូវបានដំណើរការរួចហើយ។")
                return
            doc = rec.document
            new_dir = "IN" if doc.direction == "OUT" else "OUT"
            doc.direction = new_dir
            for it in doc.items:
                it.direction = new_dir
            self.store.update_pending_document(pending_id, doc)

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
            preview = format_preview_html(doc, rec.file_name, dup_excel, dup_history)
            keyboard = build_approval_keyboard(
                pending_id, doc, force_out_only=self.settings.force_out_only
            )
            await query.edit_message_text(preview, parse_mode=ParseMode.HTML, reply_markup=keyboard)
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
            if self.settings.force_out_only:
                doc.direction = "OUT"
                for it in doc.items:
                    it.direction = "OUT"

            report_date = today_report_date()
            async with self._excel_lock:
                try:
                    svc = await asyncio.to_thread(self.stocks.get_service, report_date, True)
                    result = await asyncio.to_thread(
                        svc.write_document,
                        doc,
                        target_sheet,
                        "OUT" if self.settings.force_out_only else doc.direction,
                        True,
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

            saved_html = format_saved_html(
                doc,
                rec.file_name,
                result,
                user_name,
                auto_saved=False,
                stock_date=report_date if self.settings.daily_stock_files else "",
            )
            await query.edit_message_text(
                saved_html,
                parse_mode=ParseMode.HTML,
                reply_markup=build_saved_keyboard(record_id),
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
        app.add_handler(MessageHandler(filters.Document.ALL | filters.PHOTO, self.handle_document_or_photo))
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
