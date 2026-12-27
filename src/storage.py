"""SQLite persistence for pending approvals and processed Excel entries."""

from __future__ import annotations

import datetime as dt
import hashlib
import sqlite3
import uuid
from dataclasses import dataclass
from pathlib import Path
from typing import Optional

from src.models import CatalogItem, ExtractedDocument, SheetTarget, WriteResult


def compute_file_hash(file_path: Path) -> str:
    h = hashlib.sha256()
    with open(file_path, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


@dataclass(frozen=True)
class PendingRecord:
    pending_id: str
    chat_id: int
    file_name: str
    file_hash: str
    document: ExtractedDocument
    created_at: str
    wms_warehouse: str = "big_a"
    page_count: int = 1
    target_slot_number: Optional[int] = None


@dataclass(frozen=True)
class ProcessedRecord:
    record_id: int
    file_hash: str
    file_name: str
    sheet_name: SheetTarget
    slot_number: int
    in_col: str
    out_col: str
    shop_name: str
    dn_number: str
    invoice_ci_number: str
    direction: str
    written_rows: int
    user_name: str
    status: str
    created_at: str
    wms_warehouse: str = "big_a"
    wms_sync_status: str = ""
    wms_sync_detail: str = ""
    is_slot_append: bool = False


@dataclass(frozen=True)
class DailyItemRecord:
    entry_id: int
    processed_id: int
    report_date: str  # DD-MM-YYYY
    file_name: str
    shop_name: str
    dn_number: str
    invoice_ci_number: str
    category: str
    system_code: str
    item_name: str
    matched_row: Optional[int]
    quantity: float
    unit: str
    created_at: str
    direction: str = "OUT"


@dataclass(frozen=True)
class DailyItemTotal:
    category: str
    system_code: str
    item_name: str
    matched_row: Optional[int]
    total_qty: float
    unit: str
    invoice_count: int
    out_qty: float = 0.0
    in_qty: float = 0.0
    net_qty: float = 0.0


class HistoryStore:
    """Stores pending Telegram confirmations and written Excel audit trail."""

    def __init__(self, db_path: Path) -> None:
        self.db_path = Path(db_path)
        self.db_path.parent.mkdir(parents=True, exist_ok=True)
        self._init_db()

    def _connect(self) -> sqlite3.Connection:
        conn = sqlite3.connect(self.db_path)
        conn.row_factory = sqlite3.Row
        return conn

    def _init_db(self) -> None:
        with self._connect() as conn:
            conn.executescript(
                """
                CREATE TABLE IF NOT EXISTS pending_entries (
                    pending_id TEXT PRIMARY KEY,
                    chat_id INTEGER NOT NULL,
                    file_name TEXT NOT NULL,
                    file_hash TEXT NOT NULL,
                    extracted_json TEXT NOT NULL,
                    created_at TEXT NOT NULL
                );

                CREATE TABLE IF NOT EXISTS processed_entries (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    file_hash TEXT NOT NULL,
                    file_name TEXT NOT NULL,
                    sheet_name TEXT NOT NULL,
                    slot_number INTEGER NOT NULL,
                    in_col TEXT NOT NULL,
                    out_col TEXT NOT NULL,
                    shop_name TEXT NOT NULL,
                    dn_number TEXT NOT NULL,
                    invoice_ci_number TEXT NOT NULL,
                    direction TEXT NOT NULL,
                    written_rows INTEGER NOT NULL,
                    user_name TEXT NOT NULL,
                    status TEXT NOT NULL DEFAULT 'ACTIVE',
                    created_at TEXT NOT NULL
                );

                CREATE INDEX IF NOT EXISTS idx_processed_hash ON processed_entries(file_hash);

                CREATE TABLE IF NOT EXISTS daily_item_entries (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    processed_id INTEGER NOT NULL,
                    report_date TEXT NOT NULL,
                    file_name TEXT NOT NULL,
                    shop_name TEXT NOT NULL,
                    dn_number TEXT NOT NULL,
                    invoice_ci_number TEXT NOT NULL,
                    category TEXT NOT NULL,
                    system_code TEXT NOT NULL,
                    item_name TEXT NOT NULL,
                    matched_row INTEGER,
                    quantity REAL NOT NULL,
                    unit TEXT NOT NULL,
                    status TEXT NOT NULL DEFAULT 'ACTIVE',
                    created_at TEXT NOT NULL
                );

                CREATE INDEX IF NOT EXISTS idx_daily_items_date ON daily_item_entries(report_date, status);
                CREATE INDEX IF NOT EXISTS idx_daily_items_proc ON daily_item_entries(processed_id);
                """
            )
            # Safe schema migration for pending_entries metadata
            pcols = {r["name"] for r in conn.execute("PRAGMA table_info(pending_entries)").fetchall()}
            if "wms_warehouse" not in pcols:
                conn.execute("ALTER TABLE pending_entries ADD COLUMN wms_warehouse TEXT NOT NULL DEFAULT 'big_a'")
            if "page_count" not in pcols:
                conn.execute("ALTER TABLE pending_entries ADD COLUMN page_count INTEGER NOT NULL DEFAULT 1")
            if "target_slot_number" not in pcols:
                conn.execute("ALTER TABLE pending_entries ADD COLUMN target_slot_number INTEGER DEFAULT NULL")

            # Safe schema migration for WMS sync tracking columns
            cols = {r["name"] for r in conn.execute("PRAGMA table_info(processed_entries)").fetchall()}
            if "wms_warehouse" not in cols:
                conn.execute("ALTER TABLE processed_entries ADD COLUMN wms_warehouse TEXT NOT NULL DEFAULT 'big_a'")
            if "wms_sync_status" not in cols:
                conn.execute("ALTER TABLE processed_entries ADD COLUMN wms_sync_status TEXT NOT NULL DEFAULT ''")
            if "wms_sync_detail" not in cols:
                conn.execute("ALTER TABLE processed_entries ADD COLUMN wms_sync_detail TEXT NOT NULL DEFAULT ''")
            if "is_slot_append" not in cols:
                conn.execute("ALTER TABLE processed_entries ADD COLUMN is_slot_append INTEGER NOT NULL DEFAULT 0")

            # Safe schema migration for per-line direction in daily_item_entries
            dcols = {r["name"] for r in conn.execute("PRAGMA table_info(daily_item_entries)").fetchall()}
            if "direction" not in dcols:
                conn.execute("ALTER TABLE daily_item_entries ADD COLUMN direction TEXT NOT NULL DEFAULT 'OUT'")

    def save_pending(
        self,
        chat_id: int,
        file_name: str,
        file_hash: str,
        doc: ExtractedDocument,
        wms_warehouse: str = "big_a",
        page_count: int = 1,
        target_slot_number: Optional[int] = None,
    ) -> str:
        pending_id = uuid.uuid4().hex[:10]
        now = dt.datetime.now().isoformat(timespec="seconds")
        with self._connect() as conn:
            conn.execute(
                """
                INSERT INTO pending_entries (
                    pending_id, chat_id, file_name, file_hash, extracted_json, created_at,
                    wms_warehouse, page_count, target_slot_number
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    pending_id,
                    chat_id,
                    file_name,
                    file_hash,
                    doc.model_dump_json(),
                    now,
                    wms_warehouse or "big_a",
                    max(1, int(page_count or 1)),
                    target_slot_number,
                ),
            )
        return pending_id

    def get_pending(self, pending_id: str) -> Optional[PendingRecord]:
        with self._connect() as conn:
            row = conn.execute(
                "SELECT * FROM pending_entries WHERE pending_id = ?", (pending_id,)
            ).fetchone()
        if row is None:
            return None
        keys = row.keys()
        return PendingRecord(
            pending_id=row["pending_id"],
            chat_id=row["chat_id"],
            file_name=row["file_name"],
            file_hash=row["file_hash"],
            document=ExtractedDocument.model_validate_json(row["extracted_json"]),
            created_at=row["created_at"],
            wms_warehouse=row["wms_warehouse"] if "wms_warehouse" in keys else "big_a",
            page_count=int(row["page_count"]) if "page_count" in keys and row["page_count"] else 1,
            target_slot_number=row["target_slot_number"] if "target_slot_number" in keys else None,
        )

    def update_pending_document(
        self,
        pending_id: str,
        doc: ExtractedDocument,
        wms_warehouse: Optional[str] = None,
    ) -> None:
        with self._connect() as conn:
            if wms_warehouse is not None:
                conn.execute(
                    "UPDATE pending_entries SET extracted_json = ?, wms_warehouse = ? WHERE pending_id = ?",
                    (doc.model_dump_json(), wms_warehouse, pending_id),
                )
            else:
                conn.execute(
                    "UPDATE pending_entries SET extracted_json = ? WHERE pending_id = ?",
                    (doc.model_dump_json(), pending_id),
                )

    def delete_pending(self, pending_id: str) -> None:
        with self._connect() as conn:
            conn.execute("DELETE FROM pending_entries WHERE pending_id = ?", (pending_id,))

    def record_processed(
        self,
        file_hash: str,
        file_name: str,
        write_result: WriteResult,
        direction: str,
        user_name: str,
        wms_warehouse: str = "big_a",
        wms_sync_status: str = "PENDING",
        is_slot_append: bool = False,
    ) -> int:
        now = dt.datetime.now().isoformat(timespec="seconds")
        with self._connect() as conn:
            cur = conn.execute(
                """
                INSERT INTO processed_entries (
                    file_hash, file_name, sheet_name, slot_number, in_col, out_col,
                    shop_name, dn_number, invoice_ci_number, direction, written_rows,
                    user_name, status, created_at, wms_warehouse, wms_sync_status, wms_sync_detail, is_slot_append
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'ACTIVE', ?, ?, ?, '', ?)
                """,
                (
                    file_hash,
                    file_name,
                    write_result.sheet_name,
                    write_result.slot_number,
                    write_result.in_col_letter,
                    write_result.out_col_letter,
                    write_result.shop_name,
                    write_result.dn_number,
                    write_result.invoice_ci_number,
                    direction,
                    write_result.written_rows,
                    user_name,
                    now,
                    wms_warehouse or "big_a",
                    wms_sync_status or "PENDING",
                    1 if is_slot_append else 0,
                ),
            )
            return int(cur.lastrowid)

    def update_wms_sync_status(
        self,
        record_id: int,
        sync_status: str,
        detail: str = "",
        warehouse: Optional[str] = None,
    ) -> None:
        with self._connect() as conn:
            if warehouse is not None:
                conn.execute(
                    """
                    UPDATE processed_entries
                    SET wms_sync_status = ?, wms_sync_detail = ?, wms_warehouse = ?
                    WHERE id = ?
                    """,
                    (sync_status, detail, warehouse, record_id),
                )
            else:
                conn.execute(
                    """
                    UPDATE processed_entries
                    SET wms_sync_status = ?, wms_sync_detail = ?
                    WHERE id = ?
                    """,
                    (sync_status, detail, record_id),
                )

    def get_unsynced_wms_records(self, limit: int = 50) -> list[ProcessedRecord]:
        with self._connect() as conn:
            rows = conn.execute(
                """
                SELECT * FROM processed_entries
                WHERE status = 'ACTIVE'
                  AND sheet_name = '1-WH-SC'
                  AND wms_sync_status IN ('', 'PENDING', 'FAILED')
                ORDER BY id ASC
                LIMIT ?
                """,
                (limit,),
            ).fetchall()
        return [self._row_to_processed(r) for r in rows]

    def get_daily_items_for_processed(self, processed_id: int) -> list[DailyItemRecord]:
        with self._connect() as conn:
            rows = conn.execute(
                """
                SELECT * FROM daily_item_entries
                WHERE processed_id = ? AND status = 'ACTIVE'
                ORDER BY id ASC
                """,
                (processed_id,),
            ).fetchall()
        return [
            DailyItemRecord(
                entry_id=r["id"],
                processed_id=r["processed_id"],
                report_date=r["report_date"],
                file_name=r["file_name"],
                shop_name=r["shop_name"],
                dn_number=r["dn_number"],
                invoice_ci_number=r["invoice_ci_number"],
                category=r["category"],
                system_code=r["system_code"],
                item_name=r["item_name"],
                matched_row=r["matched_row"],
                quantity=float(r["quantity"]),
                unit=r["unit"],
                created_at=r["created_at"],
                direction=r["direction"] if "direction" in r.keys() and r["direction"] else "OUT",
            )
            for r in rows
        ]

    def find_by_file_hash(self, file_hash: str) -> list[ProcessedRecord]:
        with self._connect() as conn:
            rows = conn.execute(
                """
                SELECT * FROM processed_entries
                WHERE file_hash = ? AND status = 'ACTIVE'
                ORDER BY id DESC
                """,
                (file_hash,),
            ).fetchall()
        return [self._row_to_processed(r) for r in rows]

    def get_recent_processed(self, limit: int = 10) -> list[ProcessedRecord]:
        with self._connect() as conn:
            rows = conn.execute(
                """
                SELECT * FROM processed_entries
                WHERE status = 'ACTIVE'
                ORDER BY id DESC
                LIMIT ?
                """,
                (limit,),
            ).fetchall()
        return [self._row_to_processed(r) for r in rows]

    def get_last_active(self) -> Optional[ProcessedRecord]:
        items = self.get_recent_processed(limit=1)
        return items[0] if items else None

    def get_processed_by_id(self, record_id: int) -> Optional[ProcessedRecord]:
        with self._connect() as conn:
            row = conn.execute(
                "SELECT * FROM processed_entries WHERE id = ?",
                (record_id,),
            ).fetchone()
        return self._row_to_processed(row) if row is not None else None

    def mark_undone(self, record_id: int) -> None:
        with self._connect() as conn:
            conn.execute(
                "UPDATE processed_entries SET status = 'UNDONE' WHERE id = ?",
                (record_id,),
            )
            conn.execute(
                "UPDATE daily_item_entries SET status = 'UNDONE' WHERE processed_id = ?",
                (record_id,),
            )

    def record_daily_items(
        self,
        processed_id: int,
        report_date: str,
        file_name: str,
        doc: ExtractedDocument,
        catalog_by_row: dict[int, CatalogItem],
    ) -> int:
        """Persist every line item of an invoice for the daily item summary report."""
        now = dt.datetime.now().isoformat(timespec="seconds")
        rows_to_insert = []
        for line in doc.items:
            if line.quantity_ctn <= 0 and line.quantity_raw <= 0:
                continue
            cat_item = catalog_by_row.get(line.matched_row) if line.matched_row else None
            category = cat_item.category if cat_item else "ផ្សេងៗ (Unmatched)"
            sys_code = (cat_item.system_code if cat_item else line.matched_system_code) or ""
            item_name = (cat_item.item_name if cat_item else line.matched_item_name) or line.pdf_item_text

            if cat_item is not None:
                qty = float(line.quantity_ctn)
                if cat_item.pcs_per_ctn is not None and cat_item.pcs_per_ctn > 1:
                    unit = "Ctn"
                elif cat_item.category.strip().lower() == "ponyra":
                    # Ponyra is always normalized to individual Pcs (ដុំ):
                    # 1 ថង់តូច = 10 Pcs, 1 ថង់ធំ = 60 Pcs
                    unit = "Pcs"
                else:
                    unit = (line.unit_raw or "Pcs").strip() or "Pcs"
            else:
                qty = float(line.quantity_raw if line.quantity_raw > 0 else line.quantity_ctn)
                unit = (line.unit_raw or "Pcs").strip() or "Pcs"

            effective_dir = (line.direction or doc.direction or "OUT").upper()
            if effective_dir not in ("IN", "OUT"):
                effective_dir = "OUT"

            rows_to_insert.append(
                (
                    processed_id,
                    report_date,
                    file_name,
                    doc.shop_name.strip(),
                    doc.dn_number.strip(),
                    doc.invoice_ci_number.strip(),
                    category,
                    sys_code,
                    item_name.strip(),
                    line.matched_row,
                    qty,
                    unit,
                    effective_dir,
                    now,
                )
            )

        if not rows_to_insert:
            return 0

        with self._connect() as conn:
            conn.executemany(
                """
                INSERT INTO daily_item_entries (
                    processed_id, report_date, file_name, shop_name, dn_number,
                    invoice_ci_number, category, system_code, item_name,
                    matched_row, quantity, unit, direction, status, created_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'ACTIVE', ?)
                """,
                rows_to_insert,
            )
        return len(rows_to_insert)

    def get_report_date_for_record(self, processed_id: int) -> Optional[str]:
        with self._connect() as conn:
            row = conn.execute(
                "SELECT report_date FROM daily_item_entries WHERE processed_id = ? LIMIT 1",
                (processed_id,),
            ).fetchone()
        return str(row["report_date"]) if row else None

    def get_daily_items_for_date(self, report_date: str) -> list[DailyItemRecord]:
        with self._connect() as conn:
            rows = conn.execute(
                """
                SELECT * FROM daily_item_entries
                WHERE report_date = ? AND status = 'ACTIVE'
                ORDER BY id ASC
                """,
                (report_date,),
            ).fetchall()
        return [
            DailyItemRecord(
                entry_id=r["id"],
                processed_id=r["processed_id"],
                report_date=r["report_date"],
                file_name=r["file_name"],
                shop_name=r["shop_name"],
                dn_number=r["dn_number"],
                invoice_ci_number=r["invoice_ci_number"],
                category=r["category"],
                system_code=r["system_code"],
                item_name=r["item_name"],
                matched_row=r["matched_row"],
                quantity=float(r["quantity"]),
                unit=r["unit"],
                created_at=r["created_at"],
                direction=r["direction"] if "direction" in r.keys() and r["direction"] else "OUT",
            )
            for r in rows
        ]

    def get_daily_totals_for_date(self, report_date: str) -> tuple[list[DailyItemTotal], int]:
        """Return (aggregated item totals sorted by Excel catalog order, distinct invoice count)."""
        with self._connect() as conn:
            inv_row = conn.execute(
                """
                SELECT COUNT(DISTINCT processed_id) AS inv_count
                FROM daily_item_entries
                WHERE report_date = ? AND status = 'ACTIVE'
                """,
                (report_date,),
            ).fetchone()
            inv_count = int(inv_row["inv_count"]) if inv_row else 0

            rows = conn.execute(
                """
                SELECT
                    category,
                    system_code,
                    item_name,
                    matched_row,
                    SUM(CASE WHEN COALESCE(direction, 'OUT') = 'OUT' THEN quantity ELSE 0 END) AS out_qty,
                    SUM(CASE WHEN COALESCE(direction, 'OUT') = 'IN' THEN quantity ELSE 0 END) AS in_qty,
                    SUM(quantity) AS total_qty,
                    MAX(unit) AS unit,
                    COUNT(DISTINCT processed_id) AS invoice_count
                FROM daily_item_entries
                WHERE report_date = ? AND status = 'ACTIVE'
                GROUP BY matched_row, item_name, system_code, category
                ORDER BY
                    CASE WHEN matched_row IS NULL THEN 999999 ELSE matched_row END ASC,
                    item_name ASC
                """,
                (report_date,),
            ).fetchall()

        totals = []
        for r in rows:
            out_v = round(float(r["out_qty"] or 0.0), 4)
            in_v = round(float(r["in_qty"] or 0.0), 4)
            net_v = round(in_v - out_v, 4)
            totals.append(
                DailyItemTotal(
                    category=r["category"],
                    system_code=r["system_code"],
                    item_name=r["item_name"],
                    matched_row=r["matched_row"],
                    total_qty=out_v if out_v > 0 else in_v,
                    unit=r["unit"],
                    invoice_count=int(r["invoice_count"]),
                    out_qty=out_v,
                    in_qty=in_v,
                    net_qty=net_v,
                )
            )
        return totals, inv_count

    def list_report_dates(self, limit: int = 30) -> list[tuple[str, int, int]]:
        """Return list of (report_date 'DD-MM-YYYY', invoice_count, distinct_item_count), newest first."""
        with self._connect() as conn:
            rows = conn.execute(
                """
                SELECT
                    report_date,
                    COUNT(DISTINCT processed_id) AS inv_count,
                    COUNT(DISTINCT item_name) AS item_count,
                    MAX(id) AS latest_id
                FROM daily_item_entries
                WHERE status = 'ACTIVE'
                GROUP BY report_date
                ORDER BY
                    substr(report_date, 7, 4) DESC,
                    substr(report_date, 4, 2) DESC,
                    substr(report_date, 1, 2) DESC,
                    latest_id DESC
                LIMIT ?
                """,
                (limit,),
            ).fetchall()
        return [(str(r["report_date"]), int(r["inv_count"]), int(r["item_count"])) for r in rows]

    @staticmethod
    def _row_to_processed(row: sqlite3.Row) -> ProcessedRecord:
        keys = row.keys()
        return ProcessedRecord(
            record_id=row["id"],
            file_hash=row["file_hash"],
            file_name=row["file_name"],
            sheet_name=row["sheet_name"],
            slot_number=row["slot_number"],
            in_col=row["in_col"],
            out_col=row["out_col"],
            shop_name=row["shop_name"],
            dn_number=row["dn_number"],
            invoice_ci_number=row["invoice_ci_number"],
            direction=row["direction"],
            written_rows=row["written_rows"],
            user_name=row["user_name"],
            status=row["status"],
            created_at=row["created_at"],
            wms_warehouse=row["wms_warehouse"] if "wms_warehouse" in keys else "big_a",
            wms_sync_status=row["wms_sync_status"] if "wms_sync_status" in keys else "",
            wms_sync_detail=row["wms_sync_detail"] if "wms_sync_detail" in keys else "",
            is_slot_append=bool(row["is_slot_append"]) if "is_slot_append" in keys else False,
        )
