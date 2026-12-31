"""HTTP Integration client pushing Automation Data Daily invoices directly to WMS."""

from __future__ import annotations

import datetime as dt
import json
import logging
import time
import urllib.error
import urllib.request
from dataclasses import dataclass, field
from typing import Any, Optional

from src.models import CatalogItem, ExtractedDocument, WriteResult

logger = logging.getLogger(__name__)


def make_invoice_ref(
    record_id: int,
    file_hash: str = "",
    direction: str = "OUT",
) -> str:
    fh = (file_hash or "").strip()
    if fh:
        dir_tag = (direction or "OUT").strip().lower()
        return f"bot_{fh[:20]}_{dir_tag}"
    return f"botrec_{record_id}"


def _report_date_to_iso(report_date: str) -> str:
    raw = (report_date or "").strip()
    for fmt in ("%d-%m-%Y", "%Y-%m-%d", "%d/%m/%Y"):
        try:
            return dt.datetime.strptime(raw, fmt).strftime("%Y-%m-%d")
        except ValueError:
            continue
    return dt.date.today().strftime("%Y-%m-%d")


@dataclass
class WMSSyncResult:
    ok: bool
    skipped: bool = False
    already_synced: bool = False
    warehouse: str = "big_a"
    warehouse_name: str = "Big Warehouse A"
    synced_count: int = 0
    skipped_items: list[str] = field(default_factory=list)
    updated_items: list[dict[str, Any]] = field(default_factory=list)
    reason: str = ""
    error: str = ""


@dataclass
class WMSUndoResult:
    ok: bool
    warehouse: str = "big_a"
    deleted_count: int = 0
    error: str = ""


class WMSClient:
    """Zero-dependency HTTP bridge client for WarehouseManagerSystem(WMS)."""

    def __init__(
        self,
        base_url: str,
        api_key: str,
        default_warehouse: str = "big_a",
        enabled: bool = True,
        timeout: float = 45.0,
    ) -> None:
        self.base_url = (base_url or "").strip().rstrip("/")
        self.api_key = (api_key or "").strip()
        self.default_warehouse = (default_warehouse or "big_a").strip().lower() or "big_a"
        self.enabled = bool(enabled and self.base_url)
        self.timeout = float(timeout)

    def _request_json(
        self,
        method: str,
        path: str,
        payload: Optional[dict[str, Any]] = None,
        retries: int = 2,
    ) -> dict[str, Any]:
        url = f"{self.base_url}{path}"
        headers = {
            "Accept": "application/json",
            "X-WMS-API-Key": self.api_key,
        }
        data_bytes: Optional[bytes] = None
        if payload is not None:
            headers["Content-Type"] = "application/json; charset=utf-8"
            data_bytes = json.dumps(payload, ensure_ascii=False).encode("utf-8")

        last_exc: Optional[Exception] = None
        for attempt in range(1, max(1, retries) + 1):
            req = urllib.request.Request(url, data=data_bytes, headers=headers, method=method.upper())
            try:
                with urllib.request.urlopen(req, timeout=self.timeout) as resp:
                    raw = resp.read().decode("utf-8")
                    return json.loads(raw) if raw else {}
            except urllib.error.HTTPError as exc:
                # Retry Render Free Plan cold-start 502/503/504 once
                if exc.code in (502, 503, 504) and attempt < retries:
                    last_exc = exc
                    logger.warning("WMS HTTP %s (cold start?), retrying in 4s...", exc.code)
                    time.sleep(4.0)
                    continue
                raise
            except (TimeoutError, urllib.error.URLError) as exc:
                last_exc = exc
                msg = str(exc)
                # Do not retry local connection refused (127.0.0.1)
                if "111" in msg or "10061" in msg or "Connection refused" in msg:
                    raise
                if attempt < retries:
                    logger.warning("WMS transient network error (%s), retrying in 4s...", msg[:100])
                    time.sleep(4.0)
                    continue
                raise
        if last_exc:
            raise last_exc
        return {}

    def health_check(self) -> tuple[bool, dict[str, Any] | str]:
        if not self.enabled:
            return False, "WMS sync is disabled (WMS_SYNC_ENABLED=false or missing WMS_API_URL)"
        try:
            data = self._request_json("GET", "/api/integration/health")
            return bool(data.get("ok")), data
        except urllib.error.HTTPError as exc:
            detail = exc.read().decode("utf-8", errors="ignore")[:200]
            return False, f"HTTP {exc.code}: {detail}"
        except Exception as exc:
            return False, str(exc)

    def sync_invoice(
        self,
        record_id: int,
        report_date: str,
        file_name: str,
        doc: ExtractedDocument,
        write_result: WriteResult,
        catalog_by_row: dict[int, CatalogItem],
        sender_name: str,
        warehouse: Optional[str] = None,
        replace_existing: bool = False,
        file_hash: str = "",
    ) -> WMSSyncResult:
        wh = (warehouse or self.default_warehouse or "big_a").strip().lower()

        if not self.enabled:
            return WMSSyncResult(
                ok=False,
                skipped=True,
                warehouse=wh,
                reason="WMS auto-sync ត្រូវបានបិទក្នុង .env",
            )

        # Only 1-WH-SC (ស្តុកឆៅ) updates physical WMS stock; 2-WH-SSC is pending delivery only
        if write_result.sheet_name != "1-WH-SC":
            return WMSSyncResult(
                ok=True,
                skipped=True,
                warehouse=wh,
                reason="2-WH-SSC (ប៉ុងមិនទាន់ដឹក) សរសេរតែចូល Excel មិនកាត់ស្តុក WMS ទេ",
            )

        items_payload: list[dict[str, Any]] = []
        for line in doc.items:
            if line.matched_row is None or line.quantity_ctn <= 0:
                continue
            cat = catalog_by_row.get(line.matched_row)
            sku = (cat.system_code if cat else line.matched_system_code) or ""
            item_name = (cat.item_name if cat else line.matched_item_name) or line.pdf_item_text
            direction = (line.direction or doc.direction or "OUT").upper()
            items_payload.append(
                {
                    "sku": sku,
                    "item_name": item_name,
                    "direction": direction,
                    "quantity": float(line.quantity_ctn),
                    "note": line.note or "",
                }
            )

        return self.sync_lines(
            record_id=record_id,
            report_date=report_date,
            sheet_name=write_result.sheet_name,
            shop_name=write_result.shop_name,
            dn_number=write_result.dn_number,
            invoice_ci_number=write_result.invoice_ci_number,
            file_name=file_name,
            sender_name=sender_name,
            items_payload=items_payload,
            warehouse=wh,
            replace_existing=replace_existing,
            file_hash=file_hash,
            direction=doc.direction,
        )

    def sync_lines(
        self,
        record_id: int,
        report_date: str,
        sheet_name: str,
        shop_name: str,
        dn_number: str,
        invoice_ci_number: str,
        file_name: str,
        sender_name: str,
        items_payload: list[dict[str, Any]],
        warehouse: Optional[str] = None,
        replace_existing: bool = False,
        file_hash: str = "",
        direction: str = "OUT",
    ) -> WMSSyncResult:
        wh = (warehouse or self.default_warehouse or "big_a").strip().lower()

        if not self.enabled:
            return WMSSyncResult(
                ok=False,
                skipped=True,
                warehouse=wh,
                reason="WMS auto-sync ត្រូវបានបិទក្នុង .env",
            )

        if sheet_name != "1-WH-SC":
            return WMSSyncResult(
                ok=True,
                skipped=True,
                warehouse=wh,
                reason="2-WH-SSC (ប៉ុងមិនទាន់ដឹក) សរសេរតែចូល Excel មិនកាត់ស្តុក WMS ទេ",
            )

        payload = {
            "invoice_ref": make_invoice_ref(record_id, file_hash=file_hash, direction=direction),
            "warehouse": wh,
            "sheet_name": sheet_name,
            "movement_date": _report_date_to_iso(report_date),
            "shop_name": shop_name or "",
            "dn_number": dn_number or "",
            "invoice_ci_number": invoice_ci_number or "",
            "file_name": file_name or "",
            "sender_name": sender_name or "",
            "replace_existing": bool(replace_existing),
            "items": items_payload,
        }

        try:
            data = self._request_json("POST", "/api/integration/invoice-movements", payload)
            return WMSSyncResult(
                ok=bool(data.get("ok")),
                skipped=bool(data.get("skipped")),
                already_synced=bool(data.get("already_synced")),
                warehouse=str(data.get("warehouse") or wh),
                warehouse_name=str(data.get("warehouse_name") or wh),
                synced_count=int(data.get("synced_count") or 0),
                skipped_items=list(data.get("skipped_items") or []),
                updated_items=list(data.get("updated_items") or []),
                reason=str(data.get("reason") or ""),
            )
        except urllib.error.HTTPError as exc:
            detail = exc.read().decode("utf-8", errors="ignore")[:220]
            logger.error("WMS sync HTTP error (%s): %s", exc.code, detail)
            return WMSSyncResult(ok=False, warehouse=wh, error=f"HTTP {exc.code}: {detail}")
        except Exception as exc:
            logger.warning("WMS sync failed (server offline or unreachable): %s", exc)
            return WMSSyncResult(ok=False, warehouse=wh, error=str(exc))

    def undo_invoice(
        self,
        record_id: int,
        warehouse: Optional[str] = None,
        file_hash: str = "",
        direction: str = "OUT",
    ) -> WMSUndoResult:
        wh = (warehouse or self.default_warehouse or "big_a").strip().lower()
        if not self.enabled:
            return WMSUndoResult(ok=False, warehouse=wh, error="WMS sync disabled")

        payload = {
            "invoice_ref": make_invoice_ref(record_id, file_hash=file_hash, direction=direction),
            "warehouse": wh,
        }
        try:
            data = self._request_json("POST", "/api/integration/invoice-undo", payload)
            return WMSUndoResult(
                ok=bool(data.get("ok")),
                warehouse=str(data.get("warehouse") or wh),
                deleted_count=int(data.get("deleted_count") or 0),
            )
        except urllib.error.HTTPError as exc:
            detail = exc.read().decode("utf-8", errors="ignore")[:220]
            logger.error("WMS undo HTTP error (%s): %s", exc.code, detail)
            return WMSUndoResult(ok=False, warehouse=wh, error=f"HTTP {exc.code}: {detail}")
        except Exception as exc:
            logger.warning("WMS undo failed: %s", exc)
            return WMSUndoResult(ok=False, warehouse=wh, error=str(exc))
