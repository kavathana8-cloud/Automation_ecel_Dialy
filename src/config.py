"""Application configuration loaded from environment variables / .env."""

from __future__ import annotations

import os
import shutil
from dataclasses import dataclass, field
from pathlib import Path
from dotenv import load_dotenv

PROJECT_ROOT = Path(__file__).resolve().parent.parent


def _parse_chat_ids(raw: str | None) -> set[int]:
    if not raw:
        return set()
    result: set[int] = set()
    for part in raw.split(","):
        part = part.strip()
        if not part:
            continue
        try:
            result.add(int(part))
        except ValueError:
            pass
    return result


@dataclass(frozen=True)
class Settings:
    telegram_bot_token: str = ""
    gemini_api_key: str = ""
    gemini_model: str = "gemini-3.5-flash-lite"
    gemini_photo_model: str = "gemini-3.5-flash"
    gemini_fallback_models: tuple[str, ...] = ("gemini-3.5-flash", "gemini-3.1-flash-lite")
    excel_file_path: Path = field(default_factory=lambda: PROJECT_ROOT / "ទិន្ន័យស្តុក_ឆៅ+ឆ្អិន_ឃ្លាំង_A_.xlsx")
    template_excel_path: Path = field(default_factory=lambda: PROJECT_ROOT / "ទិន្ន័យស្តុក_ឆៅ+ឆ្អិន_ឃ្លាំង_A_.xlsx")
    daily_stocks_dir: Path = field(default_factory=lambda: PROJECT_ROOT / "daily_stocks")
    daily_stock_files: bool = True
    backup_dir: Path = field(default_factory=lambda: PROJECT_ROOT / "backups")
    daily_reports_dir: Path = field(default_factory=lambda: PROJECT_ROOT / "daily_reports")
    inbox_dir: Path = field(default_factory=lambda: PROJECT_ROOT / "inbox_pdfs")
    db_path: Path = field(default_factory=lambda: PROJECT_ROOT / "data" / "bot_history.db")
    allowed_chat_ids: set[int] = field(default_factory=set)
    default_target_sheet: str = "1-WH-SC"
    auto_approve: bool = True
    force_out_only: bool = False
    port: int = 0
    wms_sync_enabled: bool = True
    wms_api_url: str = "http://127.0.0.1:8000"
    wms_api_key: str = "wms-auto-daily-bridge-2026"
    wms_default_warehouse: str = "big_a"

    @classmethod
    def load(cls, env_path: Path | None = None) -> "Settings":
        load_dotenv(env_path or (PROJECT_ROOT / ".env"))

        # Optional persistent mount directory (e.g. DATA_DIR=/var/data on Render Disk)
        data_dir_raw = os.getenv("DATA_DIR", "").strip()
        base_data_dir = Path(data_dir_raw) if data_dir_raw else PROJECT_ROOT

        excel_raw = os.getenv("EXCEL_FILE_PATH", "ទិន្ន័យស្តុក_ឆៅ+ឆ្អិន_ឃ្លាំង_A_.xlsx").strip()
        template_path = Path(excel_raw)
        if not template_path.is_absolute():
            template_path = PROJECT_ROOT / template_path

        excel_path = Path(excel_raw)
        if not excel_path.is_absolute():
            excel_path = base_data_dir / excel_path

        daily_stocks_raw = os.getenv("DAILY_STOCKS_DIR", "daily_stocks").strip()
        daily_stocks_dir = Path(daily_stocks_raw)
        if not daily_stocks_dir.is_absolute():
            daily_stocks_dir = base_data_dir / daily_stocks_dir

        daily_stock_files = os.getenv("DAILY_STOCK_FILES", "true").strip().lower() not in ("0", "false", "no")

        backup_raw = os.getenv("BACKUP_DIR", "backups").strip()
        backup_dir = Path(backup_raw)
        if not backup_dir.is_absolute():
            backup_dir = base_data_dir / backup_dir

        daily_raw = os.getenv("DAILY_REPORTS_DIR", "daily_reports").strip()
        daily_reports_dir = Path(daily_raw)
        if not daily_reports_dir.is_absolute():
            daily_reports_dir = base_data_dir / daily_reports_dir

        inbox_raw = os.getenv("INBOX_DIR", "inbox_pdfs").strip()
        inbox_dir = Path(inbox_raw)
        if not inbox_dir.is_absolute():
            inbox_dir = base_data_dir / inbox_dir

        db_raw = os.getenv("DB_PATH", "data/bot_history.db").strip()
        db_path = Path(db_raw)
        if not db_path.is_absolute():
            db_path = base_data_dir / db_path

        default_sheet = os.getenv("DEFAULT_TARGET_SHEET", "1-WH-SC").strip()
        if default_sheet not in ("1-WH-SC", "2-WH-SSC"):
            default_sheet = "1-WH-SC"

        fallback_raw = os.getenv(
            "GEMINI_FALLBACK_MODELS", "gemini-3.5-flash,gemini-3.1-flash-lite"
        ).strip()
        fallback_models = tuple(m.strip() for m in fallback_raw.split(",") if m.strip())

        auto_approve = os.getenv("AUTO_APPROVE", "true").strip().lower() not in ("0", "false", "no")
        force_out_only = os.getenv("FORCE_OUT_ONLY", "false").strip().lower() in ("1", "true", "yes")

        port_raw = os.getenv("PORT", "").strip()
        port = int(port_raw) if port_raw.isdigit() else 0

        wms_sync_enabled = os.getenv("WMS_SYNC_ENABLED", "true").strip().lower() not in ("0", "false", "no")
        wms_api_url = os.getenv("WMS_API_URL", "http://127.0.0.1:8000").strip().rstrip("/")
        wms_api_key = os.getenv("WMS_API_KEY", "wms-auto-daily-bridge-2026").strip() or "wms-auto-daily-bridge-2026"
        wms_default_warehouse = os.getenv("WMS_WAREHOUSE", "big_a").strip().lower() or "big_a"

        return cls(
            telegram_bot_token=os.getenv("TELEGRAM_BOT_TOKEN", "").strip(),
            gemini_api_key=os.getenv("GEMINI_API_KEY", "").strip(),
            gemini_model=os.getenv("GEMINI_MODEL", "gemini-3.5-flash-lite").strip() or "gemini-3.5-flash-lite",
            gemini_photo_model=os.getenv("GEMINI_PHOTO_MODEL", "gemini-3.5-flash").strip() or "gemini-3.5-flash",
            gemini_fallback_models=fallback_models,
            excel_file_path=excel_path,
            template_excel_path=template_path,
            daily_stocks_dir=daily_stocks_dir,
            daily_stock_files=daily_stock_files,
            backup_dir=backup_dir,
            daily_reports_dir=daily_reports_dir,
            inbox_dir=inbox_dir,
            db_path=db_path,
            allowed_chat_ids=_parse_chat_ids(os.getenv("ALLOWED_CHAT_IDS")),
            default_target_sheet=default_sheet,
            auto_approve=auto_approve,
            force_out_only=force_out_only,
            port=port,
            wms_sync_enabled=wms_sync_enabled,
            wms_api_url=wms_api_url,
            wms_api_key=wms_api_key,
            wms_default_warehouse=wms_default_warehouse,
        )

    def ensure_dirs(self) -> None:
        self.excel_file_path.parent.mkdir(parents=True, exist_ok=True)
        self.daily_stocks_dir.mkdir(parents=True, exist_ok=True)
        self.backup_dir.mkdir(parents=True, exist_ok=True)
        self.daily_reports_dir.mkdir(parents=True, exist_ok=True)
        self.inbox_dir.mkdir(parents=True, exist_ok=True)
        self.db_path.parent.mkdir(parents=True, exist_ok=True)
        # On Render Persistent Disk (DATA_DIR=/var/data), seed the working Excel from the repo template once
        if (
            not self.excel_file_path.exists()
            and self.template_excel_path.exists()
            and self.excel_file_path.resolve() != self.template_excel_path.resolve()
        ):
            shutil.copy2(self.template_excel_path, self.excel_file_path)
