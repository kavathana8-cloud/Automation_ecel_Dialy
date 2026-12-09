"""Entry point to launch the Telegram Bot + Gemini AI Agent + Excel Automation."""

from __future__ import annotations

import logging
import sys

from src.config import Settings
from src.health_server import start_health_server
from src.telegram_bot import WarehouseTelegramBot


def setup_logging() -> None:
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s | %(levelname)-7s | %(name)s | %(message)s",
        handlers=[
            logging.StreamHandler(sys.stdout),
            logging.FileHandler("bot.log", encoding="utf-8"),
        ],
    )
    logging.getLogger("httpx").setLevel(logging.WARNING)


def main() -> None:
    setup_logging()
    settings = Settings.load()
    settings.ensure_dirs()

    missing = []
    if not settings.telegram_bot_token or settings.telegram_bot_token.startswith("your_"):
        missing.append("TELEGRAM_BOT_TOKEN")
    if not settings.gemini_api_key or settings.gemini_api_key.startswith("your_"):
        missing.append("GEMINI_API_KEY")

    if missing:
        print("=" * 60)
        print("❌ មិនទាន់បានកំណត់តម្លៃក្នុងឯកសារ .env ទេ៖", ", ".join(missing))
        print("👉 សូមចម្លងឯកសារ .env.example ទៅជា .env រួចបញ្ចូល Token/API Key របស់អ្នក។")
        print("=" * 60)
        sys.exit(1)

    if not settings.excel_file_path.exists():
        print(f"❌ រកមិនឃើញឯកសារ Excel ទេ៖ {settings.excel_file_path}")
        sys.exit(1)

    if settings.port > 0:
        start_health_server(settings.port)

    bot = WarehouseTelegramBot(settings)
    bot.run()


if __name__ == "__main__":
    main()
