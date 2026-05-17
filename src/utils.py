from __future__ import annotations

import re
import shutil
import sys
import unicodedata
from datetime import datetime
from pathlib import Path


def get_app_base_dir() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent.parent


BASE_DIR = get_app_base_dir()
DATA_DIR = BASE_DIR / "data"
BACKUPS_DIR = BASE_DIR / "backups"
LOGS_DIR = BASE_DIR / "logs"
IMPORTS_DIR = BASE_DIR / "importaciones" / "archivos_excel_importados"
RESPONSES_DIR = BASE_DIR / "respuestas"
WHATSAPP_DIR = BASE_DIR / "whatsapp_generado"
HTML_DIR = BASE_DIR / "html_generado"
TRACKING_FILE = DATA_DIR / "clientes_tracking.xlsx"


def ensure_directories() -> None:
    for directory in (
        DATA_DIR,
        BACKUPS_DIR,
        LOGS_DIR,
        IMPORTS_DIR,
        RESPONSES_DIR,
        WHATSAPP_DIR,
        HTML_DIR,
    ):
        directory.mkdir(parents=True, exist_ok=True)


def now_local() -> datetime:
    return datetime.now().replace(microsecond=0)


def timestamp_for_file() -> str:
    return now_local().strftime("%Y-%m-%d_%H%M")


def timestamp_compact() -> str:
    return now_local().strftime("%Y%m%d_%H%M")


def normalize_text(value: object) -> str:
    text = "" if value is None else str(value).strip()
    text = unicodedata.normalize("NFKD", text)
    text = "".join(ch for ch in text if not unicodedata.combining(ch))
    text = re.sub(r"[^a-zA-Z0-9]+", " ", text)
    return re.sub(r"\s+", " ", text).strip().lower()


def normalize_email(value: object) -> str:
    return "" if value is None else str(value).strip().lower()


def is_valid_email(value: object) -> bool:
    email = normalize_email(value)
    return bool(re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]+", email))


def normalize_phone(value: object, default_country_code: str = "+593") -> str:
    if value is None:
        return ""

    phone = re.sub(r"\D+", "", str(value))
    if not phone:
        return ""

    country_digits = re.sub(r"\D+", "", default_country_code)
    if str(value).strip().startswith("+"):
        return f"+{phone}"

    if phone.startswith("00"):
        return f"+{phone[2:]}"

    if country_digits and phone.startswith(country_digits):
        return f"+{phone}"

    if phone.startswith("0"):
        phone = phone[1:]

    return f"+{country_digits}{phone}" if country_digits else phone


def next_id(prefix: str, existing_values: list[str]) -> str:
    highest = 0
    pattern = re.compile(rf"^{re.escape(prefix)}-(\d+)$")
    for value in existing_values:
        match = pattern.match(str(value))
        if match:
            highest = max(highest, int(match.group(1)))
    return f"{prefix}-{highest + 1:06d}"


def backup_file(path: Path) -> Path | None:
    if not path.exists():
        return None
    BACKUPS_DIR.mkdir(parents=True, exist_ok=True)
    backup_path = BACKUPS_DIR / f"{path.stem}_backup_{timestamp_for_file()}{path.suffix}"
    shutil.copy2(path, backup_path)
    return backup_path
