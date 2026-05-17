from __future__ import annotations

import csv
from pathlib import Path
from typing import Any

from utils import LOGS_DIR, timestamp_for_file


def write_csv_log(prefix: str, rows: list[dict[str, Any]]) -> Path | None:
    if not rows:
        return None
    LOGS_DIR.mkdir(parents=True, exist_ok=True)
    path = LOGS_DIR / f"{prefix}_{timestamp_for_file()}.csv"
    fieldnames: list[str] = []
    for row in rows:
        for key in row:
            if key not in fieldnames:
                fieldnames.append(key)
    with path.open("w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.DictWriter(handle, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(rows)
    return path


def write_text_report(prefix: str, lines: list[str]) -> Path:
    LOGS_DIR.mkdir(parents=True, exist_ok=True)
    path = LOGS_DIR / f"{prefix}_{timestamp_for_file()}.txt"
    path.write_text("\n".join(lines), encoding="utf-8")
    return path
