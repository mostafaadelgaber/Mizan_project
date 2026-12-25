# -*- coding: utf-8 -*-
"""Where reports go, how they are named, and the persisted "open after creating" settings."""

import json
import os
import re
import sys
from datetime import datetime
from pathlib import Path

from core.paths import app_data_dir

FOLDER_NAME = "المراجعة"
SETTINGS_FILE = "settings.json"
DEFAULTS = {"open_excel": False, "open_word": False}


def documents_dir() -> Path:
    if sys.platform == "win32":  # the real "Documents" folder, also when OneDrive redirects it
        import ctypes
        buffer = ctypes.create_unicode_buffer(32768)
        if ctypes.windll.shell32.SHGetFolderPathW(None, 5, None, 0, buffer) == 0 and buffer.value:
            return Path(buffer.value)
    return Path.home() / "Documents"


def reports_dir() -> Path:
    path = documents_dir() / FOLDER_NAME
    try:
        path.mkdir(parents=True, exist_ok=True)
    except OSError:
        pass  # the save routine falls back to other folders
    return path


def safe_part(text: str) -> str:
    return re.sub(r'[\\/:*?"<>|\s\x00-\x1f]+', "-", str(text)).strip("-.")[:50]


def report_name(kind: str, tx_types=(), sources=(), company: str = "", ext: str = ".xlsx") -> str:
    """Mizan_مراجعة_المبيعات_ثنائية_SAP-الإلكتروني_2026-12-25_1200.xlsx"""
    sales = any("بيع" in t for t in tx_types)
    purchases = any("شراء" in t for t in tx_types)
    side = "مختلط" if sales and purchases else "المبيعات" if sales else "المشتريات" if purchases else ""
    parts = ["Mizan", kind, side]
    if sources:
        parts += ["ثلاثية" if len(sources) == 3 else "ثنائية", "-".join(safe_part(s) for s in sources)]
    if company and company != "شركة غير محددة":
        parts.append(safe_part(company))
    parts.append(datetime.now().strftime("%Y-%m-%d_%H%M"))
    return "_".join(p for p in parts if p) + ext


def unique_path(path: Path) -> Path:
    """Never overwrite: name.xlsx -> name_2.xlsx -> name_3.xlsx ..."""
    candidate, number = path, 2
    while candidate.exists():
        candidate = path.with_name(f"{path.stem}_{number}{path.suffix}")
        number += 1
    return candidate


def load_settings() -> dict:
    try:
        data = json.loads((app_data_dir() / SETTINGS_FILE).read_text(encoding="utf-8"))
    except (OSError, ValueError):
        data = {}
    if not isinstance(data, dict):
        data = {}
    return {key: bool(data.get(key, default)) for key, default in DEFAULTS.items()}


def save_settings(values: dict) -> None:
    target = app_data_dir() / SETTINGS_FILE
    try:
        partial = target.with_suffix(".tmp")
        partial.write_text(json.dumps(values), encoding="utf-8")
        os.replace(partial, target)
    except OSError:
        pass
