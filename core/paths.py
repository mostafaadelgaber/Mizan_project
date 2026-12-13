# -*- coding: utf-8 -*-
"""Application data locations (%APPDATA%\\Mizan on Windows)."""

import os
import sys
from pathlib import Path

APP_FOLDER = "Mizan"


def app_data_dir() -> Path:
    base = os.environ.get("APPDATA") or str(Path.home())
    path = Path(base) / APP_FOLDER
    try:
        path.mkdir(parents=True, exist_ok=True)
    except OSError:
        path = Path.home()
    return path


def resource_path(relative: str) -> str:
    base = getattr(sys, "_MEIPASS", None) or os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, relative)
