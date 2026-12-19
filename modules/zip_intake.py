# -*- coding: utf-8 -*-
"""eInvoices.zip intake for the renamer: Downloads watcher + safe PDF extraction (no GUI)."""

from __future__ import annotations

import json
import os
import re
import shutil
import sys
import threading
import time
import zipfile
from pathlib import Path
from typing import Callable, Optional

from core.log import get_logger
from core.paths import app_data_dir

log = get_logger("zip_intake")

# eInvoices.zip, eInvoices (1).zip, eInvoices(2).zip, e-invoices_may.zip ...
EINVOICES_ZIP_RE = re.compile(r"e[\s_\-]?invoices?", re.IGNORECASE)
SETTINGS_FILE = "renamer_settings.json"
POLL_SEC = 2.0
STABLE_AGE_SEC = 2.0


def is_einvoices_zip_name(name: str) -> bool:
    return name.lower().endswith(".zip") and bool(EINVOICES_ZIP_RE.search(name))


def downloads_dir() -> Path:
    """The real Downloads folder (honours a relocated folder on Windows)."""
    if sys.platform == "win32":
        try:
            import ctypes
            from ctypes import wintypes

            class GUID(ctypes.Structure):
                _fields_ = [("a", wintypes.DWORD), ("b", wintypes.WORD), ("c", wintypes.WORD), ("d", ctypes.c_ubyte * 8)]

            folder_id = GUID(0x374DE290, 0x123F, 0x4565, (ctypes.c_ubyte * 8)(0x91, 0x64, 0x39, 0xC4, 0x92, 0x5E, 0x46, 0x7B))
            buffer = ctypes.c_wchar_p()
            if ctypes.windll.shell32.SHGetKnownFolderPath(ctypes.byref(folder_id), 0, None, ctypes.byref(buffer)) == 0:
                path = Path(buffer.value)
                ctypes.windll.ole32.CoTaskMemFree(buffer)
                if path.is_dir():
                    return path
        except Exception as exc:
            log.debug("Known-folder lookup failed: %s", exc)
    return Path.home() / "Downloads"


def load_settings() -> dict:
    try:
        data = json.loads((app_data_dir() / SETTINGS_FILE).read_text(encoding="utf-8"))
        return data if isinstance(data, dict) else {}
    except (OSError, ValueError):
        return {}


def save_settings(settings: dict) -> None:
    try:
        (app_data_dir() / SETTINGS_FILE).write_text(json.dumps(settings, ensure_ascii=False), encoding="utf-8")
    except OSError as exc:
        log.warning("Could not save renamer settings: %s", exc)


def validate_zip(path: Path) -> tuple[bool, str]:
    """Return (ok, Arabic reason). Checks the file is a real, readable ZIP archive."""
    try:
        if not zipfile.is_zipfile(path):
            return False, "الملف ليس أرشيف ZIP صالحاً"
        with zipfile.ZipFile(path) as archive:
            bad = archive.testzip()
            if bad is not None:
                return False, f"الأرشيف تالف (الملف: {bad})"
            if not any(i.filename.lower().endswith(".pdf") for i in archive.infolist() if not i.is_dir()):
                return False, "الأرشيف لا يحتوي أي ملف PDF"
        return True, ""
    except (zipfile.BadZipFile, OSError, RuntimeError) as exc:
        return False, f"تعذرت قراءة الأرشيف ({type(exc).__name__})"


def extract_pdfs(zip_path: Path, target_dir: Path) -> tuple[list[str], int]:
    """Extract only the PDF members, flat, into target_dir. Returns (new paths, skipped members).

    Member names are reduced to their base name (no zip-slip) and never overwrite existing files.
    """
    extracted: list[str] = []
    skipped = 0
    target_dir.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(zip_path) as archive:
        for member in archive.infolist():
            if member.is_dir():
                continue
            base = os.path.basename(member.filename.replace("\\", "/"))
            if not base.lower().endswith(".pdf") or base.startswith("."):
                skipped += 1
                continue
            destination = target_dir / base
            stem, ext = os.path.splitext(base)
            counter = 1
            while destination.exists():
                destination = target_dir / f"{stem} ({counter}){ext}"
                counter += 1
            with archive.open(member) as source, open(destination, "wb") as out:
                shutil.copyfileobj(source, out)
            extracted.append(str(destination))
    return extracted, skipped


class DownloadsZipWatcher:
    """Polls Downloads for NEW eInvoices*.zip files (created after the watcher was started)."""

    def __init__(self, on_found: Callable[[Path], None], folder: Optional[Path] = None) -> None:
        self.on_found = on_found
        self.folder = folder or downloads_dir()
        self._stop = threading.Event()
        self._thread: Optional[threading.Thread] = None
        self._baseline: set[str] = set()
        self._handled: set[str] = set()
        self._sizes: dict[str, tuple[int, float]] = {}
        self.started_at = 0.0

    @property
    def running(self) -> bool:
        return self._thread is not None and self._thread.is_alive()

    def start(self) -> None:
        if self.running:
            return
        self.started_at = time.time()
        self._baseline = {str(p) for p in self._zips()}  # the old archive is never processed
        self._handled.clear()
        self._sizes.clear()
        self._stop.clear()
        self._thread = threading.Thread(target=self._loop, daemon=True, name="downloads-zip-watcher")
        self._thread.start()
        log.info("Watching %s for new eInvoices zip files", self.folder)

    def stop(self) -> None:
        self._stop.set()
        self._thread = None
        log.info("Downloads watcher stopped")

    def _zips(self) -> list[Path]:
        try:
            return [p for p in self.folder.iterdir() if p.is_file() and is_einvoices_zip_name(p.name)]
        except OSError:
            return []

    def _loop(self) -> None:
        while not self._stop.wait(POLL_SEC):
            try:
                self._tick()
            except Exception:
                log.exception("Downloads watcher tick failed")

    def _tick(self) -> None:
        now = time.time()
        for path in self._zips():
            key = str(path)
            if key in self._baseline or key in self._handled:
                continue
            try:
                stat = path.stat()
            except OSError:
                continue
            if max(stat.st_mtime, stat.st_ctime) < self.started_at - 5:
                self._baseline.add(key)  # old file that merely appeared (moved/renamed): not a new download
                continue
            previous = self._sizes.get(key)
            self._sizes[key] = (stat.st_size, now)
            stable = previous is not None and previous[0] == stat.st_size and stat.st_size > 0
            if stable and now - stat.st_mtime >= STABLE_AGE_SEC:
                self._handled.add(key)
                self.on_found(path)
