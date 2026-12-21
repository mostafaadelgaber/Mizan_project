# -*- coding: utf-8 -*-
"""Console/file logging. Console messages are English only by design."""

import logging
import logging.handlers
import sys

from core.paths import app_data_dir

_configured = False


def setup_logging() -> None:
    global _configured
    if _configured:
        return
    _configured = True
    root = logging.getLogger()
    root.setLevel(logging.INFO)
    fmt = logging.Formatter("%(asctime)s [%(levelname)s] %(name)s: %(message)s")
    if sys.stderr is not None:  # a windowed exe (no console) has no stderr
        console = logging.StreamHandler()
        console.setFormatter(fmt)
        root.addHandler(console)
    try:
        file_handler = logging.handlers.RotatingFileHandler(
            app_data_dir() / "mizan.log", maxBytes=1_000_000, backupCount=2, encoding="utf-8")
        file_handler.setFormatter(fmt)
        root.addHandler(file_handler)
    except OSError:
        pass


def get_logger(name: str) -> logging.Logger:
    return logging.getLogger(name)
