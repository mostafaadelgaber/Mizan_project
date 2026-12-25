# -*- coding: utf-8 -*-
"""System tray icon (pystray). Icon is drawn with Pillow, no image files needed."""

import threading
from typing import Callable, Optional

from core.log import get_logger
from core.paths import resource_path

log = get_logger("tray")

try:
    from PIL import Image, ImageDraw
except ImportError:
    Image = ImageDraw = None
try:
    import pystray
except Exception as exc:  # ImportError, or a backend error on unsupported desktops
    log.warning("System tray unavailable: %s", exc)
    pystray = None


def build_icon_image(size: int = 64):
    """The application logo (tray icon and window-icon fallback)."""
    from PIL import Image
    with Image.open(resource_path("assets/icon_64.png")) as image:
        return image.convert("RGBA").resize((size, size))


class Tray:
    def __init__(self, title: str, on_show: Callable[[], None], on_quit: Callable[[], None]) -> None:
        self._icon: Optional["pystray.Icon"] = None
        self.available = pystray is not None and Image is not None
        self._on_show, self._on_quit, self._title = on_show, on_quit, title

    def start(self) -> None:
        if not self.available or self._icon is not None:
            return
        menu = pystray.Menu(
            pystray.MenuItem("فتح البرنامج", lambda *_: self._on_show(), default=True),
            pystray.MenuItem("إنهاء", lambda *_: self._on_quit()),
        )
        self._icon = pystray.Icon("mizan", build_icon_image(), self._title, menu)
        threading.Thread(target=self._icon.run, daemon=True, name="tray").start()

    def stop(self) -> None:
        if self._icon is not None:
            try:
                self._icon.stop()
            except Exception as exc:
                log.debug("Tray stop: %s", exc)
            self._icon = None
