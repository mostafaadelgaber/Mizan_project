# -*- coding: utf-8 -*-
"""System tray icon (pystray). Icon is drawn with Pillow, no image files needed."""

import threading
from typing import Callable, Optional

from core.log import get_logger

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
    """Icon.ico (largest frame) when available, otherwise a balance-scale glyph on a teal square."""
    try:
        import os
        from core.paths import resource_path
        ico = resource_path("Icon.ico")
        if os.path.exists(ico):
            with Image.open(ico) as source:
                frames = source.ico.sizes() if hasattr(source, "ico") else []
                if frames:
                    source.size = max(frames)
                return source.convert("RGBA").resize((size, size), Image.LANCZOS)
    except Exception as exc:
        log.debug("Icon.ico not used for the tray: %s", exc)
    img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    d.rounded_rectangle((2, 2, size - 3, size - 3), radius=size // 5, fill=(31, 138, 138, 255))
    w = (255, 255, 255, 255)
    cx = size // 2
    d.line((cx, size * 0.2, cx, size * 0.78), fill=w, width=max(2, size // 20))
    d.line((size * 0.2, size * 0.3, size * 0.8, size * 0.3), fill=w, width=max(2, size // 20))
    d.rectangle((size * 0.34, size * 0.78, size * 0.66, size * 0.84), fill=w)
    for x in (size * 0.2, size * 0.8):
        d.arc((x - size * 0.13, size * 0.34, x + size * 0.13, size * 0.62), 0, 180, fill=w, width=max(2, size // 24))
        d.line((x, size * 0.3, x - size * 0.13, size * 0.48), fill=w, width=max(1, size // 40))
        d.line((x, size * 0.3, x + size * 0.13, size * 0.48), fill=w, width=max(1, size // 40))
    return img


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
