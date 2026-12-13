# -*- coding: utf-8 -*-
"""Small reusable customtkinter building blocks (Arabic / RTL friendly)."""

import customtkinter as ctk

from core import theme


def card(parent, **kw):
    kw.setdefault("fg_color", theme.C_CARD)
    kw.setdefault("corner_radius", 12)
    kw.setdefault("border_width", 1)
    kw.setdefault("border_color", theme.C_BORDER)
    return ctk.CTkFrame(parent, **kw)


def label(parent, text="", size=13, bold=False, muted=False, **kw):
    kw.setdefault("text_color", theme.C_MUTED if muted else theme.C_TEXT)
    kw.setdefault("font", ctk.CTkFont(theme.FONT, size, "bold" if bold else "normal"))
    kw.setdefault("anchor", "e")
    kw.setdefault("justify", "right")
    return ctk.CTkLabel(parent, text=text, **kw)


def button(parent, text, command, kind="primary", width=120, **kw):
    colors = {
        "primary": (theme.C_PRIMARY, theme.C_PRIMARY_HOVER, "#FFFFFF"),
        "neutral": (theme.C_CARD_ALT, theme.C_BORDER, theme.C_TEXT),
        "danger": (theme.C_DANGER, theme.C_DANGER, "#FFFFFF"),
    }[kind]
    kw.setdefault("height", 34)
    return ctk.CTkButton(
        parent, text=text, command=command, width=width, corner_radius=8,
        fg_color=colors[0], hover_color=colors[1], text_color=colors[2],
        font=ctk.CTkFont(theme.FONT, 13, "bold"), **kw)


def page_header(parent, title, subtitle):
    box = ctk.CTkFrame(parent, fg_color="transparent")
    label(box, title, 20, True).pack(anchor="e")
    label(box, subtitle, 12, muted=True).pack(anchor="e")
    return box


class ProgressRow(ctk.CTkFrame):
    """Determinate progress bar with a status line, safe to update from the UI thread only."""

    def __init__(self, parent):
        super().__init__(parent, fg_color="transparent")
        self.status = label(self, "", 12, muted=True)
        self.status.pack(fill="x")
        self.bar = ctk.CTkProgressBar(self, height=8, progress_color=theme.C_PRIMARY)
        self.bar.set(0)
        self.bar.pack(fill="x", pady=(4, 0))

    def update_progress(self, value: float, text: str = "") -> None:
        self.bar.set(max(0.0, min(1.0, value)))
        if text:
            self.status.configure(text=text)

    def reset(self, text: str = "") -> None:
        self.bar.set(0)
        self.status.configure(text=text)
