# -*- coding: utf-8 -*-
"""Visual identity, taken from the reference dashboard. (light, dark) pairs understood by customtkinter."""

import os
import sys
from tkinter import ttk

import customtkinter as ctk

from version import APP_VERSION, LAST_UPDATE as APP_UPDATED  # single source: version.py

APP_NAME_AR = "ميزان"
APP_NAME_EN = "Mizan"
APP_SUBTITLE = "منصة المراجعة والتدقيق المحاسبي المتكاملة"
DEVELOPER = "mostafaadel"

C_BG = ("#D9EAF2", "#101820")
C_SURFACE = ("#FCFEFF", "#151F29")
C_CARD = ("#FFFFFF", "#1C2733")
C_CARD_ALT = ("#F8FAFC", "#22303D")
C_BORDER = ("#E6EDF3", "#2E3D4C")
C_TEXT = ("#1E293B", "#E8EEF4")
C_MUTED = ("#64748B", "#93A4B5")
C_PRIMARY = ("#467E9F", "#5A97BA")
C_PRIMARY_HOVER = ("#3A6B88", "#6BA9CC")
C_ACCENT = ("#2E75B6", "#8CC4EA")
C_TINT = ("#EDF4F9", "#243646")
C_TINT_2 = ("#E0F0F8", "#2C4457")
C_GREEN = ("#047857", "#4ADE9C")
C_DANGER = ("#BE123C", "#FB7185")
C_WARN = ("#92400E", "#F5C451")
C_FOOTER = ("#E2E8F0", "#1C2733")
C_FOOTER_TEXT = ("#475569", "#A8B8C8")
# KPI cards: (fill, border, title colour)
KPI = {
    "blue": (("#EDF4F9", "#1F3242"), ("#DCEAF4", "#2F4A60"), C_PRIMARY),
    "green": (("#EFF8F1", "#1C3327"), ("#D8F0DD", "#2C4F3C"), C_GREEN),
    "rose": (("#FDF1ED", "#3A2524"), ("#F7DDD3", "#5A3936"), C_DANGER),
    "amber": (("#FDF9E8", "#383020"), ("#F5EBC1", "#584B2C"), C_WARN),
    "indigo": (("#F2F1FA", "#2A2940"), ("#E1DEF4", "#423F66"), ("#3730A3", "#B4B0F5")),
    "pink": (("#FDF1F6", "#382532"), ("#F4D5E4", "#57394B"), ("#BE185D", "#F4A6C8")),
}
CHART = ["#9BD0B9", "#F9E498", "#B8CEF0", "#F4C2D7", "#C5C3E8", "#A9DCE3", "#F4B8A8", "#D5C9B8"]

TOAST_BG = "#047857"
TOAST_FG = "#FFFFFF"
TOAST_MS = 2000

RAIL_WIDTH = 92
FOOTER_HEIGHT = 26

FONT = "Segoe UI"


def pick(color) -> str:
    """The colour of a (light, dark) pair for the current appearance mode (for plain Tk / PIL drawing)."""
    if isinstance(color, str):
        return color
    return color[1] if ctk.get_appearance_mode() == "Dark" else color[0]


def load_font(path: str) -> None:
    """Register the bundled Cairo font for this process (Windows); keeps Segoe UI when it cannot."""
    global FONT
    if sys.platform != "win32" or not os.path.isfile(path):
        return
    import ctypes
    if ctypes.windll.gdi32.AddFontResourceExW(path, 0x10, 0):  # FR_PRIVATE
        FONT = "Cairo"


def apply() -> None:
    """Give every customtkinter widget (popups included) the dashboard identity. Call before building UI."""
    ctk.set_default_color_theme("blue")
    t = ctk.ThemeManager.theme
    t["CTkFont"]["family"] = FONT

    def put(widget: str, **values) -> None:
        for key, value in values.items():
            if key in t[widget]:
                t[widget][key] = list(value) if isinstance(value, tuple) else value

    put("CTk", fg_color=C_BG)
    put("CTkToplevel", fg_color=C_SURFACE)
    put("CTkFrame", fg_color=C_CARD, top_fg_color=C_CARD_ALT, border_color=C_BORDER, corner_radius=14)
    put("CTkButton", fg_color=C_PRIMARY, hover_color=C_PRIMARY_HOVER, text_color=("#FFFFFF", "#FFFFFF"), corner_radius=10)
    put("CTkEntry", fg_color=C_CARD_ALT, border_color=C_BORDER, text_color=C_TEXT, corner_radius=10, border_width=1)
    for name in ("CTkCheckBox", "CTkRadioButton"):
        put(name, fg_color=C_PRIMARY, hover_color=C_PRIMARY_HOVER, border_color=("#B8CEF0", "#4A6275"), text_color=C_TEXT)
    put("CTkSwitch", progress_color=C_PRIMARY, text_color=C_TEXT)
    put("CTkProgressBar", progress_color=C_PRIMARY, fg_color=C_TINT)
    for name in ("CTkOptionMenu", "CTkComboBox"):
        put(name, fg_color=C_CARD_ALT, button_color=C_TINT_2, button_hover_color=C_PRIMARY, text_color=C_TEXT,
            border_color=C_BORDER, corner_radius=10)
    put("CTkSegmentedButton", fg_color=C_TINT, unselected_color=C_TINT, selected_color=C_PRIMARY,
        selected_hover_color=C_PRIMARY_HOVER, unselected_hover_color=C_TINT_2, text_color=("#1E293B", "#FFFFFF"))
    put("CTkScrollbar", button_color=("#CBD5E1", "#3B4D5E"), button_hover_color=("#94A3B8", "#566B7F"))


def style_ttk() -> None:
    """Tables: the same identity for every ttk.Treeview (call again after switching light/dark)."""
    style = ttk.Style()
    if "clam" in style.theme_names():
        style.theme_use("clam")
    style.configure("Mizan.Treeview", background=pick(C_CARD), fieldbackground=pick(C_CARD), foreground=pick(C_TEXT),
                    rowheight=30, font=(FONT, 10), borderwidth=0)
    style.configure("Mizan.Treeview.Heading", background=pick(C_CARD_ALT), foreground=pick(C_MUTED),
                    font=(FONT, 10, "bold"), relief="flat", padding=6)
    style.map("Mizan.Treeview", background=[("selected", pick(C_TINT_2))], foreground=[("selected", pick(C_TEXT))])
    style.layout("Mizan.Treeview", [("Mizan.Treeview.treearea", {"sticky": "nswe"})])
