# -*- coding: utf-8 -*-
"""Mizan (ميزان): all-in-one accounting suite.

Run:    python main.py
Right-click integration passes:  main.py --rename "file.pdf"
"""

from __future__ import annotations

import argparse
import json
import os
import queue
import sys
import time
import tkinter as tk
import traceback
from datetime import datetime
from typing import Callable

import customtkinter as ctk
from PIL import Image

from core import dialogs as messagebox
from core import theme
from core.icons import icon as line_icon
from core.log import get_logger, setup_logging
from core.paths import app_data_dir, resource_path
from core.single_instance import SingleInstance, send_to_primary
from core.toast import Toast
from core.tray import Tray, build_icon_image
from core.ui import button, card, label
from modules.dashboard_view import TABS, DashboardView
from modules.sorter_engine import STOP_JOIN_SEC

setup_logging()
log = get_logger("main")

NAV = [
    ("overview", "dashboard", "اللوحة"),
    ("diffs", "diff", "المختلفة"),
    ("matched", "matched", "المطابقة"),
    ("monthly", "monthly", "الشهري"),
    ("log", "log", "السجل"),
    ("matcher", "matcher", "مراجعة جديدة"),
    ("renamer", "renamer", "تسمية PDF"),
    ("sorter", "sorter", "أتمتة Excel"),
]
ACTIVITY_FILE = "activity.json"
ACTIVITY_MAX = 30


class MizanApp(ctk.CTk):
    def __init__(self, initial_pdfs: list[str]) -> None:
        ctk.set_appearance_mode("light")
        theme.load_font(resource_path("assets/Cairo.ttf"))
        theme.apply()
        super().__init__()
        theme.style_ttk()
        self.title(f"{theme.APP_NAME_AR} | {theme.APP_NAME_EN}  v{theme.APP_VERSION}")
        self.geometry("1180x740")
        self.minsize(1020, 660)
        self.configure(fg_color=theme.C_BG)

        self._ui_queue: "queue.Queue[Callable[[], None]]" = queue.Queue()
        self._busy: dict[str, bool] = {}
        self._quitting = False
        self._tray_hint_shown = False
        self.activity: list[dict] = self._load_activity()
        self.toast = Toast(self)
        self.ipc = None  # assigned by main()

        from modules.sorter_engine import SorterService
        self.sorter = SorterService(self._sorter_emit)

        self._build_shell()
        self._build_pages()
        self.show_page("dashboard")

        self.tray = Tray(f"{theme.APP_NAME_AR} - {theme.APP_NAME_EN}", self.restore_from_tray, self.quit_app)
        self.tray.start()
        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self.bind("<Unmap>", self._on_unmap)
        self.after(50, self._drain_queue)
        self.after(300, self._set_icon)
        self.after(400, self._enable_drop)
        if initial_pdfs:
            self.after(600, lambda: self.open_pdfs(initial_pdfs))

    # ------------------------------------------------------------------ thread-safe bridge
    def post(self, fn: Callable[[], None]) -> None:
        """Run fn on the UI thread (safe to call from any thread)."""
        self._ui_queue.put(fn)

    def _drain_queue(self) -> None:
        try:
            while True:
                fn = self._ui_queue.get_nowait()
                if self._quitting:
                    continue  # window is closing; drop late callbacks instead of touching destroyed widgets
                try:
                    fn()
                except Exception:
                    log.error("UI callback failed:\n%s", traceback.format_exc())
        except queue.Empty:
            pass
        if not self._quitting:
            self.after(50, self._drain_queue)

    def set_busy(self, name: str, busy: bool) -> None:
        self._busy[name] = busy

    # ------------------------------------------------------------------ shell
    def _build_shell(self) -> None:
        self.footer = ctk.CTkFrame(self, height=theme.FOOTER_HEIGHT, corner_radius=0, fg_color=theme.C_FOOTER)
        self.footer.pack(side="bottom", fill="x")
        self.footer.pack_propagate(False)
        ctk.CTkLabel(
            self.footer, text_color=theme.C_FOOTER_TEXT, font=ctk.CTkFont(theme.FONT, 11),
            text=f"{theme.DEVELOPER}   •   آخر تحديث: {theme.APP_UPDATED}   •   الإصدار {theme.APP_VERSION}",
        ).pack(expand=True)

        self.body = ctk.CTkFrame(self, fg_color=theme.C_CARD, corner_radius=20)
        self.body.pack(fill="both", expand=True, padx=10, pady=(10, 6))
        self.sidebar = ctk.CTkFrame(self.body, width=theme.RAIL_WIDTH, fg_color=theme.C_CARD, corner_radius=20)
        self.sidebar.pack(side="right", fill="y", padx=(0, 2), pady=2)
        self.sidebar.pack_propagate(False)
        ctk.CTkFrame(self.body, width=1, fg_color=theme.C_BORDER, corner_radius=0).pack(side="right", fill="y")
        surface = ctk.CTkFrame(self.body, fg_color=theme.C_SURFACE, corner_radius=14)
        surface.pack(side="left", fill="both", expand=True, padx=8, pady=8)
        self.content = ctk.CTkFrame(surface, fg_color="transparent")
        self.content.pack(fill="both", expand=True, padx=10, pady=8)

        try:
            logo = Image.open(resource_path("assets/icon_64.png"))
            ctk.CTkLabel(self.sidebar, text="", image=ctk.CTkImage(logo, size=(40, 40))).pack(pady=(8, 4))
        except OSError:
            label(self.sidebar, theme.APP_NAME_EN, 14, True, anchor="center").pack(pady=(8, 4))

        self.nav_buttons: dict[str, ctk.CTkButton] = {}
        for key, icon_name, title in NAV:
            if key == "matcher":
                ctk.CTkFrame(self.sidebar, height=1, fg_color=theme.C_BORDER).pack(fill="x", padx=18, pady=3)
            command = (lambda k=key: self.show_results_tab(k)) if key in TABS else (lambda k=key: self.show_page(k))
            btn = self._rail_button(self.sidebar, icon_name, title, command)
            btn.pack(padx=6, pady=1)
            self.nav_buttons[key] = btn
        bottom = ctk.CTkFrame(self.sidebar, fg_color="transparent")
        bottom.pack(side="bottom", pady=6)
        self._rail_button(bottom, "exit", "إنهاء", self.quit_app).pack(side="bottom")
        self._rail_button(bottom, "theme", "الوضع", self._toggle_theme).pack(side="bottom")

    def _rail_button(self, parent, icon_name: str, title: str, command) -> ctk.CTkButton:
        return ctk.CTkButton(
            parent, text=title, image=line_icon(icon_name), compound="top", width=80, height=44, corner_radius=12,
            fg_color="transparent", hover_color=theme.C_TINT, text_color=theme.C_MUTED,
            font=ctk.CTkFont(theme.FONT, 10), command=command)

    # ------------------------------------------------------------------ pages
    def _build_pages(self) -> None:
        from modules.matcher_view import MatcherView
        from modules.renamer_view import RenamerView
        from modules.sorter_view import SorterView

        self.dashboard = DashboardView(self.content, self, lambda parent: HomePanel(parent, self))
        self.matcher = MatcherView(self.content, self)
        self.renamer = RenamerView(self.content, self)
        self.sorter_view = SorterView(self.content, self)
        self.pages = {"dashboard": self.dashboard, "matcher": self.matcher, "renamer": self.renamer, "sorter": self.sorter_view}
        self._current = ""

    def show_results(self, views: list) -> None:
        """Show one comparison run in the dashboard."""
        self.dashboard.set_views(views)
        self.show_page("dashboard")

    def show_results_tab(self, tab: str) -> None:
        self.dashboard.show_tab(tab)
        self.show_page("dashboard")

    def show_page(self, name: str) -> None:
        if name != self._current:
            for page in self.pages.values():
                page.pack_forget()
            self.pages[name].pack(fill="both", expand=True)
            self._current = name
            if name == "dashboard" and not self.dashboard.views:
                self.dashboard.home.refresh()
        active = self.dashboard.tab if name == "dashboard" else name
        for key, btn in self.nav_buttons.items():
            btn.configure(fg_color=theme.C_TINT_2 if key == active else "transparent",
                          text_color=theme.C_ACCENT if key == active else theme.C_MUTED)

    # ------------------------------------------------------------------ events
    def _sorter_emit(self, kind: str, payload: dict) -> None:
        self.post(lambda: self._on_sorter_event(kind, payload))

    def _on_sorter_event(self, kind: str, payload: dict) -> None:
        if self._quitting:
            return
        self.sorter_view.handle_event(kind, payload)
        if kind in ("state", "done"):
            self.dashboard.home.refresh()

    def toast_error(self, message: str) -> None:
        self.toast.show("✕  " + message, bg="#B42318")

    def record_activity(self, source: str, text: str) -> None:
        self.activity.append({"time": datetime.now().strftime("%Y-%m-%d %H:%M"), "source": source, "text": text})
        self.activity = self.activity[-ACTIVITY_MAX:]
        try:
            (app_data_dir() / ACTIVITY_FILE).write_text(json.dumps(self.activity, ensure_ascii=False), encoding="utf-8")
        except OSError as exc:
            log.warning("Could not save activity: %s", exc)
        self.dashboard.home.refresh()

    @staticmethod
    def _load_activity() -> list[dict]:
        try:
            data = json.loads((app_data_dir() / ACTIVITY_FILE).read_text(encoding="utf-8"))
            return data if isinstance(data, list) else []
        except (OSError, ValueError):
            return []

    # ------------------------------------------------------------------ files from outside (drop / right-click)
    def open_pdfs(self, paths: list[str]) -> None:
        self.restore_from_tray()
        self.show_page("renamer")
        self.renamer.add_paths(paths)

    def _on_files_dropped(self, paths: list[str]) -> None:
        sheets = [p for p in paths if p.lower().endswith((".xlsx", ".xlsm", ".xls", ".csv"))]
        others = [p for p in paths if p not in sheets]
        target = None
        if self._current == "matcher":
            target = self.matcher.source_at(self.winfo_containing(*self.winfo_pointerxy()))
        if others:
            self.show_page("renamer")
            self.renamer.add_paths(others)
        if sheets:
            self.show_page("matcher")
            self.matcher.add_dropped(sheets, target)

    def handle_ipc(self, message: dict) -> None:
        if message.get("action") == "rename":
            paths = [p for p in message.get("paths", []) if isinstance(p, str) and p.lower().endswith(".pdf") and os.path.isfile(p)]
            if paths:
                self.post(lambda: self.open_pdfs(paths))
        elif message.get("action") == "show":
            self.post(self.restore_from_tray)

    def _enable_drop(self) -> None:
        if sys.platform != "win32":
            return
        try:
            from core.dnd import enable_windows_drag_drop
            enable_windows_drag_drop(self, self._on_files_dropped)
        except Exception:
            log.error("Drag and drop could not be enabled:\n%s", traceback.format_exc())

    # ------------------------------------------------------------------ window state / tray
    def _set_icon(self) -> None:
        """Window/taskbar icon: Icon.ico when present (also inside the built exe), else a drawn fallback."""
        ico = resource_path("Icon.ico")
        if sys.platform == "win32" and os.path.exists(ico):
            try:
                self.iconbitmap(ico)
                return
            except tk.TclError as exc:
                log.debug("Icon.ico could not be applied: %s", exc)
        try:
            from PIL import ImageTk
            self._icon_photo = ImageTk.PhotoImage(build_icon_image(64))
            self.iconphoto(True, self._icon_photo)
        except Exception as exc:
            log.debug("Window icon skipped: %s", exc)

    def _on_unmap(self, event) -> None:
        if event.widget is not self or self._quitting:
            return
        self.after(60, self._maybe_hide_to_tray)

    def _maybe_hide_to_tray(self) -> None:
        if self.tray.available and self.sorter.running and self.state() == "iconic":
            self.withdraw()
            self._tray_hint()

    def _on_close(self) -> None:
        if self.tray.available:
            self.withdraw()
            self._tray_hint()
        else:
            self.quit_app()

    def _tray_hint(self) -> None:
        if not self._tray_hint_shown:
            self._tray_hint_shown = True
            self.toast.show("البرنامج يعمل في الخلفية (أيقونات النظام المخفية)")

    def restore_from_tray(self) -> None:
        def show() -> None:
            self.deiconify()
            self.state("normal")
            self.lift()
            self.focus_force()
        self.post(show)

    def quit_app(self) -> None:
        def do_quit() -> None:
            if self._quitting:
                return
            if any(self._busy.values()) and self.state() == "withdrawn":
                self.deiconify()
            if any(self._busy.values()) and not messagebox.askokcancel("إغلاق البرنامج", "توجد عملية جارية. هل تريد الإغلاق وإلغاءها؟"):
                return
            self._quitting = True
            self.toast.dismiss()
            self.withdraw()  # the window disappears at once; cleanup continues behind it
            self.sorter_view.popup.withdraw()
            try:
                self.sorter.stop(wait=False)
                self.renamer.shutdown()
                self.tray.stop()
                if self.ipc:
                    self.ipc.stop()
            finally:
                self._destroy_when_idle(time.monotonic() + STOP_JOIN_SEC)
        self.post(do_quit)

    def _destroy_when_idle(self, deadline: float) -> None:
        """Let a running Excel job roll back and restore Excel, without blocking the event loop."""
        if self.sorter.alive and time.monotonic() < deadline:
            self.after(50, self._destroy_when_idle, deadline)
        else:
            self.destroy()

    def _toggle_theme(self) -> None:
        ctk.set_appearance_mode("dark" if ctk.get_appearance_mode() == "Light" else "light")
        theme.style_ttk()
        self.dashboard.render()

    def report_callback_exception(self, exc_type, exc_value, exc_tb) -> None:
        log.error("Unhandled UI error:\n%s", "".join(traceback.format_exception(exc_type, exc_value, exc_tb)))
        try:
            messagebox.showerror("خطأ غير متوقع", "حدث خطأ غير متوقع. تم تسجيل التفاصيل في ملف السجل.")
        except tk.TclError:
            pass


class HomePanel(ctk.CTkFrame):
    """Shown in the dashboard until the first comparison of this session."""

    def __init__(self, parent, app: MizanApp) -> None:
        super().__init__(parent, fg_color="transparent")
        self.app = app
        head = ctk.CTkFrame(self, fg_color="transparent")
        head.pack(fill="x", pady=(0, 10))
        label(head, f"{theme.APP_NAME_AR}  {theme.APP_NAME_EN}", 24, True).pack(anchor="e")
        label(head, theme.APP_SUBTITLE, 13, muted=True).pack(anchor="e")

        button(self, "ابدأ مراجعة جديدة", lambda: self._go("matcher"), width=200, height=42).pack(anchor="e", pady=(0, 10))
        row = ctk.CTkFrame(self, fg_color="transparent")
        row.pack(fill="x")
        for i in range(3):
            row.grid_columnconfigure(i, weight=1, uniform="dash")
        self.stat: dict[str, ctk.CTkLabel] = {}
        specs = [
            ("sorter", "⚙", "أتمتة الإكسل", "تشغيل المراقبة", lambda: self._go("sorter")),
            ("renamer", "✎", "تسمية الـ PDF", "فتح الوحدة", lambda: self._go("renamer")),
            ("matcher", "⚖", "مراجعة الفواتير", "فتح الوحدة", lambda: self._go("matcher")),
        ]
        for col, (key, icon, title, action, cmd) in enumerate(specs):
            box = card(row)
            box.grid(row=0, column=col, sticky="nsew", padx=5)
            label(box, f"{icon}  {title}", 15, True).pack(fill="x", padx=14, pady=(12, 2))
            self.stat[key] = label(box, "", 12, muted=True)
            self.stat[key].pack(fill="x", padx=14)
            button(box, action, cmd, "neutral", width=130).pack(anchor="e", padx=14, pady=12)

        activity = card(self)
        activity.pack(fill="both", expand=True, pady=(10, 0))
        label(activity, "آخر العمليات", 14, True).pack(fill="x", padx=14, pady=(10, 4))
        self.activity_box = ctk.CTkFrame(activity, fg_color="transparent")
        self.activity_box.pack(fill="both", expand=True, padx=14, pady=(0, 10))
        self.refresh()

    def _go(self, page: str) -> None:
        self.app.show_page(page)

    def refresh(self) -> None:
        from modules import matcher_engine, renamer_engine
        svc = self.app.sorter
        self.stat["sorter"].configure(text="● المراقبة تعمل" if svc.running else "● المراقبة متوقفة")
        self.stat["renamer"].configure(
            text="قائمة كليك يمين: مفعّلة" if renamer_engine.is_context_menu_enabled() else "قائمة كليك يمين: غير مفعّلة")
        self.stat["matcher"].configure(text=f"عدد المراجعات المسجلة: {len(matcher_engine.load_history())}")
        for child in self.activity_box.winfo_children():
            child.destroy()
        recent = list(reversed(self.app.activity))[:6]
        if not recent:
            label(self.activity_box, "لا توجد عمليات بعد", 12, muted=True).pack(anchor="e", pady=6)
        for item in recent:
            label(self.activity_box, f"{item['time']}   •   {item['source']}   •   {item['text']}", 12).pack(fill="x", pady=2)


def parse_args(argv: list[str]) -> list[str]:
    parser = argparse.ArgumentParser(add_help=False)
    parser.add_argument("--rename", nargs="*", default=[])
    parser.add_argument("paths", nargs="*")
    known, _ = parser.parse_known_args(argv)
    return [p for p in (known.rename + known.paths) if p.lower().endswith(".pdf") and os.path.isfile(p)]


def main() -> int:
    pdfs = parse_args(sys.argv[1:])
    log.info("%s v%s (updated %s)", theme.APP_NAME_EN, theme.APP_VERSION, theme.APP_UPDATED)
    guard = SingleInstance()
    if not guard.acquire():
        log.info("Another instance is running; forwarding arguments")
        send_to_primary({"action": "rename", "paths": [os.path.abspath(p) for p in pdfs]} if pdfs else {"action": "show"})
        return 0
    app = MizanApp(pdfs)
    app.ipc = guard
    try:
        guard.start_server(app.handle_ipc)
    except OSError as exc:
        log.warning("IPC server unavailable: %s", exc)
    app.mainloop()
    return 0


if __name__ == "__main__":
    sys.exit(main())
