import copy
import datetime
import os
import re
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from typing import Callable, Dict, List, Optional, Tuple

import openpyxl
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table

# Optional Drag-and-Drop support for Windows/Tkinter
try:
    from tkinterdnd2 import DND_FILES, TkinterDnD

    HAS_DND = True
except ImportError:
    HAS_DND = False
    DND_FILES = None
    TkinterDnD = None


# ==============================================================================
# 1. Core SAP Excel Merger & Validator Engine (Pure openpyxl - NO pandas)
# ==============================================================================

EXPECTED_SHEET_NAME = "المبيعات"

ARABIC_MONTH_NAMES: Dict[int, str] = {
    1: "يناير",
    2: "فبراير",
    3: "مارس",
    4: "أبريل",
    5: "مايو",
    6: "يونيو",
    7: "يوليو",
    8: "أغسطس",
    9: "سبتمبر",
    10: "أكتوبر",
    11: "نوفمبر",
    12: "ديسمبر",
}

REQUIRED_SAP_COLUMNS: Dict[str, Tuple[str, ...]] = {
    "Document Number": (
        "document number",
        "رقم الفاتورة",
        "رقم المستند",
    ),
    "Posting Date": (
        "posting date",
        "document date",
        "تاريخ الفاتورة",
        "تاريخ الترحيل",
        "تاريخ المستند",
    ),
    "Vendor / Customer": (
        "vendor",
        "customer",
        "اسم المورد",
        "المورد",
        "اسم العميل",
        "العميل",
    ),
    "Amount": (
        "amount",
        "المبلغ الإجمالي",
        "المبلغ الاجمالي",
        "إجمالي",
        "اجمالي",
        "المبلغ الصافي",
    ),
    "Company Code": (
        "company code",
        "كود الشركة",
        "نوع المستند",
    ),
}

DATE_HEADER_CANDIDATES = (
    "تاريخ الفاتورة",
    "posting date",
    "document date",
    "invoice date",
    "تاريخ المستند",
    "تاريخ الترحيل",
)


def _normalize_ar_text(text: str) -> str:
    cleaned = text.strip().lower()
    cleaned = re.sub(r"[إأآا]", "ا", cleaned)
    cleaned = cleaned.replace("ى", "ي").replace("ة", "ه")
    cleaned = re.sub(r"\s+", " ", cleaned)
    return cleaned


def _normalize_header(value) -> str:
    if value is None:
        return ""
    return str(value).strip()


def _extract_headers(ws) -> List[str]:
    return [_normalize_header(ws.cell(1, c).value) for c in range(1, ws.max_column + 1)]


def _find_date_column_index(headers: List[str]) -> Optional[int]:
    norm_headers = [_normalize_ar_text(h) for h in headers]
    for candidate in DATE_HEADER_CANDIDATES:
        cand_norm = _normalize_ar_text(candidate)
        for idx, h in enumerate(norm_headers, start=1):
            if h == cand_norm:
                return idx
    for idx, h in enumerate(norm_headers, start=1):
        if "تاريخ" in h or "date" in h:
            return idx
    return None


def _parse_date_value(value) -> Optional[datetime.date]:
    if value is None:
        return None
    if isinstance(value, datetime.datetime):
        return value.date()
    if isinstance(value, datetime.date):
        return value

    text = str(value).strip()
    if not text:
        return None

    # DD.MM.YYYY / DD/MM/YYYY / DD-MM-YYYY
    m = re.search(r"\b(\d{1,2})[./-](\d{1,2})[./-](\d{4})\b", text)
    if m:
        day, month, year = int(m.group(1)), int(m.group(2)), int(m.group(3))
        try:
            return datetime.date(year, month, day)
        except ValueError:
            return None

    # YYYY-MM-DD / YYYY.MM.DD / YYYY/MM/DD
    m = re.search(r"\b(\d{4})[./-](\d{1,2})[./-](\d{1,2})\b", text)
    if m:
        year, month, day = int(m.group(1)), int(m.group(2)), int(m.group(3))
        try:
            return datetime.date(year, month, day)
        except ValueError:
            return None

    return None


def _extract_month_year_from_value(value) -> Optional[str]:
    parsed = _parse_date_value(value)
    if parsed:
        return f"{parsed.month:02d}-{parsed.year}"
    return None


def _extract_month_year_from_filename(filepath: str) -> str:
    name = os.path.basename(filepath)
    m = re.search(r"(20\d{2})[-_.](\d{1,2})", name)
    if m:
        year, month = int(m.group(1)), int(m.group(2))
        if 1 <= month <= 12:
            return f"{month:02d}-{year}"
    m = re.search(r"(\d{1,2})[-_.](20\d{2})", name)
    if m:
        month, year = int(m.group(1)), m.group(2)
        if 1 <= month <= 12:
            return f"{month:02d}-{year}"
    return datetime.date.today().strftime("%m-%Y")


def _month_sort_key_from_str(month_year: str) -> Tuple[int, int]:
    """Return (year, month) for ascending chronological sorting."""
    m = re.match(r"^(\d{2})-(\d{4})$", month_year.strip())
    if m:
        return (int(m.group(2)), int(m.group(1)))
    return (9999, 99)


def _looks_like_data_row(headers: List[str]) -> bool:
    non_empty = [h for h in headers if h]
    if not non_empty:
        return True
    data_like = 0
    for val in non_empty:
        if re.fullmatch(r"\d+(\.\d+)?", val):
            data_like += 1
        elif re.fullmatch(r"\d{1,2}[./-]\d{1,2}[./-]\d{4}", val):
            data_like += 1
    return (data_like / len(non_empty)) >= 0.5


def inspect_and_validate_sap_file(
    filepath: str,
    reference_sheet_name: Optional[str] = None,
    reference_headers: Optional[List[str]] = None,
) -> Dict:
    filename = os.path.basename(filepath)
    result = {
        "valid": False,
        "filename": filename,
        "filepath": filepath,
        "sheet_name": "",
        "headers": [],
        "missing_columns": [],
        "row_count": 0,
        "month": "",
        "month_num": 99,
        "year_num": 9999,
        "error": "",
    }

    if not filepath.lower().endswith(".xlsx"):
        result["error"] = f"الملف {filename} مش ملف SAP - الأعمدة مختلفة ومش هينفع يندمج"
        return result

    try:
        wb = openpyxl.load_workbook(filepath, data_only=True, read_only=True)
    except Exception:
        result["error"] = f"الملف {filename} مش ملف SAP - تعذر قراءة الملف"
        return result

    try:
        ws = wb.active
        result["sheet_name"] = ws.title

        expected_sheet = reference_sheet_name or EXPECTED_SHEET_NAME
        if _normalize_ar_text(ws.title) != _normalize_ar_text(expected_sheet):
            result["error"] = (
                f"الملف {filename} مش ملف SAP - الأعمدة مختلفة ومش هينفع يندمج\n"
                f"اسم الشيت مختلف: '{ws.title}' (المتوقع: '{expected_sheet}')"
            )
            return result

        first_row = next(ws.iter_rows(min_row=1, max_row=1), None)
        if not first_row:
            result["error"] = f"الملف {filename} مش ملف SAP - الملف فارغ"
            return result

        headers = [_normalize_header(cell.value) for cell in first_row]
        result["headers"] = headers

        if _looks_like_data_row(headers):
            result["error"] = (
                f"الملف {filename} مش ملف SAP - الأعمدة مختلفة ومش هينفع يندمج\n"
                f"الصف الأول يحتوي على بيانات وليس عناوين الأعمدة (Header)"
            )
            return result

        normalized_headers = {_normalize_ar_text(h) for h in headers if h}
        missing = []
        for req_name, aliases in REQUIRED_SAP_COLUMNS.items():
            norm_aliases = {_normalize_ar_text(a) for a in aliases}
            if not (normalized_headers & norm_aliases):
                missing.append(req_name)

        if missing:
            result["missing_columns"] = missing
            missing_text = "\n".join(f"العمود الناقص: {col}" for col in missing)
            result["error"] = (
                f"الملف {filename} مش ملف SAP - الأعمدة مختلفة ومش هينفع يندمج\n"
                f"{missing_text}"
            )
            return result

        if reference_headers is not None:
            ref_norm = [_normalize_ar_text(h) for h in reference_headers]
            cur_norm = [_normalize_ar_text(h) for h in headers]
            if cur_norm != ref_norm:
                result["error"] = (
                    f"الملف {filename} مش ملف SAP - الأعمدة مختلفة ومش هينفع يندمج"
                )
                return result

        date_col_idx = _find_date_column_index(headers)
        detected_month = None
        row_count = 0
        for row in ws.iter_rows(min_row=2, values_only=True):
            if any(v is not None and str(v).strip() != "" for v in row):
                row_count += 1
                if detected_month is None and date_col_idx and date_col_idx <= len(row):
                    detected_month = _extract_month_year_from_value(row[date_col_idx - 1])

        month_str = detected_month or _extract_month_year_from_filename(filepath)
        year_num, month_num = _month_sort_key_from_str(month_str)

        result["row_count"] = row_count
        result["month"] = month_str
        result["month_num"] = month_num
        result["year_num"] = year_num
        result["valid"] = True
        return result
    finally:
        wb.close()


def _copy_cell_style(src_cell, dst_cell) -> None:
    if src_cell.has_style:
        dst_cell.font = copy.copy(src_cell.font)
        dst_cell.fill = copy.copy(src_cell.fill)
        dst_cell.border = copy.copy(src_cell.border)
        dst_cell.alignment = copy.copy(src_cell.alignment)
        dst_cell.number_format = src_cell.number_format


def _is_row_empty(ws, row_idx: int, max_col: int) -> bool:
    for c in range(1, max_col + 1):
        val = ws.cell(row_idx, c).value
        if val is not None and str(val).strip() != "":
            return False
    return True


def _detect_style_source_col(headers: List[str]) -> int:
    for idx in range(len(headers), 0, -1):
        if headers[idx - 1]:
            return idx
    return len(headers)


def _build_unique_output_path(output_dir: str) -> str:
    """Build SAP_Merged_YYYY_MM_DD_HHMM.xlsx inside output_dir without overwriting."""
    os.makedirs(output_dir, exist_ok=True)
    timestamp = datetime.datetime.now().strftime("%Y_%m_%d_%H%M")
    base_name = f"SAP_Merged_{timestamp}"
    candidate = os.path.join(output_dir, f"{base_name}.xlsx")
    if not os.path.exists(candidate):
        return candidate

    version = 1
    while True:
        candidate = os.path.join(output_dir, f"{base_name}_v{version}.xlsx")
        if not os.path.exists(candidate):
            return candidate
        version += 1


def merge_sap_excel_files(
    filepaths: List[str],
    output_dir: Optional[str] = None,
    progress_callback: Optional[Callable[[int, int, str], None]] = None,
) -> Tuple[str, int, int]:
    """
    Merge 1..12 validated SAP .xlsx files into ONE single sheet .xlsx file:
    - Auto-sorts files by month (Jan -> Dec) from Posting Date.
    - Sorts all data rows ascending by Posting Date (keeping Month column aligned).
    - Preserves exact SAP formatting via openpyxl style copy.
    - Saves to Merged_Output/SAP_Merged_YYYY_MM_DD_HHMM.xlsx (with _v1, _v2... if needed).
    """
    if not filepaths:
        raise ValueError("No files selected.")
    if len(filepaths) > 12:
        raise ValueError("You can merge up to 12 files at a time.")

    # Pre-sort files by detected month from Posting Date (Jan -> Dec)
    file_meta = []
    for fp in filepaths:
        info = inspect_and_validate_sap_file(fp)
        file_meta.append((info["year_num"], info["month_num"], fp))
    file_meta.sort(key=lambda t: (t[0], t[1]))
    sorted_files = [t[2] for t in file_meta]

    total_files = len(sorted_files)
    first_file = sorted_files[0]

    template_wb = openpyxl.load_workbook(first_file, data_only=False)
    template_ws = template_wb.active
    template_sheet_name = template_ws.title

    # Keep ONLY the single SAP sheet
    for name in list(template_wb.sheetnames):
        if name != template_sheet_name:
            del template_wb[name]

    base_max_col = template_ws.max_column
    ref_headers = _extract_headers(template_ws)
    date_col_idx = _find_date_column_index(ref_headers)
    style_col_idx = _detect_style_source_col(ref_headers)
    month_col_idx = base_max_col + 1

    # Capture header row styles & column widths before clearing/rebuilding rows
    header_styles = [
        (
            template_ws.cell(1, c).value,
            copy.copy(template_ws.cell(1, c).font) if template_ws.cell(1, c).has_style else None,
            copy.copy(template_ws.cell(1, c).fill) if template_ws.cell(1, c).has_style else None,
            copy.copy(template_ws.cell(1, c).border) if template_ws.cell(1, c).has_style else None,
            copy.copy(template_ws.cell(1, c).alignment) if template_ws.cell(1, c).has_style else None,
            template_ws.cell(1, c).number_format if template_ws.cell(1, c).has_style else "General",
        )
        for c in range(1, base_max_col + 1)
    ]

    # Collect all rows across all sorted files as snapshots:
    # (sort_date, seq_idx, row_height, cells_snapshot[(val, font, fill, border, align, num_fmt)], month_str)
    collected_rows = []
    seq_counter = 0

    for file_idx, fp in enumerate(sorted_files, start=1):
        if progress_callback:
            progress_callback(file_idx, total_files, f"Merging file {file_idx} of {total_files}...")

        fallback_month = _extract_month_year_from_filename(fp)
        src_wb = openpyxl.load_workbook(fp, data_only=False)
        try:
            src_ws = src_wb.active
            for r in range(2, src_ws.max_row + 1):
                if _is_row_empty(src_ws, r, base_max_col):
                    continue

                date_val = src_ws.cell(r, date_col_idx).value if date_col_idx else None
                parsed_date = _parse_date_value(date_val)
                month_str = (
                    f"{parsed_date.month:02d}-{parsed_date.year}"
                    if parsed_date
                    else fallback_month
                )
                sort_key_date = parsed_date or datetime.date(9999, 12, 31)

                row_height = src_ws.row_dimensions[r].height
                cells_snap = []
                for c in range(1, base_max_col + 1):
                    sc = src_ws.cell(r, c)
                    cells_snap.append(
                        (
                            sc.value,
                            copy.copy(sc.font) if sc.has_style else None,
                            copy.copy(sc.fill) if sc.has_style else None,
                            copy.copy(sc.border) if sc.has_style else None,
                            copy.copy(sc.alignment) if sc.has_style else None,
                            sc.number_format if sc.has_style else "General",
                        )
                    )

                month_style_src = src_ws.cell(r, style_col_idx)
                month_style_snap = (
                    copy.copy(month_style_src.font) if month_style_src.has_style else None,
                    copy.copy(month_style_src.fill) if month_style_src.has_style else None,
                    copy.copy(month_style_src.border) if month_style_src.has_style else None,
                    copy.copy(month_style_src.alignment) if month_style_src.has_style else None,
                    month_style_src.number_format if month_style_src.has_style else "General",
                )

                collected_rows.append(
                    (sort_key_date, seq_counter, row_height, cells_snap, month_str, month_style_snap)
                )
                seq_counter += 1
        finally:
            src_wb.close()

    # Sort all data rows ascending by Posting Date (Jan -> Dec)
    collected_rows.sort(key=lambda item: (item[0], item[1]))

    # Clear existing rows > 1 in template_ws before writing sorted rows
    if template_ws.max_row > 1:
        template_ws.delete_rows(2, template_ws.max_row - 1)

    # Restore header row + add Month column at the end
    for c in range(1, base_max_col + 1):
        h_val, h_font, h_fill, h_border, h_align, h_fmt = header_styles[c - 1]
        hc = template_ws.cell(1, c, value=h_val)
        if h_font:
            hc.font = h_font
            hc.fill = h_fill
            hc.border = h_border
            hc.alignment = h_align
            hc.number_format = h_fmt

    month_header_cell = template_ws.cell(1, month_col_idx, value="Month")
    _copy_cell_style(template_ws.cell(1, style_col_idx), month_header_cell)
    template_ws.column_dimensions[get_column_letter(month_col_idx)].width = 14

    # Write sorted rows
    current_row = 1
    for sort_key_date, _, row_height, cells_snap, month_str, m_style in collected_rows:
        current_row += 1
        if row_height is not None:
            template_ws.row_dimensions[current_row].height = row_height

        for c in range(1, base_max_col + 1):
            val, c_font, c_fill, c_border, c_align, c_fmt = cells_snap[c - 1]
            dc = template_ws.cell(current_row, c, value=val)
            if c_font:
                dc.font = c_font
                dc.fill = c_fill
                dc.border = c_border
                dc.alignment = c_align
                dc.number_format = c_fmt

        mc = template_ws.cell(current_row, month_col_idx, value=month_str)
        m_font, m_fill, m_border, m_align, m_fmt = m_style
        if m_font:
            mc.font = m_font
            mc.fill = m_fill
            mc.border = m_border
            mc.alignment = m_align
            mc.number_format = m_fmt

    # Keep AutoFilter & Excel Tables working across all merged rows + Month col
    last_col_letter = get_column_letter(month_col_idx)
    if template_ws.auto_filter.ref:
        start_cell = template_ws.auto_filter.ref.split(":")[0]
        template_ws.auto_filter.ref = f"{start_cell}:{last_col_letter}{max(current_row, 1)}"

    if template_ws.tables:
        for tname in list(template_ws.tables.keys()):
            tbl: Table = template_ws.tables[tname]
            start_cell = tbl.ref.split(":")[0]
            tbl.ref = f"{start_cell}:{last_col_letter}{max(current_row, 1)}"

    # Save to separate folder: Merged_Output (never overwrite)
    if not output_dir:
        base_folder = os.path.dirname(os.path.abspath(first_file))
        output_dir = os.path.join(base_folder, "Merged_Output")

    output_path = _build_unique_output_path(output_dir)
    template_wb.save(output_path)
    template_wb.close()

    return output_path, total_files, len(collected_rows)


# ==============================================================================
# 2. Theme hook (inherits the host application's palette automatically)
# ==============================================================================
# Every colour / font used by the dialog is a semantic token. A token is either a single colour or a
# (light, dark) pair, which customtkinter resolves by itself when the appearance mode changes.
#   * standalone run  -> DEFAULT_TOKENS (the original SAP merger palette)
#   * inside the app  -> tokens are taken from core.theme automatically (see _app_tokens)
#   * custom host     -> call configure_theme(primary=("#123456", "#abcdef"), ...) before opening the dialog

import queue
import subprocess
import sys

try:
    import customtkinter as ctk
except ImportError:  # the dialog needs customtkinter (it is part of the application requirements)
    ctk = None

try:
    from core.log import get_logger

    _log = get_logger("sap_merger")
except Exception:  # standalone use
    import logging

    _log = logging.getLogger("sap_merger")

DEFAULT_TOKENS: Dict[str, object] = {
    "bg": ("#F5F7FA", "#16191D"),
    "card": ("#FFFFFF", "#21262B"),
    "card_alt": ("#EFF6FF", "#1B1F24"),
    "border": ("#DDE3E8", "#323A42"),
    "text": ("#1F2937", "#EAEFF3"),
    "muted": ("#6B7280", "#93A0AB"),
    "primary": ("#2563EB", "#3B82F6"),
    "primary_hover": ("#1D4ED8", "#60A5FA"),
    "success": ("#16A34A", "#30D158"),
    "danger": ("#DC2626", "#E5685B"),
    "danger_bg": ("#FEE2E2", "#3A2326"),
    "disabled": ("#9CA3AF", "#4B5560"),
    "font": "Segoe UI",
}
_theme_overrides: Dict[str, object] = {}


def configure_theme(**tokens) -> None:
    """Override any theme token (host-application hook)."""
    _theme_overrides.update(tokens)


def _app_tokens() -> Dict[str, object]:
    """Map the application's core.theme palette onto the merger's tokens (empty when not available)."""
    try:
        from core import theme as app
    except Exception:
        return {}
    return {
        "bg": app.C_BG, "card": app.C_CARD, "card_alt": app.C_CARD_ALT, "border": app.C_BORDER,
        "text": app.C_TEXT, "muted": app.C_MUTED, "primary": app.C_PRIMARY,
        "primary_hover": app.C_PRIMARY_HOVER, "success": app.C_GREEN, "danger": app.C_DANGER,
        "disabled": app.C_MUTED, "font": app.FONT,
    }


def get_theme() -> Dict[str, object]:
    tokens = dict(DEFAULT_TOKENS)
    tokens.update(_app_tokens())
    tokens.update(_theme_overrides)
    return tokens


# ==============================================================================
# 3. Helpers: open the merged workbook, collapsible log panel, completion dialog
# ==============================================================================

def open_file_with_default_app(path: str, log: Optional[Callable[[str], None]] = None) -> bool:
    """Open `path` with the OS default application. Every failure is reported through `log`."""
    def report(message: str) -> None:
        _log.error("Open merged file failed: %s", path)
        if log:
            log(message)

    if not path or not os.path.isfile(path):
        report(f"تعذر فتح الملف: الملف غير موجود أو تم نقله أو حذفه ({path})")
        return False
    try:
        if sys.platform == "win32":
            os.startfile(path)  # type: ignore[attr-defined]
        elif sys.platform == "darwin":
            subprocess.Popen(["open", path])
        else:
            subprocess.Popen(["xdg-open", path])
        return True
    except PermissionError:
        report(f"تعذر فتح الملف: لا توجد صلاحية أو الملف مقفل بواسطة برنامج آخر ({path})")
    except OSError as exc:
        report(f"تعذر فتح الملف ({path}): {exc}")
    return False


class _LogPanel(ctk.CTkFrame if ctk else object):  # type: ignore[misc]
    """Collapsible log panel: same look and behaviour as the application's operations log, never truncates."""

    def __init__(self, parent, tokens: Dict[str, object]):
        super().__init__(parent, fg_color=tokens["card"], corner_radius=12, border_width=1,
                         border_color=tokens["border"])
        self._tokens = tokens
        self._open = False
        head = ctk.CTkFrame(self, fg_color="transparent")
        head.pack(fill="x", padx=10, pady=4)
        self.toggle_btn = ctk.CTkButton(
            head, text="▸ سجل العمليات", width=140, height=26, corner_radius=8, command=self.toggle,
            fg_color=tokens["card_alt"], hover_color=tokens["border"], text_color=tokens["text"],
            font=ctk.CTkFont(tokens["font"], 13, "bold"))
        self.toggle_btn.pack(side="right")
        self.hint = ctk.CTkLabel(head, text="", anchor="e", justify="right", text_color=tokens["muted"],
                                 font=ctk.CTkFont(tokens["font"], 11))
        self.hint.pack(side="right", padx=10)
        self.box = ctk.CTkTextbox(self, height=110, wrap="word", font=ctk.CTkFont(tokens["font"], 12))
        self.box.configure(state="disabled")

    def toggle(self, force: Optional[bool] = None) -> None:
        self._open = (not self._open) if force is None else force
        if self._open:
            self.box.pack(fill="x", padx=10, pady=(0, 8))
            self.toggle_btn.configure(text="▾ سجل العمليات")
        else:
            self.box.pack_forget()
            self.toggle_btn.configure(text="▸ سجل العمليات")

    def write(self, text: str, open_panel: bool = False) -> None:
        """Append one full line (no truncation; only the one-line hint is shortened)."""
        self.box.configure(state="normal")
        self.box.insert("end", f"[{datetime.datetime.now():%H:%M:%S}] {text}\n")
        self.box.see("end")
        self.box.configure(state="disabled")
        self.hint.configure(text=text[:70] + ("…" if len(text) > 70 else ""))
        if open_panel and not self._open:
            self.toggle(True)


class _MergeDoneDialog(ctk.CTkToplevel if ctk else object):  # type: ignore[misc]
    """Completion dialog with the «فتح الملف المدموج» action."""

    def __init__(self, parent, tokens: Dict[str, object], summary: str, out_path: str,
                 on_open: Callable[[], None]):
        super().__init__(parent)
        self.title("تم الدمج بنجاح")
        self.geometry("520x300")
        self.resizable(False, False)
        self.configure(fg_color=tokens["bg"])
        self.transient(parent)
        saved_name = os.path.basename(out_path)
        body = ctk.CTkFrame(self, fg_color=tokens["card"], corner_radius=12, border_width=1,
                            border_color=tokens["border"])
        body.pack(fill="both", expand=True, padx=16, pady=(16, 8))
        for text, size, bold, color in (
            ("✔  تم الدمج بنجاح", 16, True, tokens["success"]),
            (f"تم حفظ الملف باسم: {saved_name}", 13, True, tokens["text"]),
            (summary, 12, False, tokens["text"]),
            (f"المسار:\n{out_path}", 11, False, tokens["muted"]),
        ):
            ctk.CTkLabel(body, text=text, anchor="e", justify="right", wraplength=470, text_color=color,
                         font=ctk.CTkFont(tokens["font"], size, "bold" if bold else "normal")
                         ).pack(fill="x", padx=14, pady=(10, 0))
        row = ctk.CTkFrame(self, fg_color="transparent")
        row.pack(fill="x", padx=16, pady=(0, 14))
        ctk.CTkButton(row, text="فتح الملف المدموج", width=170, height=36, corner_radius=8,
                      fg_color=tokens["primary"], hover_color=tokens["primary_hover"], text_color="#FFFFFF",
                      font=ctk.CTkFont(tokens["font"], 13, "bold"), command=on_open).pack(side="right")
        ctk.CTkButton(row, text="إغلاق", width=100, height=36, corner_radius=8, command=self.destroy,
                      fg_color=tokens["card_alt"], hover_color=tokens["border"], text_color=tokens["text"],
                      font=ctk.CTkFont(tokens["font"], 13, "bold")).pack(side="right", padx=8)
        self.after(150, self.lift)


# ==============================================================================
# 4. Dialog (themed, fixed merge button, drag-drop lock, auto month sort, open merged file)
# ==============================================================================

IDLE_STATUS = "بالضغط على زر بدء الدمج سيقوم النظام بإنشاء ملف إكسيل مجمع جديد"
_ACTIVE_DIALOG: Optional["SAPMergerDialog"] = None


class SAPMergerDialog(ctk.CTkToplevel if ctk else object):  # type: ignore[misc]
    def __init__(self, parent=None, on_merged: Optional[Callable[[str, str], None]] = None):
        if ctk is None:
            raise RuntimeError("customtkinter is required for the SAP merger window")
        super().__init__(parent)
        self._tk = get_theme()
        self.title("SAP Excel Merger")
        self.geometry("820x760")
        self.minsize(740, 640)
        self.configure(fg_color=self._tk["bg"])
        if parent is not None:
            self.transient(parent)

        self._on_merged = on_merged
        self.file_items: List[Dict] = []
        self._is_running = False
        self._last_output: Optional[str] = None
        self._dnd_native = None
        self._dnd_registered = False
        self._queue: "queue.Queue[tuple]" = queue.Queue()
        self._pump_job = None
        self._closed = False

        self._build_ui()
        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self._pump_job = self.after(80, self._pump)
        self.after(250, self._enable_drop)
        self.after(200, self.lift)

    # ------------------------------------------------------------------ small widget helpers
    def _font(self, size: int, bold: bool = False):
        return ctk.CTkFont(self._tk["font"], size, "bold" if bold else "normal")

    def _label(self, parent, text="", size=12, bold=False, color="text", **kw):
        kw.setdefault("anchor", "e")
        kw.setdefault("justify", "right")
        return ctk.CTkLabel(parent, text=text, text_color=self._tk[color], font=self._font(size, bold), **kw)

    def _button(self, parent, text, command, kind="neutral", width=120, **kw):
        t = self._tk
        colors = {
            "primary": (t["primary"], t["primary_hover"], "#FFFFFF"),
            "neutral": (t["card_alt"], t["border"], t["text"]),
        }[kind]
        kw.setdefault("height", 34)
        return ctk.CTkButton(parent, text=text, command=command, width=width, corner_radius=8,
                             fg_color=colors[0], hover_color=colors[1], text_color=colors[2],
                             text_color_disabled=t["muted"], font=self._font(13, True), **kw)

    def _card(self, parent, **kw):
        t = self._tk
        return ctk.CTkFrame(parent, fg_color=t["card"], corner_radius=12, border_width=1,
                            border_color=t["border"], **kw)

    # ------------------------------------------------------------------ UI
    def _build_ui(self) -> None:
        t = self._tk
        header = self._card(self)
        header.pack(fill="x", padx=16, pady=(14, 0))
        self._label(header, "SAP Excel Merger", 20, True).pack(fill="x", padx=14, pady=(10, 0))
        self._label(
            header,
            "دمج ملفات الساب الشهرية في ملف واحد بنفس التنسيق الأصلي مع الترتيب التلقائي للشهور والحفاظ على جميع البيانات",
            11, color="muted", wraplength=760,
        ).pack(fill="x", padx=14, pady=(0, 10))

        # Big drag & drop zone
        self.drop_zone = ctk.CTkFrame(self, fg_color=t["card_alt"], corner_radius=12, border_width=2,
                                      border_color=t["primary"], height=96)
        self.drop_zone.pack(fill="x", padx=16, pady=(10, 6))
        self.drop_zone.pack_propagate(False)
        self.drop_title_lbl = self._label(self.drop_zone, "اسحب ملفات SAP هنا", 16, True, "primary", anchor="center")
        self.drop_title_lbl.pack(expand=True, pady=(14, 0))
        sub_text = "(.xlsx فقط)" if (sys.platform == "win32" or HAS_DND) else "استخدم زر «اختر ملفات»"
        self.drop_sub_lbl = self._label(self.drop_zone, sub_text, 11, color="muted", anchor="center")
        self.drop_sub_lbl.pack(pady=(0, 12))

        # Toolbar
        toolbar = ctk.CTkFrame(self, fg_color="transparent")
        toolbar.pack(fill="x", padx=16, pady=4)
        self.select_btn = self._button(toolbar, "اختر ملفات", self._select_files, "primary", 110)
        self.select_btn.pack(side="right")
        self.select_all_btn = self._button(toolbar, "تحديد الكل", lambda: self._set_all(True), width=90)
        self.select_all_btn.pack(side="right", padx=6)
        self.clear_all_btn = self._button(toolbar, "إلغاء الكل", lambda: self._set_all(False), width=90)
        self.clear_all_btn.pack(side="right")
        self.clear_list_btn = self._button(toolbar, "مسح القائمة", self._clear_list, width=100)
        self.clear_list_btn.pack(side="left")
        self.count_var = tk.StringVar(value="تم اختيار 0 ملفات")
        ctk.CTkLabel(toolbar, textvariable=self.count_var, text_color=t["text"], font=self._font(12, True)
                     ).pack(side="left", padx=16)

        # Column header bar + list
        col_bar = ctk.CTkFrame(self, fg_color=t["border"], corner_radius=8, height=28)
        col_bar.pack(fill="x", padx=16, pady=(2, 0))
        for text, width in (("الترتيب", 110), ("✓  اسم الملف", 270), ("الشهر", 80), ("الصفوف", 70), ("الحالة", 110)):
            self._label(col_bar, text, 11, True, width=width).pack(side="right", padx=2, pady=3)

        self.list_frame = ctk.CTkScrollableFrame(self, fg_color=t["card"], corner_radius=12, border_width=1,
                                                 border_color=t["border"], height=170)
        self.list_frame.pack(fill="both", expand=True, padx=16, pady=(0, 6))
        self._refresh_list()

        # Progress
        prog = ctk.CTkFrame(self, fg_color="transparent")
        prog.pack(fill="x", padx=16, pady=(2, 0))
        self.status_var = tk.StringVar(value=IDLE_STATUS)
        ctk.CTkLabel(prog, textvariable=self.status_var, text_color=t["text"], font=self._font(12),
                     anchor="e", justify="right", wraplength=780).pack(fill="x")
        self.progress = ctk.CTkProgressBar(prog, height=8, progress_color=t["primary"])
        self.progress.set(0)
        self.progress.pack(fill="x", pady=(4, 6))

        # Fixed-position action footer (the merge button never moves or resizes)
        footer = ctk.CTkFrame(self, fg_color="transparent", height=48)
        footer.pack(fill="x", padx=16, pady=(0, 4))
        footer.pack_propagate(False)
        self.merge_btn = self._button(footer, "ابدأ الدمج", self._start_merge, "primary", 170,
                                      height=44)
        self.merge_btn.pack(side="right")
        self.open_btn = self._button(footer, "فتح الملف المدموج", self._open_merged, "neutral", 170, height=44)
        # packed only once a merged file exists (see _show_open_button)
        self._label(footer, "SAP Excel Merger  |  Merged_Output", 11, color="muted").pack(side="left", anchor="s")

        # Collapsible log panel (same style as the application's operations log)
        self.log_panel = _LogPanel(self, t)
        self.log_panel.pack(fill="x", padx=16, pady=(0, 12))

    # ------------------------------------------------------------------ logging
    def _log(self, text: str, level: str = "info", open_panel: bool = False) -> None:
        """Write a full line to the log panel and an English mirror to the Python log."""
        if not self._closed:
            self.log_panel.write(text, open_panel)
        getattr(_log, "error" if level == "error" else "info")("SAP merger: %s", text.replace("\n", " | "))

    # ------------------------------------------------------------------ drag & drop (locked while merging)
    def _enable_drop(self) -> None:
        if self._closed:
            return
        if sys.platform == "win32":
            try:
                from core.dnd import enable_windows_drag_drop
                self._dnd_native = enable_windows_drag_drop(self, self._on_native_drop)
            except Exception as exc:
                self._log(f"تعذر تفعيل السحب والإفلات: {exc}", "error")
        elif HAS_DND:
            try:
                self.drop_zone.drop_target_register(DND_FILES)
                self.drop_zone.dnd_bind("<<Drop>>", self._on_drop_files)
                self._dnd_registered = True
            except Exception:
                self._dnd_registered = False

    def _set_native_drop(self, enabled: bool) -> None:
        hook = self._dnd_native
        if not hook or sys.platform != "win32":
            return
        try:
            import ctypes
            ctypes.windll.shell32.DragAcceptFiles(ctypes.c_void_p(int(hook["hwnd"])), 1 if enabled else 0)
        except Exception as exc:
            _log.debug("DragAcceptFiles toggle failed: %s", exc)

    def _set_drop_zone_enabled(self, enabled: bool) -> None:
        t = self._tk
        if enabled:
            self.drop_zone.configure(fg_color=t["card_alt"], border_color=t["primary"])
            self.drop_title_lbl.configure(text="اسحب ملفات SAP هنا", text_color=t["primary"])
        else:
            self.drop_zone.configure(fg_color=t["border"], border_color=t["disabled"])
            self.drop_title_lbl.configure(text="جاري الدمج — تم تعطيل السحب والإفلات مؤقتاً", text_color=t["muted"])
        self._set_native_drop(enabled)

    def _on_native_drop(self, paths: List[str]) -> None:
        if self._is_running:
            self._log("تم تجاهل الملفات المسقطة لأن الدمج جارٍ الآن")
            return
        self._process_incoming_files(list(paths))

    def _on_drop_files(self, event) -> None:  # tkinterdnd2 path (non-Windows / standalone)
        if self._is_running:
            return
        self._process_incoming_files(list(self.tk.splitlist(event.data)))

    def _set_controls_state(self, running: bool) -> None:
        self._is_running = running
        state = "disabled" if running else "normal"
        self.merge_btn.configure(state=state, text="جاري الدمج..." if running else "ابدأ الدمج",
                                 fg_color=self._tk["disabled"] if running else self._tk["primary"])
        for btn in (self.select_btn, self.select_all_btn, self.clear_all_btn, self.clear_list_btn, self.open_btn):
            btn.configure(state=state)
        self._set_drop_zone_enabled(not running)

    # ------------------------------------------------------------------ file intake, validation, month sort
    def _select_files(self) -> None:
        if self._is_running:
            return
        paths = filedialog.askopenfilenames(parent=self, title="اختر ملفات SAP Excel",
                                            filetypes=[("Excel Files", "*.xlsx")])
        if paths:
            self._process_incoming_files(list(paths))

    def _process_incoming_files(self, paths: List[str]) -> None:
        existing = {item["filepath"] for item in self.file_items}
        ref_sheet = self.file_items[0]["sheet_name"] if self.file_items else None
        ref_headers = self.file_items[0]["headers"] if self.file_items else None
        added_valid = 0
        invalid_errors: List[str] = []

        for fp in paths:
            if fp in existing:
                continue
            if len(self.file_items) >= 12:
                self._log("الحد الأقصى هو 12 ملف فقط.", "error", True)
                messagebox.showwarning("تنبيه", "الحد الأقصى هو 12 ملف فقط.", parent=self)
                break
            info = inspect_and_validate_sap_file(fp, ref_sheet, ref_headers)
            if not info["valid"]:
                invalid_errors.append(info["error"])
                self._log(info["error"], "error", True)
                continue
            if ref_sheet is None:
                ref_sheet = info["sheet_name"]
                ref_headers = info["headers"]
            info["var"] = tk.BooleanVar(value=True)
            self.file_items.append(info)
            existing.add(fp)
            added_valid += 1
            self._log(f"تمت إضافة الملف {info['filename']} — الشهر {info['month']} — عدد الصفوف {info['row_count']:,}")

        # Auto-sort by Posting Date month (Jan -> Dec)
        self.file_items.sort(key=lambda item: (item["year_num"], item["month_num"], item["filename"]))
        self._refresh_list()

        if invalid_errors:
            if added_valid == 0 and len(self.file_items) == 0:
                msg = "مفيش ولا ملف SAP صالح للدمج\n\n" + "\n\n".join(invalid_errors)
            else:
                msg = "\n\n".join(invalid_errors)
            messagebox.showerror("ملف غير صالح", msg, parent=self)

    # ------------------------------------------------------------------ list display
    def _refresh_list(self) -> None:
        t = self._tk
        for w in self.list_frame.winfo_children():
            w.destroy()
        self.count_var.set(f"تم اختيار {len(self.file_items)} ملفات")

        if not self.file_items:
            self._label(self.list_frame, "لم يتم إضافة أي ملفات بعد.", 12, color="muted", anchor="center"
                        ).pack(fill="x", pady=24)
            return

        for idx, item in enumerate(self.file_items, start=1):
            row = ctk.CTkFrame(self.list_frame, fg_color="transparent")
            row.pack(fill="x", pady=2)
            month_label = ARABIC_MONTH_NAMES.get(item["month_num"], item["month"])
            self._label(row, f"{idx} - {month_label}", 12, True, "primary", width=110).pack(side="right", padx=2)
            ctk.CTkCheckBox(
                row, text=item["filename"], variable=item["var"], width=270, fg_color=t["primary"],
                text_color=t["text"], font=self._font(12), checkbox_width=18, checkbox_height=18,
                state="disabled" if self._is_running else "normal",
            ).pack(side="right", padx=2)
            self._label(row, item["month"], 12, width=80, anchor="center").pack(side="right", padx=2)
            self._label(row, f"{item['row_count']:,}", 12, width=70, anchor="center").pack(side="right", padx=2)
            self._label(row, "✓ ملف SAP سليم", 11, True, "success", width=110, anchor="center"
                        ).pack(side="right", padx=2)
            ctk.CTkButton(
                row, text="X", width=30, height=26, corner_radius=6, fg_color=t["danger_bg"],
                hover_color=t["border"], text_color=t["danger"], font=self._font(11, True),
                state="disabled" if self._is_running else "normal",
                command=lambda i=idx - 1: self._remove_item(i),
            ).pack(side="left", padx=4)

    def _remove_item(self, index: int) -> None:
        if self._is_running:
            return
        if 0 <= index < len(self.file_items):
            removed = self.file_items.pop(index)
            self._log(f"تمت إزالة الملف {removed['filename']} من القائمة")
            self._refresh_list()

    def _set_all(self, value: bool) -> None:
        if self._is_running:
            return
        for item in self.file_items:
            item["var"].set(value)

    def _clear_list(self) -> None:
        if self._is_running:
            return
        self.file_items.clear()
        self._refresh_list()
        self.progress.set(0)
        self.status_var.set(IDLE_STATUS)
        self._log("تم مسح قائمة الملفات")

    # ------------------------------------------------------------------ merge execution
    def _start_merge(self) -> None:
        if self._is_running:
            return
        selected = [item["filepath"] for item in self.file_items if item["var"].get()]
        if not selected:
            self._log("مفيش ولا ملف SAP صالح للدمج.", "error", True)
            messagebox.showwarning("تنبيه", "مفيش ولا ملف SAP صالح للدمج.", parent=self)
            return

        self._set_controls_state(True)
        self._refresh_list()
        self.progress.set(0)
        self.status_var.set(f"Merging file 1 of {len(selected)}...")
        self._log(f"بدء الدمج: {len(selected)} ملف", open_panel=True)

        def on_progress(current: int, total: int, message: str) -> None:
            self._queue.put(("progress", current, total, message))

        def worker() -> None:
            try:
                out_path, num_files, total_rows = merge_sap_excel_files(selected, progress_callback=on_progress)
                self._queue.put(("success", f"Merged {num_files} files, Total Rows: {total_rows:,}", out_path))
            except Exception as exc:
                self._queue.put(("error", str(exc)))

        threading.Thread(target=worker, daemon=True, name="sap-merge").start()

    def _pump(self) -> None:
        """Apply worker messages on the UI thread (the worker never touches widgets)."""
        if self._closed:
            return
        try:
            while True:
                kind, *args = self._queue.get_nowait()
                if kind == "progress":
                    current, total, message = args
                    self.progress.set(current / max(total, 1))
                    self.status_var.set(message)
                    self._log(message)
                elif kind == "success":
                    self._on_success(*args)
                elif kind == "error":
                    self._on_error(*args)
        except queue.Empty:
            pass
        self._pump_job = self.after(80, self._pump)

    def _on_success(self, summary: str, out_path: str) -> None:
        self._set_controls_state(False)
        self._refresh_list()
        self.progress.set(1)
        self._last_output = out_path
        saved_name = os.path.basename(out_path)
        self.status_var.set(f"{summary}  |  تم حفظ الملف باسم: {saved_name}")
        self._log(summary)
        self._log(f"تم حفظ الملف باسم: {saved_name}", open_panel=True)
        self._log(f"المسار: {out_path}")
        self._show_open_button()
        if self._on_merged:
            try:
                self._on_merged(summary, out_path)
            except Exception as exc:  # a host callback must never break the dialog
                _log.error("on_merged callback failed: %s", exc)
        _MergeDoneDialog(self, self._tk, summary, out_path, self._open_merged)

    def _on_error(self, error_msg: str) -> None:
        self._set_controls_state(False)
        self._refresh_list()
        self.status_var.set(f"Error: {error_msg}")
        self._log(f"خطأ في الدمج: {error_msg}", "error", True)
        messagebox.showerror("خطأ في الدمج", error_msg, parent=self)

    # ------------------------------------------------------------------ open merged file
    def _show_open_button(self) -> None:
        if not self.open_btn.winfo_ismapped():
            self.open_btn.pack(side="right", padx=8)
        self.open_btn.configure(state="normal")

    def _open_merged(self) -> None:
        if not self._last_output:
            self._log("لا يوجد ملف مدموج لفتحه بعد", "error", True)
            return
        if open_file_with_default_app(self._last_output, lambda m: self._log(m, "error", True)):
            self._log(f"تم فتح الملف المدموج: {os.path.basename(self._last_output)}")

    # ------------------------------------------------------------------ closing
    def _on_close(self) -> None:
        global _ACTIVE_DIALOG
        if self._is_running:
            messagebox.showwarning("الدمج جارٍ", "انتظر حتى ينتهي الدمج ثم أغلق النافذة.", parent=self)
            return
        self._closed = True
        if self._pump_job is not None:
            try:
                self.after_cancel(self._pump_job)
            except Exception:
                pass
        if self._dnd_native:
            try:
                self._dnd_native["restore"]()
            except Exception:
                pass
        if _ACTIVE_DIALOG is self:
            _ACTIVE_DIALOG = None
        self.destroy()


def open_sap_merger_window(parent=None, on_merged: Optional[Callable[[str, str], None]] = None) -> "SAPMergerDialog":
    """Open the merger (a second call just brings the existing window to the front)."""
    global _ACTIVE_DIALOG
    if _ACTIVE_DIALOG is not None:
        try:
            if _ACTIVE_DIALOG.winfo_exists():
                _ACTIVE_DIALOG.deiconify()
                _ACTIVE_DIALOG.lift()
                _ACTIVE_DIALOG.focus_force()
                return _ACTIVE_DIALOG
        except Exception:
            pass
    _ACTIVE_DIALOG = SAPMergerDialog(parent, on_merged)
    return _ACTIVE_DIALOG


if __name__ == "__main__":
    root = ctk.CTk()
    root.withdraw()
    dlg = open_sap_merger_window(root)
    dlg.protocol("WM_DELETE_WINDOW", root.destroy)
    root.mainloop()
