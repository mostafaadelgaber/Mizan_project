# -*- mode: python ; coding: utf-8 -*-
# PyInstaller spec for Mizan (single-file windowed exe, icon: Icon.ico)
#   build:  pyinstaller --noconfirm --clean Mizan.spec      (or run build_exe.bat)
from PyInstaller.utils.hooks import collect_all

datas, binaries, hiddenimports = [("Icon.ico", "."), ("assets", "assets")], [], []
for package in ("customtkinter", "xlwings", "deep_translator", "docx", "pystray"):
    try:
        pkg_datas, pkg_binaries, pkg_hidden = collect_all(package)
    except Exception:
        continue  # optional package that is not installed: the app has a fallback for it
    datas += pkg_datas
    binaries += pkg_binaries
    hiddenimports += pkg_hidden

hiddenimports += [
    "pythoncom", "pywintypes", "win32com", "win32com.client", "win32timezone",
    "pystray._win32", "PIL._tkinter_finder", "openpyxl.cell._writer",
]

a = Analysis(
    ["main.py"],
    pathex=["."],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    runtime_hooks=[],
    excludes=["tests", "pytest", "matplotlib", "scipy", "IPython"],
    noarchive=False,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name="Mizan",
    icon="Icon.ico",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    runtime_tmpdir=None,
    console=False,          # set True to see the English console messages while debugging
    disable_windowed_traceback=False,
)
