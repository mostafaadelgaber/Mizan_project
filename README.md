# ميزان | Mizan

Install (Windows, Python 3.10+):

    pip install -r requirements.txt

Run:

    python main.py

Structure:

    version.py                   single source of the app version (see VERSIONING.md)
    bump_version.py              bump patch/minor/major + git pre-commit hook
    main.py                      shell: icon rail sidebar, dashboard, footer, tray, drag & drop, IPC
    core/                        paths, logging, single instance, toast, tray, drag & drop, UI helpers
    modules/matcher_engine.py    invoice matching engine (Decimal logic, reports, history)
    modules/matcher_view.py      matching page
    modules/renamer_engine.py    PDF renaming: templates, translation + cache, undo, context menu
    modules/renamer_view.py      renaming page
    modules/sorter_engine.py     Excel automation (xlwings) + background monitor service
    modules/sorter_view.py       automation page
    modules/word_report.py       short Word (.docx) summary of each comparison (python-docx)
    modules/zip_intake.py        eInvoices.zip: Downloads watcher, ZIP validation, safe PDF extraction
    modules/translation.py       EN->AR translation (library -> web API -> local dictionary), cached
    modules/sorter_popup.py      floating "file detected" popup (run now / dismiss)

Data lives in %APPDATA%\Mizan (history, reviews, translation cache, undo log, mizan.log).
Optional: fill CODE_COLUMNS_TO_TINT / CODE_COLUMNS_TO_HIDE in modules/sorter_engine.py.

Version: see version.py (currently shown in the window title and the footer). After every change run `python bump_version.py patch`.

Tests: `python -m unittest discover -s tests -v` (purchase-invoice matching: similar numbers, leading zeros,
missing/duplicate invoices, name and tax-id differences, formatting differences, row order, gaps in the middle).

Build the exe (Windows): double-click `build_exe.bat` (uses `Mizan.spec` and `Icon.ico`) -> `dist\Mizan.exe`.

SAP merger: `modules/sap_excel_merger.py` (button «دمج ملفات SAP» on the matcher page). Engine = pure openpyxl;
the dialog takes its palette from core.theme (override with `configure_theme(...)`).

Changes per version: see CHANGELOG.md.
