# ميزان | Mizan

Install (Windows, Python 3.10+):

    pip install -r requirements.txt

Run:

    python main.py

Structure:

    main.py                      shell: icon rail sidebar, dashboard, footer, tray, drag & drop, IPC
    core/                        paths, logging, single instance, toast, tray, drag & drop, UI helpers
    modules/matcher_engine.py    invoice matching engine (Decimal logic, reports, history)
    modules/matcher_view.py      matching page
    modules/renamer_engine.py    PDF renaming: templates, translation + cache, undo, context menu
    modules/renamer_view.py      renaming page
    modules/sorter_engine.py     Excel automation (xlwings) + background monitor service
    modules/sorter_view.py       automation page
    modules/sorter_popup.py      floating "file detected" popup (run now / dismiss)

Data lives in %APPDATA%\Mizan (history, reviews, translation cache, undo log, mizan.log).
Optional: fill CODE_COLUMNS_TO_TINT / CODE_COLUMNS_TO_HIDE in modules/sorter_engine.py.
