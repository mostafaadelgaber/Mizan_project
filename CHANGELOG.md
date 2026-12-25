# Changelog

## 1.9 (2026-12-25)

- New visual identity from the reference dashboard: icon rail on the right, white frame, pastel KPI cards, Cairo font (bundled, OFL), themed dialogs and tables.
- Dashboard for every comparison mode: KPIs, status chart, full list of differences (search / filter / sort), matched, monthly, log, side-by-side invoice details, net total and VAT breakdown, CSV export.
- New logo and Icon.ico (tools/make_logo.py).
- Reports go to Documents\المراجعة with names by side, mode, sources and time; existing files are never overwritten.
- "Open Excel / Word automatically" settings, off by default and remembered.
- Faster sales comparison (4,000 invoices: 13.2 s -> 1.4 s on Linux) with identical results.
- Renamer no longer drops the first English word of a company name that has no registration number.

## 1.8.1 (2026-12-24)

- Build: `Mizan.spec` is now in the repository (`*.spec` in .gitignore had excluded it, so a fresh clone could not run `build_exe.bat`).

## 1.8 (2026-12-24)

- Close: the window hides at once and the Excel monitor is stopped without blocking the UI (8.0 s -> 0.14 s with the monitor on, measured on Linux).
- Excel monitor is OFF at startup.
- Drag & drop: no Tk calls inside the Windows window procedure; a file dropped on a tile fills that tile, otherwise its headers choose SAP / e-invoice / dump. Rejected files are logged.
- SAP vs e-invoice: party name and tax id are always compared (sales: buyer <-> customer, purchases: seller <-> supplier).
- SAP vs e-invoice: e-invoice total + withholding tax == SAP total is logged as information, not a difference.
- SAP vs dump: legal-form words (شركة، مؤسسة، ش.م.م، ذ.م.م) no longer make two names differ.
- Optional EN -> AR name translation (off by default; sends names to Google, falls back to the local dictionary).
- Report: discount / fee columns shown when either side has them, thick box around each compared pair, matching totals in green, more header aliases.
- Reports are saved atomically (temp file, then rename).
- Tests: tests/test_v18_rules.py (44 tests in total).
