# CONTEXT – Digonto Sheets

> Read this first. It says what this repo is and the rules for working in it.
> Status, version and open work are in [PROJECT_NOTES.md](PROJECT_NOTES.md).

## What it is
**Digonto Sheets** – Spreadsheets with formulas, charts, XLSX and CSV.

One of the Digonto (দিগন্ত) programs by Razaur (GitHub org **digontodev**, site digonto.dev).
Free and open source (AGPL-3.0-or-later), works fully offline: no account, no tracking, no self-update over the internet.
It is a default app of **DigontoOS** (our Debian 13 + GNOME desktop) and also runs on Windows 10/11, macOS 13+ (Intel and M chip) and Ubuntu 24.04+ / Debian 13+.

## Tech
- Python 3.12 + PySide6 (Qt 6). Entry point: `digonto_sheets.py`.
- Import check used by the builder: `import PySide6.QtWidgets; import sheetkit.formula, sheetkit.model, sheetkit.grid`
- Debian packages the .deb depends on: libxcb-cursor0
- Package name on Linux: `digonto-sheets` (desktop id = package name, WM class `digonto-sheets`).

## Structure
- `digonto_sheets.py` (2419 lines) **(entry point)** – Digonto Sheets - spreadsheets with formulas, charts, XLSX and CSV. PySide6 only.
- `digonto_ui.py` (1652 lines) – shared Digonto look (colours, glass, buttons, gear) – same file in every app
- `digonto_frame.py` (2032 lines) – frameless glass window: round macOS-style buttons, move/resize/snap, top-bar menus, `_GlassPopups`
- `digonto_office.py` (261 lines) – shared office helpers (Write + Sheets)
- `sheetkit/` – package:
  - `__init__.py` (2 lines) – Spreadsheet engine for Digonto Sheets (no third-party libraries).
  - `axis.py` (55 lines) – Row / column geometry with sparse custom sizes (so one million rows cost nothing).
  - `cfmt.py` (156 lines) – Conditional formatting rules evaluated for the cells on screen.
  - `charts.py` (428 lines) – Charts that float over the grid (column, bar, line, area, pie, scatter) and follow the data.
  - `dialogs.py` (613 lines) – Dialogs for Digonto Sheets.
  - `dsht.py` (42 lines) – Digonto Sheets' own file (.dsht): a small zip with the workbook (xlsx) and the chart settings, so everything comes back exactly.
  - `formula.py` (2066 lines) – Formula engine: tokenizer, parser (compiled to closures) and the function library.
  - `grid.py` (1843 lines) – The spreadsheet grid: a scroll area that paints its own cells (fast, frozen panes, merged cells, zoom, overflow text).
  - `icons.py` (247 lines) – Small toolbar icons drawn with QPainter (no image files, sharp on every screen).
  - `model.py` (504 lines) – Workbook / Sheet data, styles, typed input, recalculation cache, undo, row & column editing.
  - `morefuncs.py` (671 lines) – More Excel functions for Digonto Sheets (engineering, statistics, finance, date, text, info).
  - `numfmt.py` (294 lines) – Number / date formatting with Excel style format codes (General, 0.00, #,##0, 0%, yyyy-mm-dd, hh:mm ...).
  - `validation.py` (155 lines) – Data validation: rules per sheet (list, whole number, decimal, date, text length, custom formula).
  - `xlsxcharts.py` (110 lines) – Write the floating charts of a sheet as real Excel charts (drawing + chart parts of the .xlsx package).
  - `xlsxio.py` (567 lines) – Read and write .xlsx (zip + XML, no extra libraries) and .csv
- `assets/` – icons (`<slug>-256.png` etc.), `screenshots/` for the Digonto Store (max 4, < 1 MB)
- `packaging/build.py` – PyInstaller + .deb/.dmg/Inno Setup builder (arch-aware); `launcher.py` – start wrapper
- `digonto-app.json` – the app's manifest: name, **version**, entry, shipped files, import check, apt deps, desktop categories/keywords
- `requirements*.txt` – pinned versions with SHA-256 hashes (`pip install --require-hashes`)
- `.github/workflows/release.yml` – builds and publishes; `dco.yml` – checks Signed-off-by

## Run from source
```
python3 -m venv .venv && . .venv/bin/activate
pip install --require-hashes -r requirements.txt
python digonto_sheets.py
```

## Build and release
- `.github/workflows/release.yml` builds on 5 runners: `ubuntu-24.04` (amd64 .deb), `ubuntu-24.04-arm` (arm64 .deb),
  `windows-latest` (Inno Setup .exe), `macos-15-intel` and `macos-15` (.dmg).
- Publish: push a tag `vX.Y.Z`, or **Actions → Release → Run workflow** with *publish* ticked (version is read from `digonto-app.json`).
- Fixed asset names (stable links for digonto.dev): `digonto-sheets-windows.exe`, `digonto-sheets-macos-mchip.dmg`, `digonto-sheets-macos-intel.dmg`,
  `digonto-sheets-linux.deb`, `digonto-sheets-linux-arm64.deb`.
- To ship a change: raise `version` in `digonto-app.json` (and the version in the code if it has one), commit, release.
  The version must always go **up**.

## How it reaches DigontoOS
`digontodev/digonto-os-update` lists this repo in `apps.list`. Every hour it takes the newest (non-pre-)release's
Linux .debs (amd64 + arm64), signs them into the apt repo, and PCs get them with `sudo apt update && sudo apt upgrade`
(or Settings → Updates). The Digonto Store page is built from `digonto-app.json` + `assets/digonto-sheets-256.png` + `assets/screenshots/`.
The .deb must install on plain Debian 13 using Debian packages only.

## Rules (keep them)
- **The icon comes from `digontodev/digonto-brand`.** Change it there, then run `tools/sync-brand.sh` (copies the
  app pack into `assets/`). Every release runs it too when the organisation secret `BRAND_TOKEN` is set.
- **Offline, always.** No sending user data anywhere, no phone-home, no self-updates.
- **Light.** Few dependencies (stdlib + what is in requirements.txt, pinned with hashes); no idle timers or polling;
  animations only when visible. DigontoOS must run well on old PCs and save battery.
- **Look: Digonto Dusk** – night #1D1548 → plum #7B2A74 → rose #D8456A; on/selected/main buttons plum→rose;
  soft white glass hover; close dot rose #E8577E. Glass frame, solid work areas; transparency 94 % by default
  (range 94–100, `glass_opacity` in settings.json). Selectable themes on the OS: Night Sky, Ocean, Sunset.
- Round macOS-style window buttons; 4 px glass rim (2 px on small windows); menus and dialogs in our glass.
- Settings button = white Digonto gear with a round hole; gradient only on the main action button.
- `digonto_ui.py` / `digonto_frame.py` are shared by all apps: change them the same way everywhere
  (master copy: digonto-ssh). Keep the arm64 entry when copying `release.yml`.
- Simple English in the interface. Works on Windows, macOS and Linux.
- Commits signed off (`git commit -s`, DCO check). See CONTRIBUTING.md.
