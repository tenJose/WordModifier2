# AGENTS.md

## What this is

DockGen (repo dir `WordModifier`) is a Python desktop app that bulk-generates `.docx` documents from a Word template plus a tabular data source (CSV/XLSX/DOCX/JSON/SPSS), **and** has a separate PDF Tools window (convert DOCX/DOC→PDF + iLovePDF-style operations: merge, extract pages, delete pages, reorder, rotate, blank page) driven by an ordered sequence of steps. The UI uses `customtkinter` widgets and `CTkMessagebox`; data is handled with `pandas`; Word docs are read/written with `python-docx`. The user-facing README is the Spanish end-user manual (`README.md`).

## Run / build

- **Run from source:** `python main.py` (entrypoint instantiates `Util.MyApp.MyApp` on a native Tk root). Python 3.13 (matches CI; `main.spec` and GitHub Actions pin `3.13`).
- **Interpreter gotcha (Windows):** if `python --version` ≠ 3.13 or you get `ModuleNotFoundError: No module named 'fitz'`, you are on the wrong interpreter. Two common causes observed in this repo: (1) the environment variable `Env:Python=C:\Python312\python.exe` is set system-wide, so PowerShell's bare `python` resolves to 3.12 without deps; (2) a stale `.venv\Scripts\python.exe` exists at the repo root but was never `pip install`'d (it has no `fitz`/`pywin32`). Fix by being explicit and re-installing: `& "C:\Python313\python.exe" -m pip install -r requirement.txt` then `& "C:\Python313\python.exe" .\main.py`. Do **not** silently delete or change `Env:Python` or `.venv` without confirming with the user.
- **Install deps:** `pip install -r requirement.txt` — exact versions are listed. Notable ones: `tksheet`, `python-docx`, `docx2txt`, `openpyxl`, `pypdf`, `pandas`, `pillow`, `PyMuPDF` (fitz, used by the PDF Tools module), `pywin32` (Windows only — Word COM for DOCX→PDF).
- **Build exe:** `pip install pyinstaller && pyinstaller main.spec` (produces `dist/main.exe`, windowed, no console). CI (`.github/workflows/build.yaml`, `workflow_dispatch` only) does the same and uploads `dist/*.exe`.
- **No tests, lint, typecheck, or formatter** are configured. Don't assume `pytest`/`ruff`/`mypy` exist; verify before adding.

## Architecture

- `main.py` — thin bootstrap: creates the native `DockGenWindow`, runs `MyApp(root)` + `root.mainloop()`.
- `Util/MyApp.py` — the entire UI and controller (~560 lines). Holds `markers` list and the `pandas.DataFrame` `data` as class/instance attributes. All UI callbacks (select template/import data/generate/unlock) live here. Records table is rendered with `tksheet.Sheet`.
- `Util/DataProcess.py` — `DataProcess.get_data(path, **kwargs)` static dispatcher keyed on file extension. `.docx` has two modes: extract tables (default) or `from_markers=[...]` regex extraction of text following each marker. Unrecognized extension raises `ValueError("Unsupported file format")`.
- `Util/FileManager.py` — Word document operations: marker replacement across body + headers/footers (`replace_in_doc`), document protection removal (`w:documentProtection`/`w:writeProtection`), per-row doc generation (`generate_documents`). **No PDF logic here** — the old `doc_to_pdf`/`merge_pdfs`/`find_libreoffice` were removed as dead code (they lacked callers and were the historical source of the spurious "LibreOffice no encontrado" error on Windows). All DOCX→PDF / PDF ops live in `Util/pdf/`.
- `Util/LanguageManager.py` — i18n from `Util/config/lang.json`. Default language is `es` (Spanish). `LanguageManager.get(key)` falls back to the key itself if missing. **`lang.json` must be referenced via `get_resource_path`** (handles `sys._MEIPASS` for PyInstaller); the spec bundles it to `config/lang.json`.
- `Util/ui_theme.py` — shared CustomTkinter theme, window classes, colors, panels, and button styles used by the main, PDF, macro, and selector windows.
- `Util/TableSelector.py` — modal native Tk window for choosing among multiple DOCX tables.
- `Util/config.py` — reads/writes `config.ini` (theme/language). Note fallback defaults are `light`/`en` here, while `LanguageManager` defaults to `es`; these can drift out of sync.
- `Util/DataEntity.py` — tiny record holder; currently unused by the main flow.
- `Util/__init__.py` re-exports `FileManager`, `MyApp`, `DataProcess`, `TableSelector`, `LanguageManager` — use `from Util import X` rather than deep paths; code uses both styles.
- `Util/pdf/` — **PDF Tools module** (incremental ops engine + UI). Subpackage:
  - `Util/pdf/win_com.py` — **Windows primary engine**: DOCX/DOC→PDF via Microsoft Word COM (`win32com.client.Dispatch("Word.Application")`, `Visible=False`, `DisplayAlerts=0`, `AutomationSecurity=3`, `Documents.Open` → `SaveAs2(FileFormat=17)`). `word_available()` probes registry without touching COM. **Caller must `pythoncom.CoInitialize()` on the worker thread before invoking** (STApartment); Word.Application objects cannot be shared across threads. Raises `NoWordInstalledError` (HRESULT 0x800401F3) / `ConvertError` on failure.
  - `Util/pdf/pdf_ops.py` — atomic operations as standalone functions (no Tkinter): `convert_to_pdf` (dispatcher: Windows → `win_com`, Linux/mac → LibreOffice headless), `merge_pdfs`, `extract_pages`, `delete_pages`, `reorder_pages`, `rotate_pages`, `add_blank_page`, `render_page_thumbnail` (PNG bytes via fitz — **pre-cabled for future UI thumbnails, not called from MVP**), `page_count`, `execute_step(...)` (runs one step, returns output path;legates naming via `build_output_name`). Uses `fitz` (PyMuPDF) for rotation/blank/thumbnail and `pypdf` for merge/extract/delete/reorder.
  - `Util/pdf/sequence.py` — `PdfStep` dataclass (`op`, `source`, `params`, `output_id`) and `SequenceRunner` (legacy batch API, still used by tests). The UI no longer uses this; it calls `PdfManager.execute_step` per step instead.
  - `Util/pdf/PdfManager.py` — **facade** that the UI talks to. Combines `pdf_ops` + `win_com`. Exposes `execute_step`, `word_available`, `libreoffice_available`, `pdf_engine_available`, step CRUD (legacy), and passthroughs to atomic ops. UI must not import `pdf_ops`/`win_com`/`SequenceRunner` directly.
  - `Util/pdf/PdfWindow.py` — native Tk UI. **Incremental flow**: each step runs immediately in a worker thread (with `pythoncom.CoInitialize()` on Windows) and its output PDF is appended to the "Files" list automatically — no `$prev`/`stepN` references. Intermediates live in `<output_folder>/_intermedios/` with readable names (`extraido_de_X_pag1.pdf`, `fusionado_A_y_B.pdf`). "Guardar PDF final" copies a chosen intermediate to the main output folder. **`MyApp.root.withdraw()` is called before opening; `on_close` callback restores with `deiconify()` so only one window is visible at a time**. Files list rendering isolated in `refresh_files_list()`; history in `render_history()`.
  - `Util/pdf/__init__.py` re-exports `PdfManager`, `PdfWindow`, `PdfStep`, `SequenceError`, `SequenceRunner`, `PREV`.
  - `MyApp.py` header has a "Herramientas PDF" button → opens `PdfWindow`. Module is optional; if `PyMuPDF` missing, only `from Util.pdf import PdfWindow` fails (the rest of the app still imports). On Windows `pywin32` is required for conversion; `PdfManager.pdf_engine_available()` gates the run button.
- `Util/DataEntity.py` — tiny record holder; currently unused by the main flow.

## Conventions & gotchas

- **Imports use the `Util.` package prefix** throughout (e.g. `from Util.DataProcess import DataProcess`). Keep files inside `Util/` and preserve that prefix; don't move modules to the repo root without updating `main.spec`'s `datas`/`hiddenimports`.
- **UI strings must go through `LanguageManager` + `lang.json`** (both `en` and `es` keys), or the app shows raw keys or English-only text. A few legacy messages in `MyApp.py` (`generate_documents`, `import_data` file dialog titles, the "Select Data File" / "Marker"/"Value"/"Save" literals in `add_record_manually`, the "Output folder" error in `generate_documents`) are **hardcoded English** — match surrounding code's i18n pattern when touching them.
- **Default UI language is Spanish**, but `lang.json` has `en` too. Don't delete `es` keys.
- **Marker ↔ column-name contract:** imported column names are sanitized on load (`Util/MyApp.import_data`): strip → internal spaces → `_`, `:` removed. Sanitized names become the `markers`. Template replacement in `FileManager.replace_on_paragraph` is **literal substring replace on the concatenated run text** — does not handle markers split across Word runs (a known limitation documented in the README).
- **Output filename:** `Document_<safe_name>.docx` where `<safe_name>` is the value of `filename_column` if provided, else the **first marker's value** for the row, else `row_<n+1>`. Spaces→`_`, `/` and `\`→`-`. (README says only spaces→`_`/`/`→`-`; the code in `_safe_file_name` also handles `\`.)
- **`remove_empty_rows` and `remove_empty_columns` currently do the same thing** (both drop all-NaN rows and columns) — `MyApp.py:461`/`:470`. If you "fix" one, check the other.
- **Generates docs only as `.docx`** from `MyApp.generate_documents`; there is no PDF path in `FileManager` anymore (the old `doc_to_pdf`/`merge_pdfs`/`find_libreoffice` were removed as dead code). PDF operations live in the separate `Util/pdf/` module (opened via the "Herramientas PDF" button). **On Windows the PDF Tools module uses Microsoft Word COM (`win_com.py`) as the primary DOCX→PDF engine** (Word pre-installed on office machines); on Linux/mac it falls back to LibreOffice via `pdf_ops.find_libreoffice`/`convert_to_pdf`. Don't assume conversion works end-to-end without `pdf_engine_available()` returning True.
- **`config.ini` is read from the current working directory** (`Util/config.py` uses `'.\config.ini'`), not next to the script — affects how the exe resolves config. PyInstaller bundle doesn't ship a `config.ini`.
- **Commit messages are lowercase, informal** (e.g. "readme added", "File generation Working"); no conventional-commits enforcement.
- **CI triggers on `workflow_dispatch` only** — pushes don't build. Run the workflow manually to produce a release artifact.

## Do not

- Don't add comments to existing lines unless asked (repo already mixes commented-out dead code and Spanish/English inline notes — leave cleanup to explicit requests).
- Don't introduce new third-party deps without adding them to `requirement.txt` **and** considering `main.spec` bundling.
- Don't commit `Util/__pycache__/*.pyc` (already tracked by mistake — don't add more).
