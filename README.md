# AutoXoffice

Desktop Office Suite built with Python & PySide6 featuring three unified standalone applications:

- **`AutoXsheet/`** — Spreadsheet, Dynamic Arrays, Econometrics (`SPSS`, `EViews`, `SmartPLS`, `AMOS`), Accounting & Global Tax Studio, SQL/REST Connectors, Code Transpiler & MCP Server.
- **`AutoXword/`** — Rich Document Editor (`.docx` OOXML reader/writer), Academic/Skripsi Writing Studio (`BibTeX`, 5 citation styles, 4-4-3-3 thesis formatting), Readability & Accessibility Auditing, Mail Merge & MCP Server.
- **`AutoXslide/`** — Native Presentation Editor (`.pptx` OOXML reader/writer), Vector Stage & Presenter Console, Aesthetic AI Slide Maker (offline zero-credit synthesizer + `Ollama` / `LM Studio` / `llama.cpp` / Cloud LLM APIs, Hero/Card-Grid/Timeline layouts), Deck Auditing & MCP Server.

## Requirements

- Python 3.11+
- `PySide6`
- `openpyxl` (for `AutoXsheet` `.xlsx` support)

```bash
pip install PySide6 openpyxl
```

## Quick Launch

Double-click any launcher in the repository root (or run inside each app folder):

- `Open_AutoXsheet.bat` — launches `AutoXsheet`
- `Open_AutoXword.bat` — launches `AutoXword`
- `Open_AutoXslide.bat` — launches `AutoXslide`

Or run via Python:

```bash
python AutoXsheet/main.py
python AutoXword/main.py
python AutoXslide/main.py
```

## Portable Build (Optional)

Each application contains a `build_portable.py` script using PyInstaller (`--onedir`).

## Testing

```bash
python -m unittest discover -s AutoXsheet/tests -v
python -m unittest discover -s AutoXword/tests -v
python -m unittest discover -s AutoXslide/tests -v
```

## Licensing

See each application's `THIRD_PARTY_NOTICES.txt` (`PySide6` / `shiboken6` LGPLv3, `openpyxl` MIT, `Pillow` HPND, Python PSF).
