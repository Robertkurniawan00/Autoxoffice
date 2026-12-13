# AutoXsheet v1.0.0

Portable Desktop Spreadsheet, Econometrics & Automation Studio for Windows.

## What Is Included
- **Spreadsheet Engine (Dynamic Grid)**: True scroll-locked Freeze Panes, `=` Formula Autocomplete, Step-by-Step Evaluate Formula Debugger, Dynamic Arrays (`LAMBDA`, `MAP`, `REDUCE`, `SCAN`, `BYROW`, `BYCOL`, `MAKEARRAY`, `ISOMITTED`, `UNIQUE`, `FILTER`, `SORT`, `SORTBY`, `TRANSPOSE`, `EXPAND`, `GROUPBY`, `PIVOTBY`, `SEQUENCE`, `RANDARRAY`, `RANDBETWEEN`, `LET`), `XLOOKUP`, `REGEXEXTRACT` / `REGEXTEST`, Conditional Formatting, full Data Validation rules (List, Whole, Decimal, Date, Text Length, Custom Formula), Sparklines, and Undo/Redo history.
- **Modular Architecture (`Automate -> Add-ins / Plugins`)**:
  - **Core Table Tools** remain clean and fast by default (Formula Builder, Flash Fill, 1D/2D Cross-Tab Pivot & Charts, Constrained Optimization Solver & What-If Scenario Manager, Rule Builder, Data Hygiene, Sheet Diff, Macro Recipes, Code Export).
  - **Optional Domain Add-ins** can be toggled on or off anytime:
    - **Accounting & Global Tax (`IFRS / US GAAP` + 43 Countries)**: Journal Balance Audit, 3-in-1 Financial Statements, AR Aging, multi-country VAT/GST/Sales Tax & Ledger CSV export (including optional local presets such as Indonesia SAK/PPN).
    - **Statistics Studio (`Data -> Research Stats` / `Ctrl+K`)**: SPSS (incl. Chi-Square Independence Test), EViews, SmartPLS (PLS-SEM), AMOS (CFA), and Monte Carlo Simulation.
    - **HR & Payroll / BEP**: Multi-country Social Security, Income Tax, Net Pay & Break-Even Point simulation.
    - **SQL / REST API & MCP Hub (`Ctrl+Shift+M`)**: Query live sheets via SQL `SELECT`, fetch REST JSON, or connect MCP clients (`AutoXsheet_Portable.exe --mcp`).
- **Multi-Format Data & Export**:
  - Import/query CSV/TSV, JSON, SQLite `.db`, and live REST JSON APIs.
  - Export to `.xlsx`, `.pdf`, `.csv`, `.json`, `.html`, `.db` (SQLite), `.md`, or copy selected ranges as Markdown (`Ctrl+Shift+C`).
  - Transpile workbook calculation logic to Python, JavaScript, TypeScript, SQL, C#, or VBA.

## Quick Start (Portable)
1. Double-click `Open_AutoXsheet.bat` (or `AutoXsheet_Portable.exe` inside the portable distribution).
2. A blank workbook opens automatically — press `Ctrl+N` / `Ctrl+O` to create or open any `.xlsx`, `.csv`, `.tsv`, `.json`, or `.db` file.
3. Settings are saved locally in `portable_config.json` in the application folder (no Windows Registry edits required).

## Key Shortcuts
- `Ctrl+S` / `Ctrl+O` / `Ctrl+N`: Save / Open / New Workbook
- `Ctrl+C` / `Ctrl+X` / `Ctrl+V`: Copy / Cut / Paste
- `Ctrl+Shift+C`: Copy selected range (or active table) as Markdown Table
- `Ctrl+Z` / `Ctrl+Y`: Undo / Redo
- `Ctrl+F` / `Ctrl+H`: Find & Replace (Active Sheet or Entire Workbook)
- `Ctrl+K`: Open Statistics Studio (SPSS / SmartPLS / AMOS / EViews)
- `Ctrl+Shift+M`: Open MCP Hub
- `F9`: Calculate Now | `Ctrl+~`: Show Formulas | `F11`: Full Screen

## Support & Licensing
See `THIRD_PARTY_NOTICES.txt` in this folder (or `Help -> About` inside the app) for open-source library notices (PySide6/shiboken6 LGPLv3, openpyxl & et_xmlfile MIT, Pillow HPND, Python PSF).
