"""
Institutional Spreadsheet Engineering Skills integrated from:
- wjgoarxiv/proxlsx-skill (Anti-Slop Workbook Linter, Auto-Fix, 4 Pro Table Themes)
- anthropics/financial-services (Wall Street Color Coding, Audit-XLS Guardrails, DCF / 3-Statement / Trading Comps)
- ComposioHQ/awesome-claude-skills (Tabular Data Profiler)
Zero emojis, 100% live evaluated formulas, deterministic scoring.
"""

from __future__ import annotations
import statistics
from typing import Any, Dict, List

from .auto_formula import wrap_with_iferror
from .formula_parser import (
    ASTNode, BinaryOpNode, FuncCallNode, InvokeNode, LiteralNode, UnaryOpNode,
    idx_to_col, parse_formula
)
from .workbook_analyzer import WorkbookModel


PRO_TABLE_THEMES: Dict[str, Dict[str, Any]] = {
    "ib": {
        "label": "Investment Banking (Navy IB)",
        "hdr_bg": "#1B365D",
        "hdr_fg": "#FFFFFF",
        "zebra_bg": "#F4F7FA",
        "total_bg": "#E8EEF5",
        "font": "Calibri",
        "size": 10,
    },
    "saas": {
        "label": "SaaS & Tech Metrics (Aptos)",
        "hdr_bg": "#312E81",
        "hdr_fg": "#FFFFFF",
        "zebra_bg": "#F5F3FF",
        "total_bg": "#EEF2FF",
        "font": "Aptos Narrow",
        "size": 11,
    },
    "engineering": {
        "label": "Engineering & SI (Consolas)",
        "hdr_bg": "#1E293B",
        "hdr_fg": "#FFFFFF",
        "zebra_bg": "#F8FAFC",
        "total_bg": "#E2E8F0",
        "font": "Consolas",
        "size": 10,
    },
    "excel_green": {
        "label": "Excel 2024 Classic Green",
        "hdr_bg": "#107C41",
        "hdr_fg": "#FFFFFF",
        "zebra_bg": "#F4F9F6",
        "total_bg": "#F3F2F1",
        "font": "Aptos Narrow",
        "size": 11,
    },
}


def apply_pro_table_theme(model: WorkbookModel, sheet: str, theme_key: str = "ib") -> None:
    """Applies pro-grade hierarchy, typography, zebra striping, number formats & freeze panes."""
    spec = PRO_TABLE_THEMES.get(theme_key, PRO_TABLE_THEMES["ib"])
    max_r, max_c = model.sheet_dims.get(sheet, (1, 1))
    font_name = spec["font"]
    font_sz = int(spec["size"])

    for c in range(1, max_c + 1):
        col_let = idx_to_col(c)
        hdr_coord = f"{col_let}1"
        hdr = model.cells.get((sheet, hdr_coord))
        if hdr and hdr.raw is not None:
            model.set_cell_style(
                sheet, hdr_coord,
                font_family=font_name, font_size=font_sz,
                bold=True, fg_color=spec["hdr_fg"], bg_color=spec["hdr_bg"],
                h_align="center", border_thin=True,
            )

        for r in range(2, max_r + 1):
            coord = f"{col_let}{r}"
            ci = model.cells.get((sheet, coord))
            if not ci or ci.raw is None:
                continue
            is_total = False
            for chk_col in ("A", "B", "C"):
                chk_ci = model.cells.get((sheet, f"{chk_col}{r}"))
                if chk_ci and isinstance(chk_ci.raw, str) and chk_ci.raw.strip().lower() in (
                    "total", "grand total", "jumlah", "enterprise value", "equity value",
                    "implied equity value", "implied share price", "balance check",
                    "gross profit", "ebit", "net income", "total assets", "total liab & equity",
                    "average", "median", "high", "low",
                ):
                    is_total = True
                    break
            val = ci.cached_value if (ci.is_formula or ci.spill_parent is not None) else ci.raw
            nfmt = ci.style.number_format
            if nfmt == "General" and isinstance(val, (int, float)) and not isinstance(val, bool):
                if theme_key == "engineering":
                    nfmt = "0.00"
                elif abs(val) >= 1000:
                    nfmt = "#,##0"
            bg = spec["total_bg"] if is_total else (spec["zebra_bg"] if r % 2 == 1 else "#FFFFFF")
            model.set_cell_style(
                sheet, coord,
                font_family=font_name, font_size=font_sz,
                bold=is_total or ci.style.bold,
                bg_color=bg,
                number_format=nfmt,
                border_thin=not is_total,
                border_top=is_total,
                border_bottom="double" if is_total else ("thin" if not is_total else ""),
            )

    if max_r >= 4 and not model.freeze_panes.get(sheet):
        model.freeze_panes[sheet] = "A2"
    model.is_dirty = True


def apply_wall_street_color_coding(model: WorkbookModel, sheet: str) -> int:
    """
    Applies institutional financial modeling color standard:
    - Blue (#0000FF): Hardcoded numeric inputs / assumptions
    - Green (#008000): Cross-sheet formula links
    - Black (#000000): Same-sheet formula calculations
    """
    updated = 0
    for (sh, coord), ci in model.cells.items():
        if sh != sheet or ci.row == 1 or ci.raw is None:
            continue
        if ci.is_formula:
            has_cross = any(psh != sheet for (psh, _pc) in ci.precedents)
            col_hex = "#008000" if has_cross else "#000000"
            model.set_cell_style(sheet, coord, fg_color=col_hex)
            updated += 1
        elif isinstance(ci.raw, (int, float)) and not isinstance(ci.raw, bool):
            model.set_cell_style(sheet, coord, fg_color="#0000FF")
            updated += 1
    return updated


def _find_hardcoded_literals(ast: ASTNode) -> List[float]:
    """Finds non-trivial hardcoded numeric constants inside formula AST expressions."""
    found: List[float] = []
    skip_fns = {
        "IFERROR", "ROUND", "ROUNDUP", "ROUNDDOWN", "SEQUENCE",
        "VLOOKUP", "HLOOKUP", "INDEX", "MATCH", "LEFT", "RIGHT", "MID",
        "DATE", "EDATE", "EOMONTH", "TAKE", "DROP", "CHOOSECOLS", "CHOOSEROWS",
        "SORT", "TEXTBEFORE", "TEXTAFTER",
    }

    def walk(node: ASTNode, parent_fn: str = "", in_exponent: bool = False) -> None:
        if isinstance(node, LiteralNode) and node.kind == "number":
            try:
                v = float(node.value)
            except ValueError:
                return
            if not in_exponent and v not in (0.0, 1.0, 2.0, -1.0, 100.0, 12.0) and parent_fn not in skip_fns:
                found.append(v)
        elif isinstance(node, UnaryOpNode):
            walk(node.operand, parent_fn, in_exponent)
        elif isinstance(node, BinaryOpNode):
            walk(node.left, parent_fn, False)
            walk(node.right, parent_fn, node.op == "^")
        elif isinstance(node, FuncCallNode):
            for idx, arg in enumerate(node.args):
                fn_ctx = node.name.upper() if (idx > 0 or node.name.upper() in ("SEQUENCE", "DATE")) else ""
                walk(arg, fn_ctx, False)
        elif isinstance(node, InvokeNode):
            walk(node.callee, parent_fn, False)
            for arg in node.args:
                walk(arg, parent_fn, False)

    walk(ast)
    return found


def _has_unprotected_division(ast: ASTNode) -> bool:
    """Returns True if AST contains a division operator '/' outside of IFERROR(...)."""
    if isinstance(ast, BinaryOpNode):
        if ast.op == "/":
            return True
        return _has_unprotected_division(ast.left) or _has_unprotected_division(ast.right)
    if isinstance(ast, UnaryOpNode):
        return _has_unprotected_division(ast.operand)
    if isinstance(ast, FuncCallNode):
        if ast.name.upper() == "IFERROR":
            return False
        return any(_has_unprotected_division(a) for a in ast.args)
    if isinstance(ast, InvokeNode):
        return _has_unprotected_division(ast.callee) or any(_has_unprotected_division(a) for a in ast.args)
    return False


def audit_workbook_pro(model: WorkbookModel, sheet: str) -> Dict[str, Any]:
    """
    Anti-Slop + Audit-XLS Linter:
    Inspects errors, hardcoded constants inside formulas, unformatted large numbers,
    unprotected divisions, missing headers, circular refs, and freeze panes.
    Returns exact quality_score (0..100) and actionable issues list.
    """
    issues: List[Dict[str, Any]] = []
    max_r, max_c = model.sheet_dims.get(sheet, (1, 1))
    penalty = 0

    for (sh, coord), ci in sorted(model.cells.items(), key=lambda x: (x[1].row, x[1].col)):
        if sh != sheet or ci.raw is None:
            continue
        if ci.error_text:
            issues.append({
                "coord": coord,
                "severity": "HIGH",
                "category": "Formula Error",
                "message": f"Error {ci.error_text} in {coord}: {ci.raw}",
                "fixable": False,
            })
            penalty += 15
            continue

        val = ci.cached_value if (ci.is_formula or ci.spill_parent is not None) else ci.raw
        if isinstance(val, (int, float)) and not isinstance(val, bool):
            if abs(val) >= 1000 and ci.style.number_format == "General" and ci.row > 1:
                issues.append({
                    "coord": coord,
                    "severity": "LOW",
                    "category": "Unformatted Number",
                    "message": f"Large value ({val:,.0f}) uses 'General' format instead of #,##0 or currency.",
                    "fixable": True,
                })
                penalty += 2

        if ci.is_formula:
            raw_s = str(ci.raw)
            try:
                ast = parse_formula(raw_s)
                if _has_unprotected_division(ast):
                    issues.append({
                        "coord": coord,
                        "severity": "LOW",
                        "category": "Unprotected Division",
                        "message": f"Division in {raw_s} without IFERROR guard.",
                        "fixable": True,
                    })
                    penalty += 3
                consts = _find_hardcoded_literals(ast)
                if consts:
                    issues.append({
                        "coord": coord,
                        "severity": "MEDIUM",
                        "category": "Hardcode in Formula",
                        "message": f"Formula {raw_s} embeds literal(s) {consts}; move assumptions to dedicated blue input cells.",
                        "fixable": False,
                    })
                    penalty += 5
            except Exception:
                pass

    # Circular refs on sheet
    sh_cycles = [c for s, c in model.circular_refs if s == sheet]
    if sh_cycles:
        issues.append({
            "coord": sh_cycles[0],
            "severity": "HIGH",
            "category": "Circular Reference",
            "message": f"Circular dependency involving: {', '.join(sh_cycles[:6])}",
            "fixable": False,
        })
        penalty += 20

    # Header & Freeze check
    missing_hdr = [
        idx_to_col(c) for c in range(1, max_c + 1)
        if not model.col_headers.get((sheet, c))
        and not (model.cells.get((sheet, f"{idx_to_col(c)}1")) and model.cells[(sheet, f"{idx_to_col(c)}1")].raw is not None)
    ]
    if missing_hdr and max_r >= 2:
        issues.append({
            "coord": f"{missing_hdr[0]}1",
            "severity": "MEDIUM",
            "category": "Missing Header",
            "message": f"Row 1 header missing for column(s): {', '.join(missing_hdr[:6])}",
            "fixable": False,
        })
        penalty += 5

    if max_r >= 5 and not model.freeze_panes.get(sheet):
        issues.append({
            "coord": "A2",
            "severity": "INFO",
            "category": "Freeze Panes",
            "message": "Top header row (A2) is not frozen on a multi-row table.",
            "fixable": True,
        })
        penalty += 3

    score = max(0, min(100, 100 - penalty))
    return {
        "sheet": sheet,
        "quality_score": score,
        "slop_score": 100 - score,
        "issue_count": len(issues),
        "issues": issues,
    }


def auto_fix_workbook_issues(model: WorkbookModel, sheet: str) -> Dict[str, int]:
    """Deterministically fixes safe quality issues: unformatted large numbers, division IFERRORs, freeze panes."""
    fixed_fmt = 0
    fixed_div = 0
    fixed_freeze = 0
    max_r, _ = model.sheet_dims.get(sheet, (1, 1))

    for (sh, coord), ci in list(model.cells.items()):
        if sh != sheet or ci.raw is None:
            continue
        val = ci.cached_value if (ci.is_formula or ci.spill_parent is not None) else ci.raw
        if isinstance(val, (int, float)) and not isinstance(val, bool) and abs(val) >= 1000:
            if ci.style.number_format == "General" and ci.row > 1:
                model.set_cell_style(sheet, coord, number_format="#,##0")
                fixed_fmt += 1
        if ci.is_formula:
            try:
                ast = parse_formula(str(ci.raw))
                if _has_unprotected_division(ast):
                    wrapped = wrap_with_iferror(str(ci.raw), "0")
                    if wrapped != str(ci.raw):
                        ci.raw = wrapped
                        fixed_div += 1
            except Exception:
                pass

    if max_r >= 5 and not model.freeze_panes.get(sheet):
        model.freeze_panes[sheet] = "A2"
        fixed_freeze = 1

    if fixed_fmt or fixed_div or fixed_freeze:
        model.is_dirty = True
        model._rebuild_analysis(recalc_all=True)

    return {"formatted": fixed_fmt, "wrapped_iferror": fixed_div, "frozen": fixed_freeze}


def profile_sheet_data(model: WorkbookModel, sheet: str) -> Dict[str, Any]:
    """Tabular Data Profiler: computes column types, nulls, uniques, min/max/avg/stdev & top values."""
    max_r, max_c = model.sheet_dims.get(sheet, (1, 1))
    end_r = 1
    for r in range(2, max_r + 1):
        a_ci = model.cells.get((sheet, f"A{r}"))
        if a_ci and isinstance(a_ci.raw, str) and a_ci.raw.strip().lower() in ("total", "grand total", "jumlah"):
            break
        end_r = r
    data_rows = max(0, end_r - 1)
    columns: List[Dict[str, Any]] = []

    for c in range(1, max_c + 1):
        col_let = idx_to_col(c)
        hdr = model.col_headers.get((sheet, c)) or f"Col {col_let}"
        nums: List[float] = []
        texts: List[str] = []
        err_cnt = 0
        f_cnt = 0
        non_null = 0
        freq: Dict[str, int] = {}

        for r in range(2, end_r + 1):
            ci = model.cells.get((sheet, f"{col_let}{r}"))
            if not ci or (ci.raw is None and ci.spill_parent is None) or ci.raw == "":
                continue
            non_null += 1
            if ci.is_formula:
                f_cnt += 1
            val = ci.cached_value if (ci.is_formula or ci.spill_parent is not None) else ci.raw
            s_val = str(val)
            freq[s_val] = freq.get(s_val, 0) + 1
            if ci.error_text or (isinstance(val, str) and val.upper().startswith("#")):
                err_cnt += 1
            elif isinstance(val, (int, float)) and not isinstance(val, bool):
                nums.append(float(val))
            elif val is not None:
                texts.append(s_val)

        if err_cnt and not nums and not texts:
            ctype = "Error"
        elif nums and not texts:
            ctype = "Formula/Numeric" if f_cnt else "Numeric"
        elif texts and not nums:
            ctype = "Formula/Text" if f_cnt else "Text"
        elif nums and texts:
            ctype = "Mixed"
        else:
            ctype = "Empty"

        top_vals = sorted(freq.items(), key=lambda x: (-x[1], x[0]))[:3]
        columns.append({
            "col": col_let,
            "header": hdr,
            "type": ctype,
            "non_null": non_null,
            "blanks": max(0, data_rows - non_null),
            "unique": len(freq),
            "sum": sum(nums) if nums else None,
            "avg": (sum(nums) / len(nums)) if nums else None,
            "min": min(nums) if nums else None,
            "max": max(nums) if nums else None,
            "stdev": statistics.stdev(nums) if len(nums) >= 2 else None,
            "top": ", ".join(f"{k} ({v})" for k, v in top_vals),
        })

    return {"sheet": sheet, "row_count": data_rows, "col_count": max_c, "columns": columns}


def create_pro_financial_template(kind: str) -> WorkbookModel:
    """
    Creates institutional live-formula financial models inspired by anthropics/financial-services:
    - 'dcf': 5-Year Discounted Cash Flow Valuation
    - 'three_statement': Linked 3-Statement Financial Model with Balance Check
    - 'comps': Trading Comparables Multiples Table
    """
    wb = WorkbookModel.create_blank()

    if kind == "dcf":
        wb.rename_sheet("Sheet1", "DCF_Valuation")
        sh = "DCF_Valuation"
        wb.file_path = "DCF_Valuation_Model.xlsx"

        # Assumptions Block (Col A-B, Rows 1-11)
        wb.set_cell(sh, "A1", "Metric / Assumption")
        wb.set_cell(sh, "B1", "Base")
        assumptions = [
            (2, "Base Year Revenue (Y0)", 1000000, "#,##0"),
            (3, "Revenue Growth Rate", 0.12, "0.0%"),
            (4, "EBITDA Margin", 0.28, "0.0%"),
            (5, "D&A % of Revenue", 0.04, "0.0%"),
            (6, "CapEx % of Revenue", 0.05, "0.0%"),
            (7, "Tax Rate", 0.22, "0.0%"),
            (8, "WACC (Discount Rate)", 0.10, "0.0%"),
            (9, "Terminal Growth Rate", 0.03, "0.0%"),
            (10, "Net Debt", 150000, "#,##0"),
            (11, "Diluted Shares", 100000, "#,##0"),
        ]
        for r, lbl, val, fmt in assumptions:
            wb.set_cell(sh, f"A{r}", lbl)
            wb.set_cell(sh, f"B{r}", val)
            wb.set_cell_style(sh, f"B{r}", number_format=fmt, fg_color="#0000FF")

        # 5-Year FCF Projection (Cols D..H = Year 1..Year 5)
        for yr in range(1, 6):
            wb.set_cell(sh, f"{idx_to_col(yr + 3)}1", f"Year {yr}")

        wb.set_cell(sh, "C1", "DCF Line Item")
        lines = [
            (2, "Revenue", lambda yr, c, prev: f"=B2*(1+$B$3)" if yr == 1 else f"={prev}2*(1+$B$3)"),
            (3, "EBITDA", lambda _yr, c, _prev: f"={c}2*$B$4"),
            (4, "D&A", lambda _yr, c, _prev: f"=-{c}2*$B$5"),
            (5, "EBIT", lambda _yr, c, _prev: f"={c}3+{c}4"),
            (6, "Taxes", lambda _yr, c, _prev: f"=-{c}5*$B$7"),
            (7, "NOPAT", lambda _yr, c, _prev: f"={c}5+{c}6"),
            (8, "Add: D&A", lambda _yr, c, _prev: f"=-{c}4"),
            (9, "Less: CapEx", lambda _yr, c, _prev: f"=-{c}2*$B$6"),
            (10, "Free Cash Flow (FCF)", lambda _yr, c, _prev: f"={c}7+{c}8+{c}9"),
        ]
        for r, title, f_fn in lines:
            wb.set_cell(sh, f"C{r}", title)
            for yr in range(1, 6):
                c_let = idx_to_col(yr + 3)
                prev_let = idx_to_col(yr + 2)
                wb.set_cell(sh, f"{c_let}{r}", f_fn(yr, c_let, prev_let))
                wb.set_cell_style(sh, f"{c_let}{r}", number_format="#,##0", bold=(r == 10))

        # Valuation Output Bridge (Cols C-D Rows 12-18)
        val_rows = [
            (12, "PV of 5Y Free Cash Flows", "=NPV(B8, D10:H10)", "#,##0"),
            (13, "Terminal Value (Gordon Growth)", "=H10*(1+B9)/(B8-B9)", "#,##0"),
            (14, "PV of Terminal Value", "=D13/((1+B8)^5)", "#,##0"),
            (15, "Enterprise Value", "=D12+D14", "#,##0"),
            (16, "Less: Net Debt", "=-B10", "#,##0"),
            (17, "Implied Equity Value", "=D15+D16", "#,##0"),
            (18, "Implied Share Price", "=D17/B11", "$ #,##0.00"),
        ]
        for r, lbl, f, fmt in val_rows:
            wb.set_cell(sh, f"C{r}", lbl)
            wb.set_cell(sh, f"D{r}", f)
            wb.set_cell_style(sh, f"D{r}", number_format=fmt, bold=(r in (15, 17, 18)))

        apply_pro_table_theme(wb, sh, "ib")
        apply_wall_street_color_coding(wb, sh)
        return wb

    if kind == "three_statement":
        wb.rename_sheet("Sheet1", "3_Statement_Model")
        sh = "3_Statement_Model"
        wb.file_path = "3_Statement_Financial_Model.xlsx"

        wb.set_cell(sh, "A1", "Statement / Line Item")
        wb.set_cell(sh, "B1", "Y0 Base / Rate")
        wb.set_cell(sh, "C1", "Year 1")
        wb.set_cell(sh, "D1", "Year 2")
        wb.set_cell(sh, "E1", "Year 3")

        # Assumptions in B2:B6
        wb.set_cell(sh, "A2", "Revenue Growth Assumption")
        wb.set_cell(sh, "B2", 0.15)
        wb.set_cell_style(sh, "B2", number_format="0.0%")
        wb.set_cell(sh, "A3", "COGS % of Revenue")
        wb.set_cell(sh, "B3", 0.60)
        wb.set_cell_style(sh, "B3", number_format="0.0%")
        wb.set_cell(sh, "A4", "OpEx % of Revenue")
        wb.set_cell(sh, "B4", 0.20)
        wb.set_cell_style(sh, "B4", number_format="0.0%")
        wb.set_cell(sh, "A5", "D&A % of Revenue")
        wb.set_cell(sh, "B5", 0.05)
        wb.set_cell_style(sh, "B5", number_format="0.0%")
        wb.set_cell(sh, "A6", "Tax Rate")
        wb.set_cell(sh, "B6", 0.22)
        wb.set_cell_style(sh, "B6", number_format="0.0%")
        wb.set_cell(sh, "A7", "CapEx % of Revenue")
        wb.set_cell(sh, "B7", 0.06)
        wb.set_cell_style(sh, "B7", number_format="0.0%")

        # Income Statement (Rows 9-16)
        wb.set_cell(sh, "A9", "Revenue")
        wb.set_cell(sh, "B9", 1000)
        for idx, col_l in enumerate(("C", "D", "E")):
            prev_l = ("B", "C", "D")[idx]
            wb.set_cell(sh, f"{col_l}9", f"={prev_l}9*(1+$B$2)")

        stmt_rows = [
            (10, "COGS", lambda c: f"=-{c}9*$B$3"),
            (11, "Gross Profit", lambda c: f"={c}9+{c}10"),
            (12, "Operating Expenses", lambda c: f"=-{c}9*$B$4"),
            (13, "Depreciation & Amort.", lambda c: f"=-{c}9*$B$5"),
            (14, "EBIT", lambda c: f"={c}11+{c}12+{c}13"),
            (15, "Taxes", lambda c: f"=-MAX(0,{c}14)*$B$6"),
            (16, "Net Income", lambda c: f"={c}14+{c}15"),
            # Cash Flow (18-21)
            (18, "CF: Net Income", lambda c: f"={c}16"),
            (19, "CF: Add Back D&A", lambda c: f"=-{c}13"),
            (20, "CF: Less CapEx", lambda c: f"=-{c}9*$B$7"),
            (21, "Net Change in Cash", lambda c: f"=SUM({c}18:{c}20)"),
        ]
        for r, lbl, fn in stmt_rows:
            wb.set_cell(sh, f"A{r}", lbl)
            for col_l in ("C", "D", "E"):
                wb.set_cell(sh, f"{col_l}{r}", fn(col_l))
                wb.set_cell_style(sh, f"{col_l}{r}", number_format="#,##0")

        # Linked Balance Sheet (23-30)
        wb.set_cell(sh, "A23", "BS: Cash & Equivalents")
        wb.set_cell(sh, "B23", 200)
        wb.set_cell(sh, "A24", "BS: Net PP&E")
        wb.set_cell(sh, "B24", 500)
        wb.set_cell(sh, "A25", "Total Assets")
        wb.set_cell(sh, "B25", "=SUM(B23:B24)")

        wb.set_cell(sh, "A26", "BS: Debt")
        wb.set_cell(sh, "B26", 300)
        wb.set_cell(sh, "A27", "BS: Common Equity")
        wb.set_cell(sh, "B27", 250)
        wb.set_cell(sh, "A28", "BS: Retained Earnings")
        wb.set_cell(sh, "B28", 150)
        wb.set_cell(sh, "A29", "Total Liab & Equity")
        wb.set_cell(sh, "B29", "=SUM(B26:B28)")
        wb.set_cell(sh, "A30", "Balance Check")
        wb.set_cell(sh, "B30", '=IF(ABS(B25-B29)<0.01, "BALANCED", "OUT OF BALANCE")')

        for idx, col_l in enumerate(("C", "D", "E")):
            prev_l = ("B", "C", "D")[idx]
            wb.set_cell(sh, f"{col_l}23", f"={prev_l}23+{col_l}21")
            wb.set_cell(sh, f"{col_l}24", f"={prev_l}24-{col_l}20+{col_l}13")
            wb.set_cell(sh, f"{col_l}25", f"=SUM({col_l}23:{col_l}24)")
            wb.set_cell(sh, f"{col_l}26", f"={prev_l}26")
            wb.set_cell(sh, f"{col_l}27", f"={prev_l}27")
            wb.set_cell(sh, f"{col_l}28", f"={prev_l}28+{col_l}16")
            wb.set_cell(sh, f"{col_l}29", f"=SUM({col_l}26:{col_l}28)")
            wb.set_cell(sh, f"{col_l}30", f'=IF(ABS({col_l}25-{col_l}29)<0.01, "BALANCED", "OUT OF BALANCE")')
            for r in range(23, 30):
                wb.set_cell_style(sh, f"{col_l}{r}", number_format="#,##0")

        apply_pro_table_theme(wb, sh, "ib")
        apply_wall_street_color_coding(wb, sh)
        return wb

    if kind == "comps":
        wb.rename_sheet("Sheet1", "Trading_Comps")
        sh = "Trading_Comps"
        wb.file_path = "Trading_Comps_Analysis.xlsx"

        headers = [
            "Ticker", "Company", "Share Price", "Market Cap", "Net Debt",
            "Enterprise Value", "Revenue", "EBITDA", "Net Income",
            "EV / Revenue", "EV / EBITDA", "P / E"
        ]
        for c, h in enumerate(headers, 1):
            wb.set_cell(sh, f"{idx_to_col(c)}1", h)

        peers = [
            ("ACME", "Acme Tech Corp", 45.20, 4520, 320, 1280, 340, 210),
            ("GLBX", "Globex Cloud", 62.50, 6875, 450, 1750, 510, 315),
            ("INIT", "Initech Systems", 28.10, 2248, -120, 890, 195, 112),
            ("SOYL", "Soylent Industrial", 51.00, 5100, 610, 1620, 420, 240),
            ("STRK", "Stark Logistics", 84.40, 9284, 800, 2450, 680, 430),
        ]
        for r, (tk, nm, px, mc, nd, rev, eb, ni) in enumerate(peers, 2):
            wb.set_cell(sh, f"A{r}", tk)
            wb.set_cell(sh, f"B{r}", nm)
            wb.set_cell(sh, f"C{r}", px)
            wb.set_cell(sh, f"D{r}", mc)
            wb.set_cell(sh, f"E{r}", nd)
            wb.set_cell(sh, f"F{r}", f"=D{r}+E{r}")
            wb.set_cell(sh, f"G{r}", rev)
            wb.set_cell(sh, f"H{r}", eb)
            wb.set_cell(sh, f"I{r}", ni)
            wb.set_cell(sh, f"J{r}", f"=IFERROR(F{r}/G{r}, 0)")
            wb.set_cell(sh, f"K{r}", f"=IFERROR(F{r}/H{r}, 0)")
            wb.set_cell(sh, f"L{r}", f"=IFERROR(D{r}/I{r}, 0)")
            wb.set_cell_style(sh, f"C{r}", number_format="$ #,##0.00")
            for cl in ("D", "E", "F", "G", "H", "I"):
                wb.set_cell_style(sh, f"{cl}{r}", number_format="#,##0")
            for cl in ("J", "K", "L"):
                wb.set_cell_style(sh, f"{cl}{r}", number_format="0.00")

        stats_rows = [
            (7, "Average", "AVERAGE"),
            (8, "Median", "MEDIAN"),
            (9, "High", "MAX"),
            (10, "Low", "MIN"),
        ]
        for r, lbl, fn in stats_rows:
            wb.set_cell(sh, f"B{r}", lbl)
            for cl in ("F", "G", "H", "I", "J", "K", "L"):
                wb.set_cell(sh, f"{cl}{r}", f"={fn}({cl}2:{cl}6)")
                fmt = "0.00" if cl in ("J", "K", "L") else "#,##0"
                wb.set_cell_style(sh, f"{cl}{r}", number_format=fmt, bold=True)

        apply_pro_table_theme(wb, sh, "ib")
        apply_wall_street_color_coding(wb, sh)
        return wb

    raise ValueError(f"Unsupported financial template kind: {kind!r}")
