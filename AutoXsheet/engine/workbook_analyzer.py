"""
Workbook Live Spreadsheet + Reverse Engineering Engine:
- Dual-pass load of .xlsx / .xlsm (formulas + cached values + styles + VBA detection)
- Blank workbook creation, live cell editing, formatting, sheet & row/col operations
- Real-time AST formula evaluation (topological recalculation)
- Header inference (column header & row label) for semantic cell names
- Dependency graph (precedents & dependents across sheets) + circular detection
- Role classification: Input, Intermediate Formula, Final Output, Static Label, Error
- Pattern deduplication: groups dragged row/column formulas into Business Rules
- Export to Markdown Specification, Python Calculation Script, and .xlsx Workbook
"""

from __future__ import annotations
import contextlib
from dataclasses import dataclass, field, replace
from typing import Any, Dict, List, Optional, Set, Tuple
import datetime
import os
import re
import zipfile
import openpyxl
from openpyxl.comments import Comment
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule, DataBarRule, Rule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

from .formula_parser import (
    ASTNode, BinaryOpNode, FuncCallNode, InvokeNode, RefNode, UnaryOpNode,
    expand_range_cells, extract_references, parse_formula, col_to_idx, idx_to_col
)
from .formula_kb import explain_ast_id, transpile_to_python
from .formula_evaluator import FormulaEvaluator, EXCEL_ERROR_CODES, _is_matrix
from .auto_formula import (
    adjust_formula_for_structural_edit, rewrite_formula_sheet_refs,
    shift_formula_references, wrap_with_iferror
)


EXCEL_ERRORS = EXCEL_ERROR_CODES


@dataclass
class CellStyle:
    font_family: str = "Aptos Narrow"
    font_size: int = 11
    bold: bool = False
    italic: bool = False
    underline: bool = False
    strike: bool = False
    fg_color: Optional[str] = None   # hex e.g. "#000000"
    bg_color: Optional[str] = None   # hex e.g. "#FFFFFF"
    h_align: str = "auto"            # "auto", "left", "center", "right"
    v_align: str = "bottom"          # "top", "center", "bottom"
    wrap_text: bool = False
    indent: int = 0
    number_format: str = "General"
    border_thin: bool = False
    border_top: bool = False
    border_bottom: str = ""          # "", "thin", "double"
    border_left: bool = False
    border_right: bool = False


@dataclass
class CellInfo:
    sheet: str
    coord: str
    row: int
    col: int
    raw: Any          # Formula string (if formula) or literal value
    cached_value: Any # Evaluated value
    is_formula: bool = False
    role: str = "static"  # input, formula, output, error, static
    label: str = ""       # Semantic label inferred from headers
    precedents: Set[Tuple[str, str]] = field(default_factory=set)
    precedent_ranges: Set[Tuple[str, str]] = field(default_factory=set)
    dependents: Set[Tuple[str, str]] = field(default_factory=set)
    error_text: Optional[str] = None
    style: CellStyle = field(default_factory=CellStyle)
    spill_parent: Optional[Tuple[str, str]] = None


@dataclass
class SparklineSpec:
    sheet: str
    target_coord: str
    data_range: str
    kind: str = "line"   # "line", "column", "winloss"
    color: str = "#107C41"


@dataclass
class ConditionalRule:
    sheet: str
    cell_range: str
    op: str          # "gt", "lt", "contains", "databar", "colorscale", "duplicate"
    val1: Any = None
    bg_color: Optional[str] = None
    fg_color: Optional[str] = None
    bar_color: str = "#63BE7B"


@dataclass
class BusinessRule:
    sheet: str
    pattern: str
    sample_formula: str
    coords: List[str]
    explanation_id: str
    python_expr: str


def _parse_openpyxl_color(color_obj: Any) -> Optional[str]:
    if not color_obj:
        return None
    try:
        if color_obj.type == "rgb" and color_obj.rgb:
            rgb = str(color_obj.rgb).upper()
            if rgb == "00000000":
                return None
            if len(rgb) == 8:
                return "#" + rgb[2:]
            if len(rgb) == 6:
                return "#" + rgb
    except Exception:
        pass
    return None


def _coerce_input_value(text: Any, auto_coerce: bool = True) -> Any:
    """Converts raw text entered by a user into number/bool/formula/text just like Excel."""
    if not isinstance(text, str):
        return text
    s = text.strip()
    if s == "":
        return None
    if s.startswith("'"):
        return s[1:]
    if s.startswith("="):
        return s
    if not auto_coerce:
        return text
    if s.upper() == "TRUE":
        return True
    if s.upper() == "FALSE":
        return False
    # Number with optional commas or %
    if re.fullmatch(r"[+-]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?", s):
        cleaned = s.replace(",", "")
        return float(cleaned) if "." in cleaned else int(cleaned)
    if re.fullmatch(r"[+-]?\d+(?:\.\d+)?%", s):
        return float(s[:-1]) / 100.0
    return text


def _has_custom_style(style: CellStyle) -> bool:
    return bool(
        style.bg_color or style.fg_color or style.bold or style.italic
        or style.underline or style.strike or style.wrap_text or style.indent > 0
        or style.h_align != "auto" or style.v_align != "bottom"
        or style.border_thin or style.border_top or style.border_bottom
        or style.border_left or style.border_right
        or (style.number_format and style.number_format != "General")
    )


def format_cell_value(val: Any, number_format: str = "General") -> str:
    """Formats a cell value for display in the Excel 2024 grid."""
    if val is None:
        return ""
    if isinstance(val, bool):
        return "TRUE" if val else "FALSE"
    if isinstance(val, datetime.datetime):
        return val.strftime("%Y-%m-%d %H:%M")
    if isinstance(val, datetime.date):
        return val.strftime("%Y-%m-%d")
    if isinstance(val, (int, float)):
        fmt = number_format or "General"
        if "%" in fmt:
            dec = 0
            if "." in fmt:
                after = fmt.split(".", 1)[1]
                dec = sum(1 for ch in after if ch in ("0", "#"))
            return f"{val * 100:,.{dec}f}%"
        if "Rp" in fmt or "IDR" in fmt:
            return f"Rp {val:,.0f}"
        if "$" in fmt:
            return f"$ {val:,.2f}"
        if "," in fmt or "#,##0" in fmt:
            dec = 0
            if "." in fmt:
                after = fmt.split(".", 1)[1]
                dec = sum(1 for ch in after if ch in ("0", "#"))
            return f"{val:,.{dec}f}"
        if isinstance(val, float):
            if val.is_integer() and abs(val) < 1e12:
                return f"{int(val):,}" if abs(val) >= 1000 else str(int(val))
            return f"{val:,.4f}".rstrip("0").rstrip(".")
        if abs(val) >= 1000:
            return f"{val:,}"
        return str(val)
    return str(val)


class WorkbookModel:
    def __init__(self, file_path: Optional[str] = None):
        self.file_path: str = file_path or "Book1.xlsx"
        self.is_dirty: bool = False
        self.sheets: List[str] = []
        self.sheet_dims: Dict[str, Tuple[int, int]] = {}
        self.cells: Dict[Tuple[str, str], CellInfo] = {}
        self.col_widths: Dict[Tuple[str, int], float] = {}
        self.row_heights: Dict[Tuple[str, int], float] = {}
        self.merged_ranges: Dict[str, List[Tuple[int, int, int, int]]] = {}
        self.freeze_panes: Dict[str, Optional[str]] = {}
        self.data_validations: Dict[Tuple[str, str], List[str]] = {}
        self.data_validation_formulas: Dict[Tuple[str, str], str] = {}
        self.validation_rules: Dict[Tuple[str, str], Dict[str, Any]] = {}
        self.conditional_rules: List[ConditionalRule] = []
        self.comments: Dict[Tuple[str, str], str] = {}
        self.sparklines: Dict[Tuple[str, str], SparklineSpec] = {}
        self.protected_sheets: Set[str] = set()
        self.page_setup: Dict[str, Dict[str, Any]] = {}
        self.hidden_rows: Dict[str, Set[int]] = {}
        self.column_filters: Dict[str, Dict[int, Set[str]]] = {}
        self.autofilter_ranges: Dict[str, str] = {}
        self.auto_recalc: bool = True
        self.default_font: str = "Aptos Narrow"
        self.default_font_size: int = 11
        self.author_name: str = "Local User"
        self.auto_coerce_numbers: bool = True
        self.rules: List[BusinessRule] = []
        self.circular_refs: List[Tuple[str, str]] = []
        self.has_vba: bool = False
        self.defined_names: Dict[str, str] = {}
        self.col_headers: Dict[Tuple[str, int], str] = {}
        self.row_headers: Dict[Tuple[str, int], str] = {}

        if file_path:
            self._load_and_analyze()
        else:
            self.sheets = ["Sheet1"]
            self.sheet_dims["Sheet1"] = (1, 1)
            self._rebuild_analysis()

    @classmethod
    def create_blank(cls) -> "WorkbookModel":
        return cls(None)

    def snapshot(self) -> Dict[str, Any]:
        """Creates a deep snapshot of editable workbook state for Undo/Redo."""
        return {
            "sheets": list(self.sheets),
            "sheet_dims": dict(self.sheet_dims),
            "cells": {
                k: CellInfo(
                    sheet=v.sheet,
                    coord=v.coord,
                    row=v.row,
                    col=v.col,
                    raw=v.raw,
                    cached_value=v.cached_value,
                    is_formula=v.is_formula,
                    role=v.role,
                    label=v.label,
                    error_text=v.error_text,
                    style=replace(v.style),
                    spill_parent=v.spill_parent,
                )
                for k, v in self.cells.items()
            },
            "col_widths": dict(self.col_widths),
            "row_heights": dict(self.row_heights),
            "merged_ranges": {k: list(v) for k, v in self.merged_ranges.items()},
            "freeze_panes": dict(self.freeze_panes),
            "data_validations": {k: list(v) for k, v in self.data_validations.items()},
            "data_validation_formulas": dict(self.data_validation_formulas),
            "validation_rules": {k: dict(v) for k, v in self.validation_rules.items()},
            "conditional_rules": [replace(r) for r in self.conditional_rules],
            "comments": dict(self.comments),
            "sparklines": {k: replace(v) for k, v in self.sparklines.items()},
            "defined_names": dict(self.defined_names),
            "protected_sheets": set(self.protected_sheets),
            "page_setup": {k: dict(v) for k, v in self.page_setup.items()},
            "hidden_rows": {k: set(v) for k, v in self.hidden_rows.items()},
            "column_filters": {k: {ci: set(vals) for ci, vals in cols.items()} for k, cols in self.column_filters.items()},
            "autofilter_ranges": dict(self.autofilter_ranges),
            "auto_recalc": self.auto_recalc,
            "is_dirty": self.is_dirty,
        }

    def restore_snapshot(self, snap: Dict[str, Any], preserve_dirty: bool = False) -> None:
        self.sheets = list(snap["sheets"])
        self.sheet_dims = dict(snap["sheet_dims"])
        self.cells = {
            k: CellInfo(
                sheet=v.sheet,
                coord=v.coord,
                row=v.row,
                col=v.col,
                raw=v.raw,
                cached_value=v.cached_value,
                is_formula=v.is_formula,
                role=v.role,
                label=v.label,
                error_text=v.error_text,
                style=replace(v.style),
                spill_parent=v.spill_parent,
            )
            for k, v in snap["cells"].items()
        }
        self.col_widths = dict(snap["col_widths"])
        self.row_heights = dict(snap["row_heights"])
        self.merged_ranges = {k: list(v) for k, v in snap.get("merged_ranges", {}).items()}
        self.freeze_panes = dict(snap.get("freeze_panes", {}))
        self.data_validations = {k: list(v) for k, v in snap.get("data_validations", {}).items()}
        self.data_validation_formulas = dict(snap.get("data_validation_formulas", {}))
        self.validation_rules = {k: dict(v) for k, v in snap.get("validation_rules", {}).items()}
        self.conditional_rules = [replace(r) for r in snap.get("conditional_rules", [])]
        self.comments = dict(snap.get("comments", {}))
        self.sparklines = {k: replace(v) for k, v in snap.get("sparklines", {}).items()}
        self.defined_names = dict(snap.get("defined_names", {}))
        self.protected_sheets = set(snap.get("protected_sheets", set()))
        self.page_setup = {k: dict(v) for k, v in snap.get("page_setup", {}).items()}
        self.hidden_rows = {k: set(v) for k, v in snap.get("hidden_rows", {}).items()}
        self.column_filters = {
            k: {ci: set(vals) for ci, vals in cols.items()}
            for k, cols in snap.get("column_filters", {}).items()
        }
        self.autofilter_ranges = dict(snap.get("autofilter_ranges", {}))
        if "auto_recalc" in snap:
            self.auto_recalc = bool(snap["auto_recalc"])
        self.is_dirty = snap.get("is_dirty", True) if preserve_dirty else True
        self._rebuild_analysis(recalc_all=True)

    def _load_and_analyze(self) -> None:
        self._check_vba()
        with contextlib.closing(openpyxl.load_workbook(self.file_path, data_only=False)) as wb_f, \
             contextlib.closing(openpyxl.load_workbook(self.file_path, data_only=True)) as wb_v:
            self._read_loaded_workbooks(wb_f, wb_v)
        self._rebuild_analysis(recalc_missing=True)

    def _read_loaded_workbooks(self, wb_f: Any, wb_v: Any) -> None:
        self.sheets = list(wb_f.sheetnames)
        for name, defn in wb_f.defined_names.items():
            try:
                self.defined_names[name] = str(defn.attr_text)
            except Exception:
                pass

        for sname in self.sheets:
            ws_f = wb_f[sname]
            ws_v = wb_v[sname]
            max_r = max(ws_f.max_row or 1, 1)
            max_c = max(ws_f.max_column or 1, 1)
            self.sheet_dims[sname] = (max_r, max_c)

            for col_let, dim in ws_f.column_dimensions.items():
                if dim.width:
                    try:
                        self.col_widths[(sname, col_to_idx(col_let))] = float(dim.width)
                    except Exception:
                        pass

            for r_idx, rdim in ws_f.row_dimensions.items():
                try:
                    if rdim.height:
                        self.row_heights[(sname, int(r_idx))] = float(rdim.height)
                    if getattr(rdim, "hidden", False):
                        self.hidden_rows.setdefault(sname, set()).add(int(r_idx))
                except Exception:
                    pass

            if ws_f.auto_filter and ws_f.auto_filter.ref:
                self.autofilter_ranges[sname] = str(ws_f.auto_filter.ref)

            try:
                ps_dict: Dict[str, Any] = {}
                ori = getattr(ws_f.page_setup, "orientation", None)
                if ori in ("portrait", "landscape"):
                    ps_dict["orientation"] = ori
                if getattr(ws_f, "print_area", None):
                    pa_str = str(ws_f.print_area).split("!", 1)[-1].replace("$", "")
                    m_pa = re.match(r"^([A-Za-z]+)(\d+):([A-Za-z]+)(\d+)$", pa_str)
                    if m_pa:
                        ps_dict["print_area"] = (
                            int(m_pa.group(2)), col_to_idx(m_pa.group(1)),
                            int(m_pa.group(4)), col_to_idx(m_pa.group(3)),
                        )
                left_m = getattr(ws_f.page_margins, "left", None)
                if left_m is not None:
                    if left_m <= 0.4:
                        ps_dict["margins"] = "narrow"
                    elif left_m >= 0.9:
                        ps_dict["margins"] = "wide"
                    else:
                        ps_dict["margins"] = "normal"
                if ps_dict:
                    self.page_setup[sname] = ps_dict
            except Exception:
                pass

            try:
                for cf in ws_f.conditional_formatting:
                    sqref = str(cf.sqref)
                    for rule in cf.rules:
                        rtype = getattr(rule, "type", "")
                        if rtype == "dataBar":
                            col_hex = "#63BE7B"
                            if rule.dataBar and rule.dataBar.color:
                                col_hex = _parse_openpyxl_color(rule.dataBar.color) or col_hex
                            self.conditional_rules.append(ConditionalRule(sname, sqref, "databar", bar_color=col_hex))
                        elif rtype == "colorScale":
                            self.conditional_rules.append(ConditionalRule(sname, sqref, "colorscale"))
                        elif rtype == "duplicateValues":
                            self.conditional_rules.append(ConditionalRule(sname, sqref, "duplicate"))
                        elif rtype == "containsText" and getattr(rule, "text", None):
                            bg = _parse_openpyxl_color(rule.dxf.fill.fgColor) if (rule.dxf and rule.dxf.fill) else "#C6EFCE"
                            fg = _parse_openpyxl_color(rule.dxf.font.color) if (rule.dxf and rule.dxf.font) else "#006100"
                            self.conditional_rules.append(ConditionalRule(sname, sqref, "contains", val1=str(rule.text), bg_color=bg, fg_color=fg))
                        elif rtype == "cellIs" and getattr(rule, "formula", None):
                            op_map = {"greaterThan": "gt", "lessThan": "lt"}
                            op_k = op_map.get(getattr(rule, "operator", ""))
                            if op_k:
                                try:
                                    v1 = float(str(rule.formula[0]))
                                except Exception:
                                    v1 = str(rule.formula[0])
                                bg = _parse_openpyxl_color(rule.dxf.fill.fgColor) if (rule.dxf and rule.dxf.fill) else "#FFC7CE"
                                fg = _parse_openpyxl_color(rule.dxf.font.color) if (rule.dxf and rule.dxf.font) else "#9C0006"
                                self.conditional_rules.append(ConditionalRule(sname, sqref, op_k, val1=v1, bg_color=bg, fg_color=fg))
            except Exception:
                pass

            self.merged_ranges[sname] = [
                (rng.min_row, rng.min_col, rng.max_row, rng.max_col)
                for rng in ws_f.merged_cells.ranges
            ]
            if ws_f.freeze_panes:
                self.freeze_panes[sname] = str(ws_f.freeze_panes)
            try:
                if getattr(ws_f.protection, "sheet", False):
                    self.protected_sheets.add(sname)
            except Exception:
                pass

            try:
                for dv in ws_f.data_validations.dataValidation:
                    if dv.type == "list" and dv.formula1:
                        raw_f1 = str(dv.formula1).strip()
                        if raw_f1.startswith("="):
                            for rng in dv.sqref.ranges:
                                for c_coord in expand_range_cells(str(rng), max_cells=10000):
                                    self.data_validation_formulas[(sname, c_coord)] = raw_f1
                        else:
                            raw_list = raw_f1.strip('"')
                            opts = [x.strip() for x in raw_list.split(",") if x.strip()]
                            if opts:
                                for rng in dv.sqref.ranges:
                                    for c_coord in expand_range_cells(str(rng), max_cells=10000):
                                        self.data_validations[(sname, c_coord)] = opts
                    elif dv.type in ("whole", "decimal", "date", "textLength", "custom"):
                        rtype = "text_length" if dv.type == "textLength" else str(dv.type)
                        rule = {
                            "type": rtype,
                            "operator": str(dv.operator or "between"),
                            "formula1": str(dv.formula1 or ""),
                            "formula2": str(dv.formula2 or ""),
                            "allow_blank": bool(dv.allow_blank if dv.allow_blank is not None else True),
                            "error_title": str(dv.errorTitle or ""),
                            "error_message": str(dv.error or ""),
                        }
                        for rng in dv.sqref.ranges:
                            for c_coord in expand_range_cells(str(rng), max_cells=10000):
                                self.validation_rules[(sname, c_coord)] = dict(rule)
            except Exception:
                pass

            for r in range(1, max_r + 1):
                for c in range(1, max_c + 1):
                    coord = f"{get_column_letter(c)}{r}"
                    cell_f = ws_f.cell(r, c)
                    raw = cell_f.value
                    val = ws_v.cell(r, c).value
                    if cell_f.comment and cell_f.comment.text:
                        self.comments[(sname, coord)] = str(cell_f.comment.text)

                    # Read style if non-default or cell has content
                    style = self._extract_style(cell_f)
                    if raw is None and val is None and not _has_custom_style(style):
                        continue

                    is_f = isinstance(raw, str) and raw.startswith("=")
                    err = None
                    if isinstance(val, str) and val.upper() in EXCEL_ERRORS:
                        err = val.upper()
                    elif isinstance(raw, str) and raw.upper() in EXCEL_ERRORS:
                        err = raw.upper()

                    self.cells[(sname, coord)] = CellInfo(
                        sheet=sname,
                        coord=coord,
                        row=r,
                        col=c,
                        raw=raw,
                        cached_value=val,
                        is_formula=is_f,
                        error_text=err,
                        style=style,
                    )

        return  # closed cleanly by contextlib.closing in _load_and_analyze

    def _extract_style(self, cell: Any) -> CellStyle:
        st = CellStyle()
        try:
            if cell.font:
                st.font_family = cell.font.name or "Aptos Narrow"
                st.font_size = int(cell.font.size or 11)
                st.bold = bool(cell.font.bold)
                st.italic = bool(cell.font.italic)
                st.underline = bool(cell.font.underline)
                st.strike = bool(cell.font.strike)
                st.fg_color = _parse_openpyxl_color(cell.font.color)
            if cell.fill and cell.fill.fill_type == "solid":
                st.bg_color = _parse_openpyxl_color(cell.fill.fgColor)
            if cell.alignment:
                st.h_align = cell.alignment.horizontal or "auto"
                st.v_align = cell.alignment.vertical or "bottom"
                st.wrap_text = bool(cell.alignment.wrap_text)
                st.indent = int(getattr(cell.alignment, "indent", 0) or 0)
            if cell.number_format:
                st.number_format = str(cell.number_format)
            if cell.border:
                b = cell.border
                st.border_left = getattr(b.left, "style", None) is not None
                st.border_right = getattr(b.right, "style", None) is not None
                st.border_top = getattr(b.top, "style", None) is not None
                b_sty = getattr(b.bottom, "style", None)
                st.border_bottom = "double" if b_sty == "double" else ("thin" if b_sty else "")
                st.border_thin = st.border_left and st.border_right and st.border_top and bool(st.border_bottom)
        except Exception:
            pass
        return st

    def _rebuild_analysis(self, recalc_all: bool = False, recalc_missing: bool = False) -> None:
        self.col_headers.clear()
        self.row_headers.clear()

        # Recompute sheet dims
        for sname in self.sheets:
            max_r, max_c = 1, 1
            for (sh, _), ci in self.cells.items():
                if sh == sname:
                    max_r = max(max_r, ci.row)
                    max_c = max(max_c, ci.col)
            self.sheet_dims[sname] = (max_r, max_c)

        # Clear old graph edges
        for ci in self.cells.values():
            ci.precedents.clear()
            ci.precedent_ranges.clear()
            ci.dependents.clear()
            ci.label = ""

        # 1. Infer headers per sheet
        for sname in self.sheets:
            max_r, max_c = self.sheet_dims[sname]
            header_row = 1
            for r in range(1, min(max_r + 1, 12)):
                str_count = 0
                for c in range(1, min(max_c + 1, 30)):
                    ci = self.cells.get((sname, f"{get_column_letter(c)}{r}"))
                    if ci and not ci.is_formula and isinstance(ci.raw, str) and ci.raw.strip():
                        str_count += 1
                if str_count >= 2:
                    header_row = r
                    break

            for c in range(1, max_c + 1):
                ci = self.cells.get((sname, f"{get_column_letter(c)}{header_row}"))
                if ci and isinstance(ci.raw, str) and ci.raw.strip():
                    self.col_headers[(sname, c)] = ci.raw.strip()

            for r in range(header_row + 1, max_r + 1):
                for c in (1, 2):
                    ci = self.cells.get((sname, f"{get_column_letter(c)}{r}"))
                    if ci and not ci.is_formula and isinstance(ci.raw, str) and ci.raw.strip():
                        self.row_headers[(sname, r)] = ci.raw.strip()
                        break

        for ci in self.cells.values():
            ch = self.col_headers.get((ci.sheet, ci.col), "")
            rh = self.row_headers.get((ci.sheet, ci.row), "")
            if ch and rh and ch != rh:
                ci.label = f"{ch} ({rh})"
            elif ch:
                ci.label = ch
            elif rh:
                ci.label = rh

        # 2. Build dependency graph (including Defined Name targets)
        dn_lookup = {dn.upper(): expr for dn, expr in self.defined_names.items()}
        for key, ci in self.cells.items():
            if not ci.is_formula:
                continue
            try:
                ast = parse_formula(str(ci.raw))
                c_refs, r_refs = extract_references(ast, ci.sheet)
                # Also extract cell/range refs from any Defined Names referenced in the AST
                def _walk_names(n: ASTNode) -> None:
                    if isinstance(n, RefNode) and n.sheet is None and not n.is_range:
                        nm = n.ref.replace("$", "").upper()
                        if nm in dn_lookup:
                            try:
                                dn_ast = parse_formula("=" + dn_lookup[nm].lstrip("="))
                                dc, dr = extract_references(dn_ast, ci.sheet)
                                c_refs.update(dc)
                                r_refs.update(dr)
                            except Exception:
                                pass
                    elif isinstance(n, UnaryOpNode):
                        _walk_names(n.operand)
                    elif isinstance(n, BinaryOpNode):
                        _walk_names(n.left)
                        _walk_names(n.right)
                    elif isinstance(n, FuncCallNode):
                        for a in n.args:
                            _walk_names(a)
                    elif isinstance(n, InvokeNode):
                        _walk_names(n.callee)
                        for a in n.args:
                            _walk_names(a)
                _walk_names(ast)

                ci.precedent_ranges = r_refs
                all_precs = set(c_refs)
                for sh, rng in r_refs:
                    dims = self.sheet_dims.get(sh)
                    for cell_coord in expand_range_cells(rng, max_cells=10000, sheet_dims=dims):
                        all_precs.add((sh, cell_coord))
                ci.precedents = all_precs
                for pkey in all_precs:
                    if pkey in self.cells:
                        self.cells[pkey].dependents.add(key)
            except Exception:
                pass

        # 3. Detect circular references
        self._detect_cycles()

        # 4. Evaluate formulas if requested
        if recalc_all or recalc_missing:
            self.recalculate(only_missing=not recalc_all)

        # 5. Classify cell roles
        for key, ci in self.cells.items():
            if ci.error_text:
                ci.role = "error"
            elif ci.is_formula:
                ci.role = "output" if len(ci.dependents) == 0 else "formula"
            elif ci.raw is not None:
                if len(ci.dependents) > 0:
                    ci.role = "input"
                else:
                    ci.role = "static"
            else:
                ci.role = "static"

        # 6. Group formula patterns (Business Rules)
        self._extract_business_rules()

    def _make_evaluator(self) -> FormulaEvaluator:
        def get_val(sh: str, coord: str) -> Any:
            if sh not in self.sheets:
                return "#REF!"
            ci = self.cells.get((sh, coord.upper()))
            if not ci:
                return None
            return ci.cached_value if (ci.is_formula or ci.spill_parent is not None) else ci.raw

        def is_f_cb(sh: str, coord: str) -> bool:
            ci = self.cells.get((sh, coord.upper()))
            return bool(ci and ci.is_formula)

        def resolve_name(name: str) -> Optional[str]:
            k = name.strip()
            for dn, expr in self.defined_names.items():
                if dn.upper() == k.upper():
                    return expr
            return None

        return FormulaEvaluator(
            get_val,
            lambda sh: self.sheet_dims.get(sh, (1, 1)),
            is_f_cb,
            resolve_name,
            is_row_hidden_cb=lambda sh, r: r in self.hidden_rows.get(sh, set()),
        )

    def recalculate(self, only_missing: bool = False) -> None:
        """Evaluates all formula cells in topological order, including Excel 2024 Dynamic Array Spilling."""
        # Remove old dynamic spill cells before re-evaluating
        if not only_missing:
            for k in [k for k, ci in self.cells.items() if ci.spill_parent is not None]:
                self.cells.pop(k, None)

        circular_set = set(self.circular_refs)
        formula_keys = [k for k, ci in self.cells.items() if ci.is_formula]
        if not formula_keys and not self.data_validation_formulas:
            return

        order: List[Tuple[str, str]] = []
        visited: Set[Tuple[str, str]] = set()
        visiting: Set[Tuple[str, str]] = set()

        def visit(k: Tuple[str, str]) -> None:
            if k in visited or k in visiting:
                return
            visiting.add(k)
            ci = self.cells.get(k)
            if ci:
                for p in ci.precedents:
                    pci = self.cells.get(p)
                    if pci and pci.is_formula:
                        visit(p)
            visiting.remove(k)
            visited.add(k)
            order.append(k)

        for k in formula_keys:
            visit(k)

        evaluator = self._make_evaluator()

        def _eval_one(k: Tuple[str, str], ci: CellInfo) -> bool:
            if k in circular_set:
                ci.cached_value = "#REF!"
                ci.error_text = "#REF!"
                return False
            res = evaluator.evaluate_full(str(ci.raw), ci.sheet)
            if _is_matrix(res):
                rows_n = len(res)
                cols_n = len(res[0]) if rows_n else 0
                if rows_n == 1 and cols_n == 1:
                    scalar = res[0][0]
                    ci.cached_value = scalar
                    ci.error_text = str(scalar).upper() if isinstance(scalar, str) and scalar.upper() in EXCEL_ERRORS else None
                    return False
                blocked = False
                for dr in range(rows_n):
                    for dc in range(cols_n):
                        if dr == 0 and dc == 0:
                            continue
                        t_coord = f"{idx_to_col(ci.col + dc)}{ci.row + dr}"
                        existing = self.cells.get((ci.sheet, t_coord))
                        if existing and existing.raw is not None and existing.spill_parent != (ci.sheet, ci.coord):
                            blocked = True
                            break
                    if blocked:
                        break
                if blocked:
                    ci.cached_value = "#SPILL!"
                    ci.error_text = "#SPILL!"
                    return False
                top_v = res[0][0] if (rows_n and cols_n) else None
                ci.cached_value = top_v
                ci.error_text = str(top_v).upper() if isinstance(top_v, str) and top_v.upper() in EXCEL_ERRORS else None
                for dr in range(rows_n):
                    for dc in range(cols_n):
                        if dr == 0 and dc == 0:
                            continue
                        t_coord = f"{idx_to_col(ci.col + dc)}{ci.row + dr}"
                        val = res[dr][dc]
                        existing = self.cells.get((ci.sheet, t_coord))
                        st = replace(existing.style) if existing else CellStyle(font_family=self.default_font, font_size=self.default_font_size)
                        s_err = str(val).upper() if isinstance(val, str) and val.upper() in EXCEL_ERRORS else None
                        self.cells[(ci.sheet, t_coord)] = CellInfo(
                            sheet=ci.sheet,
                            coord=t_coord,
                            row=ci.row + dr,
                            col=ci.col + dc,
                            raw=None,
                            cached_value=val,
                            is_formula=False,
                            role="error" if s_err else "output",
                            error_text=s_err,
                            style=st,
                            spill_parent=(ci.sheet, ci.coord),
                        )
                        max_r, max_c = self.sheet_dims.get(ci.sheet, (1, 1))
                        self.sheet_dims[ci.sheet] = (max(max_r, ci.row + dr), max(max_c, ci.col + dc))
                return True
            ci.cached_value = res
            if isinstance(res, str) and res.upper() in EXCEL_ERRORS:
                ci.error_text = res.upper()
            else:
                ci.error_text = None
            return False

        spilled_keys: Set[Tuple[str, str]] = set()
        for k in order:
            ci = self.cells.get(k)
            if not ci or not ci.is_formula:
                continue
            if only_missing and ci.cached_value is not None:
                continue
            if _eval_one(k, ci):
                spilled_keys.add(k)

        # Re-evaluate any formulas whose precedents were populated by dynamic array spills
        if spilled_keys:
            spill_coords = {k for k, ci in self.cells.items() if ci.spill_parent is not None}
            for k in order:
                if k in spilled_keys:
                    continue
                ci = self.cells.get(k)
                if ci and ci.is_formula and (ci.precedents & spill_coords):
                    _eval_one(k, ci)

        # Evaluate dynamic formula-driven dropdown lists (e.g. =OFFSET(...), =UNIQUE(...), =Sheet2!A2:A10)
        for (dv_sh, dv_coord), dv_expr in list(self.data_validation_formulas.items()):
            if dv_sh not in self.sheets:
                continue
            try:
                res = evaluator.evaluate_full(dv_expr, dv_sh)
                flat = [
                    v for row in (res if _is_matrix(res) else [[res]]) for v in row
                ]
                seen_opts: Set[str] = set()
                opts: List[str] = []
                for v in flat:
                    if v is None or (isinstance(v, str) and v.upper() in EXCEL_ERRORS):
                        continue
                    s = str(v).strip()
                    if s and s not in seen_opts:
                        seen_opts.add(s)
                        opts.append(s)
                if opts:
                    self.data_validations[(dv_sh, dv_coord)] = opts
                else:
                    self.data_validations.pop((dv_sh, dv_coord), None)
            except Exception:
                pass

    # ------------------------------------------------------------------
    # LIVE EDITING OPERATIONS
    # ------------------------------------------------------------------
    def set_cell(self, sheet: str, coord: str, raw_input: Any, recalc: bool = True) -> CellInfo:
        coord = coord.upper()
        m = re.match(r"^([A-Z]+)(\d+)$", coord)
        if not m:
            raise ValueError(f"Invalid coordinate: {coord}")
        col = col_to_idx(m.group(1))
        row = int(m.group(2))

        existing = self.cells.get((sheet, coord))
        style = existing.style if existing else CellStyle(font_family=self.default_font, font_size=self.default_font_size)
        text_escaped = isinstance(raw_input, str) and raw_input.lstrip().startswith("'")
        val = _coerce_input_value(raw_input, auto_coerce=self.auto_coerce_numbers)

        if val is None and not _has_custom_style(style):
            self.cells.pop((sheet, coord), None)
            self.is_dirty = True
            if recalc:
                self._rebuild_analysis(recalc_all=self.auto_recalc)
            return CellInfo(sheet=sheet, coord=coord, row=row, col=col, raw=None, cached_value=None)

        is_f = (not text_escaped) and isinstance(val, str) and val.startswith("=")
        err = val.upper() if isinstance(val, str) and val.upper() in EXCEL_ERRORS else None
        ci = CellInfo(
            sheet=sheet,
            coord=coord,
            row=row,
            col=col,
            raw=val,
            cached_value=None if is_f else val,
            is_formula=is_f,
            error_text=err,
            style=style,
        )
        self.cells[(sheet, coord)] = ci
        self.is_dirty = True
        if recalc:
            self._rebuild_analysis(recalc_all=self.auto_recalc)
        return self.cells[(sheet, coord)]

    def set_cell_style(self, sheet: str, coord: str, **kwargs: Any) -> None:
        coord = coord.upper()
        ci = self.cells.get((sheet, coord))
        if not ci:
            m = re.match(r"^([A-Z]+)(\d+)$", coord)
            if not m:
                return
            ci = CellInfo(
                sheet=sheet,
                coord=coord,
                row=int(m.group(2)),
                col=col_to_idx(m.group(1)),
                raw=None,
                cached_value=None,
            )
            self.cells[(sheet, coord)] = ci
        for k, v in kwargs.items():
            if hasattr(ci.style, k):
                setattr(ci.style, k, v)
        self.is_dirty = True

    def fill_formula_down(self, sheet: str, start_row: int, end_row: int, col: int) -> int:
        col_let = idx_to_col(col)
        src = self.cells.get((sheet, f"{col_let}{start_row}"))
        if not src or not src.is_formula:
            return 0
        count = 0
        for r in range(start_row + 1, end_row + 1):
            shifted = shift_formula_references(str(src.raw), r - start_row, 0)
            coord = f"{col_let}{r}"
            existing = self.cells.get((sheet, coord))
            st = replace(existing.style) if existing else replace(src.style)
            self.cells[(sheet, coord)] = CellInfo(
                sheet=sheet,
                coord=coord,
                row=r,
                col=col,
                raw=shifted,
                cached_value=None,
                is_formula=True,
                style=st,
            )
            count += 1
        if count > 0:
            self.is_dirty = True
            self._rebuild_analysis(recalc_all=True)
        return count

    def add_sheet(self, name: Optional[str] = None) -> str:
        if not name:
            idx = len(self.sheets) + 1
            while f"Sheet{idx}" in self.sheets:
                idx += 1
            name = f"Sheet{idx}"
        elif name in self.sheets:
            raise ValueError(f"Sheet '{name}' sudah ada.")
        self.sheets.append(name)
        self.sheet_dims[name] = (1, 1)
        self.is_dirty = True
        return name

    def rename_sheet(self, old_name: str, new_name: str) -> bool:
        new_name = re.sub(r"[\\/?*\[\]:]", "_", new_name.strip())[:31]
        if not new_name or old_name not in self.sheets or new_name in self.sheets:
            return False
        idx = self.sheets.index(old_name)
        self.sheets[idx] = new_name
        self.sheet_dims[new_name] = self.sheet_dims.pop(old_name, (1, 1))

        new_cells: Dict[Tuple[str, str], CellInfo] = {}
        for (sh, coord), ci in self.cells.items():
            if ci.is_formula:
                ci.raw = rewrite_formula_sheet_refs(str(ci.raw), old_name, new_name)
            if sh == old_name:
                ci.sheet = new_name
                if isinstance(ci.spill_parent, tuple) and ci.spill_parent[0] == old_name:
                    ci.spill_parent = (new_name, ci.spill_parent[1])
                new_cells[(new_name, coord)] = ci
            else:
                new_cells[(sh, coord)] = ci
        self.cells = new_cells

        self.col_widths = {(new_name if sh == old_name else sh, c): w for (sh, c), w in self.col_widths.items()}
        self.row_heights = {(new_name if sh == old_name else sh, r): h for (sh, r), h in self.row_heights.items()}
        if old_name in self.merged_ranges:
            self.merged_ranges[new_name] = self.merged_ranges.pop(old_name)
        if old_name in self.freeze_panes:
            self.freeze_panes[new_name] = self.freeze_panes.pop(old_name)
        self.data_validations = {(new_name if sh == old_name else sh, c): opts for (sh, c), opts in self.data_validations.items()}
        self.data_validation_formulas = {
            (new_name if sh == old_name else sh, c): rewrite_formula_sheet_refs(expr, old_name, new_name)
            for (sh, c), expr in self.data_validation_formulas.items()
        }
        self.validation_rules = {(new_name if sh == old_name else sh, c): r for (sh, c), r in self.validation_rules.items()}
        for rule in self.conditional_rules:
            if rule.sheet == old_name:
                rule.sheet = new_name
        self.comments = {(new_name if sh == old_name else sh, c): txt for (sh, c), txt in self.comments.items()}
        new_sparks: Dict[Tuple[str, str], SparklineSpec] = {}
        for (sh, c), sp in self.sparklines.items():
            if sh == old_name:
                sp.sheet = new_name
                new_sparks[(new_name, c)] = sp
            else:
                new_sparks[(sh, c)] = sp
        self.sparklines = new_sparks
        if old_name in self.protected_sheets:
            self.protected_sheets.discard(old_name)
            self.protected_sheets.add(new_name)
        if old_name in self.page_setup:
            self.page_setup[new_name] = self.page_setup.pop(old_name)
        if old_name in self.hidden_rows:
            self.hidden_rows[new_name] = self.hidden_rows.pop(old_name)
        if old_name in self.column_filters:
            self.column_filters[new_name] = self.column_filters.pop(old_name)
        if old_name in self.autofilter_ranges:
            self.autofilter_ranges[new_name] = self.autofilter_ranges.pop(old_name)
        for dn, expr in list(self.defined_names.items()):
            self.defined_names[dn] = rewrite_formula_sheet_refs("=" + expr.lstrip("="), old_name, new_name).lstrip("=")

        self.is_dirty = True
        self._rebuild_analysis(recalc_all=True)
        return True

    def move_sheet(self, name: str, delta: int) -> bool:
        if name not in self.sheets:
            return False
        idx = self.sheets.index(name)
        new_idx = idx + delta
        if new_idx < 0 or new_idx >= len(self.sheets):
            return False
        self.sheets.pop(idx)
        self.sheets.insert(new_idx, name)
        self.is_dirty = True
        return True

    def delete_sheet(self, name: str) -> bool:
        if len(self.sheets) <= 1 or name not in self.sheets:
            return False
        self.sheets.remove(name)
        self.sheet_dims.pop(name, None)
        self.cells = {k: v for k, v in self.cells.items() if k[0] != name}
        for ci in self.cells.values():
            if ci.is_formula:
                ci.raw = rewrite_formula_sheet_refs(str(ci.raw), name, None)
        self.col_widths = {k: v for k, v in self.col_widths.items() if k[0] != name}
        self.row_heights = {k: v for k, v in self.row_heights.items() if k[0] != name}
        self.merged_ranges.pop(name, None)
        self.freeze_panes.pop(name, None)
        self.data_validations = {k: v for k, v in self.data_validations.items() if k[0] != name}
        self.data_validation_formulas = {k: v for k, v in self.data_validation_formulas.items() if k[0] != name}
        self.validation_rules = {k: v for k, v in self.validation_rules.items() if k[0] != name}
        self.conditional_rules = [r for r in self.conditional_rules if r.sheet != name]
        self.comments = {k: v for k, v in self.comments.items() if k[0] != name}
        self.sparklines = {k: v for k, v in self.sparklines.items() if k[0] != name}
        self.protected_sheets.discard(name)
        self.page_setup.pop(name, None)
        self.hidden_rows.pop(name, None)
        self.column_filters.pop(name, None)
        self.autofilter_ranges.pop(name, None)
        self.is_dirty = True
        self._rebuild_analysis(recalc_all=True)
        return True

    def _apply_structural_shift(self, sheet: str, axis: str, idx: int, delta: int) -> None:
        # 1. Shift formulas across ALL sheets that reference `sheet`
        for ci in self.cells.values():
            if ci.is_formula:
                ci.raw = adjust_formula_for_structural_edit(str(ci.raw), ci.sheet, sheet, axis, idx, delta)

        # 2. Shift cell keys on `sheet`
        updated: Dict[Tuple[str, str], CellInfo] = {}
        for (sh, coord), ci in self.cells.items():
            if sh != sheet:
                updated[(sh, coord)] = ci
                continue
            pos = ci.row if axis == "row" else ci.col
            if delta < 0 and pos == idx:
                continue
            if (delta > 0 and pos >= idx) or (delta < 0 and pos > idx):
                if axis == "row":
                    ci.row += delta
                else:
                    ci.col += delta
                ci.coord = f"{idx_to_col(ci.col)}{ci.row}"
            updated[(sh, ci.coord)] = ci
        self.cells = updated

        # 3. Shift per-coord / per-row / per-col metadata
        def _shift_coord_str(c_str: str) -> Optional[str]:
            m = re.match(r"^([A-Za-z]+)(\d+)$", c_str)
            if not m:
                return c_str
            c_i, r_i = col_to_idx(m.group(1)), int(m.group(2))
            pos = r_i if axis == "row" else c_i
            if delta < 0 and pos == idx:
                return None
            if (delta > 0 and pos >= idx) or (delta < 0 and pos > idx):
                if axis == "row":
                    r_i += delta
                else:
                    c_i += delta
            return f"{idx_to_col(c_i)}{r_i}"

        self.comments = {
            k: v for k, v in (
                ((sh, _shift_coord_str(c)) if sh == sheet else (sh, c), txt)
                for (sh, c), txt in self.comments.items()
            ) if k[1] is not None
        }
        self.data_validations = {
            k: v for k, v in (
                ((sh, _shift_coord_str(c)) if sh == sheet else (sh, c), opts)
                for (sh, c), opts in self.data_validations.items()
            ) if k[1] is not None
        }
        self.data_validation_formulas = {
            k: v for k, v in (
                (
                    (sh, _shift_coord_str(c)) if sh == sheet else (sh, c),
                    adjust_formula_for_structural_edit(expr, sheet, sh, axis, idx, delta),
                )
                for (sh, c), expr in self.data_validation_formulas.items()
            ) if k[1] is not None
        }
        self.validation_rules = {
            k: v for k, v in (
                ((sh, _shift_coord_str(c)) if sh == sheet else (sh, c), rule)
                for (sh, c), rule in self.validation_rules.items()
            ) if k[1] is not None
        }
        new_sparks: Dict[Tuple[str, str], SparklineSpec] = {}
        for (sh, c), sp in self.sparklines.items():
            if sh != sheet:
                new_sparks[(sh, c)] = sp
            else:
                nc = _shift_coord_str(c)
                if nc is not None:
                    sp.target_coord = nc
                    new_sparks[(sh, nc)] = sp
        self.sparklines = new_sparks

        if axis == "row":
            new_rh: Dict[Tuple[str, int], float] = {}
            for (sh, r), h in self.row_heights.items():
                if sh != sheet:
                    new_rh[(sh, r)] = h
                elif delta < 0 and r == idx:
                    continue
                elif (delta > 0 and r >= idx) or (delta < 0 and r > idx):
                    new_rh[(sh, r + delta)] = h
                else:
                    new_rh[(sh, r)] = h
            self.row_heights = new_rh
            if sheet in self.hidden_rows:
                self.hidden_rows[sheet] = {
                    r + delta if ((delta > 0 and r >= idx) or (delta < 0 and r > idx)) else r
                    for r in self.hidden_rows[sheet]
                    if not (delta < 0 and r == idx)
                }
        else:
            new_cw: Dict[Tuple[str, int], float] = {}
            for (sh, c), w in self.col_widths.items():
                if sh != sheet:
                    new_cw[(sh, c)] = w
                elif delta < 0 and c == idx:
                    continue
                elif (delta > 0 and c >= idx) or (delta < 0 and c > idx):
                    new_cw[(sh, c + delta)] = w
                else:
                    new_cw[(sh, c)] = w
            self.col_widths = new_cw

        if sheet in self.merged_ranges:
            new_m = []
            for r1, c1, r2, c2 in self.merged_ranges[sheet]:
                if axis == "row":
                    if delta < 0 and r1 == r2 == idx:
                        continue
                    nr1 = r1 + delta if ((delta > 0 and r1 >= idx) or (delta < 0 and r1 > idx)) else r1
                    nr2 = r2 + delta if ((delta > 0 and r2 >= idx) or (delta < 0 and r2 >= idx)) else r2
                    if nr2 >= nr1:
                        new_m.append((nr1, c1, nr2, c2))
                else:
                    if delta < 0 and c1 == c2 == idx:
                        continue
                    nc1 = c1 + delta if ((delta > 0 and c1 >= idx) or (delta < 0 and c1 > idx)) else c1
                    nc2 = c2 + delta if ((delta > 0 and c2 >= idx) or (delta < 0 and c2 >= idx)) else c2
                    if nc2 >= nc1:
                        new_m.append((r1, nc1, r2, nc2))
            self.merged_ranges[sheet] = new_m

        self.is_dirty = True
        self._rebuild_analysis(recalc_all=True)

    def insert_row(self, sheet: str, row_idx: int) -> None:
        self._apply_structural_shift(sheet, "row", row_idx, 1)

    def delete_row(self, sheet: str, row_idx: int) -> None:
        self._apply_structural_shift(sheet, "row", row_idx, -1)

    def insert_col(self, sheet: str, col_idx: int) -> None:
        self._apply_structural_shift(sheet, "col", col_idx, 1)

    def delete_col(self, sheet: str, col_idx: int) -> None:
        self._apply_structural_shift(sheet, "col", col_idx, -1)

    def save_workbook(self, path: str) -> None:
        wb = openpyxl.Workbook()
        try:
            self._write_workbook_object(wb, path)
        finally:
            wb.close()
        self.file_path = path
        self.is_dirty = False

    def _write_workbook_object(self, wb: Any, path: str) -> None:
        # Remove default sheet
        default_ws = wb.active
        for idx, sname in enumerate(self.sheets):
            ws = default_ws if idx == 0 else wb.create_sheet(sname)
            ws.title = sname

            for (sh, col_idx), w in self.col_widths.items():
                if sh == sname:
                    ws.column_dimensions[get_column_letter(col_idx)].width = w

            for (sh, row_idx), h in self.row_heights.items():
                if sh == sname:
                    ws.row_dimensions[row_idx].height = h

            for r_hid in self.hidden_rows.get(sname, set()):
                ws.row_dimensions[r_hid].hidden = True

            for (sh, _), ci in self.cells.items():
                if sh != sname:
                    continue
                c = ws.cell(ci.row, ci.col, value=ci.raw)
                if not ci.is_formula and isinstance(ci.raw, str) and ci.raw.startswith("="):
                    c.data_type = "s"
                st = ci.style
                fg = st.fg_color.lstrip("#") if st.fg_color else None
                c.font = Font(
                    name=st.font_family or self.default_font or "Calibri",
                    size=st.font_size or self.default_font_size or 11,
                    bold=st.bold,
                    italic=st.italic,
                    underline="single" if st.underline else None,
                    strike=st.strike,
                    color=fg,
                )
                if st.bg_color:
                    bg = st.bg_color.lstrip("#")
                    c.fill = PatternFill(start_color=bg, end_color=bg, fill_type="solid")
                if st.h_align != "auto" or st.v_align != "bottom" or st.wrap_text or st.indent > 0:
                    c.alignment = Alignment(
                        horizontal=None if st.h_align == "auto" else st.h_align,
                        vertical=st.v_align or "bottom",
                        wrap_text=st.wrap_text,
                        indent=max(0, st.indent),
                    )
                if st.number_format and st.number_format != "General":
                    c.number_format = st.number_format
                if st.border_thin or st.border_top or st.border_bottom or st.border_left or st.border_right:
                    thin = Side(style="thin", color="8A8886")
                    dbl = Side(style="double", color="252423")
                    c.border = Border(
                        left=thin if (st.border_thin or st.border_left) else None,
                        right=thin if (st.border_thin or st.border_right) else None,
                        top=thin if (st.border_thin or st.border_top) else None,
                        bottom=dbl if st.border_bottom == "double" else (thin if (st.border_thin or st.border_bottom == "thin") else None),
                    )
                if (sname, ci.coord) in self.comments:
                    c.comment = Comment(self.comments[(sname, ci.coord)], self.author_name or "AutoXsheet")
            for (csh, ccoord), ctext in self.comments.items():
                if csh == sname and ctext and (csh, ccoord) not in self.cells:
                    ws[ccoord].comment = Comment(ctext, self.author_name or "AutoXsheet")
            if sname in self.protected_sheets:
                ws.protection.sheet = True
            for (r1, c1, r2, c2) in self.merged_ranges.get(sname, []):
                ws.merge_cells(start_row=r1, start_column=c1, end_row=r2, end_column=c2)
            if self.freeze_panes.get(sname):
                ws.freeze_panes = self.freeze_panes[sname]
            if self.autofilter_ranges.get(sname):
                ws.auto_filter.ref = self.autofilter_ranges[sname]

            ps = self.page_setup.get(sname, {})
            if ps.get("orientation") in ("portrait", "landscape"):
                ws.page_setup.orientation = ps["orientation"]
            if ps.get("margins") in ("narrow", "normal", "wide"):
                m_in = {"narrow": 0.25, "normal": 0.7, "wide": 1.0}[ps["margins"]]
                ws.page_margins.left = m_in
                ws.page_margins.right = m_in
            if ps.get("print_area"):
                pr1, pc1, pr2, pc2 = ps["print_area"]
                ws.print_area = f"{get_column_letter(pc1)}{pr1}:{get_column_letter(pc2)}{pr2}"

            # Save Conditional Formatting rules
            for rule in self.conditional_rules:
                if rule.sheet != sname:
                    continue
                try:
                    if rule.op == "databar":
                        cf_r = DataBarRule(start_type="min", end_type="max", color=(rule.bar_color or "#63BE7B").lstrip("#"))
                    elif rule.op == "colorscale":
                        cf_r = ColorScaleRule(
                            start_type="min", start_color="F8696B",
                            mid_type="percentile", mid_value=50, mid_color="FFEB84",
                            end_type="max", end_color="63BE7B",
                        )
                    elif rule.op == "duplicate":
                        cf_r = Rule(
                            type="duplicateValues",
                            dxf=openpyxl.styles.differential.DifferentialStyle(
                                fill=PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid"),
                                font=Font(color="9C0006"),
                            ),
                        )
                    elif rule.op in ("gt", "lt"):
                        op_xl = "greaterThan" if rule.op == "gt" else "lessThan"
                        bg_c = (rule.bg_color or "#FFC7CE").lstrip("#")
                        fg_c = (rule.fg_color or "#9C0006").lstrip("#")
                        cf_r = CellIsRule(
                            operator=op_xl,
                            formula=[str(rule.val1)],
                            fill=PatternFill(start_color=bg_c, end_color=bg_c, fill_type="solid"),
                            font=Font(color=fg_c),
                        )
                    elif rule.op == "contains":
                        bg_c = (rule.bg_color or "#C6EFCE").lstrip("#")
                        fg_c = (rule.fg_color or "#006100").lstrip("#")
                        cf_r = Rule(
                            type="containsText",
                            operator="containsText",
                            text=str(rule.val1 or ""),
                            dxf=openpyxl.styles.differential.DifferentialStyle(
                                fill=PatternFill(start_color=bg_c, end_color=bg_c, fill_type="solid"),
                                font=Font(color=fg_c),
                            ),
                        )
                    else:
                        continue
                    ws.conditional_formatting.add(rule.cell_range, cf_r)
                except Exception:
                    pass

            # Save Dynamic Formula Data Validations first, then static list DVs
            dv_f_groups: Dict[str, List[str]] = {}
            for (dsh, dcoord), dv_expr in self.data_validation_formulas.items():
                if dsh == sname and dv_expr:
                    dv_f_groups.setdefault(dv_expr, []).append(dcoord)
            for dv_expr, coords in dv_f_groups.items():
                dv = DataValidation(type="list", formula1=dv_expr, allow_blank=True)
                ws.add_data_validation(dv)
                for dc in coords:
                    dv.add(dc)

            dv_groups: Dict[Tuple[str, ...], List[str]] = {}
            for (dsh, dcoord), opts in self.data_validations.items():
                if dsh == sname and opts and (dsh, dcoord) not in self.data_validation_formulas:
                    dv_groups.setdefault(tuple(opts), []).append(dcoord)
            for opts_tup, coords in dv_groups.items():
                dv = DataValidation(type="list", formula1=f'"{",".join(opts_tup)}"', allow_blank=True)
                ws.add_data_validation(dv)
                for dc in coords:
                    dv.add(dc)

            vr_groups: Dict[Tuple[str, str, str, str, bool, str, str], List[str]] = {}
            for (dsh, dcoord), rule in self.validation_rules.items():
                if dsh == sname and rule:
                    key_r = (
                        "textLength" if rule.get("type") == "text_length" else str(rule.get("type", "whole")),
                        str(rule.get("operator", "between")),
                        str(rule.get("formula1", "")),
                        str(rule.get("formula2", "")),
                        bool(rule.get("allow_blank", True)),
                        str(rule.get("error_title", "")),
                        str(rule.get("error_message", "")),
                    )
                    vr_groups.setdefault(key_r, []).append(dcoord)
            for (vt, vop, vf1, vf2, vblank, vet, vem), coords in vr_groups.items():
                dv_kw: Dict[str, Any] = {
                    "type": vt,
                    "formula1": vf1,
                    "allow_blank": vblank,
                }
                if vt != "custom":
                    dv_kw["operator"] = vop
                if vf2 and vop in ("between", "notBetween"):
                    dv_kw["formula2"] = vf2
                dv = DataValidation(**dv_kw)
                if vet:
                    dv.errorTitle = vet
                if vem:
                    dv.error = vem
                ws.add_data_validation(dv)
                for dc in coords:
                    dv.add(dc)

        for dn, expr in self.defined_names.items():
            try:
                wb.defined_names.add(DefinedName(dn, attr_text=expr))
            except Exception:
                pass

        wb.save(path)

    # ------------------------------------------------------------------
    # BATCH TABLE AUTOMATION & MERGE
    # ------------------------------------------------------------------
    def set_dropdown_validation(self, sheet: str, coords: List[str], options: List[str]) -> None:
        if not options:
            for c in coords:
                self.data_validations.pop((sheet, c.upper()), None)
                self.data_validation_formulas.pop((sheet, c.upper()), None)
        else:
            for c in coords:
                self.data_validation_formulas.pop((sheet, c.upper()), None)
                self.data_validations[(sheet, c.upper())] = list(options)
        self.is_dirty = True

    def set_dynamic_dropdown_validation(self, sheet: str, coords: List[str], formula_expr: Optional[str]) -> None:
        expr = (formula_expr or "").strip()
        if not expr:
            for c in coords:
                self.data_validation_formulas.pop((sheet, c.upper()), None)
                self.data_validations.pop((sheet, c.upper()), None)
        else:
            if not expr.startswith("="):
                expr = "=" + expr
            for c in coords:
                self.data_validation_formulas[(sheet, c.upper())] = expr
            self.recalculate(only_missing=False)
        self.is_dirty = True

    def set_validation_rule(self, sheet: str, coords: List[str], rule: Optional[Dict[str, Any]]) -> None:
        if not rule or not rule.get("type"):
            for c in coords:
                self.validation_rules.pop((sheet, c.upper()), None)
        else:
            for c in coords:
                self.validation_rules[(sheet, c.upper())] = dict(rule)
        self.is_dirty = True

    def validate_cell_value(self, sheet: str, coord: str, raw_value: Any) -> Tuple[bool, str]:
        """Validates user input against dropdown lists or numeric/date/length/custom rules."""
        key = (sheet, coord.upper())
        txt = "" if raw_value is None else str(raw_value).strip()
        if txt.startswith("="):
            return (True, "")
        opts = self.data_validations.get(key)
        if opts:
            if not txt:
                return (True, "")
            if txt not in [str(o) for o in opts]:
                return (False, f"Value '{txt}' must be one of: {', '.join(str(o) for o in opts[:8])}")
        rule = self.validation_rules.get(key)
        if not rule:
            return (True, "")
        if not txt:
            if rule.get("allow_blank", True):
                return (True, "")
            return (False, rule.get("error_message") or "Blank values are not allowed in this cell.")

        rtype = str(rule.get("type", "")).lower()
        op = str(rule.get("operator", "between"))
        f1 = str(rule.get("formula1", "")).strip()
        f2 = str(rule.get("formula2", "")).strip()
        err_msg = rule.get("error_message") or ""

        def _cmp(val_num: float, ref1: float, ref2: Optional[float]) -> bool:
            if op == "between":
                lo, hi = (min(ref1, ref2), max(ref1, ref2)) if ref2 is not None else (ref1, ref1)
                return lo <= val_num <= hi
            if op == "notBetween":
                lo, hi = (min(ref1, ref2), max(ref1, ref2)) if ref2 is not None else (ref1, ref1)
                return val_num < lo or val_num > hi
            if op == "equal":
                return val_num == ref1
            if op == "notEqual":
                return val_num != ref1
            if op == "greaterThan":
                return val_num > ref1
            if op == "lessThan":
                return val_num < ref1
            if op == "greaterThanOrEqual":
                return val_num >= ref1
            if op == "lessThanOrEqual":
                return val_num <= ref1
            return True

        try:
            if rtype == "whole":
                num = float(txt.replace(",", ""))
                if not num.is_integer():
                    return (False, err_msg or "Value must be a whole integer.")
                r1 = float(f1)
                r2 = float(f2) if f2 else None
                if not _cmp(num, r1, r2):
                    return (False, err_msg or f"Integer must satisfy {op} {f1}" + (f" and {f2}" if r2 is not None else ""))
            elif rtype == "decimal":
                num = float(txt.replace(",", ""))
                r1 = float(f1)
                r2 = float(f2) if f2 else None
                if not _cmp(num, r1, r2):
                    return (False, err_msg or f"Decimal must satisfy {op} {f1}" + (f" and {f2}" if r2 is not None else ""))
            elif rtype == "text_length":
                ln = float(len(txt))
                r1 = float(f1)
                r2 = float(f2) if f2 else None
                if not _cmp(ln, r1, r2):
                    return (False, err_msg or f"Text length ({int(ln)}) must satisfy {op} {f1}" + (f" and {f2}" if r2 is not None else ""))
            elif rtype == "date":
                d_val = datetime.date.fromisoformat(txt[:10]).toordinal()
                r1 = float(datetime.date.fromisoformat(f1[:10]).toordinal())
                r2 = float(datetime.date.fromisoformat(f2[:10]).toordinal()) if f2 else None
                if not _cmp(float(d_val), r1, r2):
                    return (False, err_msg or f"Date must satisfy {op} {f1}" + (f" and {f2}" if f2 else ""))
            elif rtype == "custom" and f1:
                formula_expr = f1 if f1.startswith("=") else "=" + f1
                saved = self.cells.get(key)
                saved_raw = saved.raw if saved else None
                self.set_cell(sheet, coord, raw_value, recalc=False)
                ev = self._make_evaluator()
                res = ev.evaluate(formula_expr, sheet)
                if saved is not None:
                    self.set_cell(sheet, coord, saved_raw, recalc=False)
                else:
                    self.cells.pop(key, None)
                self._rebuild_analysis(recalc_all=self.auto_recalc)
                if not bool(res):
                    return (False, err_msg or f"Value violates custom validation rule {formula_expr}")
        except Exception:
            return (False, err_msg or f"Invalid format for {rtype} validation rule.")
        return (True, "")

    def add_conditional_rule(self, rule: ConditionalRule) -> None:
        self.conditional_rules.append(rule)
        self.is_dirty = True

    def clear_conditional_rules(self, sheet: str) -> None:
        self.conditional_rules = [r for r in self.conditional_rules if r.sheet != sheet]
        self.is_dirty = True

    def eval_conditional_style(self, sheet: str, coord: str) -> Tuple[Optional[str], Optional[str], Optional[Tuple[float, str]]]:
        """Returns (bg_color, fg_color, (bar_frac, bar_color)) for active Conditional Formatting rules."""
        ci = self.cells.get((sheet, coord.upper()))
        if not ci:
            return (None, None, None)
        val = ci.cached_value if (ci.is_formula or ci.spill_parent is not None) else ci.raw
        bg_out, fg_out, bar_out = None, None, None

        for rule in self.conditional_rules:
            if rule.sheet != sheet:
                continue
            targets = set(expand_range_cells(rule.cell_range, max_cells=600))
            if coord.upper() not in targets:
                continue
            if rule.op in ("databar", "colorscale") and isinstance(val, (int, float)) and not isinstance(val, bool):
                nums = []
                for tc in targets:
                    tci = self.cells.get((sheet, tc))
                    if tci:
                        tv = tci.cached_value if (tci.is_formula or tci.spill_parent is not None) else tci.raw
                        if isinstance(tv, (int, float)) and not isinstance(tv, bool):
                            nums.append(float(tv))
                hi = max(nums) if nums else 1.0
                lo = (min(0.0, min(nums)) if rule.op == "databar" else min(nums)) if nums else 0.0
                span = max(hi - lo, 1e-9)
                frac = max(0.0, min(1.0, (float(val) - lo) / span))
                if rule.op == "databar":
                    bar_out = (frac, rule.bar_color)
                else:
                    # 3-Color Excel Scale: Red (#F8696B) -> Yellow (#FFEB84) -> Green (#63BE7B)
                    if frac < 0.5:
                        t = frac * 2.0
                        r_c = int(248 + (255 - 248) * t)
                        g_c = int(105 + (235 - 105) * t)
                        b_c = int(107 + (132 - 107) * t)
                    else:
                        t = (frac - 0.5) * 2.0
                        r_c = int(255 + (99 - 255) * t)
                        g_c = int(235 + (190 - 235) * t)
                        b_c = int(132 + (123 - 132) * t)
                    bg_out = f"#{r_c:02X}{g_c:02X}{b_c:02X}"
                    fg_out = "#1F2937"
            elif rule.op == "duplicate" and val is not None and val != "":
                norm_v = str(val).strip().lower()
                cnt = 0
                for tc in targets:
                    tci = self.cells.get((sheet, tc))
                    if tci:
                        tv = tci.cached_value if (tci.is_formula or tci.spill_parent is not None) else tci.raw
                        if tv is not None and str(tv).strip().lower() == norm_v:
                            cnt += 1
                            if cnt >= 2:
                                bg_out, fg_out = "#FFC7CE", "#9C0006"
                                break
            elif rule.op == "gt" and isinstance(val, (int, float)) and not isinstance(val, bool):
                if float(val) > float(rule.val1):
                    bg_out, fg_out = rule.bg_color, rule.fg_color
            elif rule.op == "lt" and isinstance(val, (int, float)) and not isinstance(val, bool):
                if float(val) < float(rule.val1):
                    bg_out, fg_out = rule.bg_color, rule.fg_color
            elif rule.op == "contains" and val is not None:
                if str(rule.val1).lower() in str(val).lower():
                    bg_out, fg_out = rule.bg_color, rule.fg_color
        return (bg_out, fg_out, bar_out)

    def set_comment(self, sheet: str, coord: str, text: Optional[str]) -> None:
        key = (sheet, coord.upper())
        if text is None or not text.strip():
            self.comments.pop(key, None)
        else:
            self.comments[key] = text.strip()
        self.is_dirty = True

    def set_sparkline(self, sheet: str, target_coord: str, data_range: str, kind: str = "line", color: str = "#107C41") -> None:
        self.sparklines[(sheet, target_coord.upper())] = SparklineSpec(
            sheet=sheet, target_coord=target_coord.upper(), data_range=data_range.upper(), kind=kind, color=color
        )
        self.is_dirty = True

    def clear_sparklines(self, sheet: str) -> None:
        self.sparklines = {k: v for k, v in self.sparklines.items() if k[0] != sheet}
        self.is_dirty = True

    def eval_sparkline_series(self, spec: SparklineSpec) -> List[float]:
        nums: List[float] = []
        for coord in expand_range_cells(spec.data_range, max_cells=120):
            ci = self.cells.get((spec.sheet, coord))
            if not ci:
                continue
            val = ci.cached_value if (ci.is_formula or ci.spill_parent is not None) else ci.raw
            if isinstance(val, (int, float)) and not isinstance(val, bool):
                nums.append(float(val))
        return nums

    def set_defined_name(self, name: str, formula_or_ref: str) -> None:
        clean = name.strip().replace(" ", "_")
        if not clean:
            return
        self.defined_names[clean] = formula_or_ref.strip()
        self.is_dirty = True
        self._rebuild_analysis(recalc_all=self.auto_recalc)

    def delete_defined_name(self, name: str) -> None:
        if name in self.defined_names:
            self.defined_names.pop(name, None)
            self.is_dirty = True
            self._rebuild_analysis(recalc_all=self.auto_recalc)

    def split_text_to_columns(self, sheet: str, col_idx: int, delimiter: str) -> int:
        """Splits delimited text in col_idx across adjacent right columns."""
        if not delimiter:
            return 0
        max_r, _ = self.sheet_dims.get(sheet, (1, 1))
        changed = 0
        for r in range(2, max_r + 1):
            coord = f"{idx_to_col(col_idx)}{r}"
            ci = self.cells.get((sheet, coord))
            if not ci or ci.is_formula or not isinstance(ci.raw, str):
                continue
            if delimiter in ci.raw:
                parts = [p.strip() for p in ci.raw.split(delimiter)]
                for offset, part in enumerate(parts):
                    t_coord = f"{idx_to_col(col_idx + offset)}{r}"
                    self.set_cell(sheet, t_coord, part)
                changed += 1
        return changed

    def apply_column_filter(self, sheet: str, col_idx: int, allowed_values: Optional[Set[str]]) -> Set[int]:
        """Updates hidden_rows for sheet by intersecting active column_filters (keeps row 1 header visible)."""
        sh_filters = self.column_filters.setdefault(sheet, {})
        if allowed_values is None:
            sh_filters.pop(col_idx, None)
        else:
            sh_filters[col_idx] = set(allowed_values)
        if not sh_filters:
            self.column_filters.pop(sheet, None)
            self.hidden_rows[sheet] = set()
            return set()
        if sheet not in self.autofilter_ranges:
            max_r, max_c = self.sheet_dims.get(sheet, (1, 1))
            self.autofilter_ranges[sheet] = f"A1:{idx_to_col(max_c)}{max(1, max_r)}"
        max_r, _ = self.sheet_dims.get(sheet, (1, 1))
        hidden: Set[int] = set()
        for r in range(2, max_r + 1):
            for f_col, allowed in sh_filters.items():
                ci = self.cells.get((sheet, f"{idx_to_col(f_col)}{r}"))
                val = (ci.cached_value if ci and (ci.is_formula or ci.spill_parent is not None) else (ci.raw if ci else ""))
                txt = "" if val is None else str(val)
                if txt not in allowed:
                    hidden.add(r)
                    break
        self.hidden_rows[sheet] = hidden
        return hidden

    def clear_filters(self, sheet: str) -> None:
        self.hidden_rows.pop(sheet, None)
        self.column_filters.pop(sheet, None)
        self.autofilter_ranges.pop(sheet, None)

    def find_next_error(self, sheet: str, after_row: int = 0, after_col: int = 0) -> Optional[Tuple[str, str]]:
        errs = [
            ci for ci in self.cells.values()
            if ci.sheet == sheet and ci.error_text
        ]
        errs.sort(key=lambda x: (x.row, x.col))
        for ci in errs:
            if (ci.row, ci.col) > (after_row, after_col):
                return (ci.sheet, ci.coord)
        return (errs[0].sheet, errs[0].coord) if errs else None

    def get_workbook_statistics(self) -> Dict[str, Any]:
        stats = self.get_summary_stats()
        spills = sum(1 for ci in self.cells.values() if ci.spill_parent is not None)
        return {
            "sheets": len(self.sheets),
            "sheet_names": list(self.sheets),
            "total_cells": stats["total"],
            "inputs": stats["input"],
            "formulas": stats["formula"] + stats["output"],
            "spilled_cells": spills,
            "errors": stats["error"],
            "tables_rules": len(self.rules),
            "comments": len(self.comments),
            "sparklines": len(self.sparklines),
            "conditional_rules": len(self.conditional_rules),
            "data_validations": len(self.data_validations),
            "defined_names": len(self.defined_names),
            "protected_sheets": len(self.protected_sheets),
        }

    def run_accessibility_audit(self, sheet: str) -> List[str]:
        issues: List[str] = []
        merges = self.merged_ranges.get(sheet, [])
        if merges:
            issues.append(f"Merged Cells ({len(merges)}): merged ranges can disrupt screen readers & AutoFilter.")
        errs = [ci.coord for ci in self.cells.values() if ci.sheet == sheet and ci.error_text]
        if errs:
            issues.append(f"Formula Errors ({len(errs)}): {', '.join(errs[:8])} — use IFERROR shield.")
        unlabeled_hdrs = []
        _, max_c = self.sheet_dims.get(sheet, (1, 1))
        for c in range(1, max_c + 1):
            ci = self.cells.get((sheet, f"{idx_to_col(c)}1"))
            if not ci or ci.raw is None:
                unlabeled_hdrs.append(idx_to_col(c))
        if unlabeled_hdrs:
            issues.append(f"Missing Table Headers in Row 1 for column(s): {', '.join(unlabeled_hdrs[:8])}.")
        if not issues:
            issues.append("Good to go: No formula errors, no missing row-1 headers, and zero merged-cell conflicts detected.")
        return issues

    def toggle_merge(self, sheet: str, r1: int, c1: int, r2: int, c2: int) -> bool:
        if r1 == r2 and c1 == c2:
            return False
        box = (min(r1, r2), min(c1, c2), max(r1, r2), max(c1, c2))
        lst = self.merged_ranges.setdefault(sheet, [])
        if box in lst:
            lst.remove(box)
            self.is_dirty = True
            return False
        # Remove overlapping merges
        lst[:] = [m for m in lst if (m[2] < box[0] or m[0] > box[2] or m[3] < box[1] or m[1] > box[3])]
        lst.append(box)
        self.is_dirty = True
        return True

    def auto_create_total_row(self, sheet: str) -> int:
        """Detects table data rows and inserts an automated TOTAL row with =SUM(...) + accounting borders."""
        max_r, max_c = self.sheet_dims.get(sheet, (1, 1))
        if max_r < 2:
            return 0
        # Find last data row (skip if already TOTAL)
        last_data_r = max_r
        for r in range(2, max_r + 1):
            a_ci = self.cells.get((sheet, f"A{r}"))
            if a_ci and isinstance(a_ci.raw, str) and a_ci.raw.strip().lower() in ("total", "grand total"):
                return 0
        total_r = last_data_r + 1

        self.set_cell(sheet, f"A{total_r}", "TOTAL")
        self.set_cell_style(sheet, f"A{total_r}", bold=True, border_top=True, border_bottom="double", bg_color="#F3F2F1")
        sum_count = 0
        for c in range(2, max_c + 1):
            col_let = idx_to_col(c)
            num_rows = [
                r for r in range(2, last_data_r + 1)
                if (ci := self.cells.get((sheet, f"{col_let}{r}"))) is not None
                and (ci.is_formula or (isinstance(ci.raw, (int, float)) and not isinstance(ci.raw, bool)))
            ]
            # Inherit number format from cell above
            above_ci = self.cells.get((sheet, f"{col_let}{last_data_r}"))
            nfmt = above_ci.style.number_format if above_ci else "General"
            if len(num_rows) >= 2:
                self.set_cell(sheet, f"{col_let}{total_r}", f"=SUM({col_let}{num_rows[0]}:{col_let}{num_rows[-1]})")
                self.set_cell_style(
                    sheet, f"{col_let}{total_r}",
                    bold=True, border_top=True, border_bottom="double",
                    bg_color="#F3F2F1", number_format=nfmt
                )
                sum_count += 1
            else:
                self.set_cell_style(sheet, f"{col_let}{total_r}", border_top=True, border_bottom="double", bg_color="#F3F2F1")
        return sum_count

    def protect_all_formulas(self, sheet: str) -> int:
        """Wraps all unprotected formula cells on the active sheet with IFERROR(..., 0)."""
        changed = 0
        for (sh, coord), ci in list(self.cells.items()):
            if sh == sheet and ci.is_formula:
                wrapped = wrap_with_iferror(str(ci.raw), "0")
                if wrapped != str(ci.raw):
                    ci.raw = wrapped
                    changed += 1
        if changed:
            self.is_dirty = True
            self._rebuild_analysis(recalc_all=True)
        return changed

    def auto_format_table(self, sheet: str) -> None:
        """Applies clean Excel 2024 table formatting: green header, crisp borders, and currency/comma formats."""
        max_r, max_c = self.sheet_dims.get(sheet, (1, 1))
        for c in range(1, max_c + 1):
            col_let = idx_to_col(c)
            hdr = self.cells.get((sheet, f"{col_let}1"))
            if hdr and hdr.raw is not None:
                self.set_cell_style(
                    sheet, f"{col_let}1",
                    bold=True, fg_color="#FFFFFF", bg_color="#107C41",
                    h_align="center", border_thin=True
                )
            for r in range(2, max_r + 1):
                coord = f"{col_let}{r}"
                ci = self.cells.get((sheet, coord))
                if ci and ci.raw is not None:
                    val = ci.cached_value if ci.is_formula else ci.raw
                    nfmt = ci.style.number_format
                    if nfmt == "General" and isinstance(val, (int, float)) and not isinstance(val, bool) and abs(val) >= 1000:
                        nfmt = "#,##0"
                    self.set_cell_style(sheet, coord, border_thin=True, number_format=nfmt)
        self.is_dirty = True

    # ------------------------------------------------------------------
    # REVERSE ENGINEERING & ANALYSIS
    # ------------------------------------------------------------------
    def _check_vba(self) -> None:
        try:
            with zipfile.ZipFile(self.file_path, "r") as zf:
                names = zf.namelist()
                self.has_vba = any("vbaproject.bin" in n.lower() for n in names)
        except Exception:
            self.has_vba = False

    def _detect_cycles(self) -> None:
        visiting: Set[Tuple[str, str]] = set()
        visited: Set[Tuple[str, str]] = set()
        cycles: Set[Tuple[str, str]] = set()
        path: List[Tuple[str, str]] = []

        def dfs(node: Tuple[str, str]) -> None:
            if node in visited:
                return
            if node in visiting:
                if node in path:
                    for cyc_node in path[path.index(node):]:
                        cycles.add(cyc_node)
                else:
                    cycles.add(node)
                return
            visiting.add(node)
            path.append(node)
            ci = self.cells.get(node)
            if ci:
                for p in ci.precedents:
                    if p in self.cells:
                        dfs(p)
            path.pop()
            visiting.remove(node)
            visited.add(node)

        for k, ci in self.cells.items():
            if ci.is_formula and k not in visited:
                dfs(k)
        self.circular_refs = sorted(cycles)

    def _normalize_formula_pattern(self, formula: str, base_row: int) -> str:
        """Normalizes row-relative cell references so dragged formulas collapse into one rule."""
        pat = re.compile(
            r'("(?:[^"]|"")*")'
            r"|('(?:[^']|'')*'!|[A-Za-z0-9_]+!)?"
            r"(?:(?<![A-Za-z0-9_])|(?<=!))"
            r"(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?![A-Za-z0-9_(])"
        )

        def repl(m: re.Match) -> str:
            if m.group(1) is not None:
                return m.group(1)
            prefix = (m.group(2) or "").upper()
            dollar_col = m.group(3) or ""
            col = m.group(4).upper()
            dollar_row = m.group(5) or ""
            row_num = int(m.group(6))
            if dollar_row == "$":
                return m.group(0).upper()
            diff = row_num - base_row
            if diff == 0:
                return f"{prefix}{dollar_col}{col}{{r}}"
            sign = "+" if diff > 0 else ""
            return f"{prefix}{dollar_col}{col}{{r{sign}{diff}}}"

        return pat.sub(repl, formula)

    def _extract_business_rules(self) -> None:
        groups: Dict[Tuple[str, str], List[CellInfo]] = {}
        for k, ci in self.cells.items():
            if not ci.is_formula:
                continue
            pat = self._normalize_formula_pattern(str(ci.raw), ci.row)
            gkey = (ci.sheet, pat)
            groups.setdefault(gkey, []).append(ci)

        rules: List[BusinessRule] = []
        for (sname, pat), items in groups.items():
            items.sort(key=lambda x: (x.col, x.row))
            sample = items[0]
            coords = [x.coord for x in items]
            expl = self.explain_cell(sname, sample.coord)
            py = self.cell_to_python(sname, sample.coord)
            rules.append(BusinessRule(
                sheet=sname,
                pattern=pat,
                sample_formula=str(sample.raw),
                coords=coords,
                explanation_id=expl,
                python_expr=py,
            ))
        rules.sort(key=lambda r: (-len(r.coords), r.sheet, r.coords[0]))
        self.rules = rules

    def resolve_ref_label(self, sheet: Optional[str], ref: str, current_sheet: str) -> str:
        sh = sheet or current_sheet
        clean = ref.replace("$", "").upper()
        if ":" in clean:
            parts = clean.split(":", 1)
            c1 = self.cells.get((sh, parts[0]))
            hdr = self.col_headers.get((sh, c1.col)) if c1 else ""
            prefix = f"{sh}!" if sheet else ""
            return f"[{hdr} ({prefix}{clean})]" if hdr else f"[{prefix}{clean}]"
        ci = self.cells.get((sh, clean))
        prefix = f"{sh}!" if sheet else ""
        if ci:
            lbl = ci.label or clean
            val = ci.cached_value if ci.cached_value is not None else ci.raw
            val_str = f" = {val}" if (val is not None and not isinstance(val, str) or (isinstance(val, str) and not val.startswith("="))) else ""
            return f"[{lbl} ({prefix}{clean}){val_str}]"
        return f"[{prefix}{clean}]"

    def explain_cell(self, sheet: str, coord: str) -> str:
        ci = self.cells.get((sheet, coord.upper()))
        if not ci or ci.raw is None:
            return "(Sel kosong)"
        if not ci.is_formula:
            lbl = f" ({ci.label})" if ci.label else ""
            return f"Nilai tetap{lbl}: {ci.raw!r}"
        try:
            ast = parse_formula(str(ci.raw))
            return explain_ast_id(ast, lambda sh, r: self.resolve_ref_label(sh, r, sheet))
        except Exception as e:
            return f"Rumus: {ci.raw} (catatan parse: {e})"

    def cell_to_python(self, sheet: str, coord: str) -> str:
        ci = self.cells.get((sheet, coord.upper()))
        if not ci or not ci.is_formula:
            return repr(ci.raw if ci else None)

        def mapper(sh: Optional[str], ref: str) -> str:
            target_sh = sh or sheet
            clean = ref.replace("$", "").upper()
            if ":" in clean:
                return f"range_{target_sh}_{clean.replace(':', '_')}".lower().replace(" ", "_")
            target_ci = self.cells.get((target_sh, clean))
            if target_ci and target_ci.label:
                slug = re.sub(r"[^a-zA-Z0-9]+", "_", target_ci.label).strip("_").lower()
                if slug and not slug[0].isdigit():
                    return f"{slug}_{clean.lower()}"
            return f"{target_sh}_{clean}".lower().replace(" ", "_") if sh else f"cell_{clean.lower()}"

        try:
            return transpile_to_python(str(ci.raw), mapper)
        except Exception:
            return f"# {ci.raw}"

    def get_precedents(self, sheet: str, coord: str) -> List[str]:
        ci = self.cells.get((sheet, coord.upper()))
        if not ci:
            return []
        return sorted(f"{sh}!{c}" if sh != sheet else c for (sh, c) in ci.precedents)

    def get_dependents(self, sheet: str, coord: str) -> List[str]:
        ci = self.cells.get((sheet, coord.upper()))
        if not ci:
            return []
        return sorted(f"{sh}!{c}" if sh != sheet else c for (sh, c) in ci.dependents)

    def get_summary_stats(self) -> Dict[str, int]:
        counts = {"total": 0, "input": 0, "formula": 0, "output": 0, "error": 0, "static": 0}
        for ci in self.cells.values():
            if ci.raw is None:
                continue
            counts["total"] += 1
            counts[ci.role] = counts.get(ci.role, 0) + 1
        counts["rules"] = len(self.rules)
        counts["circular"] = len(self.circular_refs)
        return counts

    def export_markdown(self) -> str:
        st = self.get_summary_stats()
        lines = [
            f"# Reverse Engineering Blueprint: `{os.path.basename(self.file_path)}`",
            "",
            "## Ringkasan Struktur",
            f"- **Sheet**: {', '.join(self.sheets)}",
            f"- **Total Sel Terisi**: {st['total']}",
            f"- **Input (Parameter/Data)**: {st['input']}",
            f"- **Rumus Antara (Intermediate)**: {st['formula']}",
            f"- **Output Akhir**: {st['output']}",
            f"- **Aturan Bisnis Unik (Deduplicated Rules)**: {st['rules']}",
            f"- **Sel Error**: {st['error']} | **Circular Refs**: {st['circular']}",
            f"- **VBA Macro**: {'Ya (vbaProject.bin terdeteksi)' if self.has_vba else 'Tidak'}",
            "",
            "## Aturan Bisnis & Logika Rumus (Tanpa Hafalan)",
        ]
        for idx, rule in enumerate(self.rules, 1):
            rng_txt = f"{rule.coords[0]}..{rule.coords[-1]} ({len(rule.coords)} sel)" if len(rule.coords) > 1 else rule.coords[0]
            lines.extend([
                f"### {idx}. [{rule.sheet}] `{rng_txt}`",
                f"- **Rumus Excel (contoh)**: `{rule.sample_formula}`",
                f"- **Arti Bahasa Indonesia**: {rule.explanation_id}",
                f"- **Ekspresi Python**: `{rule.python_expr}`",
                "",
            ])

        inputs = [ci for ci in self.cells.values() if ci.role == "input"]
        if inputs:
            lines.append("## Daftar Sel Input Utama")
            for ci in inputs[:50]:
                lbl = ci.label or "(tanpa header)"
                lines.append(f"- `{ci.sheet}!{ci.coord}` — **{lbl}**: `{ci.raw}`")
        return "\n".join(lines)

    def _topological_formula_cells(self) -> List[CellInfo]:
        formula_keys = [k for k, ci in self.cells.items() if ci.is_formula]
        formula_keys.sort(key=lambda k: (self.sheets.index(k[0]) if k[0] in self.sheets else 0, self.cells[k].row, self.cells[k].col))
        order: List[CellInfo] = []
        visited: Set[Tuple[str, str]] = set()
        visiting: Set[Tuple[str, str]] = set()

        def visit(k: Tuple[str, str]) -> None:
            if k in visited or k in visiting:
                return
            visiting.add(k)
            ci = self.cells.get(k)
            if ci:
                for p in sorted(ci.precedents):
                    pci = self.cells.get(p)
                    if pci and pci.is_formula:
                        visit(p)
                visited.add(k)
                order.append(ci)
            visiting.remove(k)

        for k in formula_keys:
            visit(k)
        return order

    def export_python_script(self) -> str:
        multi_sheet = len(self.sheets) > 1
        var_names: Dict[Tuple[str, str], str] = {}

        def make_var(ci: CellInfo, default_pfx: str) -> str:
            key = (ci.sheet, ci.coord)
            if key in var_names:
                return var_names[key]
            sh_slug = re.sub(r"[^a-zA-Z0-9]+", "_", ci.sheet).strip("_").lower() + "_" if multi_sheet else ""
            lbl_slug = re.sub(r"[^a-zA-Z0-9]+", "_", f"{ci.label}_{ci.coord}").strip("_").lower()
            v = f"{sh_slug}{lbl_slug}" if (lbl_slug and not lbl_slug[0].isdigit()) else f"{sh_slug}{default_pfx}_{ci.coord.lower()}"
            if v and v[0].isdigit():
                v = f"{default_pfx}_{v}"
            var_names[key] = v
            return v

        lines = [
            '"""',
            f"Reverse-engineered Python logic from {os.path.basename(self.file_path)}",
            '"""',
            "",
            "def try_eval(fn, default=None):",
            "    try:",
            "        res = fn()",
            "        return default if isinstance(res, str) and res.startswith('#') else res",
            "    except Exception:",
            "        return default",
            "",
            "def excel_sumif(crit_rng, crit, sum_rng=None):",
            "    sr = crit_rng if sum_rng is None else sum_rng",
            "    return sum(v for c, v in zip(crit_rng, sr) if str(c).lower() == str(crit).lower() and isinstance(v, (int, float)))",
            "",
            "def excel_countif(crit_rng, crit):",
            "    return sum(1 for c in crit_rng if str(c).lower() == str(crit).lower())",
            "",
            "def excel_average(vals):",
            "    nums = [v for v in vals if isinstance(v, (int, float)) and not isinstance(v, bool)]",
            "    return sum(nums) / len(nums) if nums else 0",
            "",
            "def calculate_model(inputs: dict) -> dict:",
            "    outputs = {}",
            "    # Input & constant cells:",
        ]
        non_formula = [ci for ci in self.cells.values() if not ci.is_formula and ci.raw is not None]
        non_formula.sort(key=lambda x: (self.sheets.index(x.sheet) if x.sheet in self.sheets else 0, x.row, x.col))
        for ci in non_formula:
            v = make_var(ci, "in")
            in_key = f"{ci.sheet}!{ci.coord}" if multi_sheet else ci.coord
            c_sh = str(ci.sheet).replace("\r", " ").replace("\n", " ")
            lines.append(f"    {v} = inputs.get({in_key!r}, {ci.raw!r})  # {c_sh}!{ci.coord}")

        # Collect range variables referenced by formulas
        formula_cells = self._topological_formula_cells()
        range_defs: Dict[str, Tuple[str, str]] = {}
        for ci in formula_cells:
            for sh, rng in sorted(ci.precedent_ranges):
                rvar = f"range_{re.sub(r'[^a-zA-Z0-9]+', '_', sh).strip('_').lower()}_{rng.replace(':', '_').lower()}"
                range_defs[rvar] = (sh, rng)

        if range_defs:
            lines.append("")
            lines.append("    # Range arrays:")
            for rvar, (sh, rng) in sorted(range_defs.items()):
                coords = expand_range_cells(rng, max_cells=1000, sheet_dims=self.sheet_dims.get(sh))
                elems = []
                for rc in coords:
                    tci = self.cells.get((sh, rc))
                    elems.append(make_var(tci, "cell") if tci else "0")
                lines.append(f"    {rvar} = [{', '.join(elems)}]  # {sh}!{rng}")

        lines.append("")
        lines.append("    # Formula cells (topological dependency order):")
        for ci in formula_cells:
            v = make_var(ci, "calc")

            def py_mapper(sh: Optional[str], ref: str, cur_sh: str = ci.sheet) -> str:
                target_sh = sh or cur_sh
                clean = ref.replace("$", "").upper()
                if ":" in clean:
                    return f"range_{re.sub(r'[^a-zA-Z0-9]+', '_', target_sh).strip('_').lower()}_{clean.replace(':', '_').lower()}"
                tci = self.cells.get((target_sh, clean))
                return make_var(tci, "cell") if tci else "0"

            try:
                py = transpile_to_python(str(ci.raw), py_mapper)
            except Exception:
                py = repr(ci.cached_value)
            c_sh = str(ci.sheet).replace("\r", " ").replace("\n", " ")
            c_raw = str(ci.raw).replace("\r", " ").replace("\n", " ")
            lines.append(f"    {v} = {py}  # {c_sh}!{ci.coord}: {c_raw}")
            lines.append(f"    outputs[{f'{ci.sheet}!{ci.coord}'!r}] = {v}")

        lines.append("    return outputs")
        return "\n".join(lines)


def create_sample_workbook(path: str) -> str:
    """Creates a realistic multi-sheet pricing & invoice Excel file for instant testing."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Penjualan"

    headers = ["Kode", "Nama Produk", "Qty", "Harga Satuan", "Tier", "Subtotal", "Diskon", "Total Akhir"]
    ws.append(headers)
    for c_idx in range(1, len(headers) + 1):
        cell = ws.cell(1, c_idx)
        cell.font = Font(name="Aptos Narrow", size=11, bold=True, color="FFFFFF")
        cell.fill = PatternFill(start_color="107C41", end_color="107C41", fill_type="solid")
        cell.alignment = Alignment(horizontal="center")

    rows = [
        ("P01", "Laptop Pro", 3, 12000000, "VIP"),
        ("P02", "Mouse Wireless", 15, 250000, "Regular"),
        ("P03", "Monitor 27\"", 5, 3500000, "VIP"),
        ("P04", "Keyboard Mech", 25, 800000, "Wholesale"),
    ]
    for idx, (kode, nama, qty, harga, tier) in enumerate(rows, start=2):
        ws.append([kode, nama, qty, harga, tier])
        ws[f"F{idx}"] = f"=C{idx}*D{idx}"
        ws[f"G{idx}"] = f'=IF(E{idx}="VIP", F{idx}*0.1, IF(C{idx}>=20, F{idx}*0.15, 0))'
        ws[f"H{idx}"] = f"=F{idx}-G{idx}"
        for col_let in ("D", "F", "G", "H"):
            ws[f"{col_let}{idx}"].number_format = '"Rp "#,##0'

    ws["F7"] = "=SUM(F2:F5)"
    ws["G7"] = "=SUM(G2:G5)"
    ws["H7"] = "=SUM(H2:H5)"
    ws["A7"] = "TOTAL"
    for col_let in ("A", "F", "G", "H"):
        ws[f"{col_let}7"].font = Font(name="Aptos Narrow", size=11, bold=True)
        if col_let != "A":
            ws[f"{col_let}7"].number_format = '"Rp "#,##0'

    ws["B8"] = "Rata-rata Transaksi"
    ws["H8"] = "=AVERAGE(H2:H5)"
    ws["H8"].number_format = '"Rp "#,##0'
    ws["B9"] = "Omzet VIP"
    ws["H9"] = '=SUMIF(E2:E5, "VIP", H2:H5)'
    ws["H9"].number_format = '"Rp "#,##0'

    ws2 = wb.create_sheet("Ringkasan")
    ws2["A1"] = "Metrik"
    ws2["B1"] = "Nilai"
    for col_let in ("A", "B"):
        ws2[f"{col_let}1"].font = Font(name="Aptos Narrow", size=11, bold=True, color="FFFFFF")
        ws2[f"{col_let}1"].fill = PatternFill(start_color="107C41", end_color="107C41", fill_type="solid")
    ws2["A2"] = "Total Omzet Bersih"
    ws2["B2"] = "=Penjualan!H7"
    ws2["B2"].number_format = '"Rp "#,##0'
    ws2["A3"] = "PPN 11%"
    ws2["B3"] = "=ROUND(B2*0.11, 0)"
    ws2["B3"].number_format = '"Rp "#,##0'
    ws2["A4"] = "Grand Total"
    ws2["B4"] = "=B2+B3"
    ws2["B4"].font = Font(name="Aptos Narrow", size=11, bold=True)
    ws2["B4"].number_format = '"Rp "#,##0'
    ws2["A5"] = "Status Target (50jt)"
    ws2["B5"] = '=IF(B2>=50000000, "Tercapai", "Belum Tercapai")'

    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    wb.save(path)
    wb.close()
    return path


def create_template_workbook(kind: str) -> WorkbookModel:
    """Creates a ready-to-use live WorkbookModel template with automated formulas."""
    if kind in ("dcf", "three_statement", "comps"):
        from .pro_skills import create_pro_financial_template
        return create_pro_financial_template(kind)

    wb = WorkbookModel.create_blank()
    if kind == "loan":
        wb.rename_sheet("Sheet1", "Simulasi_Kredit")
        sh = "Simulasi_Kredit"
        wb.file_path = "Simulasi_Cicilan_Kredit.xlsx"
        headers = ["Nama Paket", "Pokok Pinjaman", "Bunga/Tahun", "Tenor (Bulan)", "Cicilan/Bulan", "Total Bayar", "Total Bunga"]
        for c, h in enumerate(headers, 1):
            wb.set_cell(sh, f"{idx_to_col(c)}1", h)
        rows = [
            ("KPR Rumah", 500000000, "8.5%", 120),
            ("Kredit Mobil", 250000000, "6.0%", 48),
            ("Modal Usaha", 100000000, "11.0%", 24),
        ]
        for r, (nama, pokok, bunga, tenor) in enumerate(rows, 2):
            wb.set_cell(sh, f"A{r}", nama)
            wb.set_cell(sh, f"B{r}", pokok)
            wb.set_cell(sh, f"C{r}", bunga)
            wb.set_cell(sh, f"D{r}", tenor)
            wb.set_cell(sh, f"E{r}", f"=-PMT(C{r}/12, D{r}, B{r})")
            wb.set_cell(sh, f"F{r}", f"=E{r}*D{r}")
            wb.set_cell(sh, f"G{r}", f"=F{r}-B{r}")
            for col_let in ("B", "E", "F", "G"):
                wb.set_cell_style(sh, f"{col_let}{r}", number_format='"Rp "#,##0')
            wb.set_cell_style(sh, f"C{r}", number_format="0.0%")
        wb.auto_format_table(sh)
        wb.auto_create_total_row(sh)
        return wb

    if kind == "payroll":
        wb.rename_sheet("Sheet1", "Gaji_Karyawan")
        sh = "Gaji_Karyawan"
        wb.file_path = "Rekap_Gaji_Karyawan.xlsx"
        headers = ["NIK", "Nama", "Divisi", "Gaji Pokok", "Jam Lembur", "Uang Lembur", "Potongan PPh", "Gaji Bersih"]
        for c, h in enumerate(headers, 1):
            wb.set_cell(sh, f"{idx_to_col(c)}1", h)
        rows = [
            ("EMP01", "Andi Pratama", "IT", 9500000, 12),
            ("EMP02", "Siti Rahma", "Finance", 8200000, 5),
            ("EMP03", "Budi Santoso", "Sales", 7000000, 18),
            ("EMP04", "Dewi Lestari", "IT", 11000000, 8),
        ]
        for r, (nik, nama, div, gp, lembur) in enumerate(rows, 2):
            wb.set_cell(sh, f"A{r}", nik)
            wb.set_cell(sh, f"B{r}", nama)
            wb.set_cell(sh, f"C{r}", div)
            wb.set_cell(sh, f"D{r}", gp)
            wb.set_cell(sh, f"E{r}", lembur)
            wb.set_cell(sh, f"F{r}", f"=E{r}*50000")
            wb.set_cell(sh, f"G{r}", f"=IF((D{r}+F{r})>10000000, ROUND((D{r}+F{r})*0.05, 0), 0)")
            wb.set_cell(sh, f"H{r}", f"=D{r}+F{r}-G{r}")
            for col_let in ("D", "F", "G", "H"):
                wb.set_cell_style(sh, f"{col_let}{r}", number_format='"Rp "#,##0')
        wb.auto_format_table(sh)
        wb.auto_create_total_row(sh)
        return wb

    if kind == "cashbook":
        wb.rename_sheet("Sheet1", "Arus_Kas_Harian")
        sh = "Arus_Kas_Harian"
        wb.file_path = "Buku_Kas_Harian.xlsx"
        headers = ["Tanggal", "No Bukti", "Keterangan", "Masuk (Debit)", "Keluar (Kredit)", "Saldo Berjalan"]
        for c, h in enumerate(headers, 1):
            wb.set_cell(sh, f"{idx_to_col(c)}1", h)
        rows = [
            ("2026-12-01", "KM-001", "Saldo Awal Kas Operasional", 50000000, 0),
            ("2026-12-02", "KK-001", "Pembayaran Sewa Kantor", 0, 12500000),
            ("2026-12-03", "KM-002", "Pelunasan Invoice INV-104", 24000000, 0),
            ("2026-12-04", "KK-002", "Pembelian ATK & Perlengkapan", 0, 1850000),
            ("2026-12-05", "KM-003", "Penjualan Tunai Cabang Pusat", 15750000, 0),
        ]
        for r, (tgl, ref, ket, masuk, keluar) in enumerate(rows, 2):
            wb.set_cell(sh, f"A{r}", tgl)
            wb.set_cell(sh, f"B{r}", ref)
            wb.set_cell(sh, f"C{r}", ket)
            wb.set_cell(sh, f"D{r}", masuk)
            wb.set_cell(sh, f"E{r}", keluar)
            wb.set_cell(sh, f"F{r}", f"=D{r}-E{r}" if r == 2 else f"=F{r-1}+D{r}-E{r}")
            for cl in ("D", "E", "F"):
                wb.set_cell_style(sh, f"{cl}{r}", number_format='"Rp "#,##0')
        wb.auto_format_table(sh)
        tot_r = len(rows) + 2
        wb.set_cell(sh, f"A{tot_r}", "TOTAL")
        wb.set_cell(sh, f"D{tot_r}", f"=SUM(D2:D{tot_r-1})")
        wb.set_cell(sh, f"E{tot_r}", f"=SUM(E2:E{tot_r-1})")
        wb.set_cell(sh, f"F{tot_r}", f"=D{tot_r}-E{tot_r}")
        for cl in ("A", "D", "E", "F"):
            wb.set_cell_style(
                sh, f"{cl}{tot_r}", bold=True, border_top=True, border_bottom="double",
                bg_color="#F3F2F1", number_format='"Rp "#,##0' if cl != "A" else "General"
            )
        return wb

    if kind == "inventory":
        wb.rename_sheet("Sheet1", "Kartu_Stok")
        sh = "Kartu_Stok"
        wb.file_path = "Kartu_Stok_Gudang.xlsx"
        headers = ["SKU", "Nama Barang", "Stok Awal", "Masuk", "Keluar", "Stok Akhir", "Min Stok", "Status", "Nilai Persediaan"]
        for c, h in enumerate(headers, 1):
            wb.set_cell(sh, f"{idx_to_col(c)}1", h)
        rows = [
            ("SKU-01", "Kertas A4 80gr (Rim)", 120, 50, 140, 40, 52000),
            ("SKU-02", "Tinta Printer Hitam", 35, 10, 12, 15, 145000),
            ("SKU-03", "Amplop Coklat Kabinet", 200, 0, 175, 50, 28000),
            ("SKU-04", "Map Folder Plastik", 80, 40, 30, 30, 18000),
        ]
        for r, (sku, nama, awal, msk, klr, min_s, hpp) in enumerate(rows, 2):
            wb.set_cell(sh, f"A{r}", sku)
            wb.set_cell(sh, f"B{r}", nama)
            wb.set_cell(sh, f"C{r}", awal)
            wb.set_cell(sh, f"D{r}", msk)
            wb.set_cell(sh, f"E{r}", klr)
            wb.set_cell(sh, f"F{r}", f"=C{r}+D{r}-E{r}")
            wb.set_cell(sh, f"G{r}", min_s)
            wb.set_cell(sh, f"H{r}", f'=IF(F{r}<=G{r}, "REORDER", "AMAN")')
            wb.set_cell(sh, f"I{r}", f"=F{r}*{hpp}")
            wb.set_cell_style(sh, f"I{r}", number_format='"Rp "#,##0')
            st_ci = wb.cells.get((sh, f"H{r}"))
            if st_ci and st_ci.cached_value == "REORDER":
                wb.set_cell_style(sh, f"H{r}", fg_color="#9C0006", bg_color="#FFC7CE", bold=True, h_align="center")
            else:
                wb.set_cell_style(sh, f"H{r}", fg_color="#006100", bg_color="#C6EFCE", bold=True, h_align="center")
        wb.auto_format_table(sh)
        wb.auto_create_total_row(sh)
        return wb

    if kind == "ar_aging":
        wb.rename_sheet("Sheet1", "Aging_Piutang")
        sh = "Aging_Piutang"
        wb.file_path = "Tracker_Aging_Piutang.xlsx"
        headers = ["No Invoice", "Customer", "Tgl Jatuh Tempo", "Nominal Tagihan", "Hari Lewat", "Kategori Aging"]
        for c, h in enumerate(headers, 1):
            wb.set_cell(sh, f"{idx_to_col(c)}1", h)
        rows = [
            ("INV-2601", "PT Maju Jaya", "2026-11-28", 45000000),
            ("INV-2602", "CV Berkah Abadi", "2026-10-20", 18500000),
            ("INV-2603", "PT Nusantara Digital", "2026-09-10", 72000000),
            ("INV-2604", "PT Sentosa Karya", "2026-08-05", 31000000),
        ]
        for r, (inv, cust, due, amt) in enumerate(rows, 2):
            wb.set_cell(sh, f"A{r}", inv)
            wb.set_cell(sh, f"B{r}", cust)
            wb.set_cell(sh, f"C{r}", due)
            wb.set_cell(sh, f"D{r}", amt)
            wb.set_cell(sh, f"E{r}", f'=MAX(0, DATEDIF(C{r}, TODAY(), "D"))')
            wb.set_cell(sh, f"F{r}", f'=IFS(E{r}=0, "Belum Jatuh Tempo", E{r}<=30, "1-30 Hari", E{r}<=60, "31-60 Hari", E{r}<=90, "61-90 Hari", TRUE, ">90 Hari (Kritis)")')
            wb.set_cell_style(sh, f"D{r}", number_format='"Rp "#,##0')
        wb.auto_format_table(sh)
        wb.auto_create_total_row(sh)
        return wb

    return wb
