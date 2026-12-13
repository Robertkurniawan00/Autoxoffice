"""
Multi-Language AST Code Transpiler & Workbook Code Generator.
Supports:
- Python ('python')
- JavaScript ('javascript')
- TypeScript ('typescript')
- SQL ('sql')
- C# ('csharp')
- Excel VBA ('vba')
"""

from __future__ import annotations
import json
import os
import re
from typing import Any, Callable, List, Optional, Tuple
from .formula_parser import (
    ASTNode, BinaryOpNode, FuncCallNode, LiteralNode, RefNode, UnaryOpNode,
    expand_range_cells, extract_references, parse_formula
)
from .formula_kb import transpile_to_js, transpile_to_python


PROGRAM_LANGUAGES = [
    ("python", "Python (.py)"),
    ("javascript", "JavaScript (.js)"),
    ("typescript", "TypeScript (.ts)"),
    ("sql", "SQL (.sql)"),
    ("csharp", "C# (.cs)"),
    ("vba", "Excel VBA (.bas)"),
]


VarMapper = Callable[[Optional[str], str], str]


def _default_mapper(sheet: Optional[str], ref: str) -> str:
    clean = ref.replace("$", "").replace(":", "_")
    return f"{sheet}_{clean}".lower().replace(" ", "_") if sheet else f"cell_{clean}".lower()


def _sql_mapper(sheet: Optional[str], ref: str) -> str:
    clean = ref.replace("$", "").replace(":", "_")
    return f"{sheet}.{clean}".lower().replace(" ", "_") if sheet else clean.lower()


def transpile_formula(formula: str, lang: str, var_mapper: Optional[VarMapper] = None) -> str:
    """Transpiles an Excel formula AST into Python, JavaScript, TypeScript, SQL, C#, or VBA."""
    key = lang.lower()
    if key == "python":
        return transpile_to_python(formula, var_mapper)
    if key == "javascript":
        return transpile_to_js(formula, var_mapper)

    ast = parse_formula(formula)

    if key == "typescript":
        return _emit_ts(ast, var_mapper or _default_mapper)
    if key == "sql":
        return _emit_sql(ast, var_mapper or _sql_mapper)
    if key == "csharp":
        return _emit_csharp(ast, var_mapper or _default_mapper)
    if key == "vba":
        return _emit_vba(ast, var_mapper or (lambda sh, r: f'Range("{sh}!{r}")' if sh else f'Range("{r}")'))
    return transpile_to_python(formula, var_mapper)


def _emit_ts(node: ASTNode, mapper: VarMapper) -> str:
    if isinstance(node, LiteralNode):
        if node.kind == "string":
            esc = node.value.replace("\\", "\\\\").replace('"', '\\"')
            return f'"{esc}"'
        if node.kind == "bool":
            return "true" if node.value == "TRUE" else "false"
        return node.value
    if isinstance(node, RefNode):
        return mapper(node.sheet, node.ref)
    if isinstance(node, UnaryOpNode):
        inner = _emit_ts(node.operand, mapper)
        return f"({inner} / 100)" if node.op == "%" else f"({node.op}{inner})"
    if isinstance(node, BinaryOpNode):
        l, r = _emit_ts(node.left, mapper), _emit_ts(node.right, mapper)
        op = {"=": "===", "<>": "!=="}.get(node.op, node.op)
        if node.op == "^":
            return f"Math.pow({l}, {r})"
        if node.op == "&":
            return f"(`${{{l}}}${{{r}}}`)"
        return f"({l} {op} {r})"
    if isinstance(node, FuncCallNode):
        fn = node.name.upper()
        a = [_emit_ts(x, mapper) for x in node.args]
        if fn == "IF":
            return f"({a[0] if a else 'false'} ? {a[1] if len(a)>1 else 'null'} : {a[2] if len(a)>2 else 'null'})"
        if fn == "AND":
            return "(" + " && ".join(a) + ")"
        if fn == "OR":
            return "(" + " || ".join(a) + ")"
        if fn == "NOT" and a:
            return f"(!{a[0]})"
        if fn == "SUM":
            return f"[{', '.join(a)}].flat().reduce((acc: number, v: any) => acc + (Number(v) || 0), 0)"
        if fn == "AVERAGE":
            return f"((arr => arr.length ? arr.reduce((a: number, b: number) => a + b, 0) / arr.length : 0)([{', '.join(a)}].flat().map((v: any) => Number(v) || 0)))"
        if fn == "MIN":
            return f"Math.min(...[{', '.join(a)}].flat().map((v: any) => Number(v)))"
        if fn == "MAX":
            return f"Math.max(...[{', '.join(a)}].flat().map((v: any) => Number(v)))"
        if fn == "ROUND" and len(a) >= 2:
            return f"(Math.round((Number({a[0]}) + Number.EPSILON) * Math.pow(10, Number({a[1]}))) / Math.pow(10, Number({a[1]})))"
        if fn == "ABS" and a:
            return f"Math.abs({a[0]})"
        return f"excel{fn.title()}({', '.join(a)})"
    return "null"


def _emit_sql(node: ASTNode, mapper: VarMapper) -> str:
    if isinstance(node, LiteralNode):
        if node.kind == "string":
            return "'" + node.value.replace("'", "''") + "'"
        if node.kind == "bool":
            return node.value
        return node.value
    if isinstance(node, RefNode):
        return mapper(node.sheet, node.ref)
    if isinstance(node, UnaryOpNode):
        inner = _emit_sql(node.operand, mapper)
        return f"({inner} / 100.0)" if node.op == "%" else f"({node.op}{inner})"
    if isinstance(node, BinaryOpNode):
        l, r = _emit_sql(node.left, mapper), _emit_sql(node.right, mapper)
        if node.op == "^":
            return f"POWER({l}, {r})"
        if node.op == "&":
            return f"CONCAT({l}, {r})"
        return f"({l} {node.op} {r})"
    if isinstance(node, FuncCallNode):
        fn = node.name.upper()
        a = [_emit_sql(x, mapper) for x in node.args]
        if fn == "IF" and len(a) >= 2:
            else_p = a[2] if len(a) > 2 else "NULL"
            return f"(CASE WHEN {a[0]} THEN {a[1]} ELSE {else_p} END)"
        if fn == "IFS":
            clauses = " ".join(f"WHEN {a[i]} THEN {a[i+1]}" for i in range(0, len(a) - 1, 2))
            return f"(CASE {clauses} ELSE NULL END)"
        if fn == "AND":
            return "(" + " AND ".join(a) + ")"
        if fn == "OR":
            return "(" + " OR ".join(a) + ")"
        if fn == "NOT" and a:
            return f"(NOT ({a[0]}))"
        if fn == "IFERROR" and len(a) >= 2:
            return f"COALESCE({a[0]}, {a[1]})"
        if fn in ("SUM", "AVERAGE", "AVG", "MIN", "MAX"):
            sql_fn = "AVG" if fn == "AVERAGE" else fn
            if len(a) > 1:
                if fn == "SUM":
                    return "(" + " + ".join(f"COALESCE({x}, 0)" for x in a) + ")"
                if fn in ("AVERAGE", "AVG"):
                    return f"(({' + '.join(f'COALESCE({x}, 0)' for x in a)}) / {float(len(a))})"
                if fn == "MIN":
                    return f"LEAST({', '.join(a)})"
                if fn == "MAX":
                    return f"GREATEST({', '.join(a)})"
            return f"{sql_fn}({', '.join(a)})"
        if fn == "ROUND" and len(a) >= 2:
            return f"ROUND({a[0]}, {a[1]})"
        if fn == "ABS" and a:
            return f"ABS({a[0]})"
        if fn == "UPPER" and a:
            return f"UPPER({a[0]})"
        if fn == "LOWER" and a:
            return f"LOWER({a[0]})"
        if fn == "TRIM" and a:
            return f"TRIM({a[0]})"
        return f"{fn}({', '.join(a)})"
    return "NULL"


def _emit_csharp(node: ASTNode, mapper: VarMapper) -> str:
    if isinstance(node, LiteralNode):
        if node.kind == "string":
            esc = node.value.replace("\\", "\\\\").replace('"', '\\"')
            return f'"{esc}"'
        if node.kind == "bool":
            return "true" if node.value == "TRUE" else "false"
        return node.value
    if isinstance(node, RefNode):
        return mapper(node.sheet, node.ref)
    if isinstance(node, UnaryOpNode):
        inner = _emit_csharp(node.operand, mapper)
        return f"({inner} / 100.0)" if node.op == "%" else f"({node.op}{inner})"
    if isinstance(node, BinaryOpNode):
        l, r = _emit_csharp(node.left, mapper), _emit_csharp(node.right, mapper)
        op = {"=": "==", "<>": "!="}.get(node.op, node.op)
        if node.op == "^":
            return f"Math.Pow({l}, {r})"
        if node.op == "&":
            return f"($\"{{{l}}}{{{r}}}\")"
        return f"({l} {op} {r})"
    if isinstance(node, FuncCallNode):
        fn = node.name.upper()
        a = [_emit_csharp(x, mapper) for x in node.args]
        if fn == "IF":
            return f"({a[0] if a else 'false'} ? {a[1] if len(a)>1 else 'null'} : {a[2] if len(a)>2 else 'null'})"
        if fn == "AND":
            return "(" + " && ".join(a) + ")"
        if fn == "OR":
            return "(" + " || ".join(a) + ")"
        if fn == "NOT" and a:
            return f"(!{a[0]})"
        if fn == "SUM":
            if len(a) == 1 and isinstance(node.args[0], RefNode) and ":" in node.args[0].ref:
                return f"{a[0]}.Sum()"
            return f"new double[] {{ {', '.join(f'Convert.ToDouble({x})' for x in a)} }}.Sum()"
        if fn == "AVERAGE":
            if len(a) == 1 and isinstance(node.args[0], RefNode) and ":" in node.args[0].ref:
                return f"{a[0]}.Average()"
            return f"new double[] {{ {', '.join(f'Convert.ToDouble({x})' for x in a)} }}.Average()"
        if fn == "MIN":
            if len(a) == 1 and isinstance(node.args[0], RefNode) and ":" in node.args[0].ref:
                return f"{a[0]}.Min()"
            return f"new double[] {{ {', '.join(f'Convert.ToDouble({x})' for x in a)} }}.Min()"
        if fn == "MAX":
            if len(a) == 1 and isinstance(node.args[0], RefNode) and ":" in node.args[0].ref:
                return f"{a[0]}.Max()"
            return f"new double[] {{ {', '.join(f'Convert.ToDouble({x})' for x in a)} }}.Max()"
        if fn == "ROUND" and len(a) >= 2:
            return f"Math.Round((double)({a[0]}), (int)({a[1]}), MidpointRounding.AwayFromZero)"
        if fn == "ABS" and a:
            return f"Math.Abs({a[0]})"
        return f"Excel.{fn.title()}({', '.join(a)})"
    return "null"


def _emit_vba(node: ASTNode, mapper: VarMapper) -> str:
    if isinstance(node, LiteralNode):
        if node.kind == "string":
            return '"' + node.value.replace('"', '""') + '"'
        if node.kind == "bool":
            return "True" if node.value == "TRUE" else "False"
        return node.value
    if isinstance(node, RefNode):
        return mapper(node.sheet, node.ref)
    if isinstance(node, UnaryOpNode):
        inner = _emit_vba(node.operand, mapper)
        return f"({inner} / 100#)" if node.op == "%" else f"({node.op}{inner})"
    if isinstance(node, BinaryOpNode):
        l, r = _emit_vba(node.left, mapper), _emit_vba(node.right, mapper)
        return f"({l} {node.op} {r})"
    if isinstance(node, FuncCallNode):
        fn = node.name.upper()
        a = [_emit_vba(x, mapper) for x in node.args]
        if fn == "IF":
            return f"IIf({a[0] if a else 'False'}, {a[1] if len(a)>1 else 'Empty'}, {a[2] if len(a)>2 else 'Empty'})"
        if fn == "AND":
            return "(" + " And ".join(a) + ")"
        if fn == "OR":
            return "(" + " Or ".join(a) + ")"
        if fn == "NOT" and a:
            return f"(Not {a[0]})"
        if fn in ("SUM", "AVERAGE", "MIN", "MAX", "ROUND", "PMT", "NPV", "IRR", "SUMIF", "SUMIFS", "COUNTIF", "COUNTIFS", "XLOOKUP", "VLOOKUP", "HLOOKUP", "INDEX", "MATCH", "IFERROR"):
            vba_map = {
                "SUMIF": "SumIf", "SUMIFS": "SumIfs", "COUNTIF": "CountIf", "COUNTIFS": "CountIfs",
                "XLOOKUP": "XLookup", "VLOOKUP": "VLookup", "HLOOKUP": "HLookup", "IFERROR": "IfError",
            }
            vba_fn = "WorksheetFunction." + vba_map.get(fn, fn.title())
            return f"{vba_fn}({', '.join(a)})"
        return f"{fn}({', '.join(a)})"
    return "Empty"


def _js_literal(val: Any) -> str:
    if val is None:
        return "null"
    if isinstance(val, bool):
        return "true" if val else "false"
    if isinstance(val, (int, float)):
        return str(val)
    return json.dumps(str(val))


def _cs_literal(val: Any) -> str:
    if val is None:
        return "(object?)null"
    if isinstance(val, bool):
        return "true" if val else "false"
    if isinstance(val, (int, float)):
        return f"{val}d" if isinstance(val, int) else repr(float(val))
    return json.dumps(str(val))


def export_workbook_code(model: Any, lang: str) -> str:
    """Exports the workbook's logic into Python, JavaScript, TypeScript, SQL, C#, or VBA."""
    key = lang.lower()
    if key == "python":
        return model.export_python_script()

    fname = os.path.basename(model.file_path)
    topo = model._topological_formula_cells() if hasattr(model, "_topological_formula_cells") else None
    if topo is not None:
        formula_cells = [ci for ci in topo if getattr(ci, "is_formula", False)]
        seen_fc = set((ci.sheet, ci.coord) for ci in formula_cells)
        for ci in model.cells.values():
            if ci.is_formula and (ci.sheet, ci.coord) not in seen_fc:
                formula_cells.append(ci)
    else:
        formula_cells = [ci for ci in model.cells.values() if ci.is_formula]
        formula_cells.sort(key=lambda x: (model.sheets.index(x.sheet), x.row, x.col))

    var_names: dict[Tuple[str, str], str] = {}
    used_names: set[str] = set()

    def var_for(sheet: str, coord: str, prefix: str = "cell") -> str:
        norm = (sheet, coord.replace("$", "").upper())
        if norm in var_names:
            return var_names[norm]
        ci = model.cells.get(norm)
        sh_slug = re.sub(r"[^a-zA-Z0-9]+", "_", sheet).strip("_").lower() or "sheet"
        lbl_slug = re.sub(r"[^a-zA-Z0-9]+", "_", ci.label).strip("_").lower() if (ci and ci.label) else ""
        base = f"{sh_slug}_{lbl_slug}_{norm[1].lower()}" if lbl_slug else f"{prefix}_{sh_slug}_{norm[1].lower()}"
        if base[0].isdigit():
            base = f"{prefix}_{base}"
        cand = base
        idx = 2
        while cand in used_names:
            cand = f"{base}_{idx}"
            idx += 1
        used_names.add(cand)
        var_names[norm] = cand
        return cand

    # Pre-assign names for inputs, formulas, and all referenced scalar/range cells
    inputs = [ci for ci in model.cells.values() if ci.role == "input"]
    referenced_constants: List[Tuple[str, str]] = []
    seen_const: set[Tuple[str, str]] = set((ci.sheet, ci.coord) for ci in inputs)
    referenced_ranges: List[Tuple[str, str]] = []
    seen_ranges: set[Tuple[str, str]] = set()

    for ci in inputs:
        var_for(ci.sheet, ci.coord, "in")
    for ci in formula_cells:
        var_for(ci.sheet, ci.coord, "calc")

    for ci in formula_cells:
        try:
            cell_refs, range_refs = extract_references(parse_formula(str(ci.raw)), ci.sheet)
        except Exception:
            continue
        for target_sh, clean in range_refs:
            rk = (target_sh, clean)
            if rk not in seen_ranges:
                seen_ranges.add(rk)
                referenced_ranges.append(rk)
            for sub_c in expand_range_cells(clean):
                sk = (target_sh, sub_c)
                sci = model.cells.get(sk)
                if (sci is None or not sci.is_formula) and sk not in seen_const:
                    seen_const.add(sk)
                    referenced_constants.append(sk)
                    var_for(target_sh, sub_c, "cell")
        for target_sh, clean in cell_refs:
            sk = (target_sh, clean)
            sci = model.cells.get(sk)
            if (sci is None or not sci.is_formula) and sk not in seen_const:
                seen_const.add(sk)
                referenced_constants.append(sk)
                var_for(target_sh, clean, "cell")

    def range_var(sheet: str, rng: str) -> str:
        sh_slug = re.sub(r"[^a-zA-Z0-9]+", "_", sheet).strip("_").lower() or "sheet"
        return f"range_{sh_slug}_{rng.replace(':', '_').replace('$', '').lower()}"

    def make_mapper(sheet: str):
        def mapper(sh: Optional[str], ref: str) -> str:
            target_sh = sh or sheet
            clean = ref.replace("$", "").upper()
            if ":" in clean:
                return range_var(target_sh, clean)
            return var_for(target_sh, clean)
        return mapper

    outputs = [ci for ci in formula_cells if getattr(ci, "role", "") in ("output", "kpi")] or formula_cells[-10:]

    if key in ("javascript", "typescript"):
        is_ts = key == "typescript"
        lines = [
            f"// Reverse-engineered {'TypeScript' if is_ts else 'JavaScript'} model from {fname}",
            "export function calculateModel(inputs" + (": Record<string, any> = {}): Record<string, any> {" if is_ts else " = {}) {"),
        ]
        for ci in inputs[:200]:
            v = var_for(ci.sheet, ci.coord, "in")
            key_ref = f"{ci.sheet}!{ci.coord}"
            lines.append(f"  const {v} = inputs[{json.dumps(key_ref)}] ?? inputs[{json.dumps(ci.coord)}] ?? {_js_literal(ci.raw)}; // {key_ref}")
        for rsh, rcoord in referenced_constants[:300]:
            v = var_for(rsh, rcoord, "cell")
            rci = model.cells.get((rsh, rcoord))
            val = rci.raw if rci else 0
            lines.append(f"  const {v} = {_js_literal(0 if val is None else val)}; // {rsh}!{rcoord}")
        if referenced_ranges:
            lines.append("")
            for rsh, rstr in referenced_ranges[:200]:
                elems = [var_for(rsh, c, "cell") for c in expand_range_cells(rstr)]
                lines.append(f"  const {range_var(rsh, rstr)} = [{', '.join(elems)}];")
        lines.append("")
        for ci in formula_cells[:300]:
            v = var_for(ci.sheet, ci.coord, "calc")
            expr = transpile_formula(str(ci.raw), key, make_mapper(ci.sheet))
            c_sh = str(ci.sheet).replace("\r", " ").replace("\n", " ")
            c_raw = str(ci.raw).replace("\r", " ").replace("\n", " ")
            lines.append(f"  const {v} = {expr}; // {c_sh}!{ci.coord}: {c_raw}")
        out_entries = ", ".join(f"{json.dumps(f'{ci.sheet}!{ci.coord}')}: {var_for(ci.sheet, ci.coord, 'calc')}" for ci in outputs[:30])
        lines.append(f"  return {{ {out_entries} }};")
        lines.append("}")
        return "\n".join(lines)

    if key == "sql":
        lines = [
            f"-- Reverse-engineered SQL SELECT expressions from {fname}",
            "SELECT",
        ]
        expr_lines = []
        for ci in formula_cells[:200]:
            v = var_for(ci.sheet, ci.coord, "col")
            expr = transpile_formula(str(ci.raw), "sql", make_mapper(ci.sheet))
            c_sh = str(ci.sheet).replace("\r", " ").replace("\n", " ")
            c_raw = str(ci.raw).replace("\r", " ").replace("\n", " ")
            expr_lines.append(f"  {expr} AS {v}  -- {c_sh}!{ci.coord}: {c_raw}")
        lines.append(",\n".join(expr_lines) if expr_lines else "  1 AS empty_model")
        base_tbl = re.sub(r"[^a-zA-Z0-9_]", "_", model.sheets[0].lower()) if getattr(model, "sheets", None) else "sheet1"
        lines.append(f"FROM {base_tbl};")
        return "\n".join(lines)

    if key == "csharp":
        lines = [
            f"// Reverse-engineered C# logic from {fname}",
            "using System;",
            "using System.Collections.Generic;",
            "using System.Linq;",
            "",
            "public static class ExcelModel {",
            "    public static Dictionary<string, object?> Calculate() {",
        ]
        for ci in inputs[:200]:
            v = var_for(ci.sheet, ci.coord, "in")
            lines.append(f"        var {v} = {_cs_literal(ci.raw)}; // {ci.sheet}!{ci.coord}")
        for rsh, rcoord in referenced_constants[:300]:
            v = var_for(rsh, rcoord, "cell")
            rci = model.cells.get((rsh, rcoord))
            val = 0.0 if (rci is None or rci.raw is None) else rci.raw
            lines.append(f"        var {v} = {_cs_literal(val)}; // {rsh}!{rcoord}")
        if referenced_ranges:
            lines.append("")
            for rsh, rstr in referenced_ranges[:200]:
                elems = [f"Convert.ToDouble({var_for(rsh, c, 'cell')})" for c in expand_range_cells(rstr)]
                lines.append(f"        var {range_var(rsh, rstr)} = new double[] {{ {', '.join(elems)} }};")
        lines.append("")
        for ci in formula_cells[:300]:
            v = var_for(ci.sheet, ci.coord, "calc")
            expr = transpile_formula(str(ci.raw), "csharp", make_mapper(ci.sheet))
            c_sh = str(ci.sheet).replace("\r", " ").replace("\n", " ")
            c_raw = str(ci.raw).replace("\r", " ").replace("\n", " ")
            lines.append(f"        var {v} = {expr}; // {c_sh}!{ci.coord}: {c_raw}")
        lines.append("        return new Dictionary<string, object?> {")
        for ci in outputs[:30]:
            v = var_for(ci.sheet, ci.coord, "calc")
            lines.append(f"            [{json.dumps(f'{ci.sheet}!{ci.coord}')}] = {v},")
        lines.append("        };")
        lines.append("    }")
        lines.append("}")
        return "\n".join(lines)

    if key == "vba":
        lines = [
            f"' Reverse-engineered Excel VBA Macro from {fname}",
            "Option Explicit",
            "",
            "Public Sub RecalculateModel()",
        ]
        for ci in formula_cells[:300]:
            vba_expr = str(transpile_formula(str(ci.raw), "vba")).replace("\r", " ").replace("\n", " ")
            safe_sh = str(ci.sheet).replace("\r", " ").replace("\n", " ").replace('"', '""')
            safe_f = str(ci.raw).replace("\r", " ").replace("\n", " ").replace('"', '""')
            lines.append(f'    \' {safe_sh}!{ci.coord} = {vba_expr}')
            lines.append(f'    Sheets("{safe_sh}").Range("{ci.coord}").Formula = "{safe_f}"')
        lines.append("End Sub")
        return "\n".join(lines)

    return model.export_python_script()
