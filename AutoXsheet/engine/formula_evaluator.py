"""
Real-time AST-based Excel 2024 Formula Evaluator.
Supports:
- Dynamic Array broadcasting & 2D array results (UNIQUE, SORT, FILTER, SEQUENCE, TAKE, DROP, VSTACK, HSTACK, etc.)
- Modern Excel 2024 Text & Regex functions (TEXTSPLIT, TEXTBEFORE, TEXTAFTER, REGEXTEST, REGEXEXTRACT, REGEXREPLACE)
- LET variable scoping, XLOOKUP match_mode/search_mode, XMATCH
- Statistical & Conditional functions (MAXIFS, MINIFS, AVERAGEIFS, STDEV.S/P, VAR.S/P, CORREL, LARGE, SMALL, RANK.EQ, PERCENTOF)
- Full backwards compatibility with scalar evaluation via .evaluate().
"""

from __future__ import annotations
import calendar
from dataclasses import dataclass
import datetime
import math
import random
import re
import statistics
from typing import Any, Callable, Dict, List, Optional, Set, Tuple

from .formula_parser import (
    ASTNode,
    BinaryOpNode,
    FuncCallNode,
    InvokeNode,
    LiteralNode,
    RefNode,
    UnaryOpNode,
    col_to_idx,
    idx_to_col,
    parse_formula,
)


class ExcelError(Exception):
    def __init__(self, code: str):
        super().__init__(code)
        self.code = code


_OMITTED = object()


@dataclass
class _LambdaClosure:
    params: List[str]
    body: ASTNode
    captured_env: List[Dict[str, Any]]
    def_sheet: str


EXCEL_ERROR_CODES = {"#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!", "#SPILL!"}


def _is_error(val: Any) -> bool:
    return isinstance(val, str) and val.upper() in EXCEL_ERROR_CODES


def _is_matrix(val: Any) -> bool:
    return isinstance(val, list) and (len(val) == 0 or isinstance(val[0], list))


def _to_matrix(val: Any) -> List[List[Any]]:
    if _is_matrix(val):
        return val
    if isinstance(val, list):
        return [[x] for x in val]
    return [[val]]


def _flatten(val: Any) -> List[Any]:
    if _is_matrix(val):
        return [cell for row in val for cell in row]
    if isinstance(val, list):
        return list(val)
    return [val]


def _to_number(val: Any, allow_bool: bool = True) -> float:
    if _is_matrix(val):
        val = val[0][0] if (val and val[0]) else 0
    if _is_error(val):
        raise ExcelError(str(val).upper())
    if val is None or val == "":
        return 0.0
    if isinstance(val, bool):
        if not allow_bool:
            raise ExcelError("#VALUE!")
        return 1.0 if val else 0.0
    if isinstance(val, (int, float)):
        return float(val)
    if isinstance(val, datetime.datetime):
        return float((val.date() - datetime.date(1899, 12, 30)).days)
    if isinstance(val, datetime.date):
        return float((val - datetime.date(1899, 12, 30)).days)
    if isinstance(val, str):
        s = val.strip()
        if not s:
            return 0.0
        pct = False
        if s.endswith("%"):
            pct = True
            s = s[:-1].strip()
        if not re.fullmatch(r"[+-]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?(?:[eE][+-]?\d+)?", s):
            raise ExcelError("#VALUE!")
        s_clean = s.replace(",", "")
        try:
            num = float(s_clean)
            return num / 100.0 if pct else num
        except ValueError:
            raise ExcelError("#VALUE!")
    raise ExcelError("#VALUE!")


def _to_bool(val: Any) -> bool:
    if _is_matrix(val):
        val = val[0][0] if (val and val[0]) else False
    if _is_error(val):
        raise ExcelError(str(val).upper())
    if isinstance(val, bool):
        return val
    if isinstance(val, (int, float)):
        return val != 0
    if isinstance(val, str):
        u = val.strip().upper()
        if u == "TRUE":
            return True
        if u == "FALSE":
            return False
    raise ExcelError("#VALUE!")


def _to_text(val: Any) -> str:
    if _is_matrix(val):
        val = val[0][0] if (val and val[0]) else ""
    if val is None:
        return ""
    if isinstance(val, bool):
        return "TRUE" if val else "FALSE"
    if isinstance(val, float) and val.is_integer():
        return str(int(val))
    if isinstance(val, (datetime.datetime, datetime.date)):
        return val.strftime("%Y-%m-%d")
    return str(val)


def _to_date(val: Any) -> datetime.date:
    if _is_matrix(val):
        val = val[0][0] if (val and val[0]) else ""
    if _is_error(val):
        raise ExcelError(str(val).upper())
    if isinstance(val, datetime.datetime):
        return val.date()
    if isinstance(val, datetime.date):
        return val
    if isinstance(val, (int, float)):
        return datetime.date(1899, 12, 30) + datetime.timedelta(days=int(val))
    if isinstance(val, str):
        s = val.strip()
        for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%m/%d/%Y", "%d-%m-%Y"):
            try:
                return datetime.datetime.strptime(s, fmt).date()
            except ValueError:
                pass
    raise ExcelError("#VALUE!")


def _normalize_result(val: Any) -> Any:
    if isinstance(val, _LambdaClosure) or val is _OMITTED:
        return "#CALC!"
    if _is_matrix(val):
        return [[_normalize_result(c) for c in row] for row in val]
    if isinstance(val, float):
        if math.isnan(val) or math.isinf(val):
            return "#NUM!"
        if val == 0.0:
            return 0
        rnd = round(val)
        if rnd != 0 and abs(val - rnd) < 1e-11:
            return int(rnd)
    return val


def _date_to_serial(val: Any) -> float:
    epoch = datetime.datetime(1899, 12, 30)
    if isinstance(val, datetime.datetime):
        return (val - epoch).total_seconds() / 86400.0
    return float((val - epoch.date()).days)


def _excel_compare(a: Any, b: Any) -> int:
    if _is_error(a):
        raise ExcelError(str(a).upper())
    if _is_error(b):
        raise ExcelError(str(b).upper())

    if a is None:
        if isinstance(b, bool):
            a = False
        elif isinstance(b, (int, float)):
            a = 0
        else:
            a = ""
    if b is None:
        if isinstance(a, bool):
            b = False
        elif isinstance(a, (int, float)):
            b = 0
        else:
            b = ""

    if isinstance(a, bool) and isinstance(b, bool):
        return (1 if a else 0) - (1 if b else 0)
    if isinstance(a, bool):
        return 1
    if isinstance(b, bool):
        return -1

    if isinstance(a, (datetime.date, datetime.datetime)):
        a = _date_to_serial(a)
    if isinstance(b, (datetime.date, datetime.datetime)):
        b = _date_to_serial(b)

    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return -1 if a < b else (1 if a > b else 0)

    if isinstance(a, (int, float)) and isinstance(b, str):
        return -1
    if isinstance(a, str) and isinstance(b, (int, float)):
        return 1

    sa = _to_text(a).lower()
    sb = _to_text(b).lower()
    return -1 if sa < sb else (1 if sa > sb else 0)


def _match_criteria(val: Any, criteria: Any) -> bool:
    if criteria is None:
        return val is None or val == ""
    if _is_error(criteria):
        return _is_error(val) and str(val).upper() == str(criteria).upper()
    if isinstance(criteria, bool):
        return isinstance(val, bool) and val == criteria
    if isinstance(criteria, (int, float)):
        if val is None or val == "" or isinstance(val, (bool, str)):
            return False
        try:
            return _excel_compare(val, criteria) == 0
        except ExcelError:
            return False

    crit = str(criteria).strip()
    if crit == "":
        return val is None or val == ""
    for op in ("<>", ">=", "<=", "=", ">", "<"):
        if crit.startswith(op):
            rhs_raw = crit[len(op):].strip()
            if rhs_raw == "":
                is_blank = (val is None or val == "")
                return is_blank if op == "=" else (not is_blank if op == "<>" else False)
            if _is_error(rhs_raw):
                eq = _is_error(val) and str(val).upper() == rhs_raw.upper()
                return eq if op == "=" else (not eq if op == "<>" else False)
            try:
                rhs: Any = float(rhs_raw)
                rhs_is_num = True
            except ValueError:
                rhs = rhs_raw
                rhs_is_num = False
            if op == "=" and isinstance(rhs, str) and ("*" in rhs or "?" in rhs):
                return _wildcard_match(_to_text(val), rhs)
            if op == "<>" and isinstance(rhs, str) and ("*" in rhs or "?" in rhs):
                return not _wildcard_match(_to_text(val), rhs)
            if rhs_is_num:
                if val is None or val == "" or isinstance(val, (bool, str)):
                    return op == "<>"
            try:
                cmp = _excel_compare(val, rhs)
            except ExcelError:
                return False
            return {"=": cmp == 0, "<>": cmp != 0, ">": cmp > 0, "<": cmp < 0, ">=": cmp >= 0, "<=": cmp <= 0}[op]

    if "*" in crit or "?" in crit:
        return False if (val is None or _is_error(val)) else _wildcard_match(_to_text(val), crit)

    try:
        num = float(crit)
        if isinstance(val, (int, float)) and not isinstance(val, bool):
            return float(val) == num
    except ValueError:
        pass
    if val is None or isinstance(val, bool):
        return False
    return _to_text(val).lower() == crit.lower()


def _wildcard_match(text: str, pattern: str) -> bool:
    regex_parts = ["^"]
    i = 0
    while i < len(pattern):
        ch = pattern[i]
        if ch == "~" and i + 1 < len(pattern):
            regex_parts.append(re.escape(pattern[i + 1]))
            i += 2
            continue
        if ch == "*":
            regex_parts.append(".*")
        elif ch == "?":
            regex_parts.append(".")
        else:
            regex_parts.append(re.escape(ch))
        i += 1
    regex_parts.append("$")
    return re.match("".join(regex_parts), text, re.IGNORECASE | re.DOTALL) is not None


def _parse_range_bounds(
    ref: str, sheet_dims: Optional[Tuple[int, int]] = None
) -> Optional[Tuple[int, int, int, int]]:
    clean = ref.replace("$", "").upper()
    if ":" not in clean:
        return None
    left, right = clean.split(":", 1)
    m1 = re.match(r"^([A-Z]+)(\d+)$", left)
    m2 = re.match(r"^([A-Z]+)(\d+)$", right)
    if m1 and m2:
        c1, r1 = col_to_idx(m1.group(1)), int(m1.group(2))
        c2, r2 = col_to_idx(m2.group(1)), int(m2.group(2))
        return min(r1, r2), max(r1, r2), min(c1, c2), max(c1, c2)
    if re.match(r"^[A-Z]+$", left) and re.match(r"^[A-Z]+$", right):
        c1, c2 = col_to_idx(left), col_to_idx(right)
        max_r = max(1, sheet_dims[0] if sheet_dims else 100)
        return 1, max_r, min(c1, c2), max(c1, c2)
    if re.match(r"^\d+$", left) and re.match(r"^\d+$", right):
        r1, r2 = int(left), int(right)
        max_c = max(1, sheet_dims[1] if sheet_dims else 26)
        return min(r1, r2), max(r1, r2), 1, max_c
    return None


def _broadcast_apply(left: Any, right: Any, fn: Callable[[Any, Any], Any]) -> Any:
    """Broadcasts scalar/vector/2D matrices element-wise matching Excel 2024 dynamic arrays."""
    if not _is_matrix(left) and not _is_matrix(right):
        return fn(left, right)
    m1 = _to_matrix(left)
    m2 = _to_matrix(right)
    r1, c1 = len(m1), len(m1[0]) if m1 else 0
    r2, c2 = len(m2), len(m2[0]) if m2 else 0
    rows = max(r1, r2)
    cols = max(c1, c2)
    out: List[List[Any]] = []
    for r in range(rows):
        row_out: List[Any] = []
        for c in range(cols):
            v1 = m1[r if r1 > 1 else 0][c if c1 > 1 else 0] if (r < r1 or r1 == 1) and (c < c1 or c1 == 1) else "#N/A"
            v2 = m2[r if r2 > 1 else 0][c if c2 > 1 else 0] if (r < r2 or r2 == 1) and (c < c2 or c2 == 1) else "#N/A"
            try:
                row_out.append(fn(v1, v2))
            except ExcelError as e:
                row_out.append(e.code)
        out.append(row_out)
    return out


class FormulaEvaluator:
    """Evaluates Excel 2024 formulas including dynamic arrays against a cell lookup callback."""

    def __init__(
        self,
        get_cell_value: Callable[[str, str], Any],
        get_sheet_dims: Optional[Callable[[str], Tuple[int, int]]] = None,
        is_formula_cb: Optional[Callable[[str, str], bool]] = None,
        resolve_name_cb: Optional[Callable[[str], Optional[str]]] = None,
        is_row_hidden_cb: Optional[Callable[[str, int], bool]] = None,
    ):
        self.get_cell_value = get_cell_value
        self.get_sheet_dims = get_sheet_dims
        self.is_formula_cb = is_formula_cb
        self.resolve_name_cb = resolve_name_cb
        self.is_row_hidden_cb = is_row_hidden_cb
        self._env_stack: List[Dict[str, Any]] = []
        self._resolving_names: Set[str] = set()
        self._lambda_depth: int = 0

    def evaluate_full(self, formula: str, current_sheet: str) -> Any:
        """Evaluates formula and preserves 2D matrix result if dynamic array."""
        prev_env = list(self._env_stack)
        prev_resolving = set(self._resolving_names)
        prev_depth = self._lambda_depth
        try:
            self._env_stack = []
            self._resolving_names = set()
            self._lambda_depth = 0
            ast = parse_formula(formula)
            res = self._eval_node(ast, current_sheet)
            return _normalize_result(res)
        except ExcelError as err:
            return err.code
        except ZeroDivisionError:
            return "#DIV/0!"
        except (ValueError, TypeError, OverflowError, KeyError, IndexError, ArithmeticError, RecursionError):
            return "#VALUE!"
        finally:
            self._env_stack = prev_env
            self._resolving_names = prev_resolving
            self._lambda_depth = prev_depth

    def explain_eval_steps(self, formula: str, current_sheet: str) -> List[Tuple[str, str]]:
        """Returns bottom-up AST evaluation steps (expr_text, result_preview) for Evaluate Formula debugger."""
        steps: List[Tuple[str, str]] = []
        prev_env = list(self._env_stack)
        prev_resolving = set(self._resolving_names)
        prev_depth = self._lambda_depth
        try:
            self._env_stack = []
            self._resolving_names = set()
            self._lambda_depth = 0
            ast = parse_formula(formula)

            def _fmt_preview(v: Any) -> str:
                if isinstance(v, _LambdaClosure):
                    return f"<LAMBDA({', '.join(v.params)})>"
                if _is_matrix(v):
                    r_cnt = len(v)
                    c_cnt = len(v[0]) if v else 0
                    return f"{{Array {r_cnt}x{c_cnt}: {v[0][:3] if v else []}}}"
                if isinstance(v, str):
                    return f'"{v}"' if not _is_error(v) else v
                return repr(v) if v is not None else "0"

            def _ast_repr(n: ASTNode) -> str:
                if isinstance(n, LiteralNode):
                    return f'"{n.value}"' if n.kind == "string" else n.value
                if isinstance(n, RefNode):
                    return f"{n.sheet}!{n.ref}" if n.sheet else n.ref
                if isinstance(n, UnaryOpNode):
                    return f"({n.operand.value}%)" if (n.op == "%" and isinstance(n.operand, LiteralNode)) else f"{n.op}{_ast_repr(n.operand)}"
                if isinstance(n, BinaryOpNode):
                    return f"({_ast_repr(n.left)} {n.op} {_ast_repr(n.right)})"
                if isinstance(n, FuncCallNode):
                    return f"{n.name}({', '.join(_ast_repr(a) for a in n.args)})"
                if isinstance(n, InvokeNode):
                    return f"{_ast_repr(n.callee)}({', '.join(_ast_repr(a) for a in n.args)})"
                return "?"

            def _walk(n: ASTNode) -> Any:
                if isinstance(n, LiteralNode):
                    return self._eval_node(n, current_sheet)
                if isinstance(n, RefNode):
                    v = self._eval_node(n, current_sheet)
                    steps.append((_ast_repr(n), _fmt_preview(v)))
                    return v
                if isinstance(n, UnaryOpNode):
                    _walk(n.operand)
                    v = self._eval_node(n, current_sheet)
                    steps.append((_ast_repr(n), _fmt_preview(v)))
                    return v
                if isinstance(n, BinaryOpNode):
                    _walk(n.left)
                    _walk(n.right)
                    v = self._eval_node(n, current_sheet)
                    steps.append((_ast_repr(n), _fmt_preview(v)))
                    return v
                if isinstance(n, FuncCallNode):
                    if n.name.upper() not in ("LET", "LAMBDA", "IF", "IFERROR"):
                        for a in n.args:
                            _walk(a)
                    v = self._eval_node(n, current_sheet)
                    steps.append((_ast_repr(n), _fmt_preview(v)))
                    return v
                if isinstance(n, InvokeNode):
                    v = self._eval_node(n, current_sheet)
                    steps.append((_ast_repr(n), _fmt_preview(v)))
                    return v
                return self._eval_node(n, current_sheet)

            _walk(ast)
            return steps[-40:]
        except ExcelError as err:
            steps.append((formula, err.code))
            return steps
        except Exception as exc:
            steps.append((formula, f"#VALUE! ({exc})"))
            return steps
        finally:
            self._env_stack = prev_env
            self._resolving_names = prev_resolving
            self._lambda_depth = prev_depth

    def _invoke_lambda(self, closure: _LambdaClosure, raw_args: List[Any], sheet: str) -> Any:
        if self._lambda_depth >= 64:
            raise ExcelError("#NUM!")
        if len(raw_args) > len(closure.params):
            raise ExcelError("#VALUE!")
        call_env: Dict[str, Any] = {}
        for idx, pname in enumerate(closure.params):
            call_env[pname] = raw_args[idx] if idx < len(raw_args) else _OMITTED
        saved_stack = self._env_stack
        self._env_stack = [dict(e) for e in closure.captured_env] + [call_env]
        self._lambda_depth += 1
        try:
            return self._eval_node(closure.body, closure.def_sheet or sheet)
        finally:
            self._lambda_depth -= 1
            self._env_stack = saved_stack

    def evaluate(self, formula: str, current_sheet: str) -> Any:
        res = self.evaluate_full(formula, current_sheet)
        if _is_matrix(res):
            return res[0][0] if (res and res[0]) else None
        return res

    def _lookup_var(self, name: str) -> Tuple[bool, Any]:
        key = name.upper()
        for env in reversed(self._env_stack):
            if key in env:
                return True, env[key]
        return False, None

    def _resolve_range_matrix(self, sheet: str, ref: str) -> List[List[Any]]:
        dims = self.get_sheet_dims(sheet) if self.get_sheet_dims else None
        bounds = _parse_range_bounds(ref, dims)
        if not bounds:
            clean = ref.replace("$", "").upper()
            return [[self.get_cell_value(sheet, clean)]]
        r1, r2, c1, c2 = bounds
        r2 = min(r2, r1 + 10000)
        c2 = min(c2, c1 + 500)
        matrix: List[List[Any]] = []
        for r in range(r1, r2 + 1):
            row_vals: List[Any] = []
            for c in range(c1, c2 + 1):
                coord = f"{idx_to_col(c)}{r}"
                row_vals.append(self.get_cell_value(sheet, coord))
            matrix.append(row_vals)
        return matrix

    def _eval_visible_items(self, node: ASTNode, sheet: str, ignore_hidden: bool = True) -> List[Any]:
        if ignore_hidden and self.is_row_hidden_cb and isinstance(node, RefNode):
            target_sh = node.sheet or sheet
            dims = self.get_sheet_dims(target_sh) if self.get_sheet_dims else None
            bounds = _parse_range_bounds(node.ref, dims)
            if bounds:
                r1, r2, c1, c2 = bounds
                r2 = min(r2, r1 + 10000)
                c2 = min(c2, c1 + 500)
                out: List[Any] = []
                for r in range(r1, r2 + 1):
                    if self.is_row_hidden_cb(target_sh, r):
                        continue
                    for c in range(c1, c2 + 1):
                        out.append(self.get_cell_value(target_sh, f"{idx_to_col(c)}{r}"))
                return out
            clean = node.ref.replace("$", "").upper()
            m = re.match(r"^[A-Z]+(\d+)$", clean)
            if m and self.is_row_hidden_cb(target_sh, int(m.group(1))):
                return []
            return [self.get_cell_value(target_sh, clean)]
        return self._eval_arg_items(node, sheet)

    def _eval_arg_items(self, node: ASTNode, sheet: str) -> List[Any]:
        val = self._eval_node(node, sheet)
        return _flatten(val)

    def _eval_range_arg(self, node: ASTNode, sheet: str) -> List[List[Any]]:
        return _to_matrix(self._eval_node(node, sheet))

    def _eval_scalar(self, node: ASTNode, sheet: str) -> Any:
        val = self._eval_node(node, sheet)
        if _is_matrix(val):
            return val[0][0] if (val and val[0]) else None
        return val

    def _eval_binary_scalar(self, op: str, l: Any, r: Any) -> Any:
        if _is_error(l):
            raise ExcelError(str(l).upper())
        if _is_error(r):
            raise ExcelError(str(r).upper())
        if op == "&":
            return _to_text(l) + _to_text(r)
        if op in ("=", "<>", "<", ">", "<=", ">="):
            cmp = _excel_compare(l, r)
            return {"=": cmp == 0, "<>": cmp != 0, "<": cmp < 0, ">": cmp > 0, "<=": cmp <= 0, ">=": cmp >= 0}[op]
        ln = _to_number(l)
        rn = _to_number(r)
        if op == "+":
            return ln + rn
        if op == "-":
            return ln - rn
        if op == "*":
            return ln * rn
        if op == "/":
            if rn == 0:
                raise ExcelError("#DIV/0!")
            return ln / rn
        if op == "^":
            return ln ** rn
        raise ExcelError("#VALUE!")

    def _eval_node(self, node: ASTNode, sheet: str) -> Any:
        if isinstance(node, LiteralNode):
            if node.kind == "number":
                v = float(node.value)
                return int(v) if v.is_integer() and "." not in node.value and "e" not in node.value.lower() else v
            if node.kind == "string":
                return node.value
            if node.kind == "bool":
                return node.value == "TRUE"
            if node.kind == "error":
                raise ExcelError(node.value.upper())
            return node.value

        if isinstance(node, RefNode):
            if node.sheet is None and not node.is_range and ":" not in node.ref:
                found, var_val = self._lookup_var(node.ref)
                if found:
                    return var_val
                clean_check = node.ref.replace("$", "").upper()
                if not re.match(r"^[A-Z]{1,3}\d+$", clean_check) and self.resolve_name_cb:
                    named_expr = self.resolve_name_cb(node.ref)
                    if named_expr is not None:
                        nkey = node.ref.upper()
                        if nkey in self._resolving_names:
                            raise ExcelError("#REF!")
                        self._resolving_names.add(nkey)
                        try:
                            expr = named_expr.strip()
                            if expr.startswith("="):
                                expr = expr[1:]
                            try:
                                return float(expr)
                            except ValueError:
                                single_ref_m = re.fullmatch(
                                    r"(?:'((?:[^']|'')*)'!|([A-Za-z0-9_]+)!)?(\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?|[A-Za-z]+:[A-Za-z]+|\d+:\d+)",
                                    expr,
                                )
                                if single_ref_m:
                                    sh_p = (
                                        single_ref_m.group(1).replace("''", "'")
                                        if single_ref_m.group(1) is not None
                                        else (single_ref_m.group(2) or sheet)
                                    )
                                    ref_p = single_ref_m.group(3)
                                    if ":" in ref_p:
                                        return self._resolve_range_matrix(sh_p, ref_p)
                                    v = self.get_cell_value(sh_p, ref_p.replace("$", "").upper())
                                    if _is_error(v):
                                        raise ExcelError(str(v).upper())
                                    return v
                                return self._eval_node(parse_formula("=" + expr), sheet)
                        finally:
                            self._resolving_names.discard(nkey)
            target_sh = node.sheet or sheet
            if node.is_range or ":" in node.ref:
                return self._resolve_range_matrix(target_sh, node.ref)
            clean = node.ref.replace("$", "").upper()
            val = self.get_cell_value(target_sh, clean)
            if _is_error(val):
                raise ExcelError(str(val).upper())
            return val

        if isinstance(node, UnaryOpNode):
            val = self._eval_node(node.operand, sheet)
            def ufn(v):
                num = _to_number(v)
                if node.op == "-":
                    return -num
                if node.op == "+":
                    return num
                if node.op == "%":
                    return num / 100.0
                raise ExcelError("#VALUE!")
            if _is_matrix(val):
                return [[ufn(c) for c in row] for row in val]
            return ufn(val)

        if isinstance(node, BinaryOpNode):
            l = self._eval_node(node.left, sheet)
            r = self._eval_node(node.right, sheet)
            return _broadcast_apply(l, r, lambda a, b: self._eval_binary_scalar(node.op, a, b))

        if isinstance(node, FuncCallNode):
            return self._eval_func(node.name.upper(), node.args, sheet)

        if isinstance(node, InvokeNode):
            callee_val = self._eval_node(node.callee, sheet)
            if not isinstance(callee_val, _LambdaClosure):
                raise ExcelError("#VALUE!")
            eval_args = [
                _OMITTED if _is_empty_lit(a) else self._eval_node(a, sheet)
                for a in node.args
            ]
            return self._invoke_lambda(callee_val, eval_args, sheet)

        return None

    def _eval_func(self, fn: str, args: List[ASTNode], sheet: str) -> Any:
        # ---- Modern Variable Binding (LET) ----
        if fn == "LET":
            if len(args) < 3 or len(args) % 2 == 0:
                raise ExcelError("#VALUE!")
            env: Dict[str, Any] = {}
            self._env_stack.append(env)
            try:
                for i in range(0, len(args) - 1, 2):
                    name_node = args[i]
                    if not isinstance(name_node, RefNode):
                        raise ExcelError("#VALUE!")
                    var_name = name_node.ref.upper()
                    env[var_name] = self._eval_node(args[i + 1], sheet)
                return self._eval_node(args[-1], sheet)
            finally:
                self._env_stack.pop()

        # ---- Functional Programming & Higher-Order Arrays (Excel 2024) ----
        if fn == "LAMBDA":
            if len(args) < 1:
                raise ExcelError("#VALUE!")
            params: List[str] = []
            for p_node in args[:-1]:
                if not isinstance(p_node, RefNode) or p_node.sheet is not None or p_node.is_range:
                    raise ExcelError("#VALUE!")
                params.append(p_node.ref.upper())
            return _LambdaClosure(
                params=params,
                body=args[-1],
                captured_env=[dict(e) for e in self._env_stack],
                def_sheet=sheet,
            )

        if fn == "ISOMITTED":
            if not args or not isinstance(args[0], RefNode):
                return False
            found, v = self._lookup_var(args[0].ref)
            return found and (v is _OMITTED)

        if fn == "MAP":
            if len(args) < 2:
                raise ExcelError("#VALUE!")
            lam = self._eval_node(args[-1], sheet)
            if not isinstance(lam, _LambdaClosure):
                raise ExcelError("#VALUE!")
            mats = [self._eval_range_arg(a, sheet) for a in args[:-1]]
            rows_cnt = max(len(m) for m in mats)
            cols_cnt = max((len(m[0]) if m else 0) for m in mats)
            out_mat: List[List[Any]] = []
            for r_i in range(rows_cnt):
                row_res: List[Any] = []
                for c_i in range(cols_cnt):
                    vals = [
                        (m[r_i][c_i] if r_i < len(m) and c_i < len(m[r_i]) else "#N/A")
                        for m in mats
                    ]
                    row_res.append(self._invoke_lambda(lam, vals, sheet))
                out_mat.append(row_res)
            return out_mat

        if fn in ("REDUCE", "SCAN"):
            if len(args) not in (2, 3):
                raise ExcelError("#VALUE!")
            lam = self._eval_node(args[-1], sheet)
            if not isinstance(lam, _LambdaClosure):
                raise ExcelError("#VALUE!")
            if len(args) == 3:
                acc = _OMITTED if _is_empty_lit(args[0]) else self._eval_node(args[0], sheet)
                arr_mat = self._eval_range_arg(args[1], sheet)
                items = [c for row in arr_mat for c in row]
            else:
                arr_mat = self._eval_range_arg(args[0], sheet)
                items = [c for row in arr_mat for c in row]
                acc = items[0] if items else 0
                items = items[1:]
            if fn == "REDUCE":
                for it in items:
                    acc = self._invoke_lambda(lam, [acc, it], sheet)
                return acc
            out_scan: List[List[Any]] = []
            for row in arr_mat:
                s_row: List[Any] = []
                for c in row:
                    acc = self._invoke_lambda(lam, [acc, c], sheet)
                    s_row.append(acc)
                out_scan.append(s_row)
            return out_scan if out_scan else [[acc]]

        if fn in ("BYROW", "BYCOL"):
            if len(args) != 2:
                raise ExcelError("#VALUE!")
            mat = self._eval_range_arg(args[0], sheet)
            lam = self._eval_node(args[1], sheet)
            if not isinstance(lam, _LambdaClosure) or not mat:
                raise ExcelError("#VALUE!")
            if fn == "BYROW":
                return [[self._invoke_lambda(lam, [[row]], sheet)] for row in mat]
            n_cols = len(mat[0])
            return [[
                self._invoke_lambda(lam, [[[mat[r][c]] for r in range(len(mat))]], sheet)
                for c in range(n_cols)
            ]]

        if fn == "MAKEARRAY":
            rows_n = int(_to_number(self._eval_scalar(args[0], sheet)))
            cols_n = int(_to_number(self._eval_scalar(args[1], sheet)))
            lam = self._eval_node(args[2], sheet)
            if rows_n < 1 or cols_n < 1 or not isinstance(lam, _LambdaClosure):
                raise ExcelError("#VALUE!")
            return [
                [self._invoke_lambda(lam, [r_i + 1, c_i + 1], sheet) for c_i in range(min(cols_n, 100))]
                for r_i in range(min(rows_n, 500))
            ]

        if fn == "SORTBY":
            if len(args) < 2:
                raise ExcelError("#VALUE!")
            mat = self._eval_range_arg(args[0], sheet)
            if not mat:
                return mat
            keys_spec: List[Tuple[List[Any], int]] = []
            idx_a = 1
            while idx_a < len(args):
                by_vals = _flatten(self._eval_node(args[idx_a], sheet))
                order = 1
                if idx_a + 1 < len(args) and not _is_empty_lit(args[idx_a + 1]):
                    order = int(_to_number(self._eval_scalar(args[idx_a + 1], sheet)))
                if len(by_vals) != len(mat):
                    raise ExcelError("#VALUE!")
                keys_spec.append((by_vals, order))
                idx_a += 2
            indices = list(range(len(mat)))
            for by_vals, order in reversed(keys_spec):
                def _sb_key(row_i: int, arr=by_vals):
                    v = arr[row_i]
                    if v is None or v == "":
                        return (2, 0.0, "")
                    if isinstance(v, (int, float)) and not isinstance(v, bool):
                        return (0, float(v), "")
                    return (1, 0.0, _to_text(v).lower())
                indices.sort(key=_sb_key, reverse=(order < 0))
            return [mat[i] for i in indices]

        if fn == "TRANSPOSE":
            mat = self._eval_range_arg(args[0], sheet)
            if not mat:
                return [[""]]
            cols_n = max(len(r) for r in mat)
            return [[(mat[r][c] if c < len(mat[r]) else "") for r in range(len(mat))] for c in range(cols_n)]

        if fn == "EXPAND":
            mat = self._eval_range_arg(args[0], sheet)
            cur_r = len(mat)
            cur_c = max((len(r) for r in mat), default=0)
            target_r = int(_to_number(self._eval_scalar(args[1], sheet))) if len(args) > 1 and not _is_empty_lit(args[1]) else cur_r
            target_c = int(_to_number(self._eval_scalar(args[2], sheet))) if len(args) > 2 and not _is_empty_lit(args[2]) else cur_c
            pad = self._eval_scalar(args[3], sheet) if len(args) > 3 and not _is_empty_lit(args[3]) else "#N/A"
            if target_r < cur_r or target_c < cur_c:
                raise ExcelError("#VALUE!")
            return [
                [(mat[r][c] if r < cur_r and c < len(mat[r]) else pad) for c in range(min(target_c, 100))]
                for r in range(min(target_r, 500))
            ]

        if fn == "RANDBETWEEN":
            lo = int(math.ceil(_to_number(self._eval_scalar(args[0], sheet))))
            hi = int(math.floor(_to_number(self._eval_scalar(args[1], sheet))))
            if lo > hi:
                raise ExcelError("#NUM!")
            return random.randint(lo, hi)

        if fn == "RANDARRAY":
            rows_n = int(_to_number(self._eval_scalar(args[0], sheet))) if len(args) > 0 and not _is_empty_lit(args[0]) else 1
            cols_n = int(_to_number(self._eval_scalar(args[1], sheet))) if len(args) > 1 and not _is_empty_lit(args[1]) else 1
            mn = _to_number(self._eval_scalar(args[2], sheet)) if len(args) > 2 and not _is_empty_lit(args[2]) else 0.0
            mx = _to_number(self._eval_scalar(args[3], sheet)) if len(args) > 3 and not _is_empty_lit(args[3]) else 1.0
            whole = _to_bool(self._eval_scalar(args[4], sheet)) if len(args) > 4 and not _is_empty_lit(args[4]) else False
            if rows_n < 1 or cols_n < 1 or mn > mx:
                raise ExcelError("#VALUE!")
            if whole and (not float(mn).is_integer() or not float(mx).is_integer()):
                raise ExcelError("#VALUE!")
            out_r = []
            for _r in range(min(rows_n, 500)):
                row_v = []
                for _c in range(min(cols_n, 100)):
                    row_v.append(random.randint(int(mn), int(mx)) if whole else round(random.uniform(mn, mx), 6))
                out_r.append(row_v)
            return out_r

        if fn in ("GROUPBY", "PIVOTBY"):
            def _agg_values(vals: List[Any], agg_spec: Any) -> Any:
                if isinstance(agg_spec, _LambdaClosure):
                    return self._invoke_lambda(agg_spec, [[[v] for v in vals]], sheet)
                agg_name = _to_text(agg_spec).strip().upper()
                if agg_name == "COUNTA":
                    return sum(1 for v in vals if v is not None and v != "")
                if agg_name == "COUNT":
                    return sum(1 for v in vals if isinstance(v, (int, float)) and not isinstance(v, bool))
                nums = [float(v) for v in vals if isinstance(v, (int, float)) and not isinstance(v, bool)]
                if agg_name == "SUM":
                    return sum(nums)
                if agg_name in ("AVERAGE", "AVG"):
                    return (sum(nums) / len(nums)) if nums else "#DIV/0!"
                if agg_name == "MIN":
                    return min(nums) if nums else 0
                if agg_name == "MAX":
                    return max(nums) if nums else 0
                if agg_name in ("MEDIAN",):
                    return statistics.median(nums) if nums else 0
                if agg_name == "STDEV":
                    return statistics.stdev(nums) if len(nums) >= 2 else 0
                return sum(nums)

            if fn == "GROUPBY":
                row_mat = self._eval_range_arg(args[0], sheet)
                val_mat = self._eval_range_arg(args[1], sheet)
                agg_node = args[2]
                agg_spec = self._eval_scalar(agg_node, sheet) if not isinstance(agg_node, RefNode) else agg_node.ref
                if isinstance(agg_node, FuncCallNode) and agg_node.name.upper() == "LAMBDA":
                    agg_spec = self._eval_node(agg_node, sheet)
                field_headers = int(_to_number(self._eval_scalar(args[3], sheet))) if len(args) > 3 and not _is_empty_lit(args[3]) else 0
                total_depth = int(_to_number(self._eval_scalar(args[4], sheet))) if len(args) > 4 and not _is_empty_lit(args[4]) else 1
                start_i = 1 if field_headers in (1, 2, 3) and len(row_mat) > 1 else 0
                groups: Dict[Tuple[Any, ...], List[List[Any]]] = {}
                for i in range(start_i, min(len(row_mat), len(val_mat))):
                    k = tuple(row_mat[i])
                    groups.setdefault(k, []).append(val_mat[i])
                n_val_cols = max((len(r) for r in val_mat), default=1)
                out_g: List[List[Any]] = []
                if field_headers in (2, 3) and row_mat and val_mat:
                    out_g.append(list(row_mat[0]) + list(val_mat[0]))
                for k, vrows in groups.items():
                    agg_cols = [_agg_values([vr[ci] for vr in vrows if ci < len(vr)], agg_spec) for ci in range(n_val_cols)]
                    out_g.append(list(k) + agg_cols)
                if total_depth != 0:
                    all_vrows = [val_mat[i] for i in range(start_i, min(len(row_mat), len(val_mat)))]
                    tot_cols = [_agg_values([vr[ci] for vr in all_vrows if ci < len(vr)], agg_spec) for ci in range(n_val_cols)]
                    out_g.append(["Total"] + [""] * max(0, len(row_mat[0]) - 1) + tot_cols)
                return out_g if out_g else [[""]]

            # PIVOTBY(row_fields, col_fields, values, function)
            row_mat = self._eval_range_arg(args[0], sheet)
            col_mat = self._eval_range_arg(args[1], sheet)
            val_mat = self._eval_range_arg(args[2], sheet)
            agg_node = args[3]
            agg_spec = self._eval_scalar(agg_node, sheet) if not isinstance(agg_node, RefNode) else agg_node.ref
            if isinstance(agg_node, FuncCallNode) and agg_node.name.upper() == "LAMBDA":
                agg_spec = self._eval_node(agg_node, sheet)
            field_headers = int(_to_number(self._eval_scalar(args[4], sheet))) if len(args) > 4 and not _is_empty_lit(args[4]) else 0
            start_i = 1 if field_headers in (1, 2, 3) and len(row_mat) > 1 else 0
            n_rows = min(len(row_mat), len(col_mat), len(val_mat))
            r_keys: List[Tuple[Any, ...]] = []
            c_keys: List[str] = []
            cells_b: Dict[Tuple[Tuple[Any, ...], str], List[Any]] = {}
            for i in range(start_i, n_rows):
                rk = tuple(row_mat[i])
                ck = " | ".join(_to_text(x) for x in col_mat[i])
                if rk not in r_keys:
                    r_keys.append(rk)
                if ck not in c_keys:
                    c_keys.append(ck)
                cells_b.setdefault((rk, ck), []).append(val_mat[i][0] if val_mat[i] else None)
            r_width = len(row_mat[0]) if row_mat else 1
            hdr_prefix = list(row_mat[0]) if (field_headers in (2, 3) and row_mat) else [f"Row{j+1}" for j in range(r_width)]
            out_p: List[List[Any]] = [hdr_prefix + c_keys + ["Total"]]
            for rk in r_keys:
                row_vals = [
                    (_agg_values(cells_b[(rk, ck)], agg_spec) if (rk, ck) in cells_b else 0)
                    for ck in c_keys
                ]
                all_rk_vals = [v for ck in c_keys for v in cells_b.get((rk, ck), [])]
                out_p.append(list(rk) + row_vals + [_agg_values(all_rk_vals, agg_spec)])
            tot_row = ["Total"] + [""] * max(0, r_width - 1)
            for ck in c_keys:
                all_ck_vals = [v for rk in r_keys for v in cells_b.get((rk, ck), [])]
                tot_row.append(_agg_values(all_ck_vals, agg_spec))
            grand_vals = [v for vals in cells_b.values() for v in vals]
            tot_row.append(_agg_values(grand_vals, agg_spec))
            out_p.append(tot_row)
            return out_p

        # ---- Dynamic Array Functions (Excel 2024) ----
        if fn == "UNIQUE":
            matrix = self._eval_range_arg(args[0], sheet)
            by_col = _to_bool(self._eval_scalar(args[1], sheet)) if len(args) > 1 and not _is_empty_lit(args[1]) else False
            exactly_once = _to_bool(self._eval_scalar(args[2], sheet)) if len(args) > 2 else False
            if not by_col:
                counts: Dict[Tuple[Any, ...], int] = {}
                order: List[Tuple[Tuple[Any, ...], List[Any]]] = []
                for row in matrix:
                    if all(c is None or c == "" for c in row):
                        continue
                    key = tuple(str(c).lower() if isinstance(c, str) else c for c in row)
                    counts[key] = counts.get(key, 0) + 1
                    if counts[key] == 1:
                        order.append((key, list(row)))
                res = [row for key, row in order if (not exactly_once or counts[key] == 1)]
                return res if res else [[""]]
            cols = list(zip(*matrix))
            col_counts: Dict[Tuple[Any, ...], int] = {}
            col_order: List[Tuple[Tuple[Any, ...], Tuple[Any, ...]]] = []
            for col_t in cols:
                if all(c is None or c == "" for c in col_t):
                    continue
                key = tuple(str(c).lower() if isinstance(c, str) else c for c in col_t)
                col_counts[key] = col_counts.get(key, 0) + 1
                if col_counts[key] == 1:
                    col_order.append((key, col_t))
            kept_cols = [col_t for key, col_t in col_order if (not exactly_once or col_counts[key] == 1)]
            return [list(r) for r in zip(*kept_cols)] if kept_cols else [[""]]

        if fn == "SORT":
            matrix = self._eval_range_arg(args[0], sheet)
            sort_idx = int(_to_number(self._eval_scalar(args[1], sheet))) if len(args) > 1 and not _is_empty_lit(args[1]) else 1
            sort_order = int(_to_number(self._eval_scalar(args[2], sheet))) if len(args) > 2 and not _is_empty_lit(args[2]) else 1
            if not matrix or sort_idx < 1 or sort_idx > len(matrix[0]):
                raise ExcelError("#VALUE!")
            def s_key(row):
                v = row[sort_idx - 1]
                if v is None or v == "":
                    return (2, 0, "")
                if isinstance(v, (int, float)) and not isinstance(v, bool):
                    return (0, float(v), "")
                return (1, 0, _to_text(v).lower())
            return sorted(matrix, key=s_key, reverse=(sort_order < 0))

        if fn == "FILTER":
            if len(args) < 2:
                raise ExcelError("#VALUE!")
            matrix = self._eval_range_arg(args[0], sheet)
            mask = _flatten(self._eval_node(args[1], sheet))
            for mv in mask:
                if _is_error(mv):
                    raise ExcelError(str(mv).upper())
            if len(matrix) == 1 and matrix[0] and len(mask) == len(matrix[0]) and len(matrix[0]) > 1:
                row_vals = [matrix[0][idx] for idx in range(len(matrix[0])) if _to_bool(mask[idx])]
                filtered = [row_vals] if row_vals else []
            else:
                filtered = [row for idx, row in enumerate(matrix) if idx < len(mask) and _to_bool(mask[idx])]
            if not filtered:
                if len(args) >= 3:
                    return self._eval_node(args[2], sheet)
                raise ExcelError("#CALC!")
            return filtered

        if fn == "SEQUENCE":
            rows = int(_to_number(self._eval_scalar(args[0], sheet)))
            cols = int(_to_number(self._eval_scalar(args[1], sheet))) if len(args) > 1 and not _is_empty_lit(args[1]) else 1
            start = _to_number(self._eval_scalar(args[2], sheet)) if len(args) > 2 and not _is_empty_lit(args[2]) else 1
            step = _to_number(self._eval_scalar(args[3], sheet)) if len(args) > 3 and not _is_empty_lit(args[3]) else 1
            if rows < 1 or cols < 1:
                raise ExcelError("#VALUE!")
            out = []
            cur = start
            for _r in range(min(rows, 2000)):
                row = []
                for _c in range(min(cols, 100)):
                    row.append(cur)
                    cur += step
                out.append(row)
            return out

        if fn in ("TAKE", "DROP"):
            matrix = self._eval_range_arg(args[0], sheet)
            r_cnt = int(_to_number(self._eval_scalar(args[1], sheet))) if len(args) > 1 and not _is_empty_lit(args[1]) else None
            c_cnt = int(_to_number(self._eval_scalar(args[2], sheet))) if len(args) > 2 and not _is_empty_lit(args[2]) else None
            res = matrix
            if r_cnt is not None:
                if fn == "TAKE":
                    res = res[:r_cnt] if r_cnt >= 0 else res[max(0, len(res) + r_cnt):]
                else:
                    res = res[r_cnt:] if r_cnt >= 0 else res[: max(0, len(res) + r_cnt)]
            if c_cnt is not None:
                if fn == "TAKE":
                    res = [r[:c_cnt] if c_cnt >= 0 else r[max(0, len(r) + c_cnt):] for r in res]
                else:
                    res = [r[c_cnt:] if c_cnt >= 0 else r[: max(0, len(r) + c_cnt)] for r in res]
            res = [r for r in res if r]
            return res if res else [[""]]

        if fn in ("CHOOSECOLS", "CHOOSEROWS"):
            matrix = self._eval_range_arg(args[0], sheet)
            idxs = [int(_to_number(self._eval_scalar(a, sheet))) for a in args[1:]]
            if fn == "CHOOSECOLS":
                res = []
                for row in matrix:
                    new_r = []
                    for i in idxs:
                        pos = i - 1 if i > 0 else len(row) + i
                        if pos < 0 or pos >= len(row):
                            raise ExcelError("#VALUE!")
                        new_r.append(row[pos])
                    res.append(new_r)
                return res
            res = []
            for i in idxs:
                pos = i - 1 if i > 0 else len(matrix) + i
                if pos < 0 or pos >= len(matrix):
                    raise ExcelError("#VALUE!")
                res.append(list(matrix[pos]))
            return res

        if fn == "VSTACK":
            out: List[List[Any]] = []
            mats = [self._eval_range_arg(a, sheet) for a in args]
            max_c = max((len(m[0]) for m in mats if m), default=1)
            for m in mats:
                for row in m:
                    out.append(list(row) + ["#N/A"] * (max_c - len(row)))
            return out

        if fn == "HSTACK":
            mats = [self._eval_range_arg(a, sheet) for a in args]
            max_r = max((len(m) for m in mats), default=1)
            out = []
            for r in range(max_r):
                row: List[Any] = []
                for m in mats:
                    w = len(m[0]) if m else 1
                    row.extend(m[r] if r < len(m) else ["#N/A"] * w)
                out.append(row)
            return out

        if fn in ("TOCOL", "TOROW"):
            mat = self._eval_range_arg(args[0], sheet)
            ignore = int(_to_number(self._eval_scalar(args[1], sheet))) if len(args) > 1 and not _is_empty_lit(args[1]) else 0
            scan_col = _to_bool(self._eval_scalar(args[2], sheet)) if len(args) > 2 and not _is_empty_lit(args[2]) else False
            if scan_col and mat:
                raw_items = [mat[r][c] for c in range(len(mat[0])) for r in range(len(mat))]
            else:
                raw_items = [v for row in mat for v in row]
            items = []
            for x in raw_items:
                is_b = (x is None or x == "")
                is_e = _is_error(x)
                if ignore == 1 and is_b:
                    continue
                if ignore == 2 and is_e:
                    continue
                if ignore == 3 and (is_b or is_e):
                    continue
                items.append(0 if is_b and ignore == 0 else x)
            if not items:
                raise ExcelError("#CALC!")
            return [[x] for x in items] if fn == "TOCOL" else [items]

        if fn in ("WRAPROWS", "WRAPCOLS"):
            items = _flatten(self._eval_node(args[0], sheet))
            if not items:
                raise ExcelError("#CALC!")
            cnt = int(_to_number(self._eval_scalar(args[1], sheet)))
            if cnt < 1:
                raise ExcelError("#VALUE!")
            pad = self._eval_scalar(args[2], sheet) if len(args) > 2 and not _is_empty_lit(args[2]) else "#N/A"
            if fn == "WRAPROWS":
                rows_out: List[List[Any]] = []
                for i in range(0, len(items), cnt):
                    chunk = items[i:i + cnt]
                    if len(chunk) < cnt:
                        chunk = chunk + [pad] * (cnt - len(chunk))
                    rows_out.append(chunk)
                return rows_out
            n_cols = (len(items) + cnt - 1) // cnt
            cols_out = [[pad] * n_cols for _ in range(cnt)]
            for idx, v in enumerate(items):
                c_i = idx // cnt
                r_i = idx % cnt
                cols_out[r_i][c_i] = v
            return cols_out

        # ---- Information Functions ----
        if fn == "ISBLANK":
            v = self._eval_scalar(args[0], sheet)
            return v is None or v == ""
        if fn == "ISNUMBER":
            v = self._eval_scalar(args[0], sheet)
            return isinstance(v, (int, float)) and not isinstance(v, bool)
        if fn == "ISTEXT":
            v = self._eval_scalar(args[0], sheet)
            return isinstance(v, str) and not _is_error(v)
        if fn == "ISLOGICAL":
            return isinstance(self._eval_scalar(args[0], sheet), bool)
        if fn == "ISERROR":
            try:
                v = self._eval_node(args[0], sheet)
                if _is_matrix(v):
                    return [[_is_error(c) for c in row] for row in v]
                return _is_error(v)
            except ExcelError:
                return True
        if fn == "ISNA":
            try:
                v = self._eval_node(args[0], sheet)
                if _is_matrix(v):
                    return [[isinstance(c, str) and c.upper() == "#N/A" for c in row] for row in v]
                return isinstance(v, str) and v.upper() == "#N/A"
            except ExcelError as e:
                return e.code == "#N/A"
        if fn == "ISFORMULA":
            if self.is_formula_cb and isinstance(args[0], RefNode):
                sh_t = args[0].sheet or sheet
                if args[0].is_range or ":" in args[0].ref:
                    mat_b = _parse_range_bounds(args[0].ref, self.get_sheet_dims(sh_t) if self.get_sheet_dims else None)
                    if mat_b:
                        r1, r2, c1, c2 = mat_b
                        return [[self.is_formula_cb(sh_t, f"{idx_to_col(c)}{r}") for c in range(c1, c2 + 1)] for r in range(r1, r2 + 1)]
                return self.is_formula_cb(sh_t, args[0].ref.replace("$", "").upper())
            return False

        # ---- Logic & Error Handling ----
        if fn == "TRUE":
            return True
        if fn == "FALSE":
            return False
        if fn == "IF":
            if len(args) < 2:
                raise ExcelError("#VALUE!")
            cond = _to_bool(self._eval_scalar(args[0], sheet))
            if cond:
                return self._eval_node(args[1], sheet)
            return self._eval_node(args[2], sheet) if len(args) >= 3 else False
        if fn == "IFS":
            for i in range(0, len(args) - 1, 2):
                if _to_bool(self._eval_scalar(args[i], sheet)):
                    return self._eval_node(args[i + 1], sheet)
            raise ExcelError("#N/A")
        if fn == "AND":
            had_bool = False
            for a in args:
                is_ref = isinstance(a, RefNode)
                for v in self._eval_arg_items(a, sheet):
                    if _is_error(v):
                        raise ExcelError(str(v).upper())
                    if v is None or v == "":
                        continue
                    if is_ref and isinstance(v, str):
                        continue
                    had_bool = True
                    if not _to_bool(v):
                        return False
            if not had_bool:
                raise ExcelError("#VALUE!")
            return True
        if fn == "OR":
            had_bool = False
            for a in args:
                is_ref = isinstance(a, RefNode)
                for v in self._eval_arg_items(a, sheet):
                    if _is_error(v):
                        raise ExcelError(str(v).upper())
                    if v is None or v == "":
                        continue
                    if is_ref and isinstance(v, str):
                        continue
                    had_bool = True
                    if _to_bool(v):
                        return True
            if not had_bool:
                raise ExcelError("#VALUE!")
            return False
        if fn == "NOT":
            return not _to_bool(self._eval_scalar(args[0], sheet))
        if fn == "XOR":
            trues = 0
            had_bool = False
            for a in args:
                is_ref = isinstance(a, RefNode)
                for v in self._eval_arg_items(a, sheet):
                    if _is_error(v):
                        raise ExcelError(str(v).upper())
                    if v is None or v == "":
                        continue
                    if is_ref and isinstance(v, str):
                        continue
                    had_bool = True
                    if _to_bool(v):
                        trues += 1
            if not had_bool:
                raise ExcelError("#VALUE!")
            return (trues % 2) == 1
        if fn == "IFERROR":
            if len(args) < 2:
                raise ExcelError("#VALUE!")
            try:
                val = self._eval_node(args[0], sheet)
                if _is_matrix(val):
                    has_err = any(_is_error(c) for row in val for c in row)
                    if not has_err:
                        return val
                    fb = self._eval_node(args[1], sheet)
                    return _broadcast_apply(val, fb, lambda v, f: f if _is_error(v) else v)
                if _is_error(val):
                    return self._eval_node(args[1], sheet)
                return val
            except ExcelError:
                return self._eval_node(args[1], sheet)
        if fn == "IFNA":
            if len(args) < 2:
                raise ExcelError("#VALUE!")
            try:
                val = self._eval_node(args[0], sheet)
                if _is_matrix(val):
                    has_na = any(isinstance(c, str) and c.upper() == "#N/A" for row in val for c in row)
                    if not has_na:
                        return val
                    fb = self._eval_node(args[1], sheet)
                    return _broadcast_apply(val, fb, lambda v, f: f if (isinstance(v, str) and v.upper() == "#N/A") else v)
                if isinstance(val, str) and val.upper() == "#N/A":
                    return self._eval_node(args[1], sheet)
                return val
            except ExcelError as e:
                if e.code == "#N/A":
                    return self._eval_node(args[1], sheet)
                raise
        if fn == "SWITCH":
            if len(args) < 3:
                raise ExcelError("#VALUE!")
            expr = self._eval_scalar(args[0], sheet)
            i = 1
            while i + 1 < len(args):
                cand = self._eval_scalar(args[i], sheet)
                if _excel_compare(expr, cand) == 0:
                    return self._eval_node(args[i + 1], sheet)
                i += 2
            if i < len(args):
                return self._eval_node(args[i], sheet)
            raise ExcelError("#N/A")

        # ---- Math & Statistics (Classic + Excel 2024) ----
        if fn == "SUM":
            total = 0.0
            for a in args:
                for v in self._eval_arg_items(a, sheet):
                    if _is_error(v):
                        raise ExcelError(str(v).upper())
                    if isinstance(v, (int, float)) and not isinstance(v, bool):
                        total += float(v)
            return total
        if fn == "SUMSQ":
            nums = _extract_nums(self._eval_arg_items, args, sheet)
            return sum(v ** 2 for v in nums)
        if fn in ("SUBTOTAL", "AGGREGATE"):
            f_num = int(_to_number(self._eval_scalar(args[0], sheet)))
            if fn == "SUBTOTAL":
                if f_num in range(101, 112):
                    code = f_num - 100
                elif f_num in range(1, 12):
                    code = f_num
                else:
                    raise ExcelError("#VALUE!")
                ignore_hidden, ignore_errors = True, False
                raw_vals: List[Any] = []
                for a in args[1:]:
                    raw_vals.extend(self._eval_visible_items(a, sheet, ignore_hidden=ignore_hidden))
                k_val = None
            else:
                code = f_num
                opt = int(_to_number(self._eval_scalar(args[1], sheet))) if len(args) > 1 else 0
                ignore_hidden = opt in (0, 1, 2, 3, 5, 7)
                ignore_errors = opt in (2, 3, 6, 7)
                raw_vals = self._eval_visible_items(args[2], sheet, ignore_hidden=ignore_hidden) if len(args) > 2 else []
                k_val = _to_number(self._eval_scalar(args[3], sheet)) if len(args) > 3 and not _is_empty_lit(args[3]) else None

            clean_vals: List[Any] = []
            for v in raw_vals:
                if _is_error(v):
                    if ignore_errors:
                        continue
                    raise ExcelError(str(v).upper())
                clean_vals.append(v)
            nums = [float(v) for v in clean_vals if isinstance(v, (int, float)) and not isinstance(v, bool)]
            if code == 1:
                if not nums:
                    raise ExcelError("#DIV/0!")
                return sum(nums) / len(nums)
            if code == 2:
                return len(nums)
            if code == 3:
                return sum(1 for v in clean_vals if v is not None and v != "")
            if code == 4:
                return max(nums) if nums else 0
            if code == 5:
                return min(nums) if nums else 0
            if code == 6:
                return math.prod(nums) if nums else 0
            if code == 7:
                if len(nums) < 2:
                    raise ExcelError("#DIV/0!")
                return statistics.stdev(nums)
            if code == 8:
                if not nums:
                    raise ExcelError("#DIV/0!")
                return statistics.pstdev(nums)
            if code == 9:
                return sum(nums)
            if code == 10:
                if len(nums) < 2:
                    raise ExcelError("#DIV/0!")
                return statistics.variance(nums)
            if code == 11:
                if not nums:
                    raise ExcelError("#DIV/0!")
                return statistics.pvariance(nums)
            if code == 12:
                if not nums:
                    raise ExcelError("#NUM!")
                return statistics.median(nums)
            if code == 14:
                if not nums or k_val is None or int(k_val) < 1 or int(k_val) > len(nums):
                    raise ExcelError("#NUM!")
                return sorted(nums, reverse=True)[int(k_val) - 1]
            if code == 15:
                if not nums or k_val is None or int(k_val) < 1 or int(k_val) > len(nums):
                    raise ExcelError("#NUM!")
                return sorted(nums)[int(k_val) - 1]
            raise ExcelError("#VALUE!")

        if fn == "PRODUCT":
            nums = _extract_nums(self._eval_arg_items, args, sheet)
            return math.prod(nums) if nums else 0

        if fn == "PERCENTOF":
            sub = sum(_extract_nums(self._eval_arg_items, [args[0]], sheet))
            tot = sum(_extract_nums(self._eval_arg_items, [args[1]], sheet))
            if tot == 0:
                raise ExcelError("#DIV/0!")
            return sub / tot
        if fn == "AVERAGE":
            nums = _extract_nums(self._eval_arg_items, args, sheet)
            if not nums:
                raise ExcelError("#DIV/0!")
            return sum(nums) / len(nums)
        if fn in ("STDEV", "STDEV.S"):
            nums = _extract_nums(self._eval_arg_items, args, sheet)
            if len(nums) < 2:
                raise ExcelError("#DIV/0!")
            return statistics.stdev(nums)
        if fn == "STDEV.P":
            nums = _extract_nums(self._eval_arg_items, args, sheet)
            if not nums:
                raise ExcelError("#DIV/0!")
            return statistics.pstdev(nums)
        if fn in ("VAR", "VAR.S"):
            nums = _extract_nums(self._eval_arg_items, args, sheet)
            if len(nums) < 2:
                raise ExcelError("#DIV/0!")
            return statistics.variance(nums)
        if fn == "VAR.P":
            nums = _extract_nums(self._eval_arg_items, args, sheet)
            if not nums:
                raise ExcelError("#DIV/0!")
            return statistics.pvariance(nums)
        if fn in ("CORREL", "SLOPE", "INTERCEPT", "RSQ"):
            a1, a2 = _extract_paired_nums(self._eval_arg_items, args[0], args[1], sheet)
            if fn == "CORREL":
                return statistics.correlation(a1, a2)
            slope, intercept = statistics.linear_regression(a2, a1)
            if fn == "SLOPE":
                return slope
            if fn == "INTERCEPT":
                return intercept
            r = statistics.correlation(a2, a1)
            return r * r
        if fn in ("FORECAST", "FORECAST.LINEAR"):
            x_target = _to_number(self._eval_scalar(args[0], sheet))
            ys_p, xs_p = _extract_paired_nums(self._eval_arg_items, args[1], args[2], sheet)
            slope, intercept = statistics.linear_regression(xs_p, ys_p)
            return intercept + slope * x_target
        if fn == "LARGE":
            nums = sorted(_extract_nums(self._eval_arg_items, [args[0]], sheet), reverse=True)
            k = int(_to_number(self._eval_scalar(args[1], sheet)))
            if k < 1 or k > len(nums):
                raise ExcelError("#NUM!")
            return nums[k - 1]
        if fn == "SMALL":
            nums = sorted(_extract_nums(self._eval_arg_items, [args[0]], sheet))
            k = int(_to_number(self._eval_scalar(args[1], sheet)))
            if k < 1 or k > len(nums):
                raise ExcelError("#NUM!")
            return nums[k - 1]
        if fn in ("RANK", "RANK.EQ"):
            val = _to_number(self._eval_scalar(args[0], sheet))
            nums = _extract_nums(self._eval_arg_items, [args[1]], sheet)
            order = int(_to_number(self._eval_scalar(args[2], sheet))) if len(args) > 2 else 0
            s_nums = sorted(nums, reverse=(order == 0))
            if val not in s_nums:
                raise ExcelError("#N/A")
            return s_nums.index(val) + 1
        if fn in ("PERCENTILE", "PERCENTILE.INC"):
            nums = sorted(_extract_nums(self._eval_arg_items, [args[0]], sheet))
            k = _to_number(self._eval_scalar(args[1], sheet))
            if not nums or k < 0 or k > 1:
                raise ExcelError("#NUM!")
            idx = k * (len(nums) - 1)
            lo = int(math.floor(idx))
            hi = int(math.ceil(idx))
            return nums[lo] + (nums[hi] - nums[lo]) * (idx - lo)
        if fn == "COUNT":
            return sum(1 for a in args for v in self._eval_arg_items(a, sheet) if isinstance(v, (int, float)) and not isinstance(v, bool))
        if fn == "COUNTA":
            return sum(1 for a in args for v in self._eval_arg_items(a, sheet) if v is not None and v != "")
        if fn == "COUNTBLANK":
            return sum(1 for a in args for v in self._eval_arg_items(a, sheet) if v is None or v == "")
        if fn in ("MIN", "MAX", "MEDIAN"):
            nums = _extract_nums(self._eval_arg_items, args, sheet)
            if not nums:
                return 0
            return min(nums) if fn == "MIN" else (max(nums) if fn == "MAX" else statistics.median(nums))
        if fn == "ROUND":
            val = _to_number(self._eval_scalar(args[0], sheet))
            digits = int(_to_number(self._eval_scalar(args[1], sheet))) if len(args) > 1 else 0
            factor = 10 ** digits
            return (math.floor(val * factor + 0.5 + 1e-12) if val >= 0 else math.ceil(val * factor - 0.5 - 1e-12)) / factor
        if fn == "ROUNDUP":
            val = _to_number(self._eval_scalar(args[0], sheet))
            digits = int(_to_number(self._eval_scalar(args[1], sheet))) if len(args) > 1 else 0
            factor = 10 ** digits
            return (math.ceil(val * factor - 1e-12) if val >= 0 else math.floor(val * factor + 1e-12)) / factor
        if fn == "ROUNDDOWN":
            val = _to_number(self._eval_scalar(args[0], sheet))
            digits = int(_to_number(self._eval_scalar(args[1], sheet))) if len(args) > 1 else 0
            factor = 10 ** digits
            return math.trunc(val * factor) / factor
        if fn in ("CEILING", "CEILING.MATH"):
            val = _to_number(self._eval_scalar(args[0], sheet))
            sig = _to_number(self._eval_scalar(args[1], sheet)) if len(args) > 1 else 1.0
            if sig == 0:
                return 0
            if fn == "CEILING" and val > 0 and sig < 0:
                raise ExcelError("#NUM!")
            return math.ceil(val / sig) * sig
        if fn in ("FLOOR", "FLOOR.MATH"):
            val = _to_number(self._eval_scalar(args[0], sheet))
            sig = _to_number(self._eval_scalar(args[1], sheet)) if len(args) > 1 else 1.0
            if sig == 0:
                raise ExcelError("#DIV/0!")
            if fn == "FLOOR" and val > 0 and sig < 0:
                raise ExcelError("#NUM!")
            return math.floor(val / sig) * sig
        if fn == "MROUND":
            val = _to_number(self._eval_scalar(args[0], sheet))
            mult = _to_number(self._eval_scalar(args[1], sheet))
            if mult == 0:
                return 0
            if (val > 0 and mult < 0) or (val < 0 and mult > 0):
                raise ExcelError("#NUM!")
            q = val / mult
            return (math.floor(q + 0.5 + 1e-12) if q >= 0 else math.ceil(q - 0.5 - 1e-12)) * mult
        if fn == "INT":
            return math.floor(_to_number(self._eval_scalar(args[0], sheet)))
        if fn == "ABS":
            return abs(_to_number(self._eval_scalar(args[0], sheet)))
        if fn == "MOD":
            n = _to_number(self._eval_scalar(args[0], sheet))
            d = _to_number(self._eval_scalar(args[1], sheet))
            if d == 0:
                raise ExcelError("#DIV/0!")
            return n % d
        if fn == "POWER":
            return _to_number(self._eval_scalar(args[0], sheet)) ** _to_number(self._eval_scalar(args[1], sheet))
        if fn == "SQRT":
            n = _to_number(self._eval_scalar(args[0], sheet))
            if n < 0:
                raise ExcelError("#NUM!")
            return math.sqrt(n)
        if fn == "SUMPRODUCT":
            arrays = [self._eval_arg_items(a, sheet) for a in args]
            if not arrays:
                return 0
            length = len(arrays[0])
            if any(len(arr) != length for arr in arrays):
                raise ExcelError("#VALUE!")
            total = 0.0
            for i in range(length):
                prod = 1.0
                for arr in arrays:
                    v = arr[i]
                    if _is_error(v):
                        raise ExcelError(str(v).upper())
                    if isinstance(v, bool):
                        prod *= 1.0 if v else 0.0
                    elif isinstance(v, (int, float)):
                        prod *= float(v)
                    else:
                        prod *= 0.0
                total += prod
            return total

        # ---- Conditional Aggregations ----
        if fn == "SUMIF":
            crit_range = self._eval_arg_items(args[0], sheet)
            criteria = self._eval_scalar(args[1], sheet)
            sum_range = self._eval_arg_items(args[2], sheet) if len(args) >= 3 else crit_range
            return sum(
                float(sum_range[idx])
                for idx, cv in enumerate(crit_range)
                if _match_criteria(cv, criteria) and idx < len(sum_range)
                and isinstance(sum_range[idx], (int, float)) and not isinstance(sum_range[idx], bool)
            )
        if fn == "SUMIFS":
            sum_range = self._eval_arg_items(args[0], sheet)
            pairs = [(self._eval_arg_items(args[i], sheet), self._eval_scalar(args[i + 1], sheet)) for i in range(1, len(args) - 1, 2)]
            return sum(
                float(sv)
                for idx, sv in enumerate(sum_range)
                if isinstance(sv, (int, float)) and not isinstance(sv, bool)
                and all(_match_criteria(cr[idx] if idx < len(cr) else None, crit) for cr, crit in pairs)
            )
        if fn == "COUNTIF":
            crit_range = self._eval_arg_items(args[0], sheet)
            criteria = self._eval_scalar(args[1], sheet)
            return sum(1 for cv in crit_range if _match_criteria(cv, criteria))
        if fn == "COUNTIFS":
            pairs = [(self._eval_arg_items(args[i], sheet), self._eval_scalar(args[i + 1], sheet)) for i in range(0, len(args) - 1, 2)]
            if not pairs:
                return 0
            n = len(pairs[0][0])
            return sum(1 for idx in range(n) if all(_match_criteria(cr[idx] if idx < len(cr) else None, crit) for cr, crit in pairs))
        if fn == "AVERAGEIF":
            crit_range = self._eval_arg_items(args[0], sheet)
            criteria = self._eval_scalar(args[1], sheet)
            avg_range = self._eval_arg_items(args[2], sheet) if len(args) >= 3 else crit_range
            nums = [
                float(avg_range[idx])
                for idx, cv in enumerate(crit_range)
                if _match_criteria(cv, criteria) and idx < len(avg_range)
                and isinstance(avg_range[idx], (int, float)) and not isinstance(avg_range[idx], bool)
            ]
            if not nums:
                raise ExcelError("#DIV/0!")
            return sum(nums) / len(nums)
        if fn == "AVERAGEIFS":
            avg_range = self._eval_arg_items(args[0], sheet)
            pairs = [(self._eval_arg_items(args[i], sheet), self._eval_scalar(args[i + 1], sheet)) for i in range(1, len(args) - 1, 2)]
            nums = [
                float(sv)
                for idx, sv in enumerate(avg_range)
                if isinstance(sv, (int, float)) and not isinstance(sv, bool)
                and all(_match_criteria(cr[idx] if idx < len(cr) else None, crit) for cr, crit in pairs)
            ]
            if not nums:
                raise ExcelError("#DIV/0!")
            return sum(nums) / len(nums)
        if fn in ("MAXIFS", "MINIFS"):
            target_range = self._eval_arg_items(args[0], sheet)
            pairs = [(self._eval_arg_items(args[i], sheet), self._eval_scalar(args[i + 1], sheet)) for i in range(1, len(args) - 1, 2)]
            nums = [
                float(sv)
                for idx, sv in enumerate(target_range)
                if isinstance(sv, (int, float)) and not isinstance(sv, bool)
                and all(_match_criteria(cr[idx] if idx < len(cr) else None, crit) for cr, crit in pairs)
            ]
            if not nums:
                return 0
            return max(nums) if fn == "MAXIFS" else min(nums)

        # ---- Lookup ----
        if fn == "XLOOKUP":
            val = self._eval_scalar(args[0], sheet)
            lookup_arr = self._eval_arg_items(args[1], sheet)
            ret_mat = self._eval_range_arg(args[2], sheet)
            is_row_lookup = len(ret_mat) == 1 and len(ret_mat[0]) == len(lookup_arr) and len(lookup_arr) > 1
            match_mode = int(_to_number(self._eval_scalar(args[4], sheet))) if len(args) > 4 and not _is_empty_lit(args[4]) else 0
            search_mode = int(_to_number(self._eval_scalar(args[5], sheet))) if len(args) > 5 and not _is_empty_lit(args[5]) else 1
            indices = list(range(len(lookup_arr) - 1, -1, -1)) if search_mode < 0 else list(range(len(lookup_arr)))

            def _ret_at(i: int) -> Any:
                if is_row_lookup:
                    return ret_mat[0][i] if i < len(ret_mat[0]) else None
                if i < len(ret_mat):
                    return ret_mat[i][0] if len(ret_mat[i]) == 1 else [ret_mat[i]]
                return None

            matched_idx: Optional[int] = None
            for idx in indices:
                cand = lookup_arr[idx]
                try:
                    if match_mode == 2:
                        if _wildcard_match(_to_text(cand), _to_text(val)):
                            matched_idx = idx
                            break
                    elif _excel_compare(cand, val) == 0:
                        matched_idx = idx
                        break
                except ExcelError:
                    continue
            if matched_idx is None and match_mode in (-1, 1):
                best_idx: Optional[int] = None
                for idx in indices:
                    cand = lookup_arr[idx]
                    try:
                        cmp = _excel_compare(cand, val)
                        if match_mode == -1 and cmp < 0:
                            if best_idx is None or _excel_compare(cand, lookup_arr[best_idx]) > 0:
                                best_idx = idx
                        elif match_mode == 1 and cmp > 0:
                            if best_idx is None or _excel_compare(cand, lookup_arr[best_idx]) < 0:
                                best_idx = idx
                    except ExcelError:
                        continue
                matched_idx = best_idx
            if matched_idx is not None:
                return _ret_at(matched_idx)
            if len(args) >= 4 and not _is_empty_lit(args[3]):
                return self._eval_node(args[3], sheet)
            raise ExcelError("#N/A")
        if fn == "XMATCH":
            val = self._eval_scalar(args[0], sheet)
            arr = self._eval_arg_items(args[1], sheet)
            match_mode = int(_to_number(self._eval_scalar(args[2], sheet))) if len(args) > 2 and not _is_empty_lit(args[2]) else 0
            search_mode = int(_to_number(self._eval_scalar(args[3], sheet))) if len(args) > 3 and not _is_empty_lit(args[3]) else 1
            indices = list(range(len(arr) - 1, -1, -1)) if search_mode < 0 else list(range(len(arr)))
            for idx in indices:
                item = arr[idx]
                try:
                    if match_mode == 2 and _wildcard_match(_to_text(item), _to_text(val)):
                        return idx + 1
                    if _excel_compare(item, val) == 0:
                        return idx + 1
                except ExcelError:
                    continue
            if match_mode in (-1, 1):
                best_idx = None
                for idx in indices:
                    item = arr[idx]
                    try:
                        cmp = _excel_compare(item, val)
                        if match_mode == -1 and cmp < 0:
                            if best_idx is None or _excel_compare(item, arr[best_idx]) > 0:
                                best_idx = idx
                        elif match_mode == 1 and cmp > 0:
                            if best_idx is None or _excel_compare(item, arr[best_idx]) < 0:
                                best_idx = idx
                    except ExcelError:
                        continue
                if best_idx is not None:
                    return best_idx + 1
            raise ExcelError("#N/A")
        if fn == "VLOOKUP":
            val = self._eval_scalar(args[0], sheet)
            matrix = self._eval_range_arg(args[1], sheet)
            col_idx = int(_to_number(self._eval_scalar(args[2], sheet)))
            exact = True if len(args) < 4 else not _to_bool(self._eval_scalar(args[3], sheet))
            if col_idx < 1 or not matrix or col_idx > len(matrix[0]):
                raise ExcelError("#REF!")
            if exact:
                for row in matrix:
                    try:
                        if _excel_compare(row[0], val) == 0:
                            return row[col_idx - 1]
                    except ExcelError:
                        continue
                raise ExcelError("#N/A")
            found_any = False
            best = None
            for row in matrix:
                key = row[0]
                if key is None or type(key) is not type(val) and not (isinstance(key, (int, float)) and not isinstance(key, bool) and isinstance(val, (int, float)) and not isinstance(val, bool)):
                    continue
                try:
                    if _excel_compare(key, val) <= 0:
                        found_any = True
                        best = row[col_idx - 1]
                    else:
                        break
                except ExcelError:
                    continue
            if not found_any:
                raise ExcelError("#N/A")
            return best
        if fn == "HLOOKUP":
            val = self._eval_scalar(args[0], sheet)
            matrix = self._eval_range_arg(args[1], sheet)
            row_idx = int(_to_number(self._eval_scalar(args[2], sheet)))
            exact = True if len(args) < 4 else not _to_bool(self._eval_scalar(args[3], sheet))
            if row_idx < 1 or row_idx > len(matrix):
                raise ExcelError("#REF!")
            if exact:
                for c_idx, cell in enumerate(matrix[0]):
                    try:
                        if _excel_compare(cell, val) == 0:
                            return matrix[row_idx - 1][c_idx]
                    except ExcelError:
                        continue
                raise ExcelError("#N/A")
            found_any = False
            best = None
            for c_idx, cell in enumerate(matrix[0]):
                if cell is None or type(cell) is not type(val) and not (isinstance(cell, (int, float)) and not isinstance(cell, bool) and isinstance(val, (int, float)) and not isinstance(val, bool)):
                    continue
                try:
                    if _excel_compare(cell, val) <= 0:
                        found_any = True
                        best = matrix[row_idx - 1][c_idx]
                    else:
                        break
                except ExcelError:
                    continue
            if not found_any:
                raise ExcelError("#N/A")
            return best
        if fn == "INDEX":
            matrix = self._eval_range_arg(args[0], sheet)
            r_num = int(_to_number(self._eval_scalar(args[1], sheet))) if len(args) >= 2 and not _is_empty_lit(args[1]) else 0
            c_num = int(_to_number(self._eval_scalar(args[2], sheet))) if len(args) >= 3 and not _is_empty_lit(args[2]) else None
            if c_num is None and len(matrix) == 1 and len(matrix[0]) > 1:
                # 1D horizontal array INDEX(A1:E1, 3)
                if r_num == 0:
                    return matrix
                if r_num < 1 or r_num > len(matrix[0]):
                    raise ExcelError("#REF!")
                return matrix[0][r_num - 1]
            c_eff = 1 if c_num is None else c_num
            if r_num < 0 or r_num > len(matrix) or c_eff < 0 or (matrix and c_eff > len(matrix[0])):
                raise ExcelError("#REF!")
            if r_num == 0 and c_eff == 0:
                return matrix
            if r_num == 0:
                return [[row[c_eff - 1]] for row in matrix]
            if c_eff == 0:
                return [list(matrix[r_num - 1])]
            return matrix[r_num - 1][c_eff - 1]
        if fn == "MATCH":
            val = self._eval_scalar(args[0], sheet)
            arr = self._eval_arg_items(args[1], sheet)
            match_type = int(_to_number(self._eval_scalar(args[2], sheet))) if len(args) >= 3 else 1
            if match_type == 0:
                for idx, item in enumerate(arr, start=1):
                    try:
                        if isinstance(val, str) and ("*" in val or "?" in val):
                            if _wildcard_match(_to_text(item), val):
                                return idx
                        elif _excel_compare(item, val) == 0:
                            return idx
                    except ExcelError:
                        continue
                raise ExcelError("#N/A")
            best_idx = None
            for idx, item in enumerate(arr, start=1):
                if item is None or (type(item) is not type(val) and not (isinstance(item, (int, float)) and not isinstance(item, bool) and isinstance(val, (int, float)) and not isinstance(val, bool))):
                    continue
                try:
                    cmp = _excel_compare(item, val)
                    if match_type > 0:
                        if cmp <= 0:
                            best_idx = idx
                        else:
                            break
                    else:
                        if cmp >= 0:
                            best_idx = idx
                        else:
                            break
                except ExcelError:
                    continue
            if best_idx is None:
                raise ExcelError("#N/A")
            return best_idx
        if fn == "OFFSET":
            if len(args) < 3 or not isinstance(args[0], RefNode):
                raise ExcelError("#VALUE!")
            ref_node = args[0]
            target_sh = ref_node.sheet or sheet
            bounds = _parse_range_bounds(ref_node.ref, self.get_sheet_dims(target_sh) if self.get_sheet_dims else None)
            if bounds:
                r1, r2, c1, c2 = bounds
                base_h, base_w = r2 - r1 + 1, c2 - c1 + 1
            else:
                m = re.match(r"^\$?([A-Za-z]{1,3})\$?(\d+)$", ref_node.ref.strip())
                if not m:
                    raise ExcelError("#REF!")
                c1, r1 = col_to_idx(m.group(1)), int(m.group(2))
                base_h, base_w = 1, 1
            dr = int(_to_number(self._eval_scalar(args[1], sheet)))
            dc = int(_to_number(self._eval_scalar(args[2], sheet)))
            h = int(_to_number(self._eval_scalar(args[3], sheet))) if len(args) > 3 and not _is_empty_lit(args[3]) else base_h
            w = int(_to_number(self._eval_scalar(args[4], sheet))) if len(args) > 4 and not _is_empty_lit(args[4]) else base_w
            nr1, nc1 = r1 + dr, c1 + dc
            if nr1 < 1 or nc1 < 1 or h < 1 or w < 1:
                raise ExcelError("#REF!")
            if h == 1 and w == 1:
                v = self.get_cell_value(target_sh, f"{idx_to_col(nc1)}{nr1}")
                if _is_error(v):
                    raise ExcelError(str(v).upper())
                return v
            rng_str = f"{idx_to_col(nc1)}{nr1}:{idx_to_col(nc1 + w - 1)}{nr1 + h - 1}"
            return self._resolve_range_matrix(target_sh, rng_str)
        if fn == "INDIRECT":
            ref_txt = _to_text(self._eval_scalar(args[0], sheet)).strip()
            if not ref_txt:
                raise ExcelError("#REF!")
            try:
                parsed = parse_formula("=" + ref_txt)
                if not isinstance(parsed, RefNode):
                    raise ExcelError("#REF!")
                return self._eval_node(parsed, sheet)
            except ExcelError:
                raise
            except Exception:
                raise ExcelError("#REF!")
        if fn == "CHOOSE":
            idx = int(_to_number(self._eval_scalar(args[0], sheet)))
            if idx < 1 or idx >= len(args):
                raise ExcelError("#VALUE!")
            return self._eval_node(args[idx], sheet)

        # ---- Text & Modern Excel 2024 Text/Regex Functions ----
        if fn in ("CONCAT", "CONCATENATE"):
            return "".join(_to_text(v) for a in args for v in self._eval_arg_items(a, sheet))
        if fn == "TEXTJOIN":
            delim = _to_text(self._eval_scalar(args[0], sheet))
            ignore_empty = _to_bool(self._eval_scalar(args[1], sheet))
            items = [v for a in args[2:] for v in self._eval_arg_items(a, sheet)]
            return delim.join(_to_text(v) for v in items if not (ignore_empty and (v is None or v == "")))
        if fn == "TEXTSPLIT":
            text = _to_text(self._eval_scalar(args[0], sheet))
            col_delim = _to_text(self._eval_scalar(args[1], sheet)) if len(args) > 1 and not _is_empty_lit(args[1]) else ""
            row_delim = _to_text(self._eval_scalar(args[2], sheet)) if len(args) > 2 and not _is_empty_lit(args[2]) else ""
            ignore_empty = _to_bool(self._eval_scalar(args[3], sheet)) if len(args) > 3 else False
            rows_raw = text.split(row_delim) if row_delim else [text]
            out = []
            for rr in rows_raw:
                parts = rr.split(col_delim) if col_delim else [rr]
                if ignore_empty:
                    parts = [p for p in parts if p != ""]
                out.append(parts if parts else [""])
            max_w = max((len(r) for r in out), default=1)
            for r in out:
                while len(r) < max_w:
                    r.append("#N/A")
            return out
        if fn == "TEXTBEFORE":
            text = _to_text(self._eval_scalar(args[0], sheet))
            delim = _to_text(self._eval_scalar(args[1], sheet))
            inst = int(_to_number(self._eval_scalar(args[2], sheet))) if len(args) > 2 else 1
            parts = text.split(delim)
            if inst == 0:
                raise ExcelError("#VALUE!")
            if inst < 0:
                pos = len(parts) + inst
                if pos <= 0 or pos >= len(parts):
                    raise ExcelError("#N/A")
                return delim.join(parts[:pos])
            if inst >= len(parts):
                raise ExcelError("#N/A")
            return delim.join(parts[:inst])
        if fn == "TEXTAFTER":
            text = _to_text(self._eval_scalar(args[0], sheet))
            delim = _to_text(self._eval_scalar(args[1], sheet))
            inst = int(_to_number(self._eval_scalar(args[2], sheet))) if len(args) > 2 else 1
            parts = text.split(delim)
            if inst == 0:
                raise ExcelError("#VALUE!")
            if inst < 0:
                pos = len(parts) + inst
                if pos < 0 or pos >= len(parts):
                    raise ExcelError("#N/A")
                return delim.join(parts[pos:])
            if inst >= len(parts):
                raise ExcelError("#N/A")
            return delim.join(parts[inst:])
        if fn == "REGEXTEST":
            text = _to_text(self._eval_scalar(args[0], sheet))
            pat = _to_text(self._eval_scalar(args[1], sheet))
            return re.search(pat, text) is not None
        if fn == "REGEXEXTRACT":
            text = _to_text(self._eval_scalar(args[0], sheet))
            pat = _to_text(self._eval_scalar(args[1], sheet))
            m = re.search(pat, text)
            if not m:
                raise ExcelError("#N/A")
            return m.group(0)
        if fn == "REGEXREPLACE":
            text = _to_text(self._eval_scalar(args[0], sheet))
            pat = _to_text(self._eval_scalar(args[1], sheet))
            rep = _to_text(self._eval_scalar(args[2], sheet))
            return re.sub(pat, rep, text)
        if fn == "ARRAYTOTEXT":
            items = [_to_text(v) for v in self._eval_arg_items(args[0], sheet)]
            return ", ".join(items)
        if fn == "LEFT":
            t = _to_text(self._eval_scalar(args[0], sheet))
            n = int(_to_number(self._eval_scalar(args[1], sheet))) if len(args) > 1 else 1
            return t[: max(n, 0)]
        if fn == "RIGHT":
            t = _to_text(self._eval_scalar(args[0], sheet))
            n = int(_to_number(self._eval_scalar(args[1], sheet))) if len(args) > 1 else 1
            return "" if n <= 0 else t[-n:]
        if fn == "MID":
            t = _to_text(self._eval_scalar(args[0], sheet))
            start = int(_to_number(self._eval_scalar(args[1], sheet)))
            n = int(_to_number(self._eval_scalar(args[2], sheet)))
            if start < 1 or n < 0:
                raise ExcelError("#VALUE!")
            return t[start - 1 : start - 1 + n]
        if fn == "LEN":
            return len(_to_text(self._eval_scalar(args[0], sheet)))
        if fn == "TRIM":
            return " ".join(_to_text(self._eval_scalar(args[0], sheet)).split())
        if fn == "UPPER":
            return _to_text(self._eval_scalar(args[0], sheet)).upper()
        if fn == "LOWER":
            return _to_text(self._eval_scalar(args[0], sheet)).lower()
        if fn == "PROPER":
            return _to_text(self._eval_scalar(args[0], sheet)).title()
        if fn in ("FIND", "SEARCH"):
            find_t = _to_text(self._eval_scalar(args[0], sheet))
            within_t = _to_text(self._eval_scalar(args[1], sheet))
            start = int(_to_number(self._eval_scalar(args[2], sheet))) if len(args) > 2 else 1
            idx = within_t.lower().find(find_t.lower(), max(start - 1, 0)) if fn == "SEARCH" else within_t.find(find_t, max(start - 1, 0))
            if idx < 0:
                raise ExcelError("#VALUE!")
            return idx + 1
        if fn == "SUBSTITUTE":
            src = _to_text(self._eval_scalar(args[0], sheet))
            old = _to_text(self._eval_scalar(args[1], sheet))
            new = _to_text(self._eval_scalar(args[2], sheet))
            if len(args) >= 4 and not _is_empty_lit(args[3]):
                inst = int(_to_number(self._eval_scalar(args[3], sheet)))
                if inst < 1:
                    raise ExcelError("#VALUE!")
                if not old:
                    return src
                parts = src.split(old)
                if inst >= len(parts):
                    return src
                return old.join(parts[:inst]) + new + old.join(parts[inst:])
            return src.replace(old, new)
        if fn == "VALUE":
            return _to_number(self._eval_scalar(args[0], sheet))
        if fn == "REPT":
            return _to_text(self._eval_scalar(args[0], sheet)) * max(int(_to_number(self._eval_scalar(args[1], sheet))), 0)
        if fn == "TEXT":
            val = self._eval_scalar(args[0], sheet)
            fmt = _to_text(self._eval_scalar(args[1], sheet))
            fmt_l = fmt.lower()
            if any(tok in fmt_l for tok in ("yyyy", "yy", "mmmm", "mmm", "dddd", "ddd", "dd", "mm")):
                d_val = _to_date(val)
                res_s = fmt
                # Order longest tokens first to avoid partial replacement
                tokens = [
                    ("yyyy", f"{d_val.year:04d}"),
                    ("yy", f"{d_val.year % 100:02d}"),
                    ("mmmm", d_val.strftime("%B")),
                    ("mmm", d_val.strftime("%b")),
                    ("mm", f"{d_val.month:02d}"),
                    ("dddd", d_val.strftime("%A")),
                    ("ddd", d_val.strftime("%a")),
                    ("dd", f"{d_val.day:02d}"),
                ]
                pat = re.compile("|".join(k for k, _ in tokens), re.IGNORECASE)
                tok_map = dict(tokens)
                return pat.sub(lambda m: tok_map[m.group(0).lower()], res_s)
            if "%" in fmt:
                dec = 0
                if "." in fmt:
                    dec = sum(1 for ch in fmt.split(".", 1)[1] if ch in ("0", "#"))
                return f"{_to_number(val)*100:,.{dec}f}%"
            if isinstance(val, (int, float)) and not isinstance(val, bool):
                dec = 0
                if "." in fmt:
                    dec = sum(1 for ch in fmt.split(".", 1)[1] if ch in ("0", "#"))
                use_comma = "," in fmt
                num_str = f"{val:,.{dec}f}" if use_comma else f"{val:.{dec}f}"
                if "$" in fmt:
                    return f"${num_str}"
                return num_str
            return _to_text(val)

        # ---- Date & Time ----
        if fn == "TODAY":
            return datetime.date.today()
        if fn == "NOW":
            return datetime.datetime.now()
        if fn == "DATE":
            y = int(_to_number(self._eval_scalar(args[0], sheet)))
            m = int(_to_number(self._eval_scalar(args[1], sheet)))
            d = int(_to_number(self._eval_scalar(args[2], sheet)))
            if y < 0 or y > 9999:
                raise ExcelError("#NUM!")
            if y < 1900:
                y += 1900
            m_tot = m - 1
            y += m_tot // 12
            m_norm = (m_tot % 12) + 1
            try:
                return datetime.date(y, m_norm, 1) + datetime.timedelta(days=d - 1)
            except (OverflowError, ValueError):
                raise ExcelError("#NUM!")
        if fn == "YEAR":
            return _to_date(self._eval_scalar(args[0], sheet)).year
        if fn == "MONTH":
            return _to_date(self._eval_scalar(args[0], sheet)).month
        if fn == "DAY":
            return _to_date(self._eval_scalar(args[0], sheet)).day
        if fn == "WEEKDAY":
            dt = _to_date(self._eval_scalar(args[0], sheet))
            rtype = int(_to_number(self._eval_scalar(args[1], sheet))) if len(args) > 1 and not _is_empty_lit(args[1]) else 1
            mon0 = dt.weekday()  # Mon=0..Sun=6
            if rtype == 1:
                return ((mon0 + 1) % 7) + 1
            if rtype == 2:
                return mon0 + 1
            if rtype == 3:
                return mon0
            if 11 <= rtype <= 17:
                start_mon0 = rtype - 11
                return ((mon0 - start_mon0) % 7) + 1
            raise ExcelError("#NUM!")
        if fn == "DATEDIF":
            d1 = _to_date(self._eval_scalar(args[0], sheet))
            d2 = _to_date(self._eval_scalar(args[1], sheet))
            unit = _to_text(self._eval_scalar(args[2], sheet)).upper()
            if d1 > d2:
                raise ExcelError("#NUM!")
            if unit == "D":
                return (d2 - d1).days
            if unit == "Y":
                years = d2.year - d1.year
                if (d2.month, d2.day) < (d1.month, d1.day):
                    years -= 1
                return years
            if unit == "M":
                months = (d2.year - d1.year) * 12 + (d2.month - d1.month)
                if d2.day < d1.day:
                    months -= 1
                return months
            if unit == "YM":
                months = (d2.year - d1.year) * 12 + (d2.month - d1.month)
                if d2.day < d1.day:
                    months -= 1
                return months % 12
            if unit == "YD":
                anniv_y = d2.year
                try:
                    anniv = datetime.date(anniv_y, d1.month, d1.day)
                except ValueError:
                    anniv = datetime.date(anniv_y, 2, 28)
                if anniv > d2:
                    try:
                        anniv = datetime.date(anniv_y - 1, d1.month, d1.day)
                    except ValueError:
                        anniv = datetime.date(anniv_y - 1, 2, 28)
                return (d2 - anniv).days
            if unit == "MD":
                if d2.day >= d1.day:
                    return d2.day - d1.day
                prev_m = d2.month - 1 if d2.month > 1 else 12
                prev_y = d2.year if d2.month > 1 else d2.year - 1
                days_in_prev = calendar.monthrange(prev_y, prev_m)[1]
                return days_in_prev - min(d1.day, days_in_prev) + d2.day
            raise ExcelError("#NUM!")
        if fn == "NETWORKDAYS":
            d1 = _to_date(self._eval_scalar(args[0], sheet))
            d2 = _to_date(self._eval_scalar(args[1], sheet))
            holidays: Set[datetime.date] = set()
            if len(args) >= 3:
                for h in self._eval_arg_items(args[2], sheet):
                    if h is not None and h != "":
                        try:
                            holidays.add(_to_date(h))
                        except ExcelError:
                            pass
            step = 1 if d2 >= d1 else -1
            cur = d1
            cnt = 0
            while True:
                if cur.weekday() < 5 and cur not in holidays:
                    cnt += step
                if cur == d2:
                    break
                cur += datetime.timedelta(days=step)
            return cnt
        if fn == "EDATE":
            d = _to_date(self._eval_scalar(args[0], sheet))
            months = int(_to_number(self._eval_scalar(args[1], sheet)))
            m_tot = d.month - 1 + months
            y = d.year + m_tot // 12
            m = (m_tot % 12) + 1
            return datetime.date(y, m, min(d.day, calendar.monthrange(y, m)[1]))
        if fn == "EOMONTH":
            d = _to_date(self._eval_scalar(args[0], sheet))
            months = int(_to_number(self._eval_scalar(args[1], sheet)))
            m_tot = d.month - 1 + months
            y = d.year + m_tot // 12
            m = (m_tot % 12) + 1
            return datetime.date(y, m, calendar.monthrange(y, m)[1])
        if fn == "DAYS":
            d_end = _to_date(self._eval_scalar(args[0], sheet))
            d_start = _to_date(self._eval_scalar(args[1], sheet))
            return (d_end - d_start).days
        if fn == "ISOWEEKNUM":
            return _to_date(self._eval_scalar(args[0], sheet)).isocalendar()[1]
        if fn == "WORKDAY":
            start_d = _to_date(self._eval_scalar(args[0], sheet))
            days_cnt = int(_to_number(self._eval_scalar(args[1], sheet)))
            holidays: Set[datetime.date] = set()
            if len(args) >= 3:
                for h in self._eval_arg_items(args[2], sheet):
                    if h is not None and h != "":
                        try:
                            holidays.add(_to_date(h))
                        except ExcelError:
                            pass
            step = 1 if days_cnt >= 0 else -1
            rem = abs(days_cnt)
            cur = start_d
            while rem > 0:
                cur += datetime.timedelta(days=step)
                if cur.weekday() < 5 and cur not in holidays:
                    rem -= 1
            return cur
        if fn == "CLEAN":
            txt = _to_text(self._eval_scalar(args[0], sheet))
            return "".join(ch for ch in txt if ord(ch) >= 32)
        if fn == "EXACT":
            t1 = _to_text(self._eval_scalar(args[0], sheet))
            t2 = _to_text(self._eval_scalar(args[1], sheet))
            return t1 == t2

        # ---- Financial ----
        if fn == "PMT":
            rate = _to_number(self._eval_scalar(args[0], sheet))
            nper = _to_number(self._eval_scalar(args[1], sheet))
            pv = _to_number(self._eval_scalar(args[2], sheet))
            fv = _to_number(self._eval_scalar(args[3], sheet)) if len(args) > 3 and not _is_empty_lit(args[3]) else 0.0
            pmt_type = 1 if (len(args) > 4 and not _is_empty_lit(args[4]) and _to_number(self._eval_scalar(args[4], sheet)) != 0) else 0
            if nper == 0:
                raise ExcelError("#NUM!")
            if rate == 0:
                return -(pv + fv) / nper
            pvif = (1 + rate) ** nper
            return -(rate * (pv * pvif + fv)) / ((1 + rate * pmt_type) * (pvif - 1))
        if fn == "FV":
            rate = _to_number(self._eval_scalar(args[0], sheet))
            nper = _to_number(self._eval_scalar(args[1], sheet))
            pmt = _to_number(self._eval_scalar(args[2], sheet))
            pv = _to_number(self._eval_scalar(args[3], sheet)) if len(args) > 3 and not _is_empty_lit(args[3]) else 0.0
            pmt_type = 1 if (len(args) > 4 and not _is_empty_lit(args[4]) and _to_number(self._eval_scalar(args[4], sheet)) != 0) else 0
            if rate == 0:
                return -(pv + pmt * nper)
            return -(pv * ((1 + rate) ** nper) + pmt * (1 + rate * pmt_type) * (((1 + rate) ** nper - 1) / rate))
        if fn == "PV":
            rate = _to_number(self._eval_scalar(args[0], sheet))
            nper = _to_number(self._eval_scalar(args[1], sheet))
            pmt = _to_number(self._eval_scalar(args[2], sheet))
            fv = _to_number(self._eval_scalar(args[3], sheet)) if len(args) > 3 and not _is_empty_lit(args[3]) else 0.0
            pmt_type = 1 if (len(args) > 4 and not _is_empty_lit(args[4]) and _to_number(self._eval_scalar(args[4], sheet)) != 0) else 0
            if rate == 0:
                return -(fv + pmt * nper)
            pvif = (1 + rate) ** nper
            return -(fv + pmt * (1 + rate * pmt_type) * ((pvif - 1) / rate)) / pvif
        if fn == "NPV":
            rate = _to_number(self._eval_scalar(args[0], sheet))
            cfs = _extract_nums(self._eval_arg_items, args[1:], sheet)
            return sum(cf / ((1 + rate) ** idx) for idx, cf in enumerate(cfs, start=1))
        if fn == "IRR":
            cfs = _extract_nums(self._eval_arg_items, args[:1], sheet)
            guess = _to_number(self._eval_scalar(args[1], sheet)) if len(args) > 1 and not _is_empty_lit(args[1]) else 0.1
            if len(cfs) < 2 or not (any(c > 0 for c in cfs) and any(c < 0 for c in cfs)):
                raise ExcelError("#NUM!")
            for start_r in (guess, 0.1, 0.0, -0.5, 0.5):
                r = start_r
                for _ in range(100):
                    if r <= -1.0:
                        break
                    try:
                        npv = sum(cf / ((1 + r) ** i) for i, cf in enumerate(cfs))
                        d_npv = sum(-i * cf / ((1 + r) ** (i + 1)) for i, cf in enumerate(cfs))
                    except (ZeroDivisionError, OverflowError):
                        break
                    if abs(npv) < 1e-8:
                        return r
                    if abs(d_npv) < 1e-12:
                        break
                    new_r = r - npv / d_npv
                    if new_r <= -1.0:
                        new_r = (r - 1.0) / 2.0
                    if abs(new_r - r) < 1e-9:
                        return new_r
                    r = new_r
            raise ExcelError("#NUM!")
        if fn == "NPER":
            rate = _to_number(self._eval_scalar(args[0], sheet))
            pmt = _to_number(self._eval_scalar(args[1], sheet))
            pv = _to_number(self._eval_scalar(args[2], sheet))
            fv = _to_number(self._eval_scalar(args[3], sheet)) if len(args) > 3 and not _is_empty_lit(args[3]) else 0.0
            pmt_type = 1 if (len(args) > 4 and not _is_empty_lit(args[4]) and _to_number(self._eval_scalar(args[4], sheet)) != 0) else 0
            if rate == 0:
                if pmt == 0:
                    raise ExcelError("#DIV/0!")
                return -(pv + fv) / pmt
            z = pmt * (1.0 + rate * pmt_type) / rate
            num = z - fv
            den = pv + z
            if den == 0 or (num / den) <= 0:
                raise ExcelError("#NUM!")
            return math.log(num / den) / math.log(1.0 + rate)
        if fn == "RATE":
            nper = _to_number(self._eval_scalar(args[0], sheet))
            pmt = _to_number(self._eval_scalar(args[1], sheet))
            pv = _to_number(self._eval_scalar(args[2], sheet))
            fv = _to_number(self._eval_scalar(args[3], sheet)) if len(args) > 3 and not _is_empty_lit(args[3]) else 0.0
            pmt_type = 1 if (len(args) > 4 and not _is_empty_lit(args[4]) and _to_number(self._eval_scalar(args[4], sheet)) != 0) else 0
            guess = _to_number(self._eval_scalar(args[5], sheet)) if len(args) > 5 and not _is_empty_lit(args[5]) else 0.1
            if nper <= 0:
                raise ExcelError("#NUM!")
            def _f_rate(r: float) -> float:
                if abs(r) < 1e-10:
                    return pv + pmt * nper + fv
                t1 = (1.0 + r) ** nper
                return pv * t1 + pmt * (1.0 + r * pmt_type) * ((t1 - 1.0) / r) + fv
            for start_r in (guess, 0.05, 0.01, -0.05, 0.2):
                r = start_r
                for _ in range(100):
                    if r <= -1.0:
                        break
                    y = _f_rate(r)
                    if abs(y) < 1e-7:
                        return r
                    h = 1e-6
                    dy = (_f_rate(r + h) - _f_rate(r - h)) / (2.0 * h)
                    if abs(dy) < 1e-12:
                        break
                    nr = r - y / dy
                    if nr <= -1.0:
                        nr = (r - 0.999) / 2.0
                    if abs(nr - r) < 1e-9 and abs(_f_rate(nr)) < 1e-6:
                        return nr
                    r = nr
            raise ExcelError("#NUM!")
        if fn in ("IPMT", "PPMT"):
            rate = _to_number(self._eval_scalar(args[0], sheet))
            per = int(_to_number(self._eval_scalar(args[1], sheet)))
            nper = _to_number(self._eval_scalar(args[2], sheet))
            pv = _to_number(self._eval_scalar(args[3], sheet))
            fv = _to_number(self._eval_scalar(args[4], sheet)) if len(args) > 4 and not _is_empty_lit(args[4]) else 0.0
            pmt_type = 1 if (len(args) > 5 and not _is_empty_lit(args[5]) and _to_number(self._eval_scalar(args[5], sheet)) != 0) else 0
            if per < 1 or per > nper or nper <= 0:
                raise ExcelError("#NUM!")
            if rate == 0:
                pmt_val = -(pv + fv) / nper
                ipmt_val = 0.0
            else:
                pvif = (1.0 + rate) ** nper
                pmt_val = -(rate * (pv * pvif + fv)) / ((1.0 + rate * pmt_type) * (pvif - 1.0))
                if per == 1 and pmt_type == 1:
                    ipmt_val = 0.0
                else:
                    if pmt_type == 1:
                        bal_before = pv * ((1.0 + rate) ** (per - 2)) + pmt_val * ((((1.0 + rate) ** (per - 1)) - 1.0) / rate) + pmt_val
                    else:
                        bal_before = pv * ((1.0 + rate) ** (per - 1)) + pmt_val * (1.0 + rate * pmt_type) * ((((1.0 + rate) ** (per - 1)) - 1.0) / rate)
                    ipmt_val = -bal_before * rate
            return ipmt_val if fn == "IPMT" else (pmt_val - ipmt_val)
        if fn == "SLN":
            cost = _to_number(self._eval_scalar(args[0], sheet))
            salvage = _to_number(self._eval_scalar(args[1], sheet))
            life = _to_number(self._eval_scalar(args[2], sheet))
            if life == 0:
                raise ExcelError("#DIV/0!")
            return (cost - salvage) / life
        if fn in ("XNPV", "XIRR"):
            if fn == "XNPV":
                rate = _to_number(self._eval_scalar(args[0], sheet))
                vals_raw = self._eval_arg_items(args[1], sheet)
                dates_raw = self._eval_arg_items(args[2], sheet)
                if rate <= -1.0 or len(vals_raw) != len(dates_raw) or not vals_raw:
                    raise ExcelError("#NUM!" if rate <= -1.0 else "#VALUE!")
            else:
                vals_raw = self._eval_arg_items(args[0], sheet)
                dates_raw = self._eval_arg_items(args[1], sheet)
                guess = _to_number(self._eval_scalar(args[2], sheet)) if len(args) > 2 and not _is_empty_lit(args[2]) else 0.1
                if len(vals_raw) != len(dates_raw) or len(vals_raw) < 2:
                    raise ExcelError("#NUM!")
            vals = [_to_number(v) for v in vals_raw]
            dts = [_to_date(d) for d in dates_raw]
            d0 = dts[0]
            if any(d < d0 for d in dts):
                raise ExcelError("#NUM!")
            exps = [(d - d0).days / 365.0 for d in dts]
            if fn == "XNPV":
                return sum(v / ((1.0 + rate) ** e) for v, e in zip(vals, exps))
            if not (any(v > 0 for v in vals) and any(v < 0 for v in vals)):
                raise ExcelError("#NUM!")
            def _xnpv(r: float) -> float:
                return sum(v / ((1.0 + r) ** e) for v, e in zip(vals, exps))
            for start_r in (guess, 0.1, 0.0, -0.5, 0.5):
                r = start_r
                for _ in range(100):
                    if r <= -0.999999:
                        break
                    try:
                        y = _xnpv(r)
                        dy = sum(-e * v / ((1.0 + r) ** (e + 1.0)) for v, e in zip(vals, exps))
                    except (ZeroDivisionError, OverflowError):
                        break
                    if abs(y) < 1e-6:
                        return r
                    if abs(dy) < 1e-12:
                        break
                    nr = r - y / dy
                    if nr <= -0.999999:
                        nr = (r - 0.999999) / 2.0
                    if abs(nr - r) < 1e-8 and abs(_xnpv(nr)) < 1e-5:
                        return nr
                    r = nr
            raise ExcelError("#NUM!")

        # Named / LET Lambda Invocation: e.g. LET(fn, LAMBDA(x, x*2), fn(5)) or Defined Name =LAMBDA(...)
        found_var, var_val = self._lookup_var(fn)
        if found_var and isinstance(var_val, _LambdaClosure):
            eval_args = [_OMITTED if _is_empty_lit(a) else self._eval_node(a, sheet) for a in args]
            return self._invoke_lambda(var_val, eval_args, sheet)
        if self.resolve_name_cb:
            named_expr = self.resolve_name_cb(fn)
            if named_expr is not None:
                expr_s = named_expr.strip()
                if not expr_s.startswith("="):
                    expr_s = "=" + expr_s
                lam_obj = self._eval_node(parse_formula(expr_s), sheet)
                if isinstance(lam_obj, _LambdaClosure):
                    eval_args = [_OMITTED if _is_empty_lit(a) else self._eval_node(a, sheet) for a in args]
                    return self._invoke_lambda(lam_obj, eval_args, sheet)

        raise ExcelError("#NAME?")


def _is_empty_lit(node: ASTNode) -> bool:
    return isinstance(node, LiteralNode) and node.kind == "string" and node.value == ""


def _extract_nums(eval_fn, args: List[ASTNode], sheet: str) -> List[float]:
    nums: List[float] = []
    for a in args:
        for v in eval_fn(a, sheet):
            if _is_error(v):
                raise ExcelError(str(v).upper())
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                nums.append(float(v))
            elif isinstance(v, (datetime.date, datetime.datetime)):
                nums.append(_to_number(v))
    return nums


def _extract_paired_nums(eval_fn, a1: ASTNode, a2: ASTNode, sheet: str) -> Tuple[List[float], List[float]]:
    raw1, raw2 = eval_fn(a1, sheet), eval_fn(a2, sheet)
    if len(raw1) != len(raw2):
        raise ExcelError("#N/A")
    out1, out2 = [], []
    for v1, v2 in zip(raw1, raw2):
        if _is_error(v1):
            raise ExcelError(str(v1).upper())
        if _is_error(v2):
            raise ExcelError(str(v2).upper())
        if isinstance(v1, (int, float)) and not isinstance(v1, bool) and isinstance(v2, (int, float)) and not isinstance(v2, bool):
            out1.append(float(v1))
            out2.append(float(v2))
    if len(out1) < 2:
        raise ExcelError("#DIV/0!")
    return out1, out2
