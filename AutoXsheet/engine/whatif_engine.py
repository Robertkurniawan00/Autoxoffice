"""
What-If Analysis Engine (Goal Seek, 1D/2D Sensitivity Data Table, Solver & Scenario Manager).
Provides Excel's Data -> What-If Analysis & Optimization capabilities natively in Python.
"""

from __future__ import annotations
from dataclasses import dataclass
from typing import Any, Dict, List, Optional, Tuple

from .formula_parser import idx_to_col


@dataclass
class GoalSeekResult:
    converged: bool
    found_input: float
    achieved_output: float
    iterations: int
    message: str


def goal_seek(
    model: Any,
    target_sheet: str,
    target_coord: str,
    desired_value: float,
    by_changing_sheet: str,
    by_changing_coord: str,
    max_iter: int = 80,
    tol: float = 1e-6,
) -> GoalSeekResult:
    """
    Finds an input value for (by_changing_sheet, by_changing_coord) such that
    (target_sheet, target_coord) evaluates to desired_value.
    Restores original model snapshot afterward; caller decides whether to commit found_input.
    """
    t_coord = target_coord.strip().upper()
    c_coord = by_changing_coord.strip().upper()
    t_ci = model.cells.get((target_sheet, t_coord))
    if not t_ci or not t_ci.is_formula:
        return GoalSeekResult(False, 0.0, 0.0, 0, f"Sel target {target_sheet}!{t_coord} harus berisi rumus.")

    c_ci = model.cells.get((by_changing_sheet, c_coord))
    if c_ci and c_ci.is_formula:
        return GoalSeekResult(False, 0.0, 0.0, 0, f"Sel input {by_changing_sheet}!{c_coord} tidak boleh berupa rumus.")

    orig_snap = model.snapshot()
    orig_dirty = model.is_dirty
    x0 = float(c_ci.raw) if (c_ci and isinstance(c_ci.raw, (int, float)) and not isinstance(c_ci.raw, bool)) else 1.0

    def eval_at(x: float) -> Optional[float]:
        model.set_cell(by_changing_sheet, c_coord, x)
        if not model.auto_recalc:
            model.recalculate(only_missing=False)
        res = model.cells.get((target_sheet, t_coord))
        if not res or isinstance(res.cached_value, bool) or not isinstance(res.cached_value, (int, float)):
            return None
        return float(res.cached_value)

    try:
        y0 = eval_at(x0)
        if y0 is None:
            return GoalSeekResult(False, x0, 0.0, 0, "Rumus target tidak menghasilkan angka.")
        if abs(y0 - desired_value) <= tol:
            return GoalSeekResult(True, x0, y0, 0, "Sudah mencapai target.")

        # Damped secant + bracketing fallback
        x1 = x0 * 1.05 if abs(x0) > 1e-6 else 1.0
        y1 = eval_at(x1)
        if y1 is None:
            x1 = x0 - 0.1
            y1 = eval_at(x1)
        if y1 is None:
            return GoalSeekResult(False, x0, y0, 1, "Gagal mengevaluasi titik uji.")

        best_x, best_y = (x1, y1) if abs(y1 - desired_value) < abs(y0 - desired_value) else (x0, y0)
        lo_pt: Optional[Tuple[float, float]] = None
        hi_pt: Optional[Tuple[float, float]] = None
        for px, py in ((x0, y0), (x1, y1)):
            if py <= desired_value:
                lo_pt = (px, py)
            if py >= desired_value:
                hi_pt = (px, py)

        iters_used = 0
        for it in range(1, max_iter + 1):
            iters_used = it
            err1 = y1 - desired_value
            if abs(err1) <= tol:
                return GoalSeekResult(True, x1, y1, it, "Solusi ditemukan (konvergen).")
            denom = y1 - y0
            if abs(denom) < 1e-12:
                if lo_pt and hi_pt:
                    x2 = 0.5 * (lo_pt[0] + hi_pt[0])
                else:
                    x2 = x1 + (1.0 if abs(x1) < 1 else abs(x1) * 0.1)
            else:
                step = err1 * (x1 - x0) / denom
                max_step = max(abs(x1 - x0) * 10.0, 100.0)
                if abs(step) > max_step:
                    step = max_step if step > 0 else -max_step
                x2 = x1 - step
            y2 = eval_at(x2)
            if y2 is None and lo_pt and hi_pt:
                x2 = 0.5 * (lo_pt[0] + hi_pt[0])
                y2 = eval_at(x2)
            if y2 is None:
                break
            if abs(y2 - desired_value) < abs(best_y - desired_value):
                best_x, best_y = x2, y2
            if y2 <= desired_value:
                lo_pt = (x2, y2)
            if y2 >= desired_value:
                hi_pt = (x2, y2)
            x0, y0 = x1, y1
            x1, y1 = x2, y2

        eff_tol = max(tol, abs(desired_value) * 1e-6, 1e-6)
        converged = abs(best_y - desired_value) <= eff_tol
        msg = "Solusi ditemukan." if converged else "Tidak konvergen sepenuhnya (coba nilai awal lain)."
        return GoalSeekResult(converged, best_x, best_y, iters_used, msg)
    finally:
        model.restore_snapshot(orig_snap, preserve_dirty=True)
        model.is_dirty = orig_dirty


def sensitivity_table_1d(
    model: Any,
    input_sheet: str,
    input_coord: str,
    input_values: List[float],
    output_targets: List[Tuple[str, str]],
) -> List[Tuple[float, List[Any]]]:
    """Evaluates multiple output cells across a list of input values (1D Data Table)."""
    orig_snap = model.snapshot()
    orig_dirty = model.is_dirty
    c_coord = input_coord.strip().upper()
    rows: List[Tuple[float, List[Any]]] = []
    try:
        for val in input_values:
            model.set_cell(input_sheet, c_coord, val)
            if not model.auto_recalc:
                model.recalculate(only_missing=False)
            outs: List[Any] = []
            for o_sh, o_coord in output_targets:
                ci = model.cells.get((o_sh, o_coord.strip().upper()))
                outs.append(ci.cached_value if ci else None)
            rows.append((val, outs))
        return rows
    finally:
        model.restore_snapshot(orig_snap, preserve_dirty=True)
        model.is_dirty = orig_dirty


def sensitivity_table_2d(
    model: Any,
    row_input_sheet: str,
    row_input_coord: str,
    row_values: List[float],
    col_input_sheet: str,
    col_input_coord: str,
    col_values: List[float],
    out_sheet: str,
    out_coord: str,
) -> List[List[Any]]:
    """Evaluates an output cell across a 2D matrix of (row_input, col_input) assumptions."""
    orig_snap = model.snapshot()
    orig_dirty = model.is_dirty
    r_coord = row_input_coord.strip().upper()
    c_coord = col_input_coord.strip().upper()
    o_coord = out_coord.strip().upper()
    matrix: List[List[Any]] = []
    try:
        for rv in row_values:
            model.set_cell(row_input_sheet, r_coord, rv, recalc=False)
            row_outs: List[Any] = []
            for cv in col_values:
                model.set_cell(col_input_sheet, c_coord, cv, recalc=False)
                model.recalculate(only_missing=False)
                ci = model.cells.get((out_sheet, o_coord))
                row_outs.append(ci.cached_value if ci else None)
            matrix.append(row_outs)
        return matrix
    finally:
        model.restore_snapshot(orig_snap, preserve_dirty=True)
        model.is_dirty = orig_dirty


@dataclass
class SolverResult:
    feasible: bool
    sense: str
    objective_value: float
    variable_values: Dict[Tuple[str, str], float]
    constraint_margins: List[str]
    iterations: int
    message: str


def solve_constrained_model(
    model: Any,
    objective_sheet: str,
    objective_coord: str,
    sense: str,
    decision_vars: List[Dict[str, Any]],
    constraints: List[Dict[str, Any]],
    target_value: float = 0.0,
    max_iter: int = 80,
) -> SolverResult:
    """
    Multi-variable bounded constrained optimizer (Projected Coordinate Pattern Search + Penalty Method).
    Restores snapshot afterward so caller previews solution before committing.
    """
    if not decision_vars:
        return SolverResult(False, sense, 0.0, {}, [], 0, "Add at least 1 decision variable cell.")
    t_sh, t_c = objective_sheet, objective_coord.strip().upper()
    t_ci = model.cells.get((t_sh, t_c))
    if not t_ci or not t_ci.is_formula:
        return SolverResult(False, sense, 0.0, {}, [], 0, f"Objective {t_sh}!{t_c} must contain a formula.")

    orig_snap = model.snapshot()
    orig_dirty = model.is_dirty

    keys: List[Tuple[str, str]] = []
    bounds: List[Tuple[float, float]] = []
    x: List[float] = []
    for dv in decision_vars:
        sh = str(dv.get("sheet") or objective_sheet)
        c = str(dv.get("coord") or "").strip().upper()
        lo = float(dv.get("low", -1e12))
        hi = float(dv.get("high", 1e12))
        if lo > hi:
            lo, hi = hi, lo
        ci = model.cells.get((sh, c))
        cur = float(ci.raw) if (ci and isinstance(ci.raw, (int, float)) and not isinstance(ci.raw, bool)) else 0.0
        cur = max(lo, min(hi, cur))
        keys.append((sh, c))
        bounds.append((lo, hi))
        x.append(cur)

    def _eval_point(vec: List[float]) -> Tuple[float, float, List[str]]:
        for (sh, c), v in zip(keys, vec):
            model.set_cell(sh, c, v, recalc=False)
        model.recalculate(only_missing=False)
        obj_ci = model.cells.get((t_sh, t_c))
        obj_raw = obj_ci.cached_value if obj_ci else None
        if isinstance(obj_raw, bool) or not isinstance(obj_raw, (int, float)):
            return 1e18, 0.0, []
        obj_v = float(obj_raw)
        penalty = 0.0
        margins: List[str] = []
        for con in constraints:
            csh = str(con.get("sheet") or objective_sheet)
            cc = str(con.get("coord") or "").strip().upper()
            op = str(con.get("op", "<="))
            rhs = float(con.get("rhs", 0.0))
            cci = model.cells.get((csh, cc))
            cval_raw = cci.cached_value if (cci and cci.is_formula) else (cci.raw if cci else 0.0)
            cval = float(cval_raw) if isinstance(cval_raw, (int, float)) and not isinstance(cval_raw, bool) else 0.0
            viol = 0.0
            if op == "<=" and cval > rhs:
                viol = cval - rhs
            elif op == ">=" and cval < rhs:
                viol = rhs - cval
            elif op == "=":
                viol = abs(cval - rhs)
            penalty += viol * viol * 1e6 + viol * 1e3
            status = "OK" if viol <= 1e-4 else f"VIOL ({viol:.4g})"
            margins.append(f"{cc}: {cval:,.4g} {op} {rhs:,.4g} [{status}]")

        if sense == "max":
            score = -obj_v + penalty
        elif sense == "target":
            score = (obj_v - target_value) ** 2 + penalty
        else:
            score = obj_v + penalty
        return score, obj_v, margins

    try:
        best_x = list(x)
        best_score, best_obj, best_margins = _eval_point(best_x)
        steps = [max(1.0, abs(v) * 0.25) for v in best_x]
        iters = 0
        for it in range(1, max_iter + 1):
            iters = it
            improved = False
            for i in range(len(best_x)):
                lo, hi = bounds[i]
                for sign in (1.0, -1.0):
                    cand = list(best_x)
                    cand[i] = max(lo, min(hi, cand[i] + sign * steps[i]))
                    if abs(cand[i] - best_x[i]) < 1e-12:
                        continue
                    sc, ov, mg = _eval_point(cand)
                    if sc < best_score - 1e-9:
                        best_x, best_score, best_obj, best_margins = cand, sc, ov, mg
                        improved = True
            if not improved:
                steps = [s * 0.5 for s in steps]
                if max(steps) < 1e-5:
                    break

        feasible = all("[OK]" in m for m in best_margins)
        var_map = {k: round(v, 6) for k, v in zip(keys, best_x)}
        msg = "Feasible optimal solution found." if feasible else "Best compromise solution found (check constraint slack)."
        return SolverResult(feasible, sense, best_obj, var_map, best_margins, iters, msg)
    finally:
        model.restore_snapshot(orig_snap, preserve_dirty=True)
        model.is_dirty = orig_dirty


def run_scenario_comparison(
    model: Any,
    scenarios: List[Dict[str, Any]],
    output_cells: List[Tuple[str, str]],
    create_sheet_name: str = "Scenario_Summary",
) -> Tuple[str, List[List[Any]]]:
    """
    Runs named What-If scenarios and writes an executive Scenario Comparison sheet.
    Restores original workbook inputs afterward while keeping the newly created summary sheet.
    """
    orig_snap = model.snapshot()
    orig_dirty = model.is_dirty
    table_rows: List[List[Any]] = []
    header = ["Output Metric"] + [sc.get("name", f"Scenario {i+1}") for i, sc in enumerate(scenarios)]
    table_rows.append(header)

    metric_vals: Dict[Tuple[str, str], List[Any]] = {oc: [] for oc in output_cells}
    try:
        for sc in scenarios:
            model.restore_snapshot(orig_snap, preserve_dirty=True)
            for (ish, icoord), val in (sc.get("inputs") or {}).items():
                model.set_cell(ish, icoord, val, recalc=False)
            model.recalculate(only_missing=False)
            for oc in output_cells:
                ci = model.cells.get((oc[0], oc[1].upper()))
                metric_vals[oc].append(ci.cached_value if ci else None)
    finally:
        model.restore_snapshot(orig_snap, preserve_dirty=True)
        model.is_dirty = orig_dirty

    for oc in output_cells:
        ci = model.cells.get((oc[0], oc[1].upper()))
        lbl = f"{ci.label} ({oc[1]})" if (ci and ci.label) else f"{oc[0]}!{oc[1]}"
        table_rows.append([lbl] + metric_vals[oc])

    base_name = create_sheet_name or "Scenario_Summary"
    out_sh = base_name
    suffix = 2
    while out_sh in model.sheets:
        out_sh = f"{base_name}_{suffix}"
        suffix += 1
    model.add_sheet(out_sh)
    for r_i, row_vals in enumerate(table_rows, start=1):
        for c_i, val in enumerate(row_vals, start=1):
            coord = f"{idx_to_col(c_i)}{r_i}"
            model.set_cell(out_sh, coord, val, recalc=False)
            if r_i == 1:
                model.set_cell_style(out_sh, coord, bold=True, fg_color="#FFFFFF", bg_color="#107C41", h_align="center")
            elif c_i > 1 and isinstance(val, (int, float)) and not isinstance(val, bool):
                model.set_cell_style(out_sh, coord, number_format="#,##0.##")
    model._rebuild_analysis(recalc_all=True)
    model.is_dirty = True
    return out_sh, table_rows
