"""
Replayable Workflow / Macro Recipe Engine (Zero Gimmick, Deterministic Action Pipelines).
Records and replays repeatable cleaning, formatting, and formula-protection steps on any worksheet.
"""

from __future__ import annotations
import copy
from dataclasses import dataclass, field
import json
import os
from typing import Any, Dict, List
from .data_engine import (
    remove_duplicate_rows, replace_in_cells, standardize_office_column, trim_clean_sheet
)
from .formula_parser import idx_to_col
from .portable_config import get_config_path
from .pro_skills import apply_pro_table_theme, apply_wall_street_color_coding


@dataclass
class RecipeStep:
    op: str
    params: Dict[str, Any] = field(default_factory=dict)

    def label(self) -> str:
        op = self.op
        p = self.params
        if op == "trim_clean":
            return "Trim & Clean Whitespace (All Cells)"
        if op == "remove_duplicates":
            col = int(p.get("col", 1))
            return f"Remove Duplicate Rows (Col {idx_to_col(col)})"
        if op == "standardize_column":
            col = int(p.get("col", 1))
            return f"Standardize Col {idx_to_col(col)}: {p.get('mode', 'currency_to_num')}"
        if op == "auto_format_table":
            return "Auto-Format Table Header & Borders"
        if op == "auto_total_row":
            return "Add Auto TOTAL Row (SUM)"
        if op == "protect_all_iferror":
            return "Protect All Formulas with IFERROR"
        if op == "apply_table_theme":
            return f"Apply Pro Table Theme ({p.get('theme', 'ib')})"
        if op == "wall_street_colors":
            return "Apply Wall Street Color Coding"
        if op == "find_replace":
            return f"Find '{p.get('find', '')}' -> '{p.get('replace', '')}'"
        return op


DEFAULT_RECIPES: Dict[str, List[Dict[str, Any]]] = {
    "ERP / CSV Clean & Report Ready": [
        {"op": "trim_clean", "params": {}},
        {"op": "standardize_column", "params": {"col": 1, "mode": "fill_down_blanks"}},
        {"op": "standardize_column", "params": {"col": 1, "mode": "remove_blank_rows"}},
        {"op": "auto_format_table", "params": {}},
        {"op": "protect_all_iferror", "params": {}},
    ],
    "Sales & Finance Cleanup": [
        {"op": "trim_clean", "params": {}},
        {"op": "auto_format_table", "params": {}},
        {"op": "auto_total_row", "params": {}},
        {"op": "protect_all_iferror", "params": {}},
        {"op": "wall_street_colors", "params": {}},
    ],
}


def get_recipes_path() -> str:
    return os.path.join(os.path.dirname(get_config_path()), "autoxsheet_recipes.json")


def load_recipes() -> Dict[str, List[Dict[str, Any]]]:
    path = get_recipes_path()
    legacy_path = os.path.join(os.path.dirname(path), "autoexcel_recipes.json")
    read_path = path if os.path.exists(path) else legacy_path
    out = copy.deepcopy(DEFAULT_RECIPES)
    if os.path.exists(read_path):
        try:
            with open(read_path, "r", encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data, dict):
                for k, v in data.items():
                    if isinstance(k, str) and isinstance(v, list):
                        out[k] = v
        except Exception:
            pass
    return out


def save_recipes(recipes: Dict[str, List[Dict[str, Any]]]) -> None:
    path = get_recipes_path()
    with open(path, "w", encoding="utf-8") as f:
        json.dump(recipes, f, indent=2, ensure_ascii=False)


def run_recipe(model: Any, sheet: str, steps: List[Dict[str, Any]]) -> List[str]:
    """Executes an ordered list of recipe steps deterministically on `sheet` and returns logs."""
    logs: List[str] = []
    for step in steps:
        op = step.get("op", "")
        p = step.get("params") or {}
        if op == "trim_clean":
            cnt = trim_clean_sheet(model, sheet)
            logs.append(f"Trim & Clean: {cnt} cell(s) updated.")
        elif op == "remove_duplicates":
            col = max(1, int(p.get("col", 1)))
            cnt = remove_duplicate_rows(model, sheet, col)
            logs.append(f"Remove Duplicates (Col {idx_to_col(col)}): {cnt} row(s) removed.")
        elif op == "standardize_column":
            col = max(1, int(p.get("col", 1)))
            mode = str(p.get("mode", "proper"))
            cnt = standardize_office_column(model, sheet, col, mode)
            logs.append(f"Standardize Col {idx_to_col(col)} ({mode}): {cnt} item(s).")
        elif op == "auto_format_table":
            model.auto_format_table(sheet)
            logs.append("Auto-Format Table applied.")
        elif op == "auto_total_row":
            cnt = model.auto_create_total_row(sheet)
            logs.append(f"Auto TOTAL Row: {cnt} SUM column(s) added.")
        elif op == "protect_all_iferror":
            cnt = model.protect_all_formulas(sheet)
            logs.append(f"IFERROR Protection: {cnt} formula(s) wrapped.")
        elif op == "apply_table_theme":
            tkey = str(p.get("theme", "ib"))
            apply_pro_table_theme(model, sheet, tkey)
            logs.append(f"Pro Table Theme '{tkey}' applied.")
        elif op == "wall_street_colors":
            cnt = apply_wall_street_color_coding(model, sheet)
            logs.append(f"Wall Street Color Coding: {cnt} cell(s) styled.")
        elif op == "find_replace":
            f_txt = str(p.get("find", ""))
            r_txt = str(p.get("replace", ""))
            mc = bool(p.get("match_case", False))
            if f_txt:
                cnt = replace_in_cells(model, f_txt, r_txt, sheet=sheet, match_case=mc)
                logs.append(f"Replace '{f_txt}' -> '{r_txt}': {cnt} cell(s).")
    return logs
