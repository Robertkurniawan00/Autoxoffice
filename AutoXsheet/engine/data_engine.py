"""
Data Engine: Auto-Pivot Summary Generator, Data Cleaning (Remove Duplicates, Trim),
Find & Replace, and CSV / JSON / HTML Import & Export.
"""

from __future__ import annotations
import csv
from datetime import datetime
import difflib
import html
import ipaddress
import json
import os
import pathlib
import re
import socket
import sqlite3
from typing import Any, Dict, List, Optional, Tuple
import urllib.error
import urllib.parse
import urllib.request
from .formula_parser import idx_to_col
from .accounting_engine import get_country_standard
from .portable_config import load_portable_config


def auto_create_pivot_sheet(
    model: Any,
    source_sheet: str,
    group_col: int,
    value_col: int,
    agg_func: str = "SUM",
    col_field: Optional[int] = None,
) -> str:
    """
    Creates a new live Pivot Summary sheet using Excel formulas:
    - 1D summary (=SUMIF / =COUNTIF / =AVERAGEIF / =MINIFS / =MAXIFS) when col_field is None.
    - 2D Matrix Cross-Tab (=SUMIFS / =AVERAGEIFS / =COUNTIFS / =MINIFS / =MAXIFS) when col_field is given.
    """
    max_r, _ = model.sheet_dims.get(source_sheet, (1, 1))
    g_let = idx_to_col(group_col)
    v_let = idx_to_col(value_col)
    use_2d = col_field is not None and col_field != group_col
    c_let = idx_to_col(col_field) if use_2d else ""

    end_r = 2
    categories: List[Any] = []
    seen = set()
    col_cats: List[Any] = []
    seen_c = set()
    for r in range(2, max_r + 1):
        a_ci = model.cells.get((source_sheet, f"A{r}"))
        if a_ci and isinstance(a_ci.raw, str) and a_ci.raw.strip().lower() in ("total", "grand total", "jumlah"):
            break
        g_ci = model.cells.get((source_sheet, f"{g_let}{r}"))
        if g_ci and (g_ci.raw is not None or g_ci.spill_parent is not None):
            end_r = r
            raw_v = g_ci.cached_value if (g_ci.is_formula or g_ci.spill_parent is not None) else g_ci.raw
            if raw_v is not None:
                val_str = str(raw_v).strip()
                if val_str and val_str not in seen:
                    seen.add(val_str)
                    categories.append(raw_v if isinstance(raw_v, (int, float, bool)) else val_str)
            if use_2d:
                c_ci = model.cells.get((source_sheet, f"{c_let}{r}"))
                if c_ci:
                    raw_c = c_ci.cached_value if (c_ci.is_formula or c_ci.spill_parent is not None) else c_ci.raw
                    if raw_c is not None:
                        c_str = str(raw_c).strip()
                        if c_str and c_str not in seen_c:
                            seen_c.add(c_str)
                            col_cats.append(raw_c if isinstance(raw_c, (int, float, bool)) else c_str)

    pivot_name = _safe_sheet_title(model, f"Pivot_{source_sheet}", "Pivot")
    model.add_sheet(pivot_name)
    g_hdr = model.col_headers.get((source_sheet, group_col)) or f"Col {g_let}"
    v_hdr = model.col_headers.get((source_sheet, value_col)) or f"Col {v_let}"
    sh_prefix = f"'{source_sheet}'!" if re.search(r"[^A-Za-z0-9_]", source_sheet) else f"{source_sheet}!"

    cfg_std = get_country_standard(str(load_portable_config().get("accounting_standard", "INTL")))
    sym = str(cfg_std["symbol"]).strip()
    dec = int(cfg_std["decimals"])
    cur_fmt = f'"{sym} "#,##0' + (".00" if dec >= 2 else "")

    crit_rng = f"{sh_prefix}${g_let}$2:${g_let}${end_r}"
    val_rng = f"{sh_prefix}${v_let}$2:${v_let}${end_r}"
    total_row = len(categories) + 2
    fn = agg_func.upper()

    if use_2d and col_cats:
        c_crit_rng = f"{sh_prefix}${c_let}$2:${c_let}${end_r}"
        model.set_cell(pivot_name, "A1", f"{g_hdr} \\ {model.col_headers.get((source_sheet, col_field)) or f'Col {c_let}'}", recalc=False)
        for j, cc in enumerate(col_cats, start=2):
            c_inp = f"'{cc}" if isinstance(cc, str) and re.fullmatch(r"0\d+|TRUE|FALSE", cc.strip(), re.I) else cc
            model.set_cell(pivot_name, f"{idx_to_col(j)}1", c_inp, recalc=False)
        tot_col_idx = len(col_cats) + 2
        tot_col_let = idx_to_col(tot_col_idx)
        model.set_cell(pivot_name, f"{tot_col_let}1", f"Grand Total ({fn})", recalc=False)

        for idx_cat, cat in enumerate(categories, start=2):
            cat_input = f"'{cat}" if isinstance(cat, str) and re.fullmatch(r"0\d+|TRUE|FALSE", cat.strip(), re.I) else cat
            model.set_cell(pivot_name, f"A{idx_cat}", cat_input, recalc=False)
            for j in range(2, tot_col_idx):
                cl = idx_to_col(j)
                if fn == "AVERAGE":
                    expr = f"=IFERROR(AVERAGEIFS({val_rng}, {crit_rng}, $A{idx_cat}, {c_crit_rng}, {cl}$1), 0)"
                elif fn == "COUNT":
                    expr = f"=COUNTIFS({crit_rng}, $A{idx_cat}, {c_crit_rng}, {cl}$1)"
                elif fn in ("MIN", "MAX"):
                    expr = f"=IFERROR({fn}IFS({val_rng}, {crit_rng}, $A{idx_cat}, {c_crit_rng}, {cl}$1), 0)"
                else:
                    expr = f"=SUMIFS({val_rng}, {crit_rng}, $A{idx_cat}, {c_crit_rng}, {cl}$1)"
                model.set_cell(pivot_name, f"{cl}{idx_cat}", expr, recalc=False)
                model.set_cell_style(pivot_name, f"{cl}{idx_cat}", number_format="#,##0" if fn == "COUNT" else cur_fmt)
            last_c = idx_to_col(tot_col_idx - 1)
            row_agg = "AVERAGE" if fn == "AVERAGE" else ("MIN" if fn == "MIN" else ("MAX" if fn == "MAX" else "SUM"))
            model.set_cell(pivot_name, f"{tot_col_let}{idx_cat}", f"={row_agg}(B{idx_cat}:{last_c}{idx_cat})", recalc=False)
            model.set_cell_style(pivot_name, f"{tot_col_let}{idx_cat}", bold=True, number_format="#,##0" if fn == "COUNT" else cur_fmt)

        if categories:
            model.set_cell(pivot_name, f"A{total_row}", "TOTAL", recalc=False)
            for j in range(2, tot_col_idx + 1):
                cl = idx_to_col(j)
                col_agg = "AVERAGE" if fn == "AVERAGE" else ("MIN" if fn == "MIN" else ("MAX" if fn == "MAX" else "SUM"))
                model.set_cell(pivot_name, f"{cl}{total_row}", f"={col_agg}({cl}2:{cl}{total_row-1})", recalc=False)
            model._rebuild_analysis(recalc_all=True)
            model.auto_format_table(pivot_name)
            b_fmt = "#,##0" if fn == "COUNT" else cur_fmt
            for j in range(1, tot_col_idx + 1):
                cl = idx_to_col(j)
                model.set_cell_style(
                    pivot_name, f"{cl}{total_row}",
                    bold=True, border_top=True, border_bottom="double", bg_color="#F3F2F1",
                    number_format="General" if j == 1 else b_fmt,
                )
        else:
            model._rebuild_analysis(recalc_all=True)
        return pivot_name

    model.set_cell(pivot_name, "A1", g_hdr, recalc=False)
    model.set_cell(pivot_name, "B1", f"{fn} ({v_hdr})", recalc=False)
    model.set_cell(pivot_name, "C1", "Count", recalc=False)
    model.set_cell(pivot_name, "D1", "Share (%)", recalc=False)

    for idx_cat, cat in enumerate(categories, start=2):
        cat_input = f"'{cat}" if isinstance(cat, str) and re.fullmatch(r"0\d+|TRUE|FALSE", cat.strip(), re.I) else cat
        model.set_cell(pivot_name, f"A{idx_cat}", cat_input, recalc=False)
        if fn == "AVERAGE":
            model.set_cell(pivot_name, f"B{idx_cat}", f'=IFERROR(AVERAGEIF({crit_rng}, A{idx_cat}, {val_rng}), 0)', recalc=False)
        elif fn == "COUNT":
            model.set_cell(pivot_name, f"B{idx_cat}", f'=COUNTIF({crit_rng}, A{idx_cat})', recalc=False)
        elif fn in ("MIN", "MAX"):
            model.set_cell(pivot_name, f"B{idx_cat}", f'=IFERROR({fn}IFS({val_rng}, {crit_rng}, A{idx_cat}), 0)', recalc=False)
        else:
            model.set_cell(pivot_name, f"B{idx_cat}", f'=SUMIF({crit_rng}, A{idx_cat}, {val_rng})', recalc=False)
        model.set_cell(pivot_name, f"C{idx_cat}", f'=COUNTIF({crit_rng}, A{idx_cat})', recalc=False)
        model.set_cell(pivot_name, f"D{idx_cat}", f'=IFERROR(B{idx_cat}/$B${total_row}, 0)', recalc=False)
        model.set_cell_style(pivot_name, f"B{idx_cat}", number_format=cur_fmt if fn != "COUNT" else "#,##0")
        model.set_cell_style(pivot_name, f"C{idx_cat}", number_format="#,##0")
        model.set_cell_style(pivot_name, f"D{idx_cat}", number_format="0.0%")

    if categories:
        model.set_cell(pivot_name, f"A{total_row}", "TOTAL", recalc=False)
        model.set_cell(pivot_name, f"B{total_row}", f"=SUM(B2:B{total_row-1})", recalc=False)
        model.set_cell(pivot_name, f"C{total_row}", f"=SUM(C2:C{total_row-1})", recalc=False)
        model.set_cell(pivot_name, f"D{total_row}", f"=SUM(D2:D{total_row-1})", recalc=False)
        model._rebuild_analysis(recalc_all=True)
        model.auto_format_table(pivot_name)
        b_fmt = "#,##0" if fn == "COUNT" else cur_fmt
        for col_let, nfmt in [("A", "General"), ("B", b_fmt), ("C", "#,##0"), ("D", "0.0%")]:
            model.set_cell_style(
                pivot_name, f"{col_let}{total_row}",
                bold=True, border_top=True, border_bottom="double", bg_color="#F3F2F1", number_format=nfmt
            )
    else:
        model._rebuild_analysis(recalc_all=True)

    return pivot_name


def remove_duplicate_rows(model: Any, sheet: str, key_col: int) -> int:
    """Removes duplicate data rows (row >= 2) based on key_col value. Returns count removed."""
    max_r, _ = model.sheet_dims.get(sheet, (1, 1))
    col_let = idx_to_col(key_col)
    seen = set()
    dup_rows: List[int] = []
    for r in range(2, max_r + 1):
        ci = model.cells.get((sheet, f"{col_let}{r}"))
        if not ci or (ci.raw is None and ci.spill_parent is None):
            continue
        raw_v = ci.cached_value if (ci.is_formula or ci.spill_parent is not None) else ci.raw
        if isinstance(raw_v, (int, float)) and not isinstance(raw_v, bool):
            key: Any = ("num", float(raw_v))
        else:
            key = ("str", str(raw_v).strip().lower())
        if key in seen:
            dup_rows.append(r)
        else:
            seen.add(key)

    for r in reversed(dup_rows):
        model.delete_row(sheet, r)
    return len(dup_rows)


def trim_clean_sheet(model: Any, sheet: str) -> int:
    """Trims extra whitespace in all non-formula string cells on the sheet."""
    changed = 0
    for (sh, coord), ci in list(model.cells.items()):
        if sh == sheet and not ci.is_formula and isinstance(ci.raw, str):
            cleaned = " ".join(ci.raw.split())
            if cleaned != ci.raw:
                ci.raw = cleaned
                ci.cached_value = cleaned
                changed += 1
    if changed:
        model.is_dirty = True
        model._rebuild_analysis(recalc_all=True)
    return changed


def find_cells(
    model: Any, query: str, sheet: Optional[str] = None, match_case: bool = False
) -> List[Tuple[str, str]]:
    """Finds all (sheet, coord) matching query in raw formula/value or displayed cached value."""
    if not query:
        return []
    q = query if match_case else query.lower()
    hits: List[Tuple[str, str]] = []
    for sh in model.sheets:
        if sheet and sh != sheet:
            continue
        sh_cells = [ci for (csh, _), ci in model.cells.items() if csh == sh and ci.raw is not None]
        sh_cells.sort(key=lambda x: (x.row, x.col))
        for ci in sh_cells:
            r_str = str(ci.raw)
            v_str = str(ci.cached_value) if ci.cached_value is not None else ""
            hay_r = r_str if match_case else r_str.lower()
            hay_v = v_str if match_case else v_str.lower()
            if q in hay_r or q in hay_v:
                hits.append((sh, ci.coord))
    return hits


def replace_in_cells(
    model: Any, query: str, replacement: str, sheet: Optional[str] = None, match_case: bool = False
) -> int:
    """Replaces query text in matching cells across sheet or entire workbook."""
    if not query:
        return 0
    flags = 0 if match_case else re.IGNORECASE
    pat = re.compile(re.escape(query), flags)
    count = 0
    for (sh, coord), ci in list(model.cells.items()):
        if sheet and sh != sheet:
            continue
        if ci.raw is None:
            continue
        raw_s = str(ci.raw)
        if pat.search(raw_s):
            new_s = pat.sub(replacement, raw_s)
            model.set_cell(sh, coord, new_s)
            count += 1
    return count


def _safe_sheet_title(model: Any, raw_name: str, fallback: str = "Sheet") -> str:
    cleaned = re.sub(r'[\\/?*\[\]:]+', "_", (raw_name or "").strip())[:26] or fallback
    name = cleaned
    i = 2
    while name in model.sheets:
        suffix = f"_{i}"
        name = f"{cleaned[:31 - len(suffix)]}{suffix}"
        i += 1
    return name


def _sheet_prefix(sheet_name: str) -> str:
    return f"'{sheet_name}'!" if re.search(r"[^A-Za-z0-9_]", sheet_name) else f"{sheet_name}!"


def _is_total_marker(model: Any, sheet: str, r: int) -> bool:
    for c_let in ("A", "B"):
        ci = model.cells.get((sheet, f"{c_let}{r}"))
        if ci and isinstance(ci.raw, str) and ci.raw.strip().lower() in ("total", "grand total", "jumlah"):
            return True
    return False


def _read_text_with_fallback(path: str) -> Tuple[str, str]:
    for enc in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
        try:
            with open(path, "r", encoding=enc) as f:
                return f.read(), enc
        except UnicodeDecodeError:
            continue
    with open(path, "r", encoding="utf-8", errors="replace") as f:
        return f.read(), "utf-8"


def _detect_csv_delimiter(sample: str, path: str) -> str:
    if path.lower().endswith(".tsv"):
        return "\t"
    try:
        dialect = csv.Sniffer().sniff(sample[:4096], delimiters=",;\t|")
        return dialect.delimiter
    except Exception:
        first_lines = "\n".join(sample.splitlines()[:5])
        counts = {d: first_lines.count(d) for d in (";", "\t", ",", "|")}
        best = max(counts.items(), key=lambda kv: kv[1])
        return best[0] if best[1] > 0 else ","


def import_csv_to_sheet(model: Any, csv_path: str, sheet_name: Optional[str] = None) -> str:
    """Imports a CSV/TSV file (auto-detecting ; , TAB | delimiters and encoding) into a formatted sheet."""
    name = _safe_sheet_title(model, sheet_name or os.path.splitext(os.path.basename(csv_path))[0], "CSV_Data")
    text, _enc = _read_text_with_fallback(csv_path)
    delim = _detect_csv_delimiter(text, csv_path)
    model.add_sheet(name)
    reader = csv.reader(text.splitlines(), delimiter=delim)
    for r_idx, row in enumerate(reader, start=1):
        for c_idx, val in enumerate(row, start=1):
            if val.strip() != "":
                safe_val = f"'{val}" if val.lstrip().startswith("=") else val
                model.set_cell(name, f"{idx_to_col(c_idx)}{r_idx}", safe_val, recalc=False)
    model._rebuild_analysis(recalc_all=True)
    model.auto_format_table(name)
    return name


def import_json_to_sheet(model: Any, json_path: str, sheet_name: Optional[str] = None) -> str:
    """Imports a JSON array of records (or dict of sheet->records) into sheet(s)."""
    text, _enc = _read_text_with_fallback(json_path)
    payload = json.loads(text)
    if isinstance(payload, dict) and all(isinstance(v, list) for v in payload.values()) and payload:
        first_sh = ""
        for k, rows in payload.items():
            sh = _import_records_list(model, rows, str(k))
            if not first_sh:
                first_sh = sh
        return first_sh
    if isinstance(payload, list):
        base = sheet_name or os.path.splitext(os.path.basename(json_path))[0]
        return _import_records_list(model, payload, base)
    if isinstance(payload, dict):
        base = sheet_name or os.path.splitext(os.path.basename(json_path))[0]
        return _import_records_list(model, [payload], base)
    raise ValueError("JSON harus berupa list of objects atau dictionary tabel.")


def _import_records_list(model: Any, records: List[Any], base_name: str) -> str:
    name = _safe_sheet_title(model, base_name, "JSON_Data")
    model.add_sheet(name)
    dict_rows = [r for r in records if isinstance(r, dict)]
    if dict_rows:
        headers: List[str] = []
        seen = set()
        for row in dict_rows:
            for k in row.keys():
                ks = str(k)
                if ks not in seen:
                    seen.add(ks)
                    headers.append(ks)
        for c_idx, h in enumerate(headers, 1):
            model.set_cell(name, f"{idx_to_col(c_idx)}1", h)
        for r_idx, row in enumerate(dict_rows, 2):
            for c_idx, h in enumerate(headers, 1):
                if h in row and row[h] is not None:
                    v = row[h]
                    model.set_cell(name, f"{idx_to_col(c_idx)}{r_idx}", json.dumps(v, ensure_ascii=False) if isinstance(v, (dict, list)) else v)
    else:
        for r_idx, row in enumerate(records, 1):
            if isinstance(row, list):
                for c_idx, v in enumerate(row, 1):
                    if v is not None:
                        model.set_cell(name, f"{idx_to_col(c_idx)}{r_idx}", v)
            elif row is not None:
                model.set_cell(name, f"A{r_idx}", row)
    model.auto_format_table(name)
    return name


def import_sqlite_to_workbook(model: Any, db_path: str) -> List[str]:
    """Imports every user table in a SQLite database (.db/.sqlite) as a live worksheet."""
    conn = sqlite3.connect(db_path)
    created: List[str] = []
    try:
        cur = conn.cursor()
        cur.execute("SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%'")
        tables = [row[0] for row in cur.fetchall()]
        if not tables:
            raise ValueError("Tidak ada tabel di database SQLite ini.")
        for tbl in tables:
            sh = _safe_sheet_title(model, str(tbl), "DB_Table")
            model.add_sheet(sh)
            safe_id = '"' + str(tbl).replace('"', '""') + '"'
            cur.execute(f"SELECT * FROM {safe_id}")
            cols = [desc[0] for desc in (cur.description or [])]
            for c_idx, col_name in enumerate(cols, 1):
                model.set_cell(sh, f"{idx_to_col(c_idx)}1", col_name)
            for r_idx, row in enumerate(cur.fetchall(), 2):
                for c_idx, val in enumerate(row, 1):
                    if val is not None:
                        model.set_cell(sh, f"{idx_to_col(c_idx)}{r_idx}", val)
            model.auto_format_table(sh)
            created.append(sh)
    finally:
        conn.close()
    return created


def export_workbook_sqlite(model: Any, db_path: str) -> int:
    """Exports every worksheet in the workbook into SQLite tables (.db) atomically."""
    abs_db = os.path.abspath(db_path)
    tmp_db = abs_db + ".tmp"
    if os.path.exists(tmp_db):
        os.remove(tmp_db)
    conn = sqlite3.connect(tmp_db)
    tables_written = 0
    try:
        cur = conn.cursor()
        for sh in model.sheets:
            max_r, max_c = model.sheet_dims.get(sh, (1, 1))
            tbl_name = re.sub(r"[^A-Za-z0-9_]+", "_", sh).strip("_") or f"Sheet_{tables_written + 1}"
            headers: List[str] = []
            seen_cols = set()
            for c in range(1, max_c + 1):
                raw_h = model.col_headers.get((sh, c)) or f"col_{idx_to_col(c)}"
                col_id = re.sub(r"[^A-Za-z0-9_]+", "_", str(raw_h)).strip("_") or f"col_{c}"
                if col_id in seen_cols:
                    col_id = f"{col_id}_{c}"
                seen_cols.add(col_id)
                headers.append(col_id)
            if not headers:
                continue
            cols_sql = ", ".join(f'"{h}" TEXT' for h in headers)
            cur.execute(f'CREATE TABLE "{tbl_name}" ({cols_sql})')
            placeholders = ", ".join("?" for _ in headers)
            for r in range(2, max_r + 1):
                row_vals = []
                has_val = False
                for c in range(1, max_c + 1):
                    ci = model.cells.get((sh, f"{idx_to_col(c)}{r}"))
                    v = (ci.cached_value if (ci and (ci.is_formula or ci.spill_parent)) else (ci.raw if ci else None))
                    if v is not None and str(v) != "":
                        has_val = True
                    row_vals.append(None if v is None else str(v))
                if has_val:
                    cur.execute(f'INSERT INTO "{tbl_name}" VALUES ({placeholders})', row_vals)
            tables_written += 1
        conn.commit()
    finally:
        conn.close()
    os.replace(tmp_db, abs_db)
    return tables_written


def lookup_merge_sheets(
    model: Any,
    target_sheet: str,
    target_key_col: int,
    lookup_sheet: str,
    lookup_key_col: int,
    pull_cols: List[int],
    fuzzy_threshold: float = 1.0,
) -> int:
    """
    1-Click XLOOKUP Merge across sheets: appends selected columns from lookup_sheet
    into target_sheet matched by key column using live =IFERROR(XLOOKUP(...), ""),
    or fuzzy similarity matching when fuzzy_threshold < 1.0.
    """
    if target_sheet not in model.sheets or lookup_sheet not in model.sheets or not pull_cols:
        return 0
    max_r_t, max_c_t = model.sheet_dims.get(target_sheet, (1, 1))
    max_r_l, _ = model.sheet_dims.get(lookup_sheet, (1, 1))
    end_r_t = 1
    for r in range(2, max_r_t + 1):
        if _is_total_marker(model, target_sheet, r):
            break
        end_r_t = r
    end_r_l = max(2, max_r_l)
    sh_p = _sheet_prefix(lookup_sheet)
    t_key_let = idx_to_col(target_key_col)
    l_key_let = idx_to_col(lookup_key_col)

    use_fuzzy = float(fuzzy_threshold) < 0.999
    lookup_rows: List[Tuple[str, int]] = []
    if use_fuzzy:
        for lr in range(2, end_r_l + 1):
            lci = model.cells.get((lookup_sheet, f"{l_key_let}{lr}"))
            lv = (lci.cached_value if (lci and (lci.is_formula or lci.spill_parent is not None)) else (lci.raw if lci else None))
            if lv is not None and str(lv).strip():
                lookup_rows.append((str(lv).strip().lower(), lr))

    written = 0
    dest_col = max_c_t + 1
    for p_col in pull_cols:
        p_let = idx_to_col(p_col)
        dest_let = idx_to_col(dest_col)
        hdr = model.col_headers.get((lookup_sheet, p_col)) or f"{lookup_sheet}_{p_let}"
        model.set_cell(target_sheet, f"{dest_let}1", hdr, recalc=False)
        model.set_cell_style(target_sheet, f"{dest_let}1", bold=True, fg_color="#FFFFFF", bg_color="#107C41", h_align="center")
        for r in range(2, end_r_t + 1):
            key_ci = model.cells.get((target_sheet, f"{t_key_let}{r}"))
            if not key_ci or key_ci.raw is None or str(key_ci.raw).strip() == "":
                continue
            if not use_fuzzy:
                formula = f'=IFERROR(XLOOKUP({t_key_let}{r}, {sh_p}${l_key_let}$2:${l_key_let}${end_r_l}, {sh_p}${p_let}$2:${p_let}${end_r_l}, ""), "")'
                model.set_cell(target_sheet, f"{dest_let}{r}", formula, recalc=False)
                written += 1
            else:
                tv = key_ci.cached_value if (key_ci.is_formula or key_ci.spill_parent is not None) else key_ci.raw
                q_norm = "" if tv is None else str(tv).strip().lower()
                best_ratio, best_lr = 0.0, None
                for l_norm, lr in lookup_rows:
                    if q_norm == l_norm:
                        best_ratio, best_lr = 1.0, lr
                        break
                    ratio = difflib.SequenceMatcher(None, q_norm, l_norm).ratio()
                    if ratio > best_ratio:
                        best_ratio, best_lr = ratio, lr
                if best_lr is not None and best_ratio >= fuzzy_threshold:
                    pci = model.cells.get((lookup_sheet, f"{p_let}{best_lr}"))
                    pv = (pci.cached_value if (pci and (pci.is_formula or pci.spill_parent is not None)) else (pci.raw if pci else ""))
                    model.set_cell(target_sheet, f"{dest_let}{r}", "" if pv is None else pv, recalc=False)
                    written += 1
        dest_col += 1
    model._rebuild_analysis(recalc_all=True)
    return written


def reconcile_two_sheets(
    model: Any,
    sheet_a: str,
    key_col_a: int,
    val_col_a: int,
    sheet_b: str,
    key_col_b: int,
    val_col_b: int,
) -> str:
    """
    Compares two tables (e.g. Invoice vs Bank Statement) by key & amount and creates
    a live Reconcile_Diff worksheet classifying MATCH, DIFF, ONLY_IN_A, ONLY_IN_B.
    """
    def _collect_map(sh: str, k_col: int, v_col: int) -> Dict[str, Tuple[str, Optional[float]]]:
        max_r, _ = model.sheet_dims.get(sh, (1, 1))
        k_let, v_let = idx_to_col(k_col), idx_to_col(v_col)
        out: Dict[str, Tuple[str, Optional[float]]] = {}
        for r in range(2, max_r + 1):
            if _is_total_marker(model, sh, r):
                break
            k_ci = model.cells.get((sh, f"{k_let}{r}"))
            if not k_ci or k_ci.raw is None:
                continue
            k_raw = str(k_ci.cached_value if k_ci.is_formula else k_ci.raw).strip()
            if not k_raw:
                continue
            norm = k_raw.lower()
            v_ci = model.cells.get((sh, f"{v_let}{r}"))
            v_raw = (v_ci.cached_value if (v_ci and v_ci.is_formula) else (v_ci.raw if v_ci else None))
            num_val: Optional[float] = None
            if isinstance(v_raw, (int, float)) and not isinstance(v_raw, bool):
                num_val = float(v_raw)
            else:
                num_val = _parse_office_currency(str(v_raw)) if v_raw is not None else None
            if norm in out and num_val is not None:
                prev_label, prev_num = out[norm]
                out[norm] = (prev_label, (prev_num or 0.0) + num_val)
            else:
                out[norm] = (k_raw, num_val)
        return out

    map_a = _collect_map(sheet_a, key_col_a, val_col_a)
    map_b = _collect_map(sheet_b, key_col_b, val_col_b)
    all_keys = list(dict.fromkeys(list(map_a.keys()) + list(map_b.keys())))

    rec_sh = _safe_sheet_title(model, "Reconcile_Diff", "Reconcile")
    model.add_sheet(rec_sh)
    headers = ["Key / ID", f"{sheet_a} Value", f"{sheet_b} Value", "Variance (A-B)", "Status"]
    for c_idx, h in enumerate(headers, 1):
        model.set_cell(rec_sh, f"{idx_to_col(c_idx)}1", h)

    for idx_k, norm_k in enumerate(all_keys, start=2):
        disp_k = map_a[norm_k][0] if norm_k in map_a else map_b[norm_k][0]
        va = map_a[norm_k][1] if norm_k in map_a else None
        vb = map_b[norm_k][1] if norm_k in map_b else None
        model.set_cell(rec_sh, f"A{idx_k}", disp_k)
        if va is not None:
            model.set_cell(rec_sh, f"B{idx_k}", va)
            model.set_cell_style(rec_sh, f"B{idx_k}", number_format="#,##0.00")
        if vb is not None:
            model.set_cell(rec_sh, f"C{idx_k}", vb)
            model.set_cell_style(rec_sh, f"C{idx_k}", number_format="#,##0.00")
        model.set_cell(rec_sh, f"D{idx_k}", f'=IF(OR(B{idx_k}="",C{idx_k}=""), "", B{idx_k}-C{idx_k})')
        model.set_cell_style(rec_sh, f"D{idx_k}", number_format="#,##0.00")
        model.set_cell(
            rec_sh,
            f"E{idx_k}",
            f'=IF(AND(B{idx_k}="",C{idx_k}<>""),"ONLY_IN_B",IF(AND(B{idx_k}<>"",C{idx_k}=""),"ONLY_IN_A",IF(ABS(D{idx_k})<0.01,"MATCH","DIFF")))',
        )
        status_ci = model.cells.get((rec_sh, f"E{idx_k}"))
        st_txt = str(status_ci.cached_value if status_ci else "")
        if st_txt == "MATCH":
            model.set_cell_style(rec_sh, f"E{idx_k}", fg_color="#006100", bg_color="#C6EFCE", bold=True, h_align="center")
        elif st_txt == "DIFF":
            model.set_cell_style(rec_sh, f"E{idx_k}", fg_color="#9C6500", bg_color="#FFEB9C", bold=True, h_align="center")
        else:
            model.set_cell_style(rec_sh, f"E{idx_k}", fg_color="#9C0006", bg_color="#FFC7CE", bold=True, h_align="center")

    model.auto_format_table(rec_sh)
    if all_keys:
        tot_r = len(all_keys) + 2
        model.set_cell(rec_sh, f"A{tot_r}", "TOTAL")
        model.set_cell(rec_sh, f"B{tot_r}", f"=SUM(B2:B{tot_r - 1})")
        model.set_cell(rec_sh, f"C{tot_r}", f"=SUM(C2:C{tot_r - 1})")
        model.set_cell(rec_sh, f"D{tot_r}", f"=B{tot_r}-C{tot_r}")
        for cl in ("A", "B", "C", "D"):
            model.set_cell_style(rec_sh, f"{cl}{tot_r}", bold=True, border_top=True, border_bottom="double", bg_color="#F3F2F1", number_format="#,##0.00" if cl != "A" else "General")
    return rec_sh


def split_sheet_by_column(model: Any, source_sheet: str, group_col: int) -> List[str]:
    """Splits rows in source_sheet into separate formatted worksheets grouped by column values."""
    if source_sheet not in model.sheets:
        return []
    max_r, max_c = model.sheet_dims.get(source_sheet, (1, 1))
    g_let = idx_to_col(group_col)
    groups: Dict[str, List[int]] = {}
    for r in range(2, max_r + 1):
        if _is_total_marker(model, source_sheet, r):
            break
        g_ci = model.cells.get((source_sheet, f"{g_let}{r}"))
        val = str(g_ci.cached_value if (g_ci and g_ci.is_formula) else (g_ci.raw if g_ci else "")).strip() or "Other"
        groups.setdefault(val, []).append(r)

    created: List[str] = []
    for g_val, row_nums in groups.items():
        sh = _safe_sheet_title(model, g_val, "Group")
        model.add_sheet(sh)
        for c in range(1, max_c + 1):
            h_ci = model.cells.get((source_sheet, f"{idx_to_col(c)}1"))
            if h_ci and h_ci.raw is not None:
                model.set_cell(sh, f"{idx_to_col(c)}1", h_ci.raw)
        for dest_r, src_r in enumerate(row_nums, 2):
            for c in range(1, max_c + 1):
                src_ci = model.cells.get((source_sheet, f"{idx_to_col(c)}{src_r}"))
                if src_ci and src_ci.raw is not None:
                    v = src_ci.cached_value if src_ci.is_formula else src_ci.raw
                    model.set_cell(sh, f"{idx_to_col(c)}{dest_r}", v)
                    if src_ci.style.number_format and src_ci.style.number_format != "General":
                        model.set_cell_style(sh, f"{idx_to_col(c)}{dest_r}", number_format=src_ci.style.number_format)
        model.auto_format_table(sh)
        created.append(sh)
    return created


def consolidate_sheets(model: Any, sheet_names: Optional[List[str]] = None, dest_name: str = "Consolidated") -> str:
    """Combines rows from multiple sheets into one master sheet with a Source_Sheet column."""
    targets = [sh for sh in (sheet_names or model.sheets) if sh in model.sheets]
    out_sh = _safe_sheet_title(model, dest_name, "Consolidated")
    model.add_sheet(out_sh)
    all_headers: List[str] = []
    seen = set()
    for sh in targets:
        _mr, mc = model.sheet_dims.get(sh, (1, 1))
        for c in range(1, mc + 1):
            h = str(model.col_headers.get((sh, c)) or f"Col_{idx_to_col(c)}")
            if h not in seen:
                seen.add(h)
                all_headers.append(h)

    model.set_cell(out_sh, "A1", "Source_Sheet")
    for c_idx, h in enumerate(all_headers, 2):
        model.set_cell(out_sh, f"{idx_to_col(c_idx)}1", h)

    dest_r = 2
    for sh in targets:
        mr, mc = model.sheet_dims.get(sh, (1, 1))
        col_map = {str(model.col_headers.get((sh, c)) or f"Col_{idx_to_col(c)}"): c for c in range(1, mc + 1)}
        for r in range(2, mr + 1):
            if _is_total_marker(model, sh, r):
                break
            row_has = False
            for c_idx, h in enumerate(all_headers, 2):
                src_c = col_map.get(h)
                if not src_c:
                    continue
                ci = model.cells.get((sh, f"{idx_to_col(src_c)}{r}"))
                if ci and ci.raw is not None:
                    v = ci.cached_value if ci.is_formula else ci.raw
                    model.set_cell(out_sh, f"{idx_to_col(c_idx)}{dest_r}", v)
                    row_has = True
            if row_has:
                model.set_cell(out_sh, f"A{dest_r}", sh)
                dest_r += 1
    model.auto_format_table(out_sh)
    return out_sh


def _parse_office_currency(raw: str) -> Optional[float]:
    s = (raw or "").strip()
    if not s:
        return None
    neg = False
    if s.startswith("(") and s.endswith(")"):
        neg = True
        s = s[1:-1].strip()
    if s.startswith("-"):
        neg = True
        s = s[1:].strip()
    s = re.sub(r"(?i)(idr|rp\.?|usd|eur|sgd|rm|\$|€|£|,-)", "", s).strip()
    s = re.sub(r"\s+", "", s)
    if not re.match(r"^[0-9.,]+$", s):
        return None
    if "." in s and "," in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "." in s:
        parts = s.split(".")
        if len(parts) > 2 or (len(parts) == 2 and len(parts[1]) == 3 and len(parts[0]) >= 1):
            s = s.replace(".", "")
    elif "," in s:
        parts = s.split(",")
        if len(parts) > 2 or (len(parts) == 2 and len(parts[1]) == 3 and len(parts[0]) >= 1):
            s = s.replace(",", "")
        else:
            s = s.replace(",", ".")
    try:
        val = float(s)
        return -val if neg else val
    except ValueError:
        return None


_ID_MONTHS = {
    "januari": "01", "jan": "01", "februari": "02", "feb": "02", "maret": "03", "mar": "03",
    "april": "04", "apr": "04", "mei": "05", "may": "05", "juni": "06", "jun": "06",
    "juli": "07", "jul": "07", "agustus": "08", "agu": "08", "aug": "08",
    "september": "09", "sep": "09", "oktober": "10", "okt": "10", "oct": "10",
    "november": "11", "nov": "11", "desember": "12", "des": "12", "dec": "12",
}


def _normalize_office_date(raw: str) -> Optional[str]:
    s = " ".join((raw or "").strip().split())
    if not s:
        return None
    m_named = re.match(r"^(\d{1,2})[\s\-/]([A-Za-z]+)[\s\-/](\d{2,4})$", s)
    if m_named:
        d, mon_s, y = int(m_named.group(1)), m_named.group(2).lower(), m_named.group(3)
        if mon_s in _ID_MONTHS:
            yr = int(y) + 2000 if len(y) == 2 else int(y)
            try:
                return datetime(yr, int(_ID_MONTHS[mon_s]), d).strftime("%Y-%m-%d")
            except ValueError:
                return None
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%d/%m/%Y", "%d-%m-%Y", "%d.%m.%Y", "%m/%d/%Y", "%d-%m-%y", "%d/%m/%y"):
        try:
            return datetime.strptime(s, fmt).strftime("%Y-%m-%d")
        except ValueError:
            continue
    return None


def standardize_office_column(model: Any, sheet: str, col_idx: int, mode: str) -> int:
    """
    Real one-click data cleaning & standardization for messy office exports:
    modes: proper, upper, lower, currency_to_num, normalize_date, fill_down_blanks, mask_pii, remove_blank_rows.
    """
    if sheet not in model.sheets:
        return 0
    max_r, max_c = model.sheet_dims.get(sheet, (1, 1))
    col_let = idx_to_col(col_idx)
    changed = 0

    if mode == "remove_blank_rows":
        blank_rows = []
        for r in range(2, max_r + 1):
            has_any = any(
                (ci := model.cells.get((sheet, f"{idx_to_col(c)}{r}"))) is not None
                and ci.raw is not None and str(ci.raw).strip() != ""
                for c in range(1, max_c + 1)
            )
            if not has_any:
                blank_rows.append(r)
        for r in reversed(blank_rows):
            model.delete_row(sheet, r)
        return len(blank_rows)

    last_val: Any = None
    for r in range(2, max_r + 1):
        if _is_total_marker(model, sheet, r):
            break
        coord = f"{col_let}{r}"
        ci = model.cells.get((sheet, coord))
        if mode == "fill_down_blanks":
            has_row_data = any(
                (rc := model.cells.get((sheet, f"{idx_to_col(c)}{r}"))) is not None and rc.raw is not None and str(rc.raw).strip() != ""
                for c in range(1, max_c + 1)
            )
            if ci and ci.raw is not None and str(ci.raw).strip() != "":
                last_val = ci.raw
            elif has_row_data and last_val is not None:
                model.set_cell(sheet, coord, last_val)
                changed += 1
            continue

        if not ci or ci.is_formula or ci.raw is None:
            continue
        raw_str = str(ci.raw)
        if mode == "proper":
            new_v = " ".join(raw_str.split()).title()
            if new_v != raw_str:
                model.set_cell(sheet, coord, new_v)
                changed += 1
        elif mode == "upper":
            new_v = raw_str.upper()
            if new_v != raw_str:
                model.set_cell(sheet, coord, new_v)
                changed += 1
        elif mode == "lower":
            new_v = raw_str.lower()
            if new_v != raw_str:
                model.set_cell(sheet, coord, new_v)
                changed += 1
        elif mode == "currency_to_num":
            num = _parse_office_currency(raw_str)
            if num is not None:
                val_out = int(num) if abs(num - round(num)) < 1e-9 else round(num, 4)
                model.set_cell(sheet, coord, val_out)
                model.set_cell_style(sheet, coord, number_format="#,##0")
                changed += 1
        elif mode == "normalize_date":
            norm_d = _normalize_office_date(raw_str)
            if norm_d and norm_d != raw_str:
                model.set_cell(sheet, coord, norm_d)
                changed += 1
        elif mode == "mask_pii":
            s = raw_str.strip()
            if len(s) >= 7:
                masked = s[:4] + ("*" * (len(s) - 7)) + s[-3:]
                model.set_cell(sheet, coord, masked)
                changed += 1

    return changed


def export_sheet_csv(model: Any, sheet: str, path: str) -> None:
    max_r, max_c = model.sheet_dims.get(sheet, (1, 1))
    with open(path, "w", encoding="utf-8-sig", newline="") as f:
        writer = csv.writer(f)
        for r in range(1, max_r + 1):
            row_vals = []
            for c in range(1, max_c + 1):
                ci = model.cells.get((sheet, f"{idx_to_col(c)}{r}"))
                val = (ci.cached_value if (ci.is_formula or ci.spill_parent is not None) else ci.raw) if ci else ""
                row_vals.append("" if val is None else val)
            writer.writerow(row_vals)


def export_workbook_json(model: Any, path: str) -> None:
    payload = {}
    for sh in model.sheets:
        max_r, max_c = model.sheet_dims.get(sh, (1, 1))
        has_header = any((sh, c) in model.col_headers for c in range(1, max_c + 1))
        start_r = 2 if (has_header and max_r >= 2) else 1
        col_keys: List[str] = []
        used_keys = set()
        for c in range(1, max_c + 1):
            base_k = model.col_headers.get((sh, c)) or idx_to_col(c)
            k = base_k if base_k not in used_keys else f"{base_k}_{idx_to_col(c)}"
            used_keys.add(k)
            col_keys.append(k)
        rows = []
        for r in range(start_r, max_r + 1):
            row_dict = {}
            for c in range(1, max_c + 1):
                ci = model.cells.get((sh, f"{idx_to_col(c)}{r}"))
                if ci and (ci.raw is not None or ci.spill_parent is not None):
                    val = ci.cached_value if (ci.is_formula or ci.spill_parent is not None) else ci.raw
                    if val is not None:
                        row_dict[col_keys[c - 1]] = val
            if row_dict:
                rows.append(row_dict)
        payload[sh] = rows
    with open(path, "w", encoding="utf-8") as f:
        json.dump(payload, f, indent=2, default=str, ensure_ascii=False)


def export_sheet_html(model: Any, sheet: str, path: str) -> None:
    max_r, max_c = model.sheet_dims.get(sheet, (1, 1))
    lines = [
        "<!DOCTYPE html><html><head><meta charset='utf-8'>",
        f"<title>{html.escape(sheet)}</title>",
        "<style>body{font-family:'Segoe UI',sans-serif;padding:20px;}table{border-collapse:collapse;}th,td{border:1px solid #d4d4d4;padding:6px 10px;}th{background:#107C41;color:#fff;}</style>",
        f"</head><body><h2>{html.escape(sheet)}</h2><table>",
    ]
    for r in range(1, max_r + 1):
        tag = "th" if r == 1 else "td"
        cells_html = []
        for c in range(1, max_c + 1):
            ci = model.cells.get((sheet, f"{idx_to_col(c)}{r}"))
            val = (ci.cached_value if (ci.is_formula or ci.spill_parent is not None) else ci.raw) if ci else ""
            cells_html.append(f"<{tag}>{html.escape('' if val is None else str(val))}</{tag}>")
        lines.append(f"<tr>{''.join(cells_html)}</tr>")
    lines.append("</table></body></html>")
    with open(path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))


def unpivot_sheet(
    model: Any,
    source_sheet: str,
    id_cols: List[int],
    var_name: str = "Attribute",
    val_name: str = "Value",
    dest_sheet: Optional[str] = None,
    skip_blanks: bool = True,
) -> str:
    """Power Query-style Unpivot: converts wide value columns into tall (ID..., Attribute, Value) rows."""
    if source_sheet not in model.sheets:
        raise ValueError(f"Sheet tidak ditemukan: {source_sheet}")
    max_r, max_c = model.sheet_dims.get(source_sheet, (1, 1))
    id_set = set(id_cols)
    ordered_ids = [c for c in id_cols if 1 <= c <= max_c]
    val_cols = [c for c in range(1, max_c + 1) if c not in id_set]
    if not val_cols:
        raise ValueError("Tidak ada kolom nilai yang bisa di-unpivot.")

    out_sh = _safe_sheet_title(model, dest_sheet or f"Unpivot_{source_sheet}", "Unpivot")
    model.add_sheet(out_sh)

    headers = [model.col_headers.get((source_sheet, c)) or f"Col_{idx_to_col(c)}" for c in ordered_ids]
    headers.extend([var_name or "Attribute", val_name or "Value"])
    for c_i, h in enumerate(headers, 1):
        model.set_cell(out_sh, f"{idx_to_col(c_i)}1", h, recalc=False)

    out_r = 2
    for r in range(2, max_r + 1):
        if _is_total_marker(model, source_sheet, r):
            break
        id_vals = []
        for ic in ordered_ids:
            ici = model.cells.get((source_sheet, f"{idx_to_col(ic)}{r}"))
            iv = (ici.cached_value if (ici and (ici.is_formula or ici.spill_parent is not None)) else (ici.raw if ici else None))
            id_vals.append("" if iv is None else iv)
        for vc in val_cols:
            vci = model.cells.get((source_sheet, f"{idx_to_col(vc)}{r}"))
            vv = (vci.cached_value if (vci and (vci.is_formula or vci.spill_parent is not None)) else (vci.raw if vci else None))
            if skip_blanks and (vv is None or (isinstance(vv, str) and vv.strip() == "")):
                continue
            attr = model.col_headers.get((source_sheet, vc)) or idx_to_col(vc)
            row_vals = id_vals + [attr, "" if vv is None else vv]
            for c_i, rv in enumerate(row_vals, 1):
                model.set_cell(out_sh, f"{idx_to_col(c_i)}{out_r}", rv, recalc=False)
            out_r += 1

    model._rebuild_analysis(recalc_all=True)
    model.auto_format_table(out_sh)
    return out_sh


def combine_folder_files(
    model: Any,
    folder_path: str,
    file_filter: str = "all",
    dest_sheet: str = "Combined_Folder",
) -> Tuple[str, int]:
    """Combines all .csv/.tsv/.xlsx files in a folder into one master table with Source_File tracking."""
    if not os.path.isdir(folder_path):
        raise ValueError(f"Folder tidak ditemukan: {folder_path}")

    allowed_exts = {".csv", ".tsv", ".xlsx"}
    if file_filter == "csv":
        allowed_exts = {".csv", ".tsv"}
    elif file_filter == "xlsx":
        allowed_exts = {".xlsx"}

    files = [
        fn for fn in sorted(os.listdir(folder_path))
        if os.path.isfile(os.path.join(folder_path, fn))
        and os.path.splitext(fn)[1].lower() in allowed_exts
        and not fn.startswith("~$")
    ]
    if not files:
        raise ValueError("Tidak ada file CSV/TSV/XLSX yang ditemukan di folder tersebut.")

    all_headers: List[str] = ["Source_File"]
    seen_hdr = {"Source_File"}
    records: List[Dict[str, Any]] = []

    for fn in files:
        fpath = os.path.join(folder_path, fn)
        ext = os.path.splitext(fn)[1].lower()
        rows_raw: List[List[Any]] = []
        if ext in (".csv", ".tsv"):
            txt, _enc = _read_text_with_fallback(fpath)
            delim = _detect_csv_delimiter(txt, fpath)
            for row in csv.reader(txt.splitlines(), delimiter=delim):
                if any(str(x).strip() != "" for x in row):
                    rows_raw.append([f"'{x}" if isinstance(x, str) and x.lstrip().startswith("=") else x for x in row])
        elif ext == ".xlsx":
            import openpyxl
            wb_ext = openpyxl.load_workbook(fpath, data_only=True, read_only=True)
            try:
                ws_ext = wb_ext.active
                for row in ws_ext.iter_rows(values_only=True):
                    if any(x is not None and str(x).strip() != "" for x in row):
                        rows_raw.append(["" if x is None else x for x in row])
            finally:
                wb_ext.close()

        if len(rows_raw) < 1:
            continue
        file_hdrs = [str(h).strip() or f"Col_{i}" for i, h in enumerate(rows_raw[0], 1)]
        for fh in file_hdrs:
            if fh not in seen_hdr:
                seen_hdr.add(fh)
                all_headers.append(fh)
        for data_row in rows_raw[1:]:
            rec: Dict[str, Any] = {"Source_File": fn}
            for i, fh in enumerate(file_hdrs):
                if i < len(data_row) and data_row[i] not in (None, ""):
                    rec[fh] = data_row[i]
            records.append(rec)

    out_sh = _safe_sheet_title(model, dest_sheet, "Combined_Folder")
    model.add_sheet(out_sh)
    for c_i, h in enumerate(all_headers, 1):
        model.set_cell(out_sh, f"{idx_to_col(c_i)}1", h, recalc=False)
    for r_i, rec in enumerate(records, 2):
        for c_i, h in enumerate(all_headers, 1):
            if h in rec:
                model.set_cell(out_sh, f"{idx_to_col(c_i)}{r_i}", rec[h], recalc=False)
    model._rebuild_analysis(recalc_all=True)
    model.auto_format_table(out_sh)
    return out_sh, len(files)


def compare_sheets_diff(
    model: Any,
    sheet_a: str,
    sheet_b: str,
    dest_sheet: Optional[str] = None,
) -> Tuple[str, Dict[str, int]]:
    """Spreadsheet Inquire-style cell-by-cell comparison between two sheets (values + formulas)."""
    if sheet_a not in model.sheets or sheet_b not in model.sheets:
        raise ValueError("Kedua sheet harus tersedia dalam workbook.")

    keys_a = {c: ci for (sh, c), ci in model.cells.items() if sh == sheet_a and (ci.raw is not None or ci.spill_parent is not None)}
    keys_b = {c: ci for (sh, c), ci in model.cells.items() if sh == sheet_b and (ci.raw is not None or ci.spill_parent is not None)}
    all_coords = sorted(
        set(keys_a.keys()) | set(keys_b.keys()),
        key=lambda coord: (
            (keys_a.get(coord) or keys_b.get(coord)).row,
            (keys_a.get(coord) or keys_b.get(coord)).col,
        ),
    )

    out_sh = _safe_sheet_title(model, dest_sheet or f"Diff_{sheet_a[:10]}_{sheet_b[:10]}", "Sheet_Diff")
    model.add_sheet(out_sh)
    headers = ["Cell", f"{sheet_a} Value", f"{sheet_a} Formula", f"{sheet_b} Value", f"{sheet_b} Formula", "Diff Status"]
    for c_i, h in enumerate(headers, 1):
        model.set_cell(out_sh, f"{idx_to_col(c_i)}1", h, recalc=False)

    stats = {"modified": 0, "only_in_a": 0, "only_in_b": 0, "same": 0}
    out_r = 2
    for coord in all_coords:
        ca = keys_a.get(coord)
        cb = keys_b.get(coord)
        va = (ca.cached_value if (ca and (ca.is_formula or ca.spill_parent is not None)) else (ca.raw if ca else None))
        vb = (cb.cached_value if (cb and (cb.is_formula or cb.spill_parent is not None)) else (cb.raw if cb else None))
        fa = str(ca.raw) if (ca and ca.is_formula) else ""
        fb = str(cb.raw) if (cb and cb.is_formula) else ""

        if ca and not cb:
            status = f"ONLY_IN_{sheet_a}"
            stats["only_in_a"] += 1
            bg, fg = "#FFF2CC", "#7F6000"
        elif cb and not ca:
            status = f"ONLY_IN_{sheet_b}"
            stats["only_in_b"] += 1
            bg, fg = "#D9E1F2", "#1F4E78"
        elif va != vb or fa != fb:
            status = "MODIFIED"
            stats["modified"] += 1
            bg, fg = "#FFC7CE", "#9C0006"
        else:
            stats["same"] += 1
            continue

        row_vals = [
            coord,
            "" if va is None else va,
            fa,
            "" if vb is None else vb,
            fb,
            status,
        ]
        for c_i, rv in enumerate(row_vals, 1):
            model.set_cell(out_sh, f"{idx_to_col(c_i)}{out_r}", f"'{rv}" if isinstance(rv, str) and rv.startswith("=") else rv, recalc=False)
        model.set_cell_style(out_sh, f"F{out_r}", bold=True, bg_color=bg, fg_color=fg)
        out_r += 1

    model._rebuild_analysis(recalc_all=True)
    model.auto_format_table(out_sh)
    return out_sh, stats


# ======================================================================
# LIVE REST/JSON CONNECTOR, SQL QUERY ON WORKBOOK, FUZZY DEDUP & BATCH UTILS
# ======================================================================

def _flatten_record(obj: Any, prefix: str = "") -> Dict[str, Any]:
    out: Dict[str, Any] = {}
    if isinstance(obj, dict):
        for k, v in obj.items():
            key = f"{prefix}.{k}" if prefix else str(k)
            if isinstance(v, dict):
                out.update(_flatten_record(v, key))
            elif isinstance(v, list):
                out[key] = ", ".join(str(x) for x in v[:12])
            else:
                out[key] = v
    else:
        out[prefix or "Value"] = obj
    return out


_MAX_HTTP_BYTES = 10 * 1024 * 1024


def _validate_external_url(url: str) -> str:
    clean_url = (url or "").strip()
    parsed = urllib.parse.urlparse(clean_url)
    if parsed.scheme.lower() not in ("http", "https") or not parsed.hostname:
        raise ValueError("URL must start with http:// or https:// and include a valid host.")
    host = parsed.hostname.lower()
    if host in ("localhost", "ip6-localhost") or host.endswith(".local"):
        raise ValueError("Blocked access to loopback/local hostnames.")
    try:
        ip_obj = ipaddress.ip_address(host)
        if ip_obj.is_private or ip_obj.is_loopback or ip_obj.is_link_local or ip_obj.is_reserved or ip_obj.is_multicast:
            raise ValueError(f"Blocked access to private/internal IP address: {host}")
    except ValueError as ve:
        if "Blocked access" in str(ve):
            raise
        try:
            infos = socket.getaddrinfo(host, parsed.port or (443 if parsed.scheme == "https" else 80), type=socket.SOCK_STREAM)
            for _fam, _tp, _pr, _cn, sockaddr in infos:
                addr = ipaddress.ip_address(sockaddr[0])
                if addr.is_private or addr.is_loopback or addr.is_link_local or addr.is_reserved or addr.is_multicast:
                    raise ValueError(f"Blocked external request resolving to private/internal IP: {addr}")
        except OSError:
            pass
    return clean_url


class _SafeRedirectHandler(urllib.request.HTTPRedirectHandler):
    def redirect_request(self, req, fp, code, msg, headers, newurl):
        _validate_external_url(newurl)
        return super().redirect_request(req, fp, code, msg, headers, newurl)


def _sql_readonly_authorizer(action: int, arg1: Optional[str], arg2: Optional[str], dbname: Optional[str], source: Optional[str]) -> int:
    allowed = {sqlite3.SQLITE_SELECT, sqlite3.SQLITE_READ, sqlite3.SQLITE_FUNCTION}
    return sqlite3.SQLITE_OK if action in allowed else sqlite3.SQLITE_DENY


def import_rest_api_to_sheet(
    model: Any,
    url: str = "",
    json_text: str = "",
    headers: Optional[Dict[str, str]] = None,
    sheet_name: str = "Web_Data",
    timeout: float = 15.0,
) -> str:
    """
    Data Fetcher / Web JSON Connector: pulls JSON from an HTTP/HTTPS REST endpoint
    (or parses provided JSON payload), unwraps data/items/results, flattens nested keys,
    and imports cleanly as a structured AutoXsheet table.
    """
    raw_txt = (json_text or "").strip()
    if not raw_txt:
        clean_url = _validate_external_url(url)
        req = urllib.request.Request(
            clean_url,
            headers={**(headers or {}), "Accept": "application/json", "User-Agent": "AutoXsheet/1.0"},
            method="GET",
        )
        opener = urllib.request.build_opener(_SafeRedirectHandler())
        with opener.open(req, timeout=timeout) as resp:
            blob = resp.read(_MAX_HTTP_BYTES + 1)
            if len(blob) > _MAX_HTTP_BYTES:
                raise ValueError("REST response exceeded 10 MB safety limit.")
            raw_txt = blob.decode("utf-8", errors="replace")

    payload = json.loads(raw_txt)
    if isinstance(payload, dict):
        for wrapper in ("data", "items", "results", "records", "rows", "value", "entries"):
            if isinstance(payload.get(wrapper), list):
                payload = payload[wrapper]
                break
        else:
            payload = [payload]
    if not isinstance(payload, list) or not payload:
        raise ValueError("REST/JSON response did not contain any records.")

    flat_records = [_flatten_record(item) for item in payload]
    return _import_records_list(model, flat_records, sheet_name)


def execute_readonly_sql(
    model: Any,
    sql_query: str,
    db_path: str = "",
) -> Tuple[List[str], List[Tuple[Any, ...]]]:
    """Execute a read-only single-statement SELECT/WITH query over workbook sheets or a local SQLite DB."""
    q = (sql_query or "").strip()
    if not q:
        raise ValueError("SQL query cannot be empty.")
    q_check = q.rstrip(";").strip()
    if ";" in q_check or not re.match(r"^(SELECT|WITH)\b", q_check, re.I):
        raise ValueError("Only single-statement SELECT or WITH queries are permitted.")

    if db_path:
        if not os.path.exists(db_path):
            raise FileNotFoundError(f"SQLite database not found: {db_path}")
        uri = pathlib.Path(db_path).resolve().as_uri() + "?mode=ro"
        conn = sqlite3.connect(uri, uri=True)
    else:
        conn = sqlite3.connect(":memory:")

    try:
        if not db_path:
            for sh in model.sheets:
                max_r, max_c = model.sheet_dims.get(sh, (1, 1))
                col_names: List[str] = []
                seen: Dict[str, int] = {}
                for c in range(1, max_c + 1):
                    raw_h = model.col_headers.get((sh, c)) or f"Col_{idx_to_col(c)}"
                    clean_h = re.sub(r"\W+", "_", str(raw_h).strip()).strip("_") or f"Col_{c}"
                    if clean_h in seen:
                        seen[clean_h] += 1
                        clean_h = f"{clean_h}_{seen[clean_h]}"
                    else:
                        seen[clean_h] = 1
                    col_names.append(clean_h)
                q_table = '"' + sh.replace('"', '""') + '"'
                col_defs = ", ".join(f'"{cn}"' for cn in col_names)
                conn.execute(f"CREATE TABLE {q_table} ({col_defs})")
                placeholders = ", ".join("?" for _ in col_names)
                for r in range(2, max_r + 1):
                    if _is_total_marker(model, sh, r):
                        continue
                    vals = []
                    any_val = False
                    for c in range(1, max_c + 1):
                        ci = model.cells.get((sh, f"{idx_to_col(c)}{r}"))
                        v = None
                        if ci:
                            v = ci.cached_value if (ci.is_formula or ci.spill_parent is not None) else ci.raw
                        if v is not None and v != "":
                            any_val = True
                        vals.append(v)
                    if any_val:
                        conn.execute(f"INSERT INTO {q_table} VALUES ({placeholders})", vals)

        conn.set_authorizer(_sql_readonly_authorizer)
        cur = conn.execute(q_check)
        if cur.description is None:
            raise ValueError("SQL statement did not return rows (use SELECT / WITH).")
        cols = [d[0] for d in cur.description]
        rows = cur.fetchall()
        return cols, rows
    finally:
        conn.close()


def run_sql_on_workbook(
    model: Any,
    sql_query: str,
    db_path: str = "",
    dest_sheet: str = "",
) -> Tuple[str, List[str], int]:
    """Execute read-only SQL query and write results to a new sheet."""
    cols, rows = execute_readonly_sql(model, sql_query, db_path=db_path)

    out_sh = _safe_sheet_title(model, dest_sheet or "SQL_Result", "SQL_Result")
    model.add_sheet(out_sh)
    for c_i, col_nm in enumerate(cols, 1):
        model.set_cell(out_sh, f"{idx_to_col(c_i)}1", col_nm, recalc=False)
    for r_i, rec in enumerate(rows, 2):
        for c_i, val in enumerate(rec, 1):
            cell_v = "" if val is None else val
            if isinstance(cell_v, str) and cell_v.startswith("="):
                cell_v = "'" + cell_v
            model.set_cell(out_sh, f"{idx_to_col(c_i)}{r_i}", cell_v, recalc=False)
    model._rebuild_analysis(recalc_all=True)
    model.auto_format_table(out_sh)
    return out_sh, cols, len(rows)


def find_fuzzy_duplicates(
    model: Any,
    sheet: str,
    col_idx: int,
    threshold: float = 0.82,
    mark_only: bool = True,
) -> List[Dict[str, Any]]:
    """
    Ablebits / Fuzzy Lookup style Near-Duplicate Finder within a column.
    Returns list of matched near-duplicate pairs; if mark_only=False, deletes later duplicate rows.
    """
    max_r, _ = model.sheet_dims.get(sheet, (1, 1))
    c_let = idx_to_col(col_idx)
    entries: List[Tuple[int, str, str]] = []
    for r in range(2, max_r + 1):
        if _is_total_marker(model, sheet, r):
            continue
        ci = model.cells.get((sheet, f"{c_let}{r}"))
        if ci and ci.raw is not None:
            s = str(ci.cached_value if ci.is_formula else ci.raw).strip()
            if s:
                norm = re.sub(r"\s+", " ", s.lower())
                entries.append((r, s, norm))

    matches: List[Dict[str, Any]] = []
    dup_rows = set()
    thr = max(0.5, min(0.99, float(threshold)))
    for i in range(len(entries)):
        r1, s1, n1 = entries[i]
        if r1 in dup_rows:
            continue
        for j in range(i + 1, len(entries)):
            r2, s2, n2 = entries[j]
            if r2 in dup_rows:
                continue
            ratio = 1.0 if n1 == n2 else difflib.SequenceMatcher(None, n1, n2).ratio()
            if ratio >= thr:
                matches.append({"row1": r1, "val1": s1, "row2": r2, "val2": s2, "similarity": round(ratio, 3)})
                dup_rows.add(r2)
                if mark_only:
                    model.set_cell_style(sheet, f"{c_let}{r2}", bg_color="#FFF2CC", fg_color="#7F6000")

    if not mark_only and dup_rows:
        for r in sorted(dup_rows, reverse=True):
            model.delete_row(sheet, r)
    return matches


def combine_columns_to_target(
    model: Any,
    sheet: str,
    source_cols: List[int],
    dest_col: Optional[int] = None,
    separator: str = " ",
    skip_blanks: bool = True,
    header_name: str = "Combined",
) -> Tuple[int, int]:
    """
    Kutools / Ablebits Combine Columns using live Excel 2024 =TEXTJOIN(...) formulas.
    Returns (dest_col_idx, formula_count).
    """
    if len(source_cols) < 2:
        raise ValueError("Select at least 2 columns to combine.")
    max_r, max_c = model.sheet_dims.get(sheet, (1, 1))
    target_c = dest_col or (max_c + 1)
    dest_let = idx_to_col(target_c)
    model.set_cell(sheet, f"{dest_let}1", header_name or "Combined", recalc=False)
    sep_esc = separator.replace('"', '""')
    ign = "TRUE" if skip_blanks else "FALSE"
    count = 0
    for r in range(2, max_r + 1):
        if _is_total_marker(model, sheet, r):
            continue
        refs = [f"{idx_to_col(c)}{r}" for c in source_cols]
        has_any = any(
            (ci := model.cells.get((sheet, rf))) is not None and ci.raw not in (None, "")
            for rf in refs
        )
        if not has_any:
            continue
        model.set_cell(sheet, f"{dest_let}{r}", f'=TEXTJOIN("{sep_esc}", {ign}, {", ".join(refs)})', recalc=False)
        count += 1
    model._rebuild_analysis(recalc_all=True)
    return target_c, count


def regex_extract_column(
    model: Any,
    sheet: str,
    source_col: int,
    pattern: str,
    dest_col: Optional[int] = None,
    header_name: str = "Extracted",
) -> Tuple[int, int]:
    """
    Regex Solver Add-in: writes live Excel 2024 =IFERROR(REGEXEXTRACT(cell, pattern), "")
    formulas down the column. Returns (dest_col_idx, formula_count).
    """
    if not pattern:
        raise ValueError("Regex pattern cannot be empty.")
    re.compile(pattern)  # validate syntax upfront
    max_r, max_c = model.sheet_dims.get(sheet, (1, 1))
    src_let = idx_to_col(source_col)
    target_c = dest_col or (max_c + 1)
    dest_let = idx_to_col(target_c)
    model.set_cell(sheet, f"{dest_let}1", header_name or "Extracted", recalc=False)
    pat_esc = pattern.replace('"', '""')
    count = 0
    for r in range(2, max_r + 1):
        if _is_total_marker(model, sheet, r):
            continue
        ci = model.cells.get((sheet, f"{src_let}{r}"))
        if not ci or ci.raw in (None, ""):
            continue
        model.set_cell(sheet, f"{dest_let}{r}", f'=IFERROR(REGEXEXTRACT({src_let}{r}, "{pat_esc}"), "")', recalc=False)
        count += 1
    model._rebuild_analysis(recalc_all=True)
    return target_c, count


def sort_workbook_sheets(model: Any, descending: bool = False) -> List[str]:
    """ASAP Utilities / Kutools style Sort Sheet Tabs alphabetically."""
    model.sheets.sort(key=lambda s: s.lower(), reverse=descending)
    model.is_dirty = True
    return list(model.sheets)


def flash_fill_column(model: Any, sheet: str, target_col: int) -> Tuple[int, str]:
    """
    Pattern-by-Example Flash Fill: infers transformation from existing non-empty examples in target_col
    (combining adjacent columns with delimiter, extracting first/last token, digits, domain, or case transform)
    and populates remaining empty rows down the table.
    """
    max_r, max_c = model.sheet_dims.get(sheet, (1, 1))
    if max_r < 2 or max_c < 1:
        return 0, "Not enough rows for Flash Fill."
    t_let = idx_to_col(target_col)

    def _row_str(r_idx: int, c_idx: int) -> str:
        ci = model.cells.get((sheet, f"{idx_to_col(c_idx)}{r_idx}"))
        if not ci:
            return ""
        v = ci.cached_value if (ci.is_formula or ci.spill_parent is not None) else ci.raw
        return "" if v is None else str(v).strip()

    examples: List[Tuple[int, str]] = []
    blank_rows: List[int] = []
    for r in range(2, max_r + 1):
        if _is_total_marker(model, sheet, r):
            continue
        has_row_data = any(_row_str(r, c) != "" for c in range(1, max_c + 1) if c != target_col)
        t_val = _row_str(r, target_col)
        if t_val:
            examples.append((r, t_val))
        elif has_row_data:
            blank_rows.append(r)

    if not examples or not blank_rows:
        return 0, "Provide at least 1 filled example cell and 1 empty target cell in the column."

    src_cols = [c for c in range(1, max_c + 1) if c != target_col]
    rules: List[Tuple[str, Any]] = []

    # 1. Single-column token/case/regex extraction rules
    for sc in src_cols:
        rules.extend([
            (f"First word from {idx_to_col(sc)}", lambda r, c=sc: (_row_str(r, c).split() or [""])[0]),
            (f"Last word from {idx_to_col(sc)}", lambda r, c=sc: (_row_str(r, c).split() or [""])[-1]),
            (f"UPPERCASE({idx_to_col(sc)})", lambda r, c=sc: _row_str(r, c).upper()),
            (f"lowercase({idx_to_col(sc)})", lambda r, c=sc: _row_str(r, c).lower()),
            (f"Title Case({idx_to_col(sc)})", lambda r, c=sc: _row_str(r, c).title()),
            (f"Digits only from {idx_to_col(sc)}", lambda r, c=sc: "".join(re.findall(r"\d+", _row_str(r, c)))),
            (f"Email username from {idx_to_col(sc)}", lambda r, c=sc: _row_str(r, c).split("@")[0] if "@" in _row_str(r, c) else ""),
            (f"Email domain from {idx_to_col(sc)}", lambda r, c=sc: _row_str(r, c).split("@", 1)[1] if "@" in _row_str(r, c) else ""),
            (f"Initials from {idx_to_col(sc)}", lambda r, c=sc: "".join(w[0].upper() for w in _row_str(r, c).split() if w)),
        ])

    # 2. Two-column concatenation rules with delimiter
    for sep in (" ", " - ", "-", "_", ", ", " | "):
        for c1 in src_cols:
            for c2 in src_cols:
                if c1 != c2:
                    rules.append((
                        f"Combine {idx_to_col(c1)} + '{sep}' + {idx_to_col(c2)}",
                        lambda r, a=c1, b=c2, sp=sep: f"{_row_str(r, a)}{sp}{_row_str(r, b)}".strip(),
                    ))

    chosen_name = ""
    chosen_fn = None
    for name, fn in rules:
        if all(str(fn(r)) == ex for r, ex in examples):
            chosen_name = name
            chosen_fn = fn
            break

    # Fallback: delimiter split of adjacent left column if target examples match piece N
    if chosen_fn is None and target_col > 1:
        left_c = target_col - 1
        for delim in ("/", "-", ",", "|", " "):
            for tok_idx in range(4):
                def _split_fn(r, lc=left_c, d=delim, idx=tok_idx):
                    parts = [p.strip() for p in _row_str(r, lc).split(d)]
                    return parts[idx] if idx < len(parts) else ""
                if all(_split_fn(r) == ex for r, ex in examples):
                    chosen_name = f"Split {idx_to_col(left_c)} by '{delim}' part {tok_idx + 1}"
                    chosen_fn = _split_fn
                    break
            if chosen_fn:
                break

    if chosen_fn is None:
        return 0, "Could not infer a consistent Flash Fill pattern from existing examples."

    filled = 0
    for r in blank_rows:
        out_val = chosen_fn(r)
        if out_val != "":
            model.set_cell(sheet, f"{t_let}{r}", out_val, recalc=False)
            filled += 1
    model._rebuild_analysis(recalc_all=True)
    return filled, chosen_name
