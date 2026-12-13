"""
Context-Aware Formula Automation Engine ("Zero Memorization / Zero Manual Formula Typing").
Inspects the active cell, surrounding table headers, adjacent rows/columns, and other sheets
to generate 1-click automated Excel formulas, natural-language synthesized formulas,
smart fills, batch table totals, and error-protection wrappers.
"""

from __future__ import annotations
from dataclasses import dataclass
from typing import Any, List, Optional, Tuple
import re

from .formula_parser import col_to_idx, idx_to_col
from .intent_builder import search_intents
from .formula_kb import FUNCTION_KB


@dataclass
class AutoSuggestion:
    id: str
    title: str
    subtitle: str
    formula: str
    category: str
    can_fill_column: bool = False
    is_fill_action: bool = False


_REF_TOKEN_RE = re.compile(
    r'("(?:[^"]|"")*")'                                 # Group 1: string literal (leave untouched)
    r"|('(?:[^']|'')*'!|[A-Za-z0-9_]+!)?"               # Group 2: optional sheet prefix
    r"(?:(?<![A-Za-z0-9_])|(?<=!))"                      # Boundary: not preceded by identifier char unless after '!'
    r"(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?![A-Za-z0-9_(])"  # Groups 3..6: col_dollar, col, row_dollar, row
)


def _format_sheet_prefix(sheet: str) -> str:
    if re.search(r"[^A-Za-z0-9_]", sheet):
        escaped = sheet.replace("'", "''")
        return f"'{escaped}'!"
    return f"{sheet}!"


def _parse_sheet_prefix_name(prefix: str) -> Optional[str]:
    if not prefix:
        return None
    s = prefix[:-1]  # strip trailing '!'
    if s.startswith("'") and s.endswith("'") and len(s) >= 2:
        return s[1:-1].replace("''", "'")
    return s


def shift_formula_references(formula: str, row_delta: int, col_delta: int) -> str:
    """Shifts relative Excel cell/range references by (row_delta, col_delta) respecting $ locks."""
    if not isinstance(formula, str) or not formula.startswith("="):
        return formula

    def repl(m: re.Match) -> str:
        if m.group(1) is not None:
            return m.group(1)
        sheet_prefix = m.group(2) or ""
        col_dollar = m.group(3) or ""
        col_str = m.group(4).upper()
        row_dollar = m.group(5) or ""
        row_num = int(m.group(6))

        new_col_idx = col_to_idx(col_str)
        if col_dollar != "$" and col_delta != 0:
            new_col_idx += col_delta
        new_row_num = row_num
        if row_dollar != "$" and row_delta != 0:
            new_row_num += row_delta
        if new_col_idx < 1 or new_row_num < 1:
            return "#REF!"
        return f"{sheet_prefix}{col_dollar}{idx_to_col(new_col_idx)}{row_dollar}{new_row_num}"

    return _REF_TOKEN_RE.sub(repl, formula)


def rewrite_formula_sheet_refs(formula: str, old_sheet: str, new_sheet: Optional[str]) -> str:
    """Rewrites cross-sheet references from old_sheet to new_sheet (or #REF! if deleted)."""
    if not isinstance(formula, str) or not formula.startswith("="):
        return formula

    pat = re.compile(
        r'("(?:[^"]|"")*")'
        r"|('(?:[^']|'')*'!|[A-Za-z0-9_]+!)"
        r"(\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?|[A-Za-z]+:[A-Za-z]+|\d+:\d+)?"
    )

    def repl(m: re.Match) -> str:
        if m.group(1) is not None:
            return m.group(1)
        sh_name = _parse_sheet_prefix_name(m.group(2) or "")
        ref_part = m.group(3) or ""
        if sh_name != old_sheet:
            return m.group(0)
        if new_sheet is None:
            return "#REF!"
        return f"{_format_sheet_prefix(new_sheet)}{ref_part}"

    return pat.sub(repl, formula)


def adjust_formula_for_structural_edit(
    formula: str,
    formula_sheet: str,
    edited_sheet: str,
    axis: str,
    index: int,
    delta: int,
) -> str:
    """
    Adjusts cell/range references in `formula` when inserting/deleting a row or column on `edited_sheet`.
    Excel shifts both relative and $-locked references on structural row/column insert/delete.
    """
    if not isinstance(formula, str) or not formula.startswith("="):
        return formula

    range_or_cell_re = re.compile(
        r'("(?:[^"]|"")*")'
        r"|('(?:[^']|'')*'!|[A-Za-z0-9_]+!)?"
        r"(?:(?<![A-Za-z0-9_])|(?<=!))"
        r"(\$?)([A-Za-z]{1,3})(\$?)(\d+)"
        r"(?::(\$?)([A-Za-z]{1,3})(\$?)(\d+))?"
        r"(?![A-Za-z0-9_(])"
    )

    def shift_coord(col_i: int, row_i: int, is_end: bool = False) -> Tuple[Optional[int], Optional[int]]:
        if axis == "row":
            if delta > 0:
                if row_i >= index:
                    row_i += delta
            else:
                if row_i == index:
                    return (col_i, None)
                if row_i > index:
                    row_i += delta
        else:
            if delta > 0:
                if col_i >= index:
                    col_i += delta
            else:
                if col_i == index:
                    return (None, row_i)
                if col_i > index:
                    col_i += delta
        return (col_i, row_i)

    def repl(m: re.Match) -> str:
        if m.group(1) is not None:
            return m.group(1)
        sh_prefix = m.group(2) or ""
        target_sh = _parse_sheet_prefix_name(sh_prefix) or formula_sheet
        if target_sh != edited_sheet:
            return m.group(0)

        cd1, cs1, rd1, rs1 = m.group(3) or "", m.group(4).upper(), m.group(5) or "", int(m.group(6))
        c1 = col_to_idx(cs1)
        if m.group(8) is None:
            nc1, nr1 = shift_coord(c1, rs1)
            if nc1 is None or nr1 is None or nc1 < 1 or nr1 < 1:
                return "#REF!"
            return f"{sh_prefix}{cd1}{idx_to_col(nc1)}{rd1}{nr1}"

        # Range ref a1:b2
        cd2, cs2, rd2, rs2 = m.group(7) or "", m.group(8).upper(), m.group(9) or "", int(m.group(10))
        c2 = col_to_idx(cs2)
        if axis == "row" and delta < 0:
            lo, hi = min(rs1, rs2), max(rs1, rs2)
            if lo == hi == index:
                return "#REF!"
            new_lo = lo if lo < index else max(index, lo + delta)
            new_hi = max(lo - 1, hi + delta) if hi >= index else hi
            nr1, nr2 = (new_lo, new_hi) if rs1 <= rs2 else (new_hi, new_lo)
            return f"{sh_prefix}{cd1}{cs1}{rd1}{nr1}:{cd2}{cs2}{rd2}{nr2}"
        if axis == "col" and delta < 0:
            lo, hi = min(c1, c2), max(c1, c2)
            if lo == hi == index:
                return "#REF!"
            new_lo = lo if lo < index else max(index, lo + delta)
            new_hi = max(lo - 1, hi + delta) if hi >= index else hi
            nc1, nc2 = (new_lo, new_hi) if c1 <= c2 else (new_hi, new_lo)
            return f"{sh_prefix}{cd1}{idx_to_col(nc1)}{rd1}{rs1}:{cd2}{idx_to_col(nc2)}{rd2}{rs2}"

        nc1, nr1 = shift_coord(c1, rs1)
        nc2, nr2 = shift_coord(c2, rs2)
        if nc1 is None or nr1 is None or nc2 is None or nr2 is None:
            return "#REF!"
        return f"{sh_prefix}{cd1}{idx_to_col(nc1)}{rd1}{nr1}:{cd2}{idx_to_col(nc2)}{rd2}{nr2}"

    return range_or_cell_re.sub(repl, formula)


def wrap_with_iferror(formula: str, fallback: str = "0") -> str:
    s = formula.strip()
    if not s.startswith("="):
        return formula
    inner = s[1:].strip()
    if inner.upper().startswith("IFERROR("):
        return formula
    return f"=IFERROR({inner}, {fallback})"


def _is_numeric_cell(ci: Any) -> bool:
    if ci is None:
        return False
    if ci.is_formula:
        return True
    return isinstance(ci.raw, (int, float)) and not isinstance(ci.raw, bool)


def detect_vertical_numeric_block(model: Any, sheet: str, row: int, col: int) -> Optional[Tuple[int, int]]:
    """Finds contiguous numeric/formula cells directly above (row, col)."""
    col_letter = idx_to_col(col)
    r = row - 1
    if r < 1:
        return None
    end_r = r
    ci = model.cells.get((sheet, f"{col_letter}{end_r}"))
    if not _is_numeric_cell(ci):
        return None
    start_r = end_r
    while start_r > 1:
        prev_ci = model.cells.get((sheet, f"{col_letter}{start_r - 1}"))
        if _is_numeric_cell(prev_ci):
            start_r -= 1
        else:
            break
    if end_r >= start_r:
        return (start_r, end_r)
    return None


def detect_horizontal_numeric_block(model: Any, sheet: str, row: int, col: int) -> Optional[Tuple[int, int]]:
    """Finds contiguous numeric/formula cells directly to the left of (row, col)."""
    c = col - 1
    if c < 1:
        return None
    end_c = c
    ci = model.cells.get((sheet, f"{idx_to_col(end_c)}{row}"))
    if not _is_numeric_cell(ci):
        return None
    start_c = end_c
    while start_c > 1:
        prev_ci = model.cells.get((sheet, f"{idx_to_col(start_c - 1)}{row}"))
        if _is_numeric_cell(prev_ci):
            start_c -= 1
        else:
            break
    return (start_c, end_c)


def auto_agg_formula(model: Any, sheet: str, row: int, col: int, func: str = "SUM") -> str:
    """Builds =SUM(...) / =AVERAGE(...) / =COUNT(...) / =MAX(...) / =MIN(...) automatically."""
    fn = func.upper()
    v_block = detect_vertical_numeric_block(model, sheet, row, col)
    if v_block:
        c_let = idx_to_col(col)
        return f"={fn}({c_let}{v_block[0]}:{c_let}{v_block[1]})"
    h_block = detect_horizontal_numeric_block(model, sheet, row, col)
    if h_block:
        return f"={fn}({idx_to_col(h_block[0])}{row}:{idx_to_col(h_block[1])}{row})"
    return f"={fn}()"


def detect_table_fill_range(model: Any, sheet: str, row: int, col: int) -> Tuple[int, int]:
    """Detects contiguous table rows below (row, col) based on adjacent columns having data."""
    max_r, max_c = model.sheet_dims.get(sheet, (row, col))
    end_r = row
    adj_cols = [c for c in range(max(1, col - 3), col)] or [c for c in range(col + 1, min(max_c + 1, col + 4))]
    for r in range(row + 1, max_r + 1):
        has_adj = any(model.cells.get((sheet, f"{idx_to_col(c)}{r}")) is not None for c in adj_cols)
        if not has_adj:
            break
        first_ci = model.cells.get((sheet, f"A{r}")) or model.cells.get((sheet, f"B{r}"))
        if first_ci and isinstance(first_ci.raw, str) and first_ci.raw.strip().lower() in (
            "total", "jumlah", "grand total", "rata-rata", "omzet vip"
        ):
            break
        end_r = r
    return (row, end_r)


def _col_header(model: Any, sheet: str, col: int) -> str:
    return model.col_headers.get((sheet, col)) or f"Kolom {idx_to_col(col)}"


def _sheet_header_columns(model: Any, sheet: str) -> List[Tuple[int, str]]:
    cols = [(c, hdr) for (sh, c), hdr in model.col_headers.items() if sh == sheet]
    cols.sort(key=lambda x: x[0])
    return cols


def _column_data_span(model: Any, sheet: str, col: int) -> Tuple[int, int]:
    """Finds data start..end rows (excluding header row 1 and summary/total footer)."""
    max_r, _ = model.sheet_dims.get(sheet, (2, col))
    col_let = idx_to_col(col)
    start_r = 2
    end_r = 2
    for r in range(2, max_r + 1):
        first_ci = model.cells.get((sheet, f"A{r}")) or model.cells.get((sheet, f"B{r}"))
        if first_ci and isinstance(first_ci.raw, str) and first_ci.raw.strip().lower() in (
            "total", "jumlah", "grand total", "rata-rata", "rata-rata transaksi", "omzet vip"
        ):
            break
        if model.cells.get((sheet, f"{col_let}{r}")) is not None:
            end_r = r
    return (start_r, max(start_r, end_r))


def _match_columns_in_query(query: str, header_cols: List[Tuple[int, str]]) -> List[Tuple[int, str]]:
    ql = query.lower()
    matched: List[Tuple[int, str]] = []
    for c, hdr in header_cols:
        hl = hdr.lower()
        tokens = [t for t in re.split(r"[^a-z0-9]+", hl) if len(t) >= 2]
        if hl in ql or any(re.search(rf"\b{re.escape(t)}\b", ql) for t in tokens):
            matched.append((c, hdr))
    return matched


def _sample_col_kind(model: Any, sheet: str, col: int) -> str:
    """Samples rows 2..15 to determine if a column holds 'numeric' or 'text' data."""
    max_r, _ = model.sheet_dims.get(sheet, (2, col))
    c_let = idx_to_col(col)
    num_cnt = 0
    txt_cnt = 0
    for r in range(2, min(max_r + 1, 16)):
        ci = model.cells.get((sheet, f"{c_let}{r}"))
        if not ci or ci.raw is None:
            continue
        if _is_numeric_cell(ci):
            num_cnt += 1
        elif isinstance(ci.raw, str) and ci.raw.strip():
            txt_cnt += 1
    if num_cnt > txt_cnt:
        return "numeric"
    if txt_cnt > 0:
        return "text"
    return "empty"


def _synthesize_from_natural_indonesian(
    query: str, model: Any, sheet: str, row: int, col: int
) -> List[AutoSuggestion]:
    """Synthesizes exact sheet-bound Excel formulas directly from Indonesian intent sentences."""
    ql = query.strip().lower()
    if not ql or not model:
        return []

    out: List[AutoSuggestion] = []
    header_cols = _sheet_header_columns(model, sheet)
    matched_cols = _match_columns_in_query(ql, header_cols)
    target_row = max(2, row)

    # Extract percentage e.g. 10%, 11%, 15%
    pct_m = re.search(r"(\d+(?:\.\d+)?)\s*%", ql)
    pct_factor = float(pct_m.group(1)) / 100.0 if pct_m else None

    # Extract quoted or keyword condition value (e.g., vip, jakarta, lunas, regular)
    lit_m = re.search(r'"([^"]+)"|\'([^\']+)\'', query)
    cond_val: Optional[str] = (lit_m.group(1) or lit_m.group(2)) if lit_m else None
    if not cond_val:
        for (sh, coord), ci in model.cells.items():
            if sh == sheet and ci.row >= 2 and isinstance(ci.raw, str) and not ci.is_formula:
                val = ci.raw.strip()
                if len(val) >= 2 and val.lower() in ql:
                    cond_val = val
                    break

    # 1. Multiply ("kali", "kalikan", "x")
    if any(k in ql for k in ("kali", "kalikan", "perkalian")) and len(matched_cols) >= 2:
        (c1, h1), (c2, h2) = matched_cols[0], matched_cols[1]
        f = f"={idx_to_col(c1)}{target_row}*{idx_to_col(c2)}{target_row}"
        out.append(AutoSuggestion(
            id="nlp_mul",
            title=f"Sintesis Otomatis: Kalikan {h1} × {h2}",
            subtitle=f"Dibuat dari kalimat Anda menggunakan kolom '{h1}' dan '{h2}'.",
            formula=f,
            category="Sintesis NLP",
            can_fill_column=True,
        ))

    # 2. Conditional SUMIF ("jumlah" / "total" + "jika" / "khusus" / "untuk")
    if any(k in ql for k in ("jumlah", "total", "rekap", "omzet")) and any(k in ql for k in ("jika", "kalau", "khusus", "untuk", "yang", "per")):
        crit_col = None
        sum_col = None
        for c, h in matched_cols:
            kind = _sample_col_kind(model, sheet, c)
            if kind == "text" and crit_col is None:
                crit_col = (c, h)
            elif kind == "numeric":
                sum_col = (c, h)
        if not crit_col:
            for c, h in header_cols:
                if _sample_col_kind(model, sheet, c) == "text" and c > 2:
                    crit_col = (c, h)
                    break
        if not sum_col:
            for c, h in reversed(header_cols):
                if _sample_col_kind(model, sheet, c) == "numeric":
                    sum_col = (c, h)
                    break
        if crit_col and sum_col and cond_val:
            r1, r2 = _column_data_span(model, sheet, crit_col[0])
            c_let = idx_to_col(crit_col[0])
            s_let = idx_to_col(sum_col[0])
            f = f'=SUMIF({c_let}{r1}:{c_let}{r2}, "{cond_val}", {s_let}{r1}:{s_let}{r2})'
            out.append(AutoSuggestion(
                id="nlp_sumif",
                title=f"Sintesis Otomatis: Total '{sum_col[1]}' jika {crit_col[1]} = \"{cond_val}\"",
                subtitle="Menggunakan SUMIF sesuai kolom tabel aktif.",
                formula=f,
                category="Sintesis NLP",
            ))

    # 3. Conditional COUNTIF ("hitung" / "berapa" + value)
    if any(k in ql for k in ("hitung", "berapa", "frekuensi", "jumlah baris")) and cond_val:
        crit_c = matched_cols[0] if matched_cols else (header_cols[-1] if header_cols else (1, "A"))
        r1, r2 = _column_data_span(model, sheet, crit_c[0])
        c_let = idx_to_col(crit_c[0])
        f = f'=COUNTIF({c_let}{r1}:{c_let}{r2}, "{cond_val}")'
        out.append(AutoSuggestion(
            id="nlp_countif",
            title=f"Sintesis Otomatis: Hitung jumlah '{cond_val}' di {crit_c[1]}",
            subtitle=f"Menghitung kemunculan \"{cond_val}\" pada rentang {c_let}{r1}:{c_let}{r2}.",
            formula=f,
            category="Sintesis NLP",
        ))

    # 4. Conditional IF ("jika" / "kalau" + numeric comparison or text equality)
    if any(k in ql for k in ("jika", "kalau", "apabila", "diskon", "bonus", "status")):
        num_cmp = re.search(r"(>=|<=|>|<|=)\s*(-?\d+(?:\.\d+)?)", ql)
        cond_c = None
        num_c = None
        for c, h in matched_cols:
            kind = _sample_col_kind(model, sheet, c)
            if kind == "text" and cond_c is None:
                cond_c = (c, h)
            elif kind == "numeric":
                num_c = (c, h)
        if not num_c and col > 1:
            num_c = (col - 1, _col_header(model, sheet, col - 1))
        if num_cmp and (matched_cols or num_c):
            cmp_col = matched_cols[0] if matched_cols else num_c
            op, thresh = num_cmp.group(1), num_cmp.group(2)
            factor = pct_factor if pct_factor is not None else 0.1
            status_m = re.search(r"(?:status|maka|hasil)\s+([A-Za-z0-9_]+)", query, re.IGNORECASE)
            if status_m and pct_factor is None:
                t_val = f'"{status_m.group(1)}"'
                f_val = '"Normal"'
            else:
                val_col = num_c or cmp_col
                t_val = f"{idx_to_col(val_col[0])}{target_row}*{factor:g}"
                f_val = "0"
            f = f"=IF({idx_to_col(cmp_col[0])}{target_row}{op}{thresh}, {t_val}, {f_val})"
            out.append(AutoSuggestion(
                id="nlp_if_num",
                title=f"Sintesis Otomatis: Jika {cmp_col[1]} {op} {thresh}",
                subtitle="Keputusan bersyarat IF siap pakai untuk baris tabel.",
                formula=f,
                category="Sintesis NLP",
                can_fill_column=True,
            ))
        elif cond_c and num_c and cond_val:
            factor = pct_factor if pct_factor is not None else 0.1
            f = f'=IF({idx_to_col(cond_c[0])}{target_row}="{cond_val}", {idx_to_col(num_c[0])}{target_row}*{factor:g}, 0)'
            out.append(AutoSuggestion(
                id="nlp_if",
                title=f"Sintesis Otomatis: Jika {cond_c[1]} = \"{cond_val}\" maka {factor*100:g}% dari {num_c[1]}",
                subtitle="Keputusan bersyarat IF siap pakai untuk baris tabel.",
                formula=f,
                category="Sintesis NLP",
                can_fill_column=True,
            ))

    # 5. Tax / PPN / Percentage / Round ("ppn", "pajak", "persen", "bulatkan")
    if pct_factor is not None and (matched_cols or col > 1) and not any(s.id.startswith("nlp_if") for s in out):
        base_c = matched_cols[0][0] if matched_cols else (col - 1)
        base_ref = f"{idx_to_col(base_c)}{target_row}"
        f = f"=ROUND({base_ref}*{pct_factor:g}, 0)" if any(k in ql for k in ("ppn", "pajak", "bulat")) else f"={base_ref}*{pct_factor:g}"
        out.append(AutoSuggestion(
            id="nlp_pct",
            title=f"Sintesis Otomatis: Hitung {pct_factor*100:g}% dari {_col_header(model, sheet, base_c)}",
            subtitle=f"Menghitung persentase otomatis dari {base_ref}.",
            formula=f,
            category="Sintesis NLP",
            can_fill_column=True,
        ))

    # 6. Average / Sum / Max / Min on matched column
    for keywords, fn_name, label_id in [
        (("rata", "average", "rerata"), "AVERAGE", "Rata-rata"),
        (("tertinggi", "maksimal", "terbesar", "max"), "MAX", "Nilai Tertinggi"),
        (("terendah", "minimal", "terkecil", "min"), "MIN", "Nilai Terendah"),
        (("total semua", "grand total", "jumlahkan semua", "sum"), "SUM", "Jumlah Total"),
    ]:
        if any(k in ql for k in keywords) and matched_cols:
            c, h = matched_cols[-1]
            r1, r2 = _column_data_span(model, sheet, c)
            c_let = idx_to_col(c)
            f = f"={fn_name}({c_let}{r1}:{c_let}{r2})"
            out.append(AutoSuggestion(
                id=f"nlp_{fn_name.lower()}",
                title=f"Sintesis Otomatis: {label_id} '{h}' ({c_let}{r1}:{c_let}{r2})",
                subtitle=f"Menggunakan {fn_name} pada kolom '{h}'.",
                formula=f,
                category="Sintesis NLP",
            ))

    return out


def suggest_formulas_for_cell(model: Any, sheet: str, row: int, col: int) -> List[AutoSuggestion]:
    """Generates smart, zero-memorization 1-click formula suggestions for the active cell."""
    suggestions: List[AutoSuggestion] = []
    coord = f"{idx_to_col(col)}{row}"
    curr_ci = model.cells.get((sheet, coord))
    col_letter = idx_to_col(col)

    # 1. If current cell already has a formula
    if curr_ci and curr_ci.is_formula:
        f_str = str(curr_ci.raw)
        start_r, end_r = detect_table_fill_range(model, sheet, row, col)
        if end_r > row:
            suggestions.append(
                AutoSuggestion(
                    id="fill_down",
                    title=f"Auto-Terapkan ke Baris {row+1}..{end_r} ({end_r - row} baris)",
                    subtitle=f"Salin pola rumus {f_str} ke seluruh baris tabel di bawah secara otomatis.",
                    formula=f_str,
                    category="Otomatis",
                    is_fill_action=True,
                )
            )
        if not f_str.upper().startswith("=IFERROR"):
            suggestions.append(
                AutoSuggestion(
                    id="wrap_iferror",
                    title="Lindungi Rumus dari Error (IFERROR)",
                    subtitle="Otomatis ganti hasil #DIV/0! / #N/A / #VALUE! menjadi angka 0.",
                    formula=wrap_with_iferror(f_str, "0"),
                    category="Perlindungan",
                )
            )

    # 2. If cell directly above has a formula and current cell is empty -> continue pattern
    if (not curr_ci or not curr_ci.is_formula) and row > 2:
        above_ci = model.cells.get((sheet, f"{col_letter}{row - 1}"))
        if above_ci and above_ci.is_formula:
            shifted = shift_formula_references(str(above_ci.raw), 1, 0)
            suggestions.append(
                AutoSuggestion(
                    id="continue_above",
                    title=f"Lanjutkan Pola Rumus dari {col_letter}{row - 1}",
                    subtitle=f"Salin & sesuaikan otomatis dari baris atas: {shifted}",
                    formula=shifted,
                    category="Otomatis",
                    can_fill_column=True,
                )
            )

    # 3. Vertical numeric block above -> SUM, AVERAGE, MAX, MIN, COUNT
    v_block = detect_vertical_numeric_block(model, sheet, row, col)
    if v_block:
        r1, r2 = v_block
        rng = f"{col_letter}{r1}:{col_letter}{r2}"
        hdr = _col_header(model, sheet, col)
        suggestions.extend([
            AutoSuggestion(
                id="v_sum",
                title=f"Jumlah Total '{hdr}' ({rng})",
                subtitle=f"Menjumlahkan seluruh nilai kolom {col_letter} dari baris {r1} sampai {r2}.",
                formula=f"=SUM({rng})",
                category="Kolom",
            ),
            AutoSuggestion(
                id="v_avg",
                title=f"Rata-rata '{hdr}' ({rng})",
                subtitle=f"Menghitung nilai rata-rata dari {rng}.",
                formula=f"=AVERAGE({rng})",
                category="Kolom",
            ),
            AutoSuggestion(
                id="v_max",
                title=f"Nilai Tertinggi '{hdr}' ({rng})",
                subtitle=f"Mencari angka paling besar di {rng}.",
                formula=f"=MAX({rng})",
                category="Kolom",
            ),
            AutoSuggestion(
                id="v_count",
                title=f"Hitung Jumlah Baris Data ({rng})",
                subtitle=f"Menghitung berapa banyak sel berisi angka di {rng}.",
                formula=f"=COUNT({rng})",
                category="Kolom",
            ),
        ])

    # 4. Horizontal cells on the same row to the left
    num_cols: List[Tuple[int, str]] = []
    text_cols: List[Tuple[int, str, str]] = []
    for c in range(1, col):
        ci = model.cells.get((sheet, f"{idx_to_col(c)}{row}"))
        if not ci:
            continue
        hdr = _col_header(model, sheet, c)
        if _is_numeric_cell(ci):
            num_cols.append((c, hdr))
        elif isinstance(ci.raw, str) and ci.raw.strip():
            text_cols.append((c, hdr, ci.raw.strip()))

    if len(num_cols) >= 2:
        c1, h1 = num_cols[0]
        c2, h2 = num_cols[1]
        for ca, ha in num_cols:
            if any(k in ha.lower() for k in ("qty", "jumlah", "unit", "jml", "banyak")):
                for cb, hb in num_cols:
                    if cb != ca and any(k in hb.lower() for k in ("harga", "price", "tarif", "rate", "satuan")):
                        c1, h1, c2, h2 = ca, ha, cb, hb
                        break

        ref1 = f"{idx_to_col(c1)}{row}"
        ref2 = f"{idx_to_col(c2)}{row}"
        suggestions.append(
            AutoSuggestion(
                id="row_mul",
                title=f"Kalikan {h1} × {h2}",
                subtitle=f"Menghitung {ref1} × {ref2} untuk baris {row}.",
                formula=f"={ref1}*{ref2}",
                category="Baris",
                can_fill_column=True,
            )
        )

        ca, ha = num_cols[-2]
        cb, hb = num_cols[-1]
        suggestions.append(
            AutoSuggestion(
                id="row_sub",
                title=f"Selisih / Kurangkan ({ha} − {hb})",
                subtitle=f"Menghitung {idx_to_col(ca)}{row} - {idx_to_col(cb)}{row}.",
                formula=f"={idx_to_col(ca)}{row}-{idx_to_col(cb)}{row}",
                category="Baris",
                can_fill_column=True,
            )
        )

        h_block = detect_horizontal_numeric_block(model, sheet, row, col)
        if h_block and (h_block[1] - h_block[0] >= 1):
            rng = f"{idx_to_col(h_block[0])}{row}:{idx_to_col(h_block[1])}{row}"
            suggestions.append(
                AutoSuggestion(
                    id="row_sum",
                    title=f"Jumlahkan Baris ({rng})",
                    subtitle=f"Menjumlahkan angka ke kiri pada baris {row}.",
                    formula=f"=SUM({rng})",
                    category="Baris",
                    can_fill_column=True,
                )
            )

        suggestions.append(
            AutoSuggestion(
                id="row_pct",
                title=f"Persentase / Rasio ({h1} ÷ {h2})",
                subtitle=f"Membagi {ref1} dengan {ref2} secara aman (anti-error).",
                formula=f"=IFERROR({ref1}/{ref2}, 0)",
                category="Baris",
                can_fill_column=True,
            )
        )

    # 5. Conditional logic suggestion
    if text_cols and num_cols:
        tc, thdr, tval = text_cols[-1]
        nc, nhdr = num_cols[-1]
        tref = f"{idx_to_col(tc)}{row}"
        nref = f"{idx_to_col(nc)}{row}"
        suggestions.append(
            AutoSuggestion(
                id="row_if_cat",
                title=f"Diskon / Bonus Jika {thdr} = \"{tval}\" (IF)",
                subtitle=f"Jika {tref}=\"{tval}\" maka {nref}*0.1 (10%), selain itu 0.",
                formula=f'=IF({tref}="{tval}", {nref}*0.1, 0)',
                category="Logika",
                can_fill_column=True,
            )
        )

    # 6. Cross-sheet XLOOKUP suggestion
    if len(model.sheets) > 1 and (text_cols or num_cols):
        key_c = text_cols[0][0] if text_cols else num_cols[0][0]
        key_hdr = _col_header(model, sheet, key_c)
        key_ref = f"{idx_to_col(key_c)}{row}"
        for other_sh in model.sheets:
            if other_sh == sheet:
                continue
            omax_r, omax_c = model.sheet_dims.get(other_sh, (1, 1))
            if omax_r >= 2 and omax_c >= 2:
                sh_prefix = f"'{other_sh}'!" if re.search(r"[^A-Za-z0-9_]", other_sh) else f"{other_sh}!"
                suggestions.append(
                    AutoSuggestion(
                        id=f"xlookup_{other_sh}",
                        title=f"Ambil Data dari Sheet '{other_sh}' berdasarkan {key_hdr} (XLOOKUP)",
                        subtitle=f"Mencocokkan {key_ref} ke kolom A '{other_sh}' lalu mengambil kolom B.",
                        formula=f'=XLOOKUP({key_ref}, {sh_prefix}$A$2:$A${omax_r}, {sh_prefix}$B$2:$B${omax_r}, "Tidak Ada")',
                        category="Lookup",
                        can_fill_column=True,
                    )
                )
                break

    seen = set()
    unique: List[AutoSuggestion] = []
    for s in suggestions:
        if s.formula not in seen or s.is_fill_action:
            seen.add(s.formula)
            unique.append(s)
    return unique


def natural_goal_to_suggestions(query: str, model: Any, sheet: str, row: int, col: int) -> List[AutoSuggestion]:
    """Converts a natural Indonesian search query into ready-to-insert formula suggestions."""
    q = query.strip().lower()
    if not q:
        return suggest_formulas_for_cell(model, sheet, row, col)

    results: List[AutoSuggestion] = []
    # 1. NLP synthesis bound to active sheet headers
    results.extend(_synthesize_from_natural_indonesian(query, model, sheet, row, col))

    # 2. Context suggestions matching query
    for ctx_s in suggest_formulas_for_cell(model, sheet, row, col):
        hay = f"{ctx_s.title} {ctx_s.subtitle} {ctx_s.formula}".lower()
        if any(w in hay for w in q.split()):
            results.append(ctx_s)

    # 3. Intent templates with smart defaults
    v_block = detect_vertical_numeric_block(model, sheet, row, col)
    col_letter = idx_to_col(col)
    default_rng = f"{col_letter}{v_block[0]}:{col_letter}{v_block[1]}" if v_block else f"{col_letter}2:{col_letter}{max(2, row-1)}"
    left_ref = f"{idx_to_col(max(1, col - 1))}{row}"

    for t in search_intents(q):
        spec = FUNCTION_KB.get(t.func_name)
        if not spec:
            continue
        formula = spec.example
        if t.func_name in ("SUM", "AVERAGE", "MAX", "MIN", "COUNT"):
            formula = f"={t.func_name}({default_rng})"
        elif t.func_name == "IFERROR":
            curr_ci = model.cells.get((sheet, f"{col_letter}{row}"))
            if curr_ci and curr_ci.is_formula:
                formula = wrap_with_iferror(str(curr_ci.raw), "0")
            elif col > 1:
                formula = f"=IFERROR({left_ref}, 0)"
        elif t.func_name in ("XLOOKUP", "VLOOKUP") and model:
            other_sheets = [s for s in model.sheets if s != sheet]
            target_sh = other_sheets[0] if other_sheets else sheet
            tmax_r, tmax_c = model.sheet_dims.get(target_sh, (5, 2))
            tmax_r = max(2, tmax_r)
            key_c = idx_to_col(max(1, col - 1 if col > 1 else 1))
            pref = _format_sheet_prefix(target_sh) if target_sh != sheet else ""
            if t.func_name == "XLOOKUP":
                formula = f'=XLOOKUP({key_c}{row}, {pref}$A$2:$A${tmax_r}, {pref}$B$2:$B${tmax_r}, "Tidak ditemukan")'
            else:
                ret_col = min(2, max(1, tmax_c))
                end_col = idx_to_col(max(2, tmax_c))
                formula = f"=VLOOKUP({key_c}{row}, {pref}$A$2:${end_col}${tmax_r}, {ret_col}, FALSE)"
        results.append(
            AutoSuggestion(
                id=f"intent_{t.id}",
                title=t.title,
                subtitle=t.description,
                formula=formula,
                category=t.category,
                can_fill_column=t.func_name in ("IF", "IFS", "XLOOKUP", "VLOOKUP", "IFERROR", "MID"),
            )
        )

    seen = set()
    unique: List[AutoSuggestion] = []
    for s in results:
        if s.formula not in seen:
            seen.add(s.formula)
            unique.append(s)
    return unique
