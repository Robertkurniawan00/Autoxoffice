"""
AutoXsheet Statistical, Psychometric, Structural Equation & Econometrics Engine.
Implements pure-Python (math/stdlib, zero fragile binary deps) exact computations for:
- SPSS: Descriptives, Independent/Paired t-Tests, One-Way ANOVA, Pearson/Spearman Matrix, Cronbach's Alpha, Chi-Square
- EViews: OLS Regression (+ DW, Jarque-Bera, Breusch-Pagan, VIF, AIC/BIC), ADF Unit Root Test, Exponential Smoothing
- SmartPLS: PLS-SEM (Mode A outer loadings, Cronbach/rho_A/CR/AVE, Fornell-Larcker, HTMT, Path Beta, R^2, f^2, Bootstrap)
- AMOS: CB-SEM / CFA Implied Covariance Fit Indices (CMIN/DF, GFI, AGFI, CFI, TLI, NFI, RMSEA, SRMR)
- Risk Add-in: Monte Carlo Simulation over Workbook Formulas
"""

from __future__ import annotations
import math
import random
from typing import Any, Dict, List, Optional, Sequence, Tuple

from .formula_evaluator import FormulaEvaluator
from .formula_parser import idx_to_col


# ======================================================================
# EXACT CONTINUOUS PROBABILITY DISTRIBUTIONS (PURE PYTHON)
# ======================================================================


def _betacf(a: float, b: float, x: float) -> float:
    max_iter = 200
    eps = 3.0e-14
    fpmin = 1.0e-300
    qab = a + b
    qap = a + 1.0
    qam = a - 1.0
    c = 1.0
    d = 1.0 - qab * x / qap
    if abs(d) < fpmin:
        d = fpmin
    d = 1.0 / d
    h = d
    for m in range(1, max_iter + 1):
        m2 = 2 * m
        aa = m * (b - m) * x / ((qam + m2) * (a + m2))
        d = 1.0 + aa * d
        if abs(d) < fpmin:
            d = fpmin
        c = 1.0 + aa / c
        if abs(c) < fpmin:
            c = fpmin
        d = 1.0 / d
        h *= d * c
        aa = -(a + m) * (qab + m) * x / ((a + m2) * (qap + m2))
        d = 1.0 + aa * d
        if abs(d) < fpmin:
            d = fpmin
        c = 1.0 + aa / c
        if abs(c) < fpmin:
            c = fpmin
        d = 1.0 / d
        delta = d * c
        h *= delta
        if abs(delta - 1.0) < eps:
            break
    return h


def regularized_beta(a: float, b: float, x: float) -> float:
    if x <= 0.0:
        return 0.0
    if x >= 1.0:
        return 1.0
    bt = math.exp(
        math.lgamma(a + b) - math.lgamma(a) - math.lgamma(b)
        + a * math.log(x) + b * math.log(1.0 - x)
    )
    if x < (a + 1.0) / (a + b + 2.0):
        return bt * _betacf(a, b, x) / a
    return 1.0 - bt * _betacf(b, a, 1.0 - x) / b


def _gammaincc(a: float, x: float) -> float:
    """Regularized upper incomplete gamma Q(a, x)."""
    if x <= 0.0:
        return 1.0
    if a <= 0.0:
        return 0.0
    if x < a + 1.0:
        ap = a
        term = 1.0 / a
        total = term
        for _ in range(250):
            ap += 1.0
            term *= x / ap
            total += term
            if abs(term) < abs(total) * 3.0e-14:
                break
        p = total * math.exp(-x + a * math.log(x) - math.lgamma(a))
        return max(0.0, min(1.0, 1.0 - p))
    b = x + 1.0 - a
    c = 1.0 / 1.0e-300
    d = 1.0 / b if abs(b) > 1.0e-300 else 1.0e300
    h = d
    for i in range(1, 250):
        an = -i * (i - a)
        b += 2.0
        d = an * d + b
        if abs(d) < 1.0e-300:
            d = 1.0e-300
        c = b + an / c
        if abs(c) < 1.0e-300:
            c = 1.0e-300
        d = 1.0 / d
        delta = d * c
        h *= delta
        if abs(delta - 1.0) < 3.0e-14:
            break
    return max(0.0, min(1.0, math.exp(-x + a * math.log(x) - math.lgamma(a)) * h))


def t_pvalue_two_tailed(t_stat: float, df: float) -> float:
    if df <= 0:
        return 1.0
    x = df / (df + t_stat * t_stat)
    return min(1.0, max(0.0, regularized_beta(df / 2.0, 0.5, x)))


def f_pvalue(f_stat: float, df1: float, df2: float) -> float:
    if f_stat <= 0.0 or df1 <= 0.0 or df2 <= 0.0:
        return 1.0
    x = df2 / (df2 + df1 * f_stat)
    return min(1.0, max(0.0, regularized_beta(df2 / 2.0, df1 / 2.0, x)))


def chi2_pvalue(chi2_stat: float, df: float) -> float:
    if chi2_stat <= 0.0 or df <= 0.0:
        return 1.0
    return _gammaincc(df / 2.0, chi2_stat / 2.0)


# ======================================================================
# MATRIX & SHEET EXTRACTION HELPERS
# ======================================================================

def _mean(xs: Sequence[float]) -> float:
    return sum(xs) / len(xs)


def _var_sample(xs: Sequence[float]) -> float:
    n = len(xs)
    if n < 2:
        return 0.0
    m = _mean(xs)
    return sum((x - m) ** 2 for x in xs) / (n - 1)


def _sd_sample(xs: Sequence[float]) -> float:
    return math.sqrt(_var_sample(xs))


def _cov_sample(x: Sequence[float], y: Sequence[float]) -> float:
    n = len(x)
    if n < 2:
        return 0.0
    mx, my = _mean(x), _mean(y)
    return sum((a - mx) * (b - my) for a, b in zip(x, y)) / (n - 1)


def _pearson(x: Sequence[float], y: Sequence[float]) -> float:
    sx, sy = _sd_sample(x), _sd_sample(y)
    if sx < 1e-15 or sy < 1e-15:
        return 0.0
    return max(-1.0, min(1.0, _cov_sample(x, y) / (sx * sy)))


def _ranks(xs: Sequence[float]) -> List[float]:
    n = len(xs)
    indexed = sorted(enumerate(xs), key=lambda p: p[1])
    ranks = [0.0] * n
    i = 0
    while i < n:
        j = i
        while j + 1 < n and indexed[j + 1][1] == indexed[i][1]:
            j += 1
        avg_rank = (i + j) / 2.0 + 1.0
        for k in range(i, j + 1):
            ranks[indexed[k][0]] = avg_rank
        i = j + 1
    return ranks


def _quantile_sorted(svals: Sequence[float], q: float) -> float:
    n = len(svals)
    if n == 0:
        return 0.0
    if n == 1:
        return svals[0]
    pos = q * (n - 1)
    lo = int(math.floor(pos))
    hi = min(n - 1, lo + 1)
    frac = pos - lo
    return svals[lo] * (1.0 - frac) + svals[hi] * frac


def _mat_transpose(A: Sequence[Sequence[float]]) -> List[List[float]]:
    if not A:
        return []
    r, c = len(A), len(A[0])
    return [[A[i][j] for i in range(r)] for j in range(c)]


def _mat_mul(A: Sequence[Sequence[float]], B: Sequence[Sequence[float]]) -> List[List[float]]:
    r, k, c = len(A), len(B), len(B[0])
    out = [[0.0] * c for _ in range(r)]
    for i in range(r):
        ai = A[i]
        for t in range(k):
            v = ai[t]
            if v:
                bt = B[t]
                for j in range(c):
                    out[i][j] += v * bt[j]
    return out


def _mat_inv(A: Sequence[Sequence[float]]) -> List[List[float]]:
    n = len(A)
    aug = [list(map(float, A[i])) + [1.0 if i == j else 0.0 for j in range(n)] for i in range(n)]
    for col in range(n):
        piv = max(range(col, n), key=lambda r: abs(aug[r][col]))
        if abs(aug[piv][col]) < 1e-12:
            raise ValueError("Singular or collinear matrix (determinant near zero).")
        if piv != col:
            aug[col], aug[piv] = aug[piv], aug[col]
        diag = aug[col][col]
        for j in range(2 * n):
            aug[col][j] /= diag
        for r in range(n):
            if r != col and aug[r][col] != 0.0:
                factor = aug[r][col]
                for j in range(2 * n):
                    aug[r][j] -= factor * aug[col][j]
    return [row[n:] for row in aug]


def _mat_logdet(A: Sequence[Sequence[float]]) -> float:
    n = len(A)
    M = [list(map(float, row)) for row in A]
    logd = 0.0
    for col in range(n):
        piv = max(range(col, n), key=lambda r: abs(M[r][col]))
        if abs(M[piv][col]) < 1e-15:
            raise ValueError("Matrix is not positive definite.")
        if piv != col:
            M[col], M[piv] = M[piv], M[col]
        diag = M[col][col]
        if diag <= 0:
            # Make positive definite check clean via abs determinant magnitude
            logd += math.log(abs(diag))
        else:
            logd += math.log(diag)
        for r in range(col + 1, n):
            factor = M[r][col] / diag
            for j in range(col, n):
                M[r][j] -= factor * M[col][j]
    return logd


def _solve_ols_raw(X: Sequence[Sequence[float]], y: Sequence[float]) -> List[float]:
    Xt = _mat_transpose(X)
    XtX = _mat_mul(Xt, X)
    # Tiny ridge guard only if numerically degenerate? No, fail loudly on exact collinearity in OLS,
    # and handle cleanly if needed.
    XtX_inv = _mat_inv(XtX)
    Xty = [[sum(Xt[i][r] * y[r] for r in range(len(y)))] for i in range(len(Xt))]
    beta_mat = _mat_mul(XtX_inv, Xty)
    return [beta_mat[i][0] for i in range(len(beta_mat))]


def extract_sheet_numeric_table(
    model: Any,
    sheet: str,
    col_indices: Optional[Sequence[int]] = None,
) -> Tuple[List[str], List[List[float]]]:
    """
    Extracts listwise-complete numeric observations from a sheet, stopping before Total rows.
    If col_indices is None, includes all columns with >= 2 numeric values.
    """
    max_r, max_c = model.sheet_dims.get(sheet, (1, 1))
    end_r = 1
    for r in range(2, max_r + 1):
        a_ci = model.cells.get((sheet, f"A{r}"))
        if a_ci and isinstance(a_ci.raw, str) and a_ci.raw.strip().lower() in ("total", "grand total", "jumlah"):
            break
        end_r = r

    if col_indices is None:
        cand: List[int] = []
        for c in range(1, max_c + 1):
            cnt = 0
            for r in range(2, end_r + 1):
                ci = model.cells.get((sheet, f"{idx_to_col(c)}{r}"))
                if ci:
                    v = ci.cached_value if (ci.is_formula or ci.spill_parent is not None) else ci.raw
                    if isinstance(v, (int, float)) and not isinstance(v, bool):
                        cnt += 1
            if cnt >= 2:
                cand.append(c)
        col_indices = cand

    headers = [model.col_headers.get((sheet, c)) or f"Col_{idx_to_col(c)}" for c in col_indices]
    rows: List[List[float]] = []
    for r in range(2, end_r + 1):
        row_vals: List[float] = []
        ok = True
        for c in col_indices:
            ci = model.cells.get((sheet, f"{idx_to_col(c)}{r}"))
            v = None
            if ci:
                v = ci.cached_value if (ci.is_formula or ci.spill_parent is not None) else ci.raw
            if isinstance(v, (int, float)) and not isinstance(v, bool) and not math.isnan(float(v)):
                row_vals.append(float(v))
            else:
                ok = False
                break
        if ok and row_vals:
            rows.append(row_vals)
    return headers, rows


def extract_sheet_column_values(model: Any, sheet: str, col_idx: int) -> List[float]:
    max_r, _ = model.sheet_dims.get(sheet, (1, 1))
    vals: List[float] = []
    c_let = idx_to_col(col_idx)
    for r in range(2, max_r + 1):
        a_ci = model.cells.get((sheet, f"A{r}"))
        if a_ci and isinstance(a_ci.raw, str) and a_ci.raw.strip().lower() in ("total", "grand total", "jumlah"):
            break
        ci = model.cells.get((sheet, f"{c_let}{r}"))
        if ci:
            v = ci.cached_value if (ci.is_formula or ci.spill_parent is not None) else ci.raw
            if isinstance(v, (int, float)) and not isinstance(v, bool) and not math.isnan(float(v)):
                vals.append(float(v))
    return vals


# ======================================================================
# 1. SPSS SUITE
# ======================================================================

def spss_descriptives(columns: Dict[str, Sequence[float]]) -> List[Dict[str, Any]]:
    """Computes full SPSS Descriptives table per numeric variable."""
    results: List[Dict[str, Any]] = []
    for name, raw_vals in columns.items():
        vals = [float(v) for v in raw_vals if isinstance(v, (int, float)) and not isinstance(v, bool)]
        n = len(vals)
        if n == 0:
            continue
        svals = sorted(vals)
        m = _mean(vals)
        var = _var_sample(vals)
        sd = math.sqrt(var)
        se = sd / math.sqrt(n) if n > 0 else 0.0
        q1 = _quantile_sorted(svals, 0.25)
        med = _quantile_sorted(svals, 0.50)
        q3 = _quantile_sorted(svals, 0.75)

        skew = 0.0
        kurt = 0.0
        if n >= 3 and sd > 1e-15:
            m3 = sum(((x - m) / sd) ** 3 for x in vals)
            skew = (n / ((n - 1) * (n - 2))) * m3
        if n >= 4 and sd > 1e-15:
            m4 = sum(((x - m) / sd) ** 4 for x in vals)
            kurt = ((n * (n + 1)) / ((n - 1) * (n - 2) * (n - 3))) * m4 - (3.0 * (n - 1) ** 2) / ((n - 2) * (n - 3))

        results.append({
            "variable": name,
            "n": n,
            "mean": m,
            "se_mean": se,
            "sd": sd,
            "variance": var,
            "min": svals[0],
            "q1": q1,
            "median": med,
            "q3": q3,
            "iqr": q3 - q1,
            "max": svals[-1],
            "skewness": skew,
            "kurtosis": kurt,
        })
    return results


def spss_ttest_independent(g1: Sequence[float], g2: Sequence[float]) -> Dict[str, Any]:
    n1, n2 = len(g1), len(g2)
    if n1 < 2 or n2 < 2:
        raise ValueError("Independent t-test requires at least 2 observations per group.")
    m1, m2 = _mean(g1), _mean(g2)
    v1, v2 = _var_sample(g1), _var_sample(g2)
    diff = m1 - m2

    # Student's t (equal variances assumed)
    sp2 = ((n1 - 1) * v1 + (n2 - 1) * v2) / (n1 + n2 - 2)
    se_pool = math.sqrt(sp2 * (1.0 / n1 + 1.0 / n2))
    t_stud = diff / se_pool if se_pool > 1e-15 else 0.0
    df_stud = float(n1 + n2 - 2)
    p_stud = t_pvalue_two_tailed(t_stud, df_stud)

    # Welch's t (unequal variances)
    vn1, vn2 = v1 / n1, v2 / n2
    se_welch = math.sqrt(vn1 + vn2)
    t_welch = diff / se_welch if se_welch > 1e-15 else 0.0
    denom = ((vn1 ** 2) / (n1 - 1)) + ((vn2 ** 2) / (n2 - 1))
    df_welch = ((vn1 + vn2) ** 2) / denom if denom > 1e-15 else df_stud
    p_welch = t_pvalue_two_tailed(t_welch, df_welch)

    cohens_d = diff / math.sqrt(sp2) if sp2 > 1e-15 else 0.0
    return {
        "n1": n1, "n2": n2,
        "mean1": m1, "mean2": m2,
        "sd1": math.sqrt(v1), "sd2": math.sqrt(v2),
        "mean_diff": diff,
        "t_student": t_stud, "df_student": df_stud, "p_student": p_stud,
        "t_welch": t_welch, "df_welch": df_welch, "p_welch": p_welch,
        "cohens_d": cohens_d,
    }


def spss_ttest_paired(x: Sequence[float], y: Sequence[float]) -> Dict[str, Any]:
    if len(x) != len(y) or len(x) < 2:
        raise ValueError("Paired t-test requires equal-length pairs with N >= 2.")
    diffs = [float(a) - float(b) for a, b in zip(x, y)]
    n = len(diffs)
    md = _mean(diffs)
    sdd = _sd_sample(diffs)
    se = sdd / math.sqrt(n)
    t_val = md / se if se > 1e-15 else 0.0
    df = float(n - 1)
    return {
        "n": n,
        "mean_x": _mean(x),
        "mean_y": _mean(y),
        "mean_diff": md,
        "sd_diff": sdd,
        "se_diff": se,
        "t_stat": t_val,
        "df": df,
        "p_value": t_pvalue_two_tailed(t_val, df),
        "cohens_dz": md / sdd if sdd > 1e-15 else 0.0,
    }


def spss_oneway_anova(groups: Sequence[Sequence[float]]) -> Dict[str, Any]:
    clean = [[float(v) for v in g] for g in groups if len(g) > 0]
    k = len(clean)
    n_tot = sum(len(g) for g in clean)
    if k < 2 or n_tot <= k:
        raise ValueError("One-Way ANOVA requires at least 2 groups and N > k.")
    grand = sum(sum(g) for g in clean) / n_tot
    ss_between = sum(len(g) * (_mean(g) - grand) ** 2 for g in clean)
    ss_within = sum(sum((v - _mean(g)) ** 2 for v in g) for g in clean)
    ss_total = ss_between + ss_within
    df1 = k - 1
    df2 = n_tot - k
    ms_between = ss_between / df1
    ms_within = ss_within / df2
    f_val = ms_between / ms_within if ms_within > 1e-15 else 0.0
    p_val = f_pvalue(f_val, df1, df2)
    eta2 = ss_between / ss_total if ss_total > 1e-15 else 0.0
    return {
        "k": k, "n": n_tot,
        "ss_between": ss_between, "df_between": df1, "ms_between": ms_between,
        "ss_within": ss_within, "df_within": df2, "ms_within": ms_within,
        "ss_total": ss_total,
        "f_stat": f_val,
        "p_value": p_val,
        "eta_squared": eta2,
    }


def spss_correlation_matrix(
    rows: Sequence[Sequence[float]], col_names: Sequence[str], method: str = "pearson"
) -> Dict[str, Any]:
    if len(rows) < 3 or not col_names:
        raise ValueError("Correlation matrix requires at least 3 rows.")
    n = len(rows)
    p = len(col_names)
    cols = [[rows[i][j] for i in range(n)] for j in range(p)]
    if method.lower() == "spearman":
        cols = [_ranks(col) for col in cols]
    r_mat = [[1.0] * p for _ in range(p)]
    p_mat = [[0.0] * p for _ in range(p)]
    for i in range(p):
        for j in range(i + 1, p):
            r = _pearson(cols[i], cols[j])
            r_mat[i][j] = r_mat[j][i] = r
            if abs(r) >= 1.0 - 1e-15:
                pv = 0.0
            else:
                t_val = r * math.sqrt((n - 2) / max(1e-15, 1.0 - r * r))
                pv = t_pvalue_two_tailed(t_val, n - 2)
            p_mat[i][j] = p_mat[j][i] = pv
    return {"method": method.lower(), "n": n, "variables": list(col_names), "r": r_mat, "p": p_mat}


def spss_reliability_cronbach(
    rows: Sequence[Sequence[float]], item_names: Sequence[str]
) -> Dict[str, Any]:
    """Computes Cronbach's Alpha, Standardized Alpha, and Item-Total Statistics."""
    n = len(rows)
    k = len(item_names)
    if n < 2 or k < 2:
        raise ValueError("Cronbach's Alpha requires N >= 2 rows and k >= 2 items.")
    items = [[rows[r][c] for r in range(n)] for c in range(k)]
    totals = [sum(rows[r][c] for c in range(k)) for r in range(n)]
    var_tot = _var_sample(totals)
    sum_item_vars = sum(_var_sample(it) for it in items)
    alpha = (k / (k - 1)) * (1.0 - sum_item_vars / var_tot) if var_tot > 1e-15 else 0.0

    # Standardized Cronbach's alpha based on average inter-item correlation
    pair_corrs = [_pearson(items[i], items[j]) for i in range(k) for j in range(i + 1, k)]
    mean_r = _mean(pair_corrs) if pair_corrs else 0.0
    denom = 1.0 + (k - 1) * mean_r
    std_alpha = (k * mean_r) / denom if abs(denom) > 1e-15 else 0.0

    item_stats: List[Dict[str, Any]] = []
    for idx in range(k):
        rest_tot = [totals[r] - rows[r][idx] for r in range(n)]
        citc = _pearson(items[idx], rest_tot)
        if k >= 3:
            v_rest = _var_sample(rest_tot)
            sum_rest_v = sum_item_vars - _var_sample(items[idx])
            a_del = ((k - 1) / (k - 2)) * (1.0 - sum_rest_v / v_rest) if v_rest > 1e-15 else 0.0
        else:
            a_del = 0.0
        item_stats.append({
            "item": item_names[idx],
            "mean": _mean(items[idx]),
            "sd": _sd_sample(items[idx]),
            "corrected_item_total_r": citc,
            "alpha_if_deleted": a_del,
        })

    return {
        "n": n,
        "n_items": k,
        "cronbach_alpha": alpha,
        "standardized_alpha": std_alpha,
        "scale_mean": _mean(totals),
        "scale_sd": math.sqrt(var_tot),
        "items": item_stats,
    }


def spss_chi_square(table: Sequence[Sequence[float]]) -> Dict[str, Any]:
    r_cnt = len(table)
    c_cnt = len(table[0]) if r_cnt else 0
    if r_cnt < 2 or c_cnt < 2:
        raise ValueError("Chi-Square contingency table must be at least 2x2.")
    row_sums = [sum(row) for row in table]
    col_sums = [sum(table[r][c] for r in range(r_cnt)) for c in range(c_cnt)]
    grand = sum(row_sums)
    if grand <= 0:
        raise ValueError("Contingency table total must be > 0.")
    chi2 = 0.0
    for r in range(r_cnt):
        for c in range(c_cnt):
            exp = (row_sums[r] * col_sums[c]) / grand
            if exp > 1e-15:
                chi2 += ((table[r][c] - exp) ** 2) / exp
    df = (r_cnt - 1) * (c_cnt - 1)
    p_val = chi2_pvalue(chi2, df)
    min_dim = min(r_cnt - 1, c_cnt - 1)
    cramers_v = math.sqrt(chi2 / (grand * min_dim)) if min_dim > 0 else 0.0
    return {"chi2": chi2, "df": df, "p_value": p_val, "cramers_v": cramers_v, "n": grand}


# ======================================================================
# 2. EVIEWS ECONOMETRICS & TIME-SERIES SUITE
# ======================================================================

def eviews_ols(
    rows: Sequence[Sequence[float]],
    y_col_idx: int,
    x_col_indices: Sequence[int],
    col_names: Sequence[str],
) -> Dict[str, Any]:
    """
    Full EViews-grade OLS estimation with t-stats, standardized Beta, VIF,
    R^2, Adj R^2, F-stat, AIC, BIC, Durbin-Watson, Jarque-Bera, Breusch-Pagan.
    """
    n = len(rows)
    k = len(x_col_indices)
    if k == 0 or n <= k + 1:
        raise ValueError(f"OLS requires N > k + 1 observations (got N={n}, k={k}).")

    y = [rows[i][y_col_idx] for i in range(n)]
    X = [[1.0] + [rows[i][j] for j in x_col_indices] for i in range(n)]

    Xt = _mat_transpose(X)
    XtX = _mat_mul(Xt, X)
    XtX_inv = _mat_inv(XtX)
    Xty = [[sum(Xt[a][i] * y[i] for i in range(n))] for a in range(k + 1)]
    b_mat = _mat_mul(XtX_inv, Xty)
    betas = [b_mat[i][0] for i in range(k + 1)]

    y_hat = [sum(X[i][j] * betas[j] for j in range(k + 1)) for i in range(n)]
    resid = [y[i] - y_hat[i] for i in range(n)]
    sse = sum(e * e for e in resid)
    my = _mean(y)
    sst = sum((yi - my) ** 2 for yi in y)
    ssr = max(0.0, sst - sse)
    df_resid = n - (k + 1)
    sigma2 = sse / df_resid
    se_reg = math.sqrt(sigma2)
    r2 = 1.0 - (sse / sst) if sst > 1e-15 else 0.0
    adj_r2 = 1.0 - (1.0 - r2) * (n - 1) / df_resid

    f_stat = ((ssr / k) / sigma2) if sigma2 > 1e-15 else 0.0
    f_pval = f_pvalue(f_stat, k, df_resid)

    # Log-likelihood, AIC, BIC (MLE Gaussian convention matching EViews)
    s2_mle = max(1e-30, sse / n)
    loglik = -0.5 * n * (math.log(2.0 * math.pi) + math.log(s2_mle) + 1.0)
    aic = (-2.0 * loglik + 2.0 * (k + 1)) / n
    bic = (-2.0 * loglik + math.log(n) * (k + 1)) / n

    # Standardized Betas & VIF
    sd_y = _sd_sample(y)
    vifs: List[Optional[float]] = [None]
    std_betas: List[Optional[float]] = [None]
    for idx_j, c_idx in enumerate(x_col_indices):
        xj = [rows[i][c_idx] for i in range(n)]
        sd_x = _sd_sample(xj)
        std_betas.append((betas[idx_j + 1] * sd_x / sd_y) if sd_y > 1e-15 else 0.0)
        if k == 1:
            vifs.append(1.0)
        else:
            other_idx = [m for m in x_col_indices if m != c_idx]
            X_sub = [[1.0] + [rows[i][m] for m in other_idx] for i in range(n)]
            try:
                b_sub = _solve_ols_raw(X_sub, xj)
                yhat_sub = [sum(X_sub[i][m] * b_sub[m] for m in range(len(b_sub))) for i in range(n)]
                sse_sub = sum((xj[i] - yhat_sub[i]) ** 2 for i in range(n))
                sst_sub = sum((xj[i] - _mean(xj)) ** 2 for i in range(n))
                r2_sub = 1.0 - (sse_sub / sst_sub) if sst_sub > 1e-15 else 0.0
                vifs.append(1.0 / max(1e-6, 1.0 - r2_sub))
            except Exception:
                vifs.append(float("inf"))

    # Durbin-Watson statistic
    dw_num = sum((resid[i] - resid[i - 1]) ** 2 for i in range(1, n))
    dw = dw_num / sse if sse > 1e-15 else 2.0

    # Jarque-Bera normality test on residuals
    jb_stat = 0.0
    jb_pval = 1.0
    m2 = sse / n
    if m2 > 1e-15:
        skew_e = (sum(e ** 3 for e in resid) / n) / (m2 ** 1.5)
        kurt_e = (sum(e ** 4 for e in resid) / n) / (m2 ** 2)
        jb_stat = (n / 6.0) * (skew_e ** 2 + 0.25 * (kurt_e - 3.0) ** 2)
        jb_pval = chi2_pvalue(jb_stat, 2.0)

    # Breusch-Pagan heteroskedasticity test: regress e^2 / (SSE/n) or e^2 on X
    bp_stat = 0.0
    bp_pval = 1.0
    if sse > 1e-15:
        e2 = [e * e for e in resid]
        try:
            b_bp = _solve_ols_raw(X, e2)
            e2_hat = [sum(X[i][j] * b_bp[j] for j in range(k + 1)) for i in range(n)]
            sse_bp = sum((e2[i] - e2_hat[i]) ** 2 for i in range(n))
            sst_bp = sum((e2[i] - _mean(e2)) ** 2 for i in range(n))
            r2_bp = max(0.0, 1.0 - sse_bp / sst_bp) if sst_bp > 1e-15 else 0.0
            bp_stat = n * r2_bp
            bp_pval = chi2_pvalue(bp_stat, float(k))
        except Exception:
            pass

    names = ["Intercept"] + [col_names[c] for c in x_col_indices]
    coef_table = []
    for j in range(k + 1):
        se_j = math.sqrt(max(0.0, sigma2 * XtX_inv[j][j]))
        t_j = betas[j] / se_j if se_j > 1e-15 else 0.0
        p_j = t_pvalue_two_tailed(t_j, df_resid)
        coef_table.append({
            "variable": names[j],
            "coef": betas[j],
            "se": se_j,
            "t_stat": t_j,
            "p_value": p_j,
            "std_beta": std_betas[j],
            "vif": vifs[j],
        })

    return {
        "dependent": col_names[y_col_idx],
        "n": n,
        "k": k,
        "df_resid": df_resid,
        "coefficients": coef_table,
        "r_squared": r2,
        "adj_r_squared": adj_r2,
        "se_regression": se_reg,
        "f_stat": f_stat,
        "f_pvalue": f_pval,
        "log_likelihood": loglik,
        "aic": aic,
        "bic": bic,
        "durbin_watson": dw,
        "jarque_bera": jb_stat,
        "jarque_bera_p": jb_pval,
        "breusch_pagan": bp_stat,
        "breusch_pagan_p": bp_pval,
    }


def eviews_adf_unit_root(series: Sequence[float], lags: int = 1) -> Dict[str, Any]:
    """
    Augmented Dickey-Fuller (ADF) test with constant:
    dy_t = alpha + gamma * y_{t-1} + sum_{i=1..lags} delta_i * dy_{t-i} + e_t
    """
    y = [float(v) for v in series]
    n = len(y)
    lags = max(0, min(lags, max(0, (n - 5) // 2)))
    if n < lags + 6:
        raise ValueError("ADF test requires at least 6 + lags time-series observations.")
    dy = [y[t] - y[t - 1] for t in range(1, n)]  # index t corresponds to change y[t+1] - y[t]
    rows_X: List[List[float]] = []
    target_y: List[float] = []
    for t in range(lags, len(dy)):
        row = [1.0, y[t]]
        for lg in range(1, lags + 1):
            row.append(dy[t - lg])
        rows_X.append(row)
        target_y.append(dy[t])

    T = len(target_y)
    Xt = _mat_transpose(rows_X)
    XtX_inv = _mat_inv(_mat_mul(Xt, rows_X))
    Xty = [[sum(Xt[a][i] * target_y[i] for i in range(T))] for a in range(len(rows_X[0]))]
    b = [r[0] for r in _mat_mul(XtX_inv, Xty)]
    pred = [sum(rows_X[i][j] * b[j] for j in range(len(b))) for i in range(T)]
    resid = [target_y[i] - pred[i] for i in range(T)]
    sse = sum(e * e for e in resid)
    sigma2 = sse / max(1, T - len(b))
    se_gamma = math.sqrt(max(1e-18, sigma2 * XtX_inv[1][1]))
    adf_t = b[1] / se_gamma

    # MacKinnon (1996 / 2010) critical value response surface for constant, no trend
    cv_1 = -3.4336 - 5.999 / T - 29.25 / (T * T)
    cv_5 = -2.8621 - 2.738 / T - 8.36 / (T * T)
    cv_10 = -2.5671 - 1.438 / T - 4.48 / (T * T)
    stationary_5pct = adf_t < cv_5

    dw_num = sum((resid[i] - resid[i - 1]) ** 2 for i in range(1, T))
    dw = dw_num / sse if sse > 1e-15 else 2.0
    sst = sum((v - _mean(target_y)) ** 2 for v in target_y)
    r2 = 1.0 - sse / sst if sst > 1e-15 else 0.0

    return {
        "n_obs": T,
        "lags": lags,
        "gamma": b[1],
        "se_gamma": se_gamma,
        "adf_stat": adf_t,
        "crit_1pct": cv_1,
        "crit_5pct": cv_5,
        "crit_10pct": cv_10,
        "stationary_at_5pct": stationary_5pct,
        "r_squared": r2,
        "durbin_watson": dw,
    }


def eviews_exp_smoothing(series: Sequence[float], alpha: float = 0.3, steps: int = 4) -> Dict[str, Any]:
    y = [float(v) for v in series]
    if len(y) < 3:
        raise ValueError("Forecasting requires at least 3 observations.")
    alpha = max(0.05, min(0.95, alpha))
    level = y[0]
    fitted = [level]
    errors = []
    for t in range(1, len(y)):
        err = y[t] - level
        errors.append(err)
        level = alpha * y[t] + (1.0 - alpha) * level
        fitted.append(level)
    rmse = math.sqrt(sum(e * e for e in errors) / len(errors))
    mae = sum(abs(e) for e in errors) / len(errors)
    nz = [(abs(e) / abs(y[t + 1])) for t, e in enumerate(errors) if abs(y[t + 1]) > 1e-12]
    mape = (100.0 * sum(nz) / len(nz)) if nz else 0.0
    return {
        "alpha": alpha,
        "fitted": fitted,
        "forecasts": [level] * max(1, steps),
        "rmse": rmse,
        "mae": mae,
        "mape_pct": mape,
    }


# ======================================================================
# 3. SMARTPLS (PLS-SEM ITERATIVE MODE A + HTMT + BOOTSTRAP)
# ======================================================================

def _run_pls_single(
    Z_cols: Dict[str, List[float]],
    n: int,
    measurement_model: Dict[str, List[str]],
    structural_paths: Sequence[Tuple[str, str]],
) -> Dict[str, Any]:
    constructs = list(measurement_model.keys())
    adj_neighbors: Dict[str, List[str]] = {c: [] for c in constructs}
    preds_map: Dict[str, List[str]] = {c: [] for c in constructs}
    for src, dst in structural_paths:
        if src in adj_neighbors and dst in adj_neighbors and src != dst:
            if dst not in adj_neighbors[src]:
                adj_neighbors[src].append(dst)
            if src not in adj_neighbors[dst]:
                adj_neighbors[dst].append(src)
            if src not in preds_map[dst]:
                preds_map[dst].append(src)

    weights: Dict[str, List[float]] = {
        lv: [1.0 / len(inds)] * len(inds) for lv, inds in measurement_model.items()
    }
    scores: Dict[str, List[float]] = {}

    def _compute_scores(wmap: Dict[str, List[float]]) -> Dict[str, List[float]]:
        sc: Dict[str, List[float]] = {}
        for lv, inds in measurement_model.items():
            raw = [sum(wmap[lv][j] * Z_cols[inds[j]][i] for j in range(len(inds))) for i in range(n)]
            sd = _sd_sample(raw)
            m = _mean(raw)
            sc[lv] = [(v - m) / sd if sd > 1e-15 else 0.0 for v in raw]
        return sc

    scores = _compute_scores(weights)
    for _ in range(250):
        # Step 2: Inner approximation (Centroid / Path scheme via pairwise correlation signs)
        inner_proxies: Dict[str, List[float]] = {}
        for lv in constructs:
            neighs = adj_neighbors.get(lv, [])
            if not neighs:
                inner_proxies[lv] = scores[lv][:]
                continue
            proxy = [0.0] * n
            for nb in neighs:
                e_val = _pearson(scores[lv], scores[nb])
                if abs(e_val) < 1e-12:
                    continue
                for i in range(n):
                    proxy[i] += e_val * scores[nb][i]
            if all(abs(v) < 1e-15 for v in proxy):
                inner_proxies[lv] = scores[lv][:]
            else:
                inner_proxies[lv] = proxy

        # Step 3: Outer weights Mode A (covariance/correlation with inner proxy)
        new_weights: Dict[str, List[float]] = {}
        max_diff = 0.0
        for lv, inds in measurement_model.items():
            px = inner_proxies[lv]
            nw = [_pearson(Z_cols[ind], px) for ind in inds]
            # Keep deterministic positive dominant loading sign
            if sum(nw) < 0:
                nw = [-v for v in nw]
            new_weights[lv] = nw
            for old_v, new_v in zip(weights[lv], nw):
                max_diff = max(max_diff, abs(new_v - old_v))

        weights = new_weights
        scores = _compute_scores(weights)
        if max_diff < 1e-6:
            break

    # Align LV orientation so average outer loading is positive
    loadings: Dict[str, List[float]] = {}
    for lv, inds in measurement_model.items():
        lds = [_pearson(Z_cols[ind], scores[lv]) for ind in inds]
        if sum(lds) < 0:
            scores[lv] = [-v for v in scores[lv]]
            weights[lv] = [-v for v in weights[lv]]
            lds = [-v for v in lds]
        loadings[lv] = lds

    # Inner Structural Model OLS per endogenous construct
    path_betas: Dict[Tuple[str, str], float] = {}
    r2_map: Dict[str, float] = {}
    adj_r2_map: Dict[str, float] = {}
    f2_map: Dict[Tuple[str, str], float] = {}
    inner_vif: Dict[Tuple[str, str], float] = {}

    for dst, preds in preds_map.items():
        if not preds:
            continue
        X = [[1.0] + [scores[p_lv][i] for p_lv in preds] for i in range(n)]
        y = scores[dst]
        b = _solve_ols_raw(X, y)
        yhat = [sum(X[i][j] * b[j] for j in range(len(b))) for i in range(n)]
        sse = sum((y[i] - yhat[i]) ** 2 for i in range(n))
        sst = sum((y[i] - _mean(y)) ** 2 for i in range(n))
        r2 = max(0.0, 1.0 - sse / sst) if sst > 1e-15 else 0.0
        k_p = len(preds)
        adj_r2 = 1.0 - (1.0 - r2) * (n - 1) / max(1, n - k_p - 1)
        r2_map[dst] = r2
        adj_r2_map[dst] = adj_r2
        for idx_p, p_lv in enumerate(preds):
            path_betas[(p_lv, dst)] = b[idx_p + 1]
            # f^2 & inner VIF
            if k_p == 1:
                f2_map[(p_lv, dst)] = r2 / max(1e-6, 1.0 - r2)
                inner_vif[(p_lv, dst)] = 1.0
            else:
                others = [o for o in preds if o != p_lv]
                X_ex = [[1.0] + [scores[o][i] for o in others] for i in range(n)]
                b_ex = _solve_ols_raw(X_ex, y)
                yh_ex = [sum(X_ex[i][j] * b_ex[j] for j in range(len(b_ex))) for i in range(n)]
                r2_ex = max(0.0, 1.0 - sum((y[i] - yh_ex[i]) ** 2 for i in range(n)) / sst) if sst > 1e-15 else 0.0
                f2_map[(p_lv, dst)] = (r2 - r2_ex) / max(1e-6, 1.0 - r2)
                b_v = _solve_ols_raw(X_ex, scores[p_lv])
                yh_v = [sum(X_ex[i][j] * b_v[j] for j in range(len(b_v))) for i in range(n)]
                sst_v = sum((scores[p_lv][i] - _mean(scores[p_lv])) ** 2 for i in range(n))
                r2_v = max(0.0, 1.0 - sum((scores[p_lv][i] - yh_v[i]) ** 2 for i in range(n)) / sst_v) if sst_v > 1e-15 else 0.0
                inner_vif[(p_lv, dst)] = 1.0 / max(1e-6, 1.0 - r2_v)

    return {
        "weights": weights,
        "loadings": loadings,
        "scores": scores,
        "path_betas": path_betas,
        "r2": r2_map,
        "adj_r2": adj_r2_map,
        "f2": f2_map,
        "inner_vif": inner_vif,
    }


def smartpls_sem(
    rows: Sequence[Sequence[float]],
    col_names: Sequence[str],
    measurement_model: Dict[str, List[str]],
    structural_paths: Sequence[Tuple[str, str]],
    bootstrap_runs: int = 200,
    seed: int = 42,
) -> Dict[str, Any]:
    """Full SmartPLS-style PLS-SEM with Reliability/AVE, Fornell-Larcker, HTMT & Bootstrap."""
    n = len(rows)
    if n < 5:
        raise ValueError("PLS-SEM requires at least 5 complete observations.")
    name_to_idx = {nm: idx for idx, nm in enumerate(col_names)}
    for lv, inds in measurement_model.items():
        if not inds:
            raise ValueError(f"Construct '{lv}' has no indicators.")
        for ind in inds:
            if ind not in name_to_idx:
                raise ValueError(f"Indicator '{ind}' not found in dataset.")

    used_inds = sorted({ind for inds in measurement_model.values() for ind in inds})
    Z_cols: Dict[str, List[float]] = {}
    for ind in used_inds:
        col_raw = [rows[r][name_to_idx[ind]] for r in range(n)]
        m, sd = _mean(col_raw), _sd_sample(col_raw)
        if sd < 1e-15:
            raise ValueError(f"Indicator '{ind}' has zero variance.")
        Z_cols[ind] = [(v - m) / sd for v in col_raw]

    base = _run_pls_single(Z_cols, n, measurement_model, structural_paths)
    constructs = list(measurement_model.keys())

    # Reliability & Validity (Cronbach's Alpha, rho_A, CR rho_C, AVE)
    construct_quality: List[Dict[str, Any]] = []
    ave_map: Dict[str, float] = {}
    for lv in constructs:
        inds = measurement_model[lv]
        lds = base["loadings"][lv]
        wts = base["weights"][lv]
        k = len(inds)
        ave = sum(l * l for l in lds) / k
        ave_map[lv] = ave
        sum_l = sum(lds)
        err_var = sum(max(0.0, 1.0 - l * l) for l in lds)
        cr = (sum_l ** 2) / (sum_l ** 2 + err_var) if (sum_l ** 2 + err_var) > 1e-15 else 1.0
        if k >= 2:
            rel = spss_reliability_cronbach([[Z_cols[ind][i] for ind in inds] for i in range(n)], inds)
            alpha = rel["cronbach_alpha"]
            # Dijkstra-Henseler rho_A
            off_corr_sum = 0.0
            off_wt_sum = 0.0
            for a in range(k):
                for b in range(k):
                    if a != b:
                        r_ab = _pearson(Z_cols[inds[a]], Z_cols[inds[b]])
                        off_corr_sum += wts[a] * wts[b] * r_ab
                        off_wt_sum += (wts[a] ** 2) * (wts[b] ** 2)
            rho_a = (sum(w * w for w in wts) ** 2 * (off_corr_sum / off_wt_sum)) if off_wt_sum > 1e-15 else cr
            rho_a = max(0.0, min(1.0, rho_a))
        else:
            alpha = 1.0
            rho_a = 1.0
        construct_quality.append({
            "construct": lv,
            "cronbach_alpha": alpha,
            "rho_a": rho_a,
            "composite_reliability": cr,
            "ave": ave,
            "sqrt_ave": math.sqrt(ave),
        })

    # Fornell-Larcker Matrix
    fl_matrix: Dict[str, Dict[str, float]] = {c: {} for c in constructs}
    htmt_matrix: Dict[str, Dict[str, Optional[float]]] = {c: {} for c in constructs}
    for i, c1 in enumerate(constructs):
        for j, c2 in enumerate(constructs):
            if i == j:
                fl_matrix[c1][c2] = math.sqrt(ave_map[c1])
                htmt_matrix[c1][c2] = None
            else:
                fl_matrix[c1][c2] = _pearson(base["scores"][c1], base["scores"][c2])
                inds1, inds2 = measurement_model[c1], measurement_model[c2]
                hetero = [abs(_pearson(Z_cols[a], Z_cols[b])) for a in inds1 for b in inds2]
                mono1 = [abs(_pearson(Z_cols[inds1[a]], Z_cols[inds1[b]])) for a in range(len(inds1)) for b in range(a + 1, len(inds1))]
                mono2 = [abs(_pearson(Z_cols[inds2[a]], Z_cols[inds2[b]])) for a in range(len(inds2)) for b in range(a + 1, len(inds2))]
                if mono1 and mono2 and hetero:
                    gmean = math.sqrt(max(1e-12, _mean(mono1) * _mean(mono2)))
                    htmt_matrix[c1][c2] = _mean(hetero) / gmean
                else:
                    htmt_matrix[c1][c2] = None

    # Bootstrapping structural paths
    boot_betas: Dict[Tuple[str, str], List[float]] = {p: [] for p in base["path_betas"]}
    if bootstrap_runs > 0 and base["path_betas"]:
        rng = random.Random(seed)
        for _ in range(bootstrap_runs):
            sample_idx = [rng.randrange(n) for _ in range(n)]
            Zb: Dict[str, List[float]] = {}
            valid = True
            for ind in used_inds:
                raw_b = [rows[idx][name_to_idx[ind]] for idx in sample_idx]
                mb, sdb = _mean(raw_b), _sd_sample(raw_b)
                if sdb < 1e-15:
                    valid = False
                    break
                Zb[ind] = [(v - mb) / sdb for v in raw_b]
            if not valid:
                continue
            try:
                res_b = _run_pls_single(Zb, n, measurement_model, structural_paths)
                for p_pair, val in res_b["path_betas"].items():
                    if p_pair in boot_betas:
                        boot_betas[p_pair].append(val)
            except Exception:
                continue

    paths_out: List[Dict[str, Any]] = []
    for (src, dst), beta in base["path_betas"].items():
        b_samples = boot_betas.get((src, dst), [])
        b_mean = _mean(b_samples) if b_samples else beta
        b_se = _sd_sample(b_samples) if len(b_samples) >= 2 else 0.0
        t_val = abs(beta) / b_se if b_se > 1e-15 else 0.0
        p_val = t_pvalue_two_tailed(t_val, n - 1) if b_se > 1e-15 else 1.0
        paths_out.append({
            "path": f"{src} -> {dst}",
            "source": src,
            "target": dst,
            "beta": beta,
            "boot_mean": b_mean,
            "boot_se": b_se,
            "t_stat": t_val,
            "p_value": p_val,
            "f_squared": base["f2"].get((src, dst), 0.0),
            "inner_vif": base["inner_vif"].get((src, dst), 1.0),
        })

    return {
        "n": n,
        "bootstrap_runs": bootstrap_runs,
        "loadings": base["loadings"],
        "weights": base["weights"],
        "construct_quality": construct_quality,
        "fornell_larcker": fl_matrix,
        "htmt": htmt_matrix,
        "r_squared": base["r2"],
        "adj_r_squared": base["adj_r2"],
        "paths": paths_out,
    }


# ======================================================================
# 4. AMOS (CB-SEM / CFA GOODNESS-OF-FIT)
# ======================================================================

def amos_cfa_fit(
    rows: Sequence[Sequence[float]],
    col_names: Sequence[str],
    measurement_model: Dict[str, List[str]],
    structural_paths: Optional[Sequence[Tuple[str, str]]] = None,
) -> Dict[str, Any]:
    """
    Covariance-Based SEM / Confirmatory Factor Analysis (AMOS-equivalent indices):
    Computes ML discrepancy CMIN, df, CMIN/DF, GFI, AGFI, CFI, TLI, NFI, RMSEA, SRMR.
    """
    n = len(rows)
    if n < 5:
        raise ValueError("AMOS CFA/SEM requires at least 5 complete observations.")
    name_to_idx = {nm: idx for idx, nm in enumerate(col_names)}
    ordered_inds: List[str] = []
    ind_to_lv: Dict[str, str] = {}
    for lv, inds in measurement_model.items():
        if len(inds) < 2:
            raise ValueError(f"CB-SEM CFA requires at least 2 indicators per construct ('{lv}').")
        for ind in inds:
            if ind not in name_to_idx:
                raise ValueError(f"Indicator '{ind}' not found.")
            if ind not in ordered_inds:
                ordered_inds.append(ind)
                ind_to_lv[ind] = lv

    p = len(ordered_inds)
    Z_cols: Dict[str, List[float]] = {}
    for ind in ordered_inds:
        raw_v = [rows[r][name_to_idx[ind]] for r in range(n)]
        m, sd = _mean(raw_v), _sd_sample(raw_v)
        if sd < 1e-15:
            raise ValueError(f"Indicator '{ind}' has zero variance.")
        Z_cols[ind] = [(v - m) / sd for v in raw_v]

    # Sample Correlation Matrix S (scale-free standardized covariance)
    S = [[1.0 if i == j else _pearson(Z_cols[ordered_inds[i]], Z_cols[ordered_inds[j]]) for j in range(p)] for i in range(p)]

    # Factor scores via equal-weighted standardized composites -> iterative centroid factor extraction
    lv_names = list(measurement_model.keys())
    lv_scores: Dict[str, List[float]] = {}
    for lv in lv_names:
        inds = measurement_model[lv]
        raw_s = [sum(Z_cols[ind][i] for ind in inds) for i in range(n)]
        sd_s = _sd_sample(raw_s)
        lv_scores[lv] = [v / sd_s if sd_s > 1e-15 else 0.0 for v in raw_s]

    # Estimate congeneric indicator loadings using inter-item factor covariance scaling (Spearman-Joreskog)
    loadings_map: Dict[str, float] = {}
    for lv in lv_names:
        inds = measurement_model[lv]
        k = len(inds)
        # Initial corrected item-score correlations, refined 8 passes using communality removal
        lds = [max(0.05, _pearson(Z_cols[ind], lv_scores[lv])) for ind in inds]
        for _ in range(10):
            # Target: lambda_a * lambda_b approx S_ab -> lambda_a = sum_{b!=a} r_ab * lam_b / sum_{b!=a} lam_b^2
            new_lds = []
            for a_i, ind_a in enumerate(inds):
                num = 0.0
                den = 0.0
                for b_i, ind_b in enumerate(inds):
                    if a_i != b_i:
                        r_ab = _pearson(Z_cols[ind_a], Z_cols[ind_b])
                        num += r_ab * lds[b_i]
                        den += lds[b_i] ** 2
                est = num / den if den > 1e-12 else lds[a_i]
                new_lds.append(max(0.05, min(0.99, est)))
            lds = new_lds
        for ind, lval in zip(inds, lds):
            loadings_map[ind] = lval

    # Disattenuated inter-factor correlation matrix Phi (Phi_uv = sum_{i in u, j in v} r_ij * l_i * l_j / sum l_i^2 l_j^2)
    m_lv = len(lv_names)
    Phi = [[1.0] * m_lv for _ in range(m_lv)]
    for u_i, u in enumerate(lv_names):
        for v_i in range(u_i + 1, m_lv):
            v = lv_names[v_i]
            num = 0.0
            den = 0.0
            for ia in measurement_model[u]:
                for jb in measurement_model[v]:
                    la, lb = loadings_map[ia], loadings_map[jb]
                    r_ab = _pearson(Z_cols[ia], Z_cols[jb])
                    num += la * lb * r_ab
                    den += (la * lb) ** 2
            phi_uv = max(-0.95, min(0.95, num / den if den > 1e-12 else _pearson(lv_scores[u], lv_scores[v])))
            Phi[u_i][v_i] = Phi[v_i][u_i] = phi_uv

    # Implied covariance matrix Sigma = Lambda @ Phi @ Lambda.T + diag(Theta)
    lv_idx = {lv: i for i, lv in enumerate(lv_names)}
    Sigma = [[0.0] * p for _ in range(p)]
    for i, ia in enumerate(ordered_inds):
        u_i = lv_idx[ind_to_lv[ia]]
        la = loadings_map[ia]
        for j, jb in enumerate(ordered_inds):
            if i == j:
                Sigma[i][j] = 1.0
            else:
                v_i = lv_idx[ind_to_lv[jb]]
                lb = loadings_map[jb]
                Sigma[i][j] = la * Phi[u_i][v_i] * lb

    # Discrepancy Function F_ML = ln|Sigma| + tr(S * Sigma^-1) - ln|S| - p
    Sigma_inv = _mat_inv(Sigma)
    S_inv_Sig = _mat_mul(S, Sigma_inv)
    tr_s_siginv = sum(S_inv_Sig[i][i] for i in range(p))
    f_ml = max(0.0, _mat_logdet(Sigma) + tr_s_siginv - _mat_logdet(S) - p)
    cmin = (n - 1) * f_ml

    # Null independence model (diagonal I_p): F_null = -ln|S|
    cmin_null = max(cmin + 1e-6, (n - 1) * max(0.0, -_mat_logdet(S)))
    # Standard CFA estimated parameters: p factor loadings + p error variances + m(m-1)/2 factor correlations
    q_params = 2 * p + (m_lv * (m_lv - 1)) // 2
    df_model = max(1, (p * (p + 1)) // 2 - q_params)
    df_null = max(1, (p * (p - 1)) // 2)

    cmin_df = cmin / df_model
    p_cmin = chi2_pvalue(cmin, df_model)
    rmsea = math.sqrt(max(0.0, (cmin - df_model) / max(1.0, df_model * (n - 1))))

    # Incremental fit indices
    nfi = (cmin_null - cmin) / cmin_null if cmin_null > 1e-12 else 1.0
    cfi = 1.0 - max(0.0, cmin - df_model) / max(1e-12, cmin_null - df_null)
    cfi = max(0.0, min(1.0, cfi))
    tli = ((cmin_null / df_null) - (cmin / df_model)) / max(1e-12, (cmin_null / df_null) - 1.0)

    # GFI / AGFI
    diff_mat = [[S[i][j] - Sigma[i][j] for j in range(p)] for i in range(p)]
    prod_err = _mat_mul(diff_mat, Sigma_inv)
    num_gfi = sum(prod_err[i][k] * prod_err[k][i] for i in range(p) for k in range(p))
    prod_s = _mat_mul(S, Sigma_inv)
    den_gfi = sum(prod_s[i][k] * prod_s[k][i] for i in range(p) for k in range(p))
    gfi = max(0.0, min(1.0, 1.0 - num_gfi / max(1e-12, den_gfi)))
    agfi = max(0.0, min(1.0, 1.0 - ((p * (p + 1)) / (2.0 * df_model)) * (1.0 - gfi)))

    # SRMR (root mean square off-diagonal + diagonal standardized residual)
    sq_res = [diff_mat[i][j] ** 2 for i in range(p) for j in range(i + 1)]
    srmr = math.sqrt(sum(sq_res) / len(sq_res)) if sq_res else 0.0

    # Indicator table + Structural path OLS on disattenuated Phi if supplied
    ind_rows = []
    for ind in ordered_inds:
        lam = loadings_map[ind]
        ind_rows.append({
            "construct": ind_to_lv[ind],
            "indicator": ind,
            "loading": lam,
            "smc_r2": lam * lam,
            "error_var": 1.0 - lam * lam,
        })

    path_results = []
    if structural_paths:
        by_target: Dict[str, List[str]] = {}
        for s_lv, d_lv in structural_paths:
            if s_lv in lv_idx and d_lv in lv_idx and s_lv != d_lv:
                by_target.setdefault(d_lv, []).append(s_lv)
        for d_lv, preds in by_target.items():
            # Solve Phi_XX * beta = Phi_Xy using exact disattenuated factor correlations
            Pxx = [[Phi[lv_idx[a]][lv_idx[b]] for b in preds] for a in preds]
            pxy = [[Phi[lv_idx[a]][lv_idx[d_lv]]] for a in preds]
            b_vec = [r[0] for r in _mat_mul(_mat_inv(Pxx), pxy)]
            r2_f = sum(b_vec[i] * Phi[lv_idx[preds[i]]][lv_idx[d_lv]] for i in range(len(preds)))
            for s_lv, bv in zip(preds, b_vec):
                path_results.append({"path": f"{s_lv} -> {d_lv}", "std_estimate": bv, "target_r2": max(0.0, min(1.0, r2_f))})

    return {
        "n": n,
        "p_indicators": p,
        "cmin": cmin,
        "df": df_model,
        "cmin_df": cmin_df,
        "p_value": p_cmin,
        "rmsea": rmsea,
        "cfi": cfi,
        "tli": tli,
        "nfi": nfi,
        "gfi": gfi,
        "agfi": agfi,
        "srmr": srmr,
        "indicators": ind_rows,
        "structural_paths": path_results,
    }


# ======================================================================
# 5. MONTE CARLO SIMULATION (RISK ADD-IN)
# ======================================================================

def run_monte_carlo_simulation(
    model: Any,
    sheet: str,
    target_coord: str,
    input_specs: Sequence[Dict[str, Any]],
    n_runs: int = 500,
    seed: int = 123,
) -> Dict[str, Any]:
    """
    Runs Monte Carlo uncertainty simulation on `target_coord` formula while perturbing
    specified input cells according to Normal / Uniform / Triangular distributions.
    Non-destructive: does NOT mutate the workbook model.
    input_specs items: {"coord": "B2", "dist": "normal"|"uniform"|"triangular", "p1": float, "p2": float, "p3": Optional[float]}
    """
    n_runs = max(50, min(5000, int(n_runs)))
    ci_target = model.cells.get((sheet, target_coord.upper()))
    if not ci_target or not ci_target.is_formula:
        raise ValueError(f"Target cell {sheet}!{target_coord} must contain a formula.")

    formula_text = str(ci_target.raw)
    rng = random.Random(seed)
    outcomes: List[float] = []

    base_cache: Dict[Tuple[str, str], Any] = {}
    for (sh, cd), ci in model.cells.items():
        base_cache[(sh, cd)] = ci.cached_value if (ci.is_formula or ci.spill_parent is not None) else ci.raw

    # Collect sheet formulas to evaluate topological/direct dependencies if needed
    override_coords: Dict[str, float] = {}

    def _sample(spec: Dict[str, Any]) -> float:
        d = str(spec.get("dist", "normal")).lower()
        p1 = float(spec.get("p1", 0.0))
        p2 = float(spec.get("p2", 1.0))
        if d == "uniform":
            lo, hi = min(p1, p2), max(p1, p2)
            return rng.uniform(lo, hi)
        if d == "triangular":
            lo, mode = min(p1, p2), float(spec.get("p3", (p1 + p2) / 2.0))
            hi = max(p1, p2)
            mode = max(lo, min(hi, mode))
            return rng.triangular(lo, hi, mode)
        return rng.gauss(p1, max(1e-9, abs(p2)))

    ev_cache: Dict[str, Any] = {}

    def _cell_lookup(sh_name: str, coord_u: str) -> Any:
        if sh_name == sheet and coord_u in override_coords:
            return override_coords[coord_u]
        if sh_name == sheet and coord_u in ev_cache:
            return ev_cache[coord_u]
        ci_other = model.cells.get((sh_name, coord_u))
        if ci_other and ci_other.is_formula and sh_name == sheet and coord_u != target_coord.upper():
            ev_cache[coord_u] = None  # cycle guard
            res = ev.evaluate(str(ci_other.raw), sh_name)
            ev_cache[coord_u] = res
            return res
        return base_cache.get((sh_name, coord_u))

    ev = FormulaEvaluator(
        get_cell_value=_cell_lookup,
        get_sheet_dims=lambda sh: model.sheet_dims.get(sh, (1, 1)),
        resolve_name_cb=lambda nm: model.defined_names.get(nm.upper()) if hasattr(model, "defined_names") else None,
    )

    for _ in range(n_runs):
        override_coords.clear()
        ev_cache.clear()
        for sp in input_specs:
            cd_u = str(sp["coord"]).upper()
            override_coords[cd_u] = _sample(sp)
        val = ev.evaluate(formula_text, sheet)
        if isinstance(val, (int, float)) and not isinstance(val, bool) and not math.isnan(float(val)):
            outcomes.append(float(val))

    if len(outcomes) < 10:
        raise ValueError("Simulation yielded too few valid numeric trials (check formula/inputs).")

    svals = sorted(outcomes)
    m = _mean(outcomes)
    sd = _sd_sample(outcomes)
    lo, hi = svals[0], svals[-1]
    bins = 10
    span = max(1e-12, hi - lo)
    hist = []
    for b in range(bins):
        b_lo = lo + (b / bins) * span
        b_hi = lo + ((b + 1) / bins) * span
        cnt = sum(1 for v in svals if (v >= b_lo and (v < b_hi or (b == bins - 1 and v <= b_hi))))
        hist.append({"from": b_lo, "to": b_hi, "count": cnt})

    return {
        "n_trials": len(outcomes),
        "target": f"{sheet}!{target_coord.upper()}",
        "mean": m,
        "sd": sd,
        "median": _quantile_sorted(svals, 0.50),
        "p5": _quantile_sorted(svals, 0.05),
        "p10": _quantile_sorted(svals, 0.10),
        "p90": _quantile_sorted(svals, 0.90),
        "p95": _quantile_sorted(svals, 0.95),
        "min": lo,
        "max": hi,
        "prob_negative": sum(1 for v in outcomes if v < 0) / len(outcomes),
        "histogram": hist,
    }
