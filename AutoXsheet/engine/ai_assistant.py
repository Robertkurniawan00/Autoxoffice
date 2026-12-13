"""
AutoXsheet AI & Formula Assistant Engine.
Modes:
1. Built-in Grounded Spreadsheet Helper (offline, deterministic against live workbook data)
2. Local / Cloud Multi-API Providers (Ollama, Kimi, Zhipu GLM, Gemini, Groq, OpenRouter, DeepSeek, Copilot, OpenAI)

Outputs concise, factual, actionable responses without filler or emojis.
"""

from __future__ import annotations
from dataclasses import dataclass
from datetime import datetime
import json
import os
import re
import urllib.request
import urllib.error
import urllib.parse
from typing import Any, Dict, List, Optional, Tuple

from .auto_formula import natural_goal_to_suggestions
from .formula_parser import idx_to_col, parse_formula
from .i18n import explain_ast_lang


EXCEL_JOB_SKILLS: List[Dict[str, str]] = [
    {
        "id": "auto",
        "name": "Auto Router (All Excel Skills)",
        "prompt": "Auto-detect whether the task needs Formula Synthesis, Auditing, Cleaning, Statistics (SPSS/EViews/SmartPLS/AMOS), FP&A, or Code Transpilation.",
    },
    {
        "id": "formula_debug",
        "name": "Formula Debugger & Precedent Auditor",
        "prompt": "Trace cell precedents/dependents, diagnose #REF!/#DIV/0!/#VALUE!/#NAME?/#SPILL!, and propose exact repaired formulas.",
    },
    {
        "id": "data_clean",
        "name": "Data Cleaning, Dedup & Standardization",
        "prompt": "Audit whitespace, text-formatted numbers, duplicates, blank gaps, regex extraction, and column splits/merges.",
    },
    {
        "id": "fpa_finance",
        "name": "FP&A, Valuation & Accounting",
        "prompt": "Assist with DCF, 3-Statement modeling, variance analysis, CAGR, XNPV/XIRR/PMT/RATE/SLN, and Wall Street color-coding.",
    },
    {
        "id": "stats_research",
        "name": "Statistics & Econometrics (SPSS/EViews/PLS/AMOS)",
        "prompt": "Compute Descriptives, t-Tests, ANOVA, Pearson/Spearman Correlation, Cronbach's Alpha, OLS/ADF, PLS-SEM, and CFA fit.",
    },
    {
        "id": "sql_code",
        "name": "SQL Query, Python & VBA Automation",
        "prompt": "Run SQL queries across sheets and transpile spreadsheet logic cleanly to Python, TypeScript, SQL, C#, or VBA.",
    },
    {
        "id": "ops_hr_sales",
        "name": "Sales, Inventory & HR Operations",
        "prompt": "Automate commission tiers, invoice aging, stock reorder alerts, overtime/payroll, and XLOOKUP/SUMIFS pipelines.",
    },
]


def _run_formula_debug_skill(model: Any, sheet: str, row: int, col: int) -> AssistantReply:
    errs = [ci for (sh, _), ci in model.cells.items() if sh == sheet and ci.error_text]
    coord = f"{idx_to_col(col)}{row}"
    ci_act = model.cells.get((sheet, coord))
    lines: List[str] = []
    if errs:
        lines.append(f"Formula Debugger found {len(errs)} error(s) in '{sheet}':")
        for ci in errs[:8]:
            precs = model.get_precedents(sheet, ci.coord) if hasattr(model, "get_precedents") else []
            prec_txt = f" | precedents: {', '.join(precs[:5])}" if precs else ""
            hint = ""
            if ci.error_text == "#DIV/0!":
                hint = f" -> Wrap denominator or use =IFERROR({str(ci.raw)[1:]}, 0)"
            elif ci.error_text == "#N/A":
                hint = " -> Lookup key missing; verify trim/exact match or add if_not_found fallback"
            elif ci.error_text == "#NAME?":
                hint = " -> Check function spelling or unknown named range"
            lines.append(f"- {ci.coord}: {ci.error_text} [{ci.raw}]{prec_txt}{hint}")
        return AssistantReply(text="\n".join(lines), action_id="protect_all_iferror", provider_used="Local Free AI")
    if ci_act and ci_act.is_formula:
        precs = model.get_precedents(sheet, coord) if hasattr(model, "get_precedents") else []
        deps = model.get_dependents(sheet, coord) if hasattr(model, "get_dependents") else []
        lines.append(f"Cell {sheet}!{coord}: {ci_act.raw} = {ci_act.cached_value}")
        lines.append(f"Precedents ({len(precs)}): {', '.join(precs[:8]) or 'None'}")
        lines.append(f"Dependents ({len(deps)}): {', '.join(deps[:8]) or 'None'}")
        return AssistantReply(text="\n".join(lines), provider_used="Local Free AI")
    return AssistantReply(text=f"No formula errors found in '{sheet}'. Select a formula cell to trace precedents/dependents.", provider_used="Local Free AI")


def _run_data_clean_skill(model: Any, sheet: str) -> AssistantReply:
    max_r, max_c = model.sheet_dims.get(sheet, (1, 1))
    ws_count = 0
    str_num_count = 0
    seen_first: Dict[str, int] = {}
    dup_count = 0
    for (sh, _), ci in model.cells.items():
        if sh != sheet or ci.is_formula or ci.raw is None:
            continue
        if isinstance(ci.raw, str):
            if ci.raw != ci.raw.strip() or "  " in ci.raw:
                ws_count += 1
            if re.fullmatch(r"\s*[\$€£Rp ]*[-+]?\d[\d.,]*\s*", ci.raw) and any(ch.isdigit() for ch in ci.raw):
                str_num_count += 1
        if ci.col == 1 and ci.row >= 2:
            k = str(ci.raw).strip().lower()
            if k in seen_first:
                dup_count += 1
            else:
                seen_first[k] = ci.row
    lines = [
        f"Data Quality Hygiene Scan ('{sheet}', {max_r}x{max_c}):",
        f"- Extra whitespace cells: {ws_count}",
        f"- Numeric text / currency strings: {str_num_count}",
        f"- Exact duplicate keys in Col A: {dup_count}",
    ]
    if ws_count or str_num_count or dup_count:
        lines.append("Recommended action: Clean & Standardize / Remove Duplicates.")
        return AssistantReply(text="\n".join(lines), action_id="clean_office_data", provider_used="Local Free AI")
    lines.append("Sheet hygiene looks clean.")
    return AssistantReply(text="\n".join(lines), provider_used="Local Free AI")


def _run_stats_skill_if_matched(ql: str, model: Any, sheet: str, col: int) -> Optional[AssistantReply]:
    from .stats_engine import (
        eviews_adf_unit_root, eviews_ols, extract_sheet_column_values,
        extract_sheet_numeric_table, spss_correlation_matrix,
        spss_descriptives, spss_reliability_cronbach,
    )

    if any(k in ql for k in ("smartpls", "pls-sem", "pls sem", "htmt", "fornell", "amos", "cfa", "cb-sem", "rmsea", "anova", "t-test", "ttest", "chi-square", "chi square")):
        return AssistantReply(
            text="Opening AutoXsheet Statistical & SEM Studio (SPSS / SmartPLS / AMOS / EViews).",
            action_id="open_stats_studio",
            provider_used="Local Free AI",
        )

    if any(k in ql for k in ("monte carlo", "montecarlo", "simulasi risiko", "risk simulation")):
        return AssistantReply(
            text="Opening Monte Carlo Probabilistic Risk Simulator.",
            action_id="open_monte_carlo",
            provider_used="Local Free AI",
        )

    if any(k in ql for k in ("deskriptif", "descriptive", "skewness", "kurtosis", "quartil", "iqr", "spss")):
        headers, rows = extract_sheet_numeric_table(model, sheet)
        if not rows or not headers:
            return AssistantReply(text=f"No complete numeric columns found on '{sheet}' for SPSS Descriptives.")
        cols_dict = {headers[j]: [rows[i][j] for i in range(len(rows))] for j in range(len(headers))}
        desc = spss_descriptives(cols_dict)
        lines = [f"SPSS Descriptives ('{sheet}', N={len(rows)}):"]
        for d in desc[:6]:
            lines.append(
                f"- {d['variable']}: Mean={d['mean']:.3f}, SD={d['sd']:.3f}, Med={d['median']:.3f}, "
                f"IQR={d['iqr']:.3f}, Skew={d['skewness']:.2f}, Kurt={d['kurtosis']:.2f}"
            )
        return AssistantReply(text="\n".join(lines), action_id="open_stats_studio", provider_used="Local Free AI")

    if any(k in ql for k in ("korelasi", "correlation", "pearson", "spearman")):
        headers, rows = extract_sheet_numeric_table(model, sheet)
        if len(rows) < 3 or len(headers) < 2:
            return AssistantReply(text="Need at least 2 numeric columns and 3 rows for correlation analysis.")
        method = "spearman" if "spearman" in ql else "pearson"
        res = spss_correlation_matrix(rows, headers[:6], method=method)
        lines = [f"SPSS {method.title()} Correlation ('{sheet}', N={res['n']}):"]
        vars_l = res["variables"]
        for i in range(len(vars_l)):
            for j in range(i + 1, len(vars_l)):
                lines.append(f"- {vars_l[i]} vs {vars_l[j]}: r={res['r'][i][j]:.4f} (p={res['p'][i][j]:.4g})")
        return AssistantReply(text="\n".join(lines[:10]), action_id="open_stats_studio", provider_used="Local Free AI")

    if any(k in ql for k in ("cronbach", "reliability", "reliabilitas", "alpha item")):
        headers, rows = extract_sheet_numeric_table(model, sheet)
        if len(rows) < 2 or len(headers) < 2:
            return AssistantReply(text="Need at least 2 numeric indicator columns and 2 rows for Cronbach's Alpha.")
        res = spss_reliability_cronbach(rows, headers)
        lines = [
            f"SPSS Reliability ('{sheet}', N={res['n']}, k={res['n_items']}):",
            f"- Cronbach's Alpha: {res['cronbach_alpha']:.4f}",
            f"- Standardized Alpha: {res['standardized_alpha']:.4f}",
        ]
        for it in res["items"][:5]:
            lines.append(f"  * {it['item']}: r_it={it['corrected_item_total_r']:.3f}, alpha_if_deleted={it['alpha_if_deleted']:.4f}")
        return AssistantReply(text="\n".join(lines), action_id="open_stats_studio", provider_used="Local Free AI")

    if any(k in ql for k in ("adf", "unit root", "stasioner", "stationarity", "dickey")):
        vals = extract_sheet_column_values(model, sheet, col)
        if len(vals) < 8:
            return AssistantReply(text=f"Column {idx_to_col(col)} needs at least 8 numeric points for ADF Unit Root Test.")
        res = eviews_adf_unit_root(vals, lags=1)
        hdr = model.col_headers.get((sheet, col)) or f"Col {idx_to_col(col)}"
        verdict = "STATIONARY (reject H0 unit root at 5%)" if res["stationary_at_5pct"] else "NON-STATIONARY (unit root at 5%)"
        return AssistantReply(
            text=(
                f"EViews ADF Unit Root Test ({hdr}, N={res['n_obs']}, lags={res['lags']}):\n"
                f"- ADF t-stat = {res['adf_stat']:.4f} | 5% Crit = {res['crit_5pct']:.4f} (1%: {res['crit_1pct']:.4f})\n"
                f"- Verdict: {verdict} | DW = {res['durbin_watson']:.3f}"
            ),
            action_id="open_stats_studio",
            provider_used="Local Free AI",
        )

    if any(k in ql for k in ("regresi", "regression", "ols", "eviews")):
        headers, rows = extract_sheet_numeric_table(model, sheet)
        if len(rows) < 4 or len(headers) < 2:
            return AssistantReply(text="OLS Regression needs at least 2 numeric columns and 4 rows.")
        y_idx = len(headers) - 1
        x_idxs = list(range(len(headers) - 1))
        res = eviews_ols(rows, y_idx, x_idxs, headers)
        lines = [
            f"EViews OLS (Dep={res['dependent']}, N={res['n']}):",
            f"- R2={res['r_squared']:.4f}, Adj R2={res['adj_r_squared']:.4f}, F={res['f_stat']:.3f} (p={res['f_pvalue']:.4g})",
            f"- DW={res['durbin_watson']:.3f}, JB={res['jarque_bera']:.3f} (p={res['jarque_bera_p']:.3g}), AIC={res['aic']:.3f}",
        ]
        for c in res["coefficients"]:
            vif_txt = f", VIF={c['vif']:.2f}" if c["vif"] is not None else ""
            lines.append(f"  * {c['variable']}: B={c['coef']:.4f} (t={c['t_stat']:.2f}, p={c['p_value']:.4g}{vif_txt})")
        return AssistantReply(text="\n".join(lines[:10]), action_id="open_stats_studio", provider_used="Local Free AI")

    return None


@dataclass
class AssistantReply:
    text: str
    suggested_formula: Optional[str] = None
    can_fill_column: bool = False
    action_id: Optional[str] = None
    provider_used: str = "Local Free AI"


DEFAULT_PERSONA_ID = "direct"

AI_PERSONAS: List[Dict[str, str]] = [
    {
        "id": "direct",
        "name": "To the Point (Recommended)",
        "instruction": (
            "Respond concisely and directly to the core point. Zero filler, zero small talk, zero fluff. "
            "State exact answers, cell coordinates, numbers, or FORMULA: =... immediately. "
            "If you do not know or lack data/internet access, state the limitation plainly without guessing."
        ),
    },
    {
        "id": "fpa_research",
        "name": "FP&A & Econometrics Advisor",
        "instruction": (
            "Respond as a senior financial modeling and econometrics specialist (SPSS, EViews, SmartPLS, AMOS). "
            "Prioritize decision-relevant metrics, statistical assumptions, edge risks, and exact formulas succinctly."
        ),
    },
    {
        "id": "tutor",
        "name": "Step-by-Step Guide",
        "instruction": (
            "Explain clearly in short numbered steps so beginners understand why a formula or workflow works, "
            "while staying factual and grounded in the workbook data."
        ),
    },
    {
        "id": "custom",
        "name": "Custom Persona (User Defined)",
        "instruction": "",
    },
]


def resolve_persona_instruction(persona_id: str = DEFAULT_PERSONA_ID, custom_persona: str = "") -> str:
    pid = (persona_id or DEFAULT_PERSONA_ID).strip().lower()
    if pid == "custom":
        cleaned = (custom_persona or "").strip()
        if cleaned:
            return cleaned
        pid = DEFAULT_PERSONA_ID
    for item in AI_PERSONAS:
        if item["id"] == pid and item["instruction"]:
            return item["instruction"]
    return AI_PERSONAS[0]["instruction"]


def get_persona_label(persona_id: str = DEFAULT_PERSONA_ID) -> str:
    pid = (persona_id or DEFAULT_PERSONA_ID).strip().lower()
    for item in AI_PERSONAS:
        if item["id"] == pid:
            return item["name"]
    return AI_PERSONAS[0]["name"]


def _format_local_datetime_reply(lang: str = "id") -> str:
    now = datetime.now()
    if lang == "id":
        days_id = ["Senin", "Selasa", "Rabu", "Kamis", "Jumat", "Sabtu", "Minggu"]
        months_id = [
            "Januari", "Februari", "Maret", "April", "Mei", "Juni",
            "Juli", "Agustus", "September", "Oktober", "November", "Desember",
        ]
        return f"Hari ini: {days_id[now.weekday()]}, {now.day} {months_id[now.month - 1]} {now.year} ({now.strftime('%H:%M')} waktu lokal)."
    return f"Today is {now.strftime('%A, %B %d, %Y (%H:%M local time)')}."


def _handle_meta_or_datetime_query(
    prompt: str,
    lang: str = "id",
    active_provider_label: str = "Local Free AI (Offline)",
    active_model_name: str = "",
    persona_id: str = DEFAULT_PERSONA_ID,
    custom_persona: str = "",
) -> Optional[AssistantReply]:
    ql = (prompt or "").strip().lower()
    if not ql:
        return None
    excel_date_terms = ("rumus", "formula", "datedif", "networkdays", "eomonth", "today(", "sel ", "cell ", "kolom ", "column ")
    if not any(t in ql for t in excel_date_terms):
        if re.search(
            r"\b(hari ini hari apa|sekarang hari apa|hari apa sekarang|hari apa ini|tanggal berapa|jam berapa|"
            r"what day is (?:it|today)|what is today'?s date|what date is it|what time is it)\b",
            ql,
        ):
            return AssistantReply(
                text=_format_local_datetime_reply(lang),
                provider_used=active_provider_label,
            )

    if re.search(
        r"\b(apa model ai|model ai apa|pakai ai apa|pakai model apa|siapa kamu|siapa anda|"
        r"what ai model|which model|what model are you|who are you|active model)\b",
        ql,
    ):
        p_lbl = get_persona_label(persona_id)
        if persona_id == "custom" and (custom_persona or "").strip():
            p_lbl = f"Custom ({custom_persona.strip()[:45]}{'...' if len(custom_persona.strip()) > 45 else ''})"
        is_local = (not active_model_name) and ("local" in active_provider_label.lower() or "offline" in active_provider_label.lower())
        if lang == "id":
            if is_local:
                txt = (
                    f"Engine aktif: Built-in Local Engine (offline, rule-based di AutoXsheet — tanpa model LLM eksternal).\n"
                    f"Persona aktif: {p_lbl}.\n"
                    "Untuk memakai model LLM (Gemini, Kimi, Zhipu GLM, Groq, OpenRouter, DeepSeek, atau Ollama lokal), "
                    "pilih di dropdown AI Engine atau klik 'Atur API...'."
                )
            else:
                mod_txt = active_model_name or "-"
                txt = (
                    f"Engine aktif: {active_provider_label}\n"
                    f"Model aktif: {mod_txt}\n"
                    f"Persona aktif: {p_lbl}."
                )
        else:
            if is_local:
                txt = (
                    "Active Engine: Built-in Local Engine (offline deterministic spreadsheet helper — no external LLM model loaded).\n"
                    f"Active Persona: {p_lbl}.\n"
                    "To use an LLM model (Gemini, Kimi, Zhipu GLM, Groq, OpenRouter, DeepSeek, or local Ollama), "
                    "choose it in AI Engine or click 'Atur API...'."
                )
            else:
                txt = (
                    f"Active Engine: {active_provider_label}\n"
                    f"Active Model: {active_model_name or '-'}\n"
                    f"Active Persona: {p_lbl}."
                )
        return AssistantReply(text=txt, provider_used=active_provider_label)
    return None


def _is_non_spreadsheet_general_question(ql: str, model: Any, sheet: str) -> bool:
    """Detects open-ended general-knowledge or opinion prompts that Local offline mode must NOT force into a cell formula."""
    sheet_terms = (
        "rumus", "formula", "cell", "sel ", "kolom", "column", "baris", "row", "sheet", "tabel", "table",
        "sum", "average", "rata", "hitung", "count", "total", "diskon", "discount", "pajak", "tax", "ppn",
        "if ", "jika", "lookup", "xlookup", "vlookup", "pivot", "chart", "grafik", "error", "iferror",
        "spss", "eviews", "smartpls", "amos", "pls-sem", "regresi", "anova", "cronbach", "korelas",
        "dcf", "npv", "irr", "pmt", "cicilan", "unique", "filter", "sort", "urut", "duplikat", "duplicate",
        "sql", "regex", "textsplit", "datedif", "eomonth", "networkdays", "kalikan", "multiply", "bagi",
    )
    if any(t in ql for t in sheet_terms):
        return False
    _, max_c = model.sheet_dims.get(sheet, (1, 1))
    for c_idx in range(1, max_c + 1):
        hdr = (model.col_headers.get((sheet, c_idx)) or "").strip().lower()
        if hdr and len(hdr) >= 2 and re.search(rf"\b{re.escape(hdr)}\b", ql):
            return False
    general_cues = (
        "siapa", "siapakah", "artis", "aktor", "aktris", "penyanyi", "presiden", "menteri", "artis",
        "ibukota", "ibu kota", "negara", "kota", "film", "lagu", "bola", "sejarah", "cuaca", "berita",
        "terbaik", "terkenal", "paling bagus", "menurutmu", "menurut anda", "rekomendasi",
        "kenapa ", "mengapa ", "kapan ", "dimana ", "di mana ", "who is ", "who are ", "best ", "weather",
    )
    return any(c in ql for c in general_cues)


AI_PROVIDER_PRESETS: Dict[str, Dict[str, str]] = {
    "gemini": {
        "label": "Google Gemini (Free Tier)",
        "base_url": "https://generativelanguage.googleapis.com/v1beta",
        "default_model": "gemini-2.5-flash",
        "env_var": "GEMINI_API_KEY",
    },
    "groq": {
        "label": "Groq (Free Tier Ultra-Fast)",
        "base_url": "https://api.groq.com/openai/v1",
        "default_model": "llama-3.3-70b-versatile",
        "env_var": "GROQ_API_KEY",
    },
    "openrouter": {
        "label": "OpenRouter (:free Models)",
        "base_url": "https://openrouter.ai/api/v1",
        "default_model": "openrouter/free",
        "env_var": "OPENROUTER_API_KEY",
    },
    "kimi": {
        "label": "Kimi AI (Moonshot AI)",
        "base_url": "https://api.moonshot.ai/v1",
        "default_model": "moonshot-v1-8k",
        "env_var": "MOONSHOT_API_KEY",
    },
    "zhipu": {
        "label": "Zhipu AI (GLM / BigModel CN)",
        "base_url": "https://open.bigmodel.cn/api/paas/v4",
        "default_model": "glm-4-flash",
        "env_var": "ZHIPUAI_API_KEY",
    },
    "zai": {
        "label": "Z.ai (Zhipu GLM Global)",
        "base_url": "https://api.z.ai/api/paas/v4",
        "default_model": "glm-4.7-flash",
        "env_var": "ZAI_API_KEY",
    },
    "cerebras": {
        "label": "Cerebras (Free Tier)",
        "base_url": "https://api.cerebras.ai/v1",
        "default_model": "llama-3.3-70b",
        "env_var": "CEREBRAS_API_KEY",
    },
    "mistral": {
        "label": "Mistral AI (Free Tier)",
        "base_url": "https://api.mistral.ai/v1",
        "default_model": "mistral-small-latest",
        "env_var": "MISTRAL_API_KEY",
    },
    "huggingface": {
        "label": "Hugging Face Router (Free Tier)",
        "base_url": "https://api-inference.huggingface.co/v1",
        "default_model": "Qwen/Qwen2.5-72B-Instruct",
        "env_var": "HF_TOKEN",
    },
    "deepseek": {
        "label": "DeepSeek",
        "base_url": "https://api.deepseek.com",
        "default_model": "deepseek-chat",
        "env_var": "DEEPSEEK_API_KEY",
    },
    "copilot": {
        "label": "GitHub Copilot / Models",
        "base_url": "https://models.github.ai/inference",
        "default_model": "openai/gpt-4o",
        "env_var": "GITHUB_TOKEN",
    },
    "openai": {
        "label": "OpenAI",
        "base_url": "https://api.openai.com/v1",
        "default_model": "gpt-4o-mini",
        "env_var": "OPENAI_API_KEY",
    },
    "ollama": {
        "label": "Ollama Local (Free Offline)",
        "base_url": "http://localhost:11434",
        "default_model": "",
        "env_var": "",
    },
    "custom": {
        "label": "Custom OpenAI-Compatible API",
        "base_url": "http://localhost:8080/v1",
        "default_model": "",
        "env_var": "",
    },
}


def _ensure_http_url(url: str) -> str:
    clean = (url or "").strip()
    parsed = urllib.parse.urlparse(clean)
    if parsed.scheme.lower() not in ("http", "https") or not parsed.netloc:
        raise ValueError("Endpoint URL must start with http:// or https://.")
    return clean


def list_ollama_models(base_url: str = "http://localhost:11434", timeout: float = 1.2) -> List[str]:
    """Discovers locally installed free Ollama models if Ollama is running."""
    try:
        url = _ensure_http_url(base_url).rstrip("/") + "/api/tags"
        req = urllib.request.Request(url, method="GET")
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            data = json.loads(resp.read().decode("utf-8"))
        return [m["name"] for m in data.get("models", []) if "name" in m]
    except Exception:
        return []


def fetch_provider_models(
    provider: str,
    api_key: str = "",
    base_url: str = "",
    timeout: float = 8.0,
) -> Tuple[List[str], str]:
    """Queries live available models for the supplied API key & provider."""
    p = (provider or "").lower().strip()
    preset = AI_PROVIDER_PRESETS.get(p, {})
    eff_base = (base_url or preset.get("base_url") or "").strip().rstrip("/")
    eff_key = (api_key or (os.environ.get(preset.get("env_var", ""), "") if preset.get("env_var") else "")).strip()

    if p == "ollama":
        mods = list_ollama_models(eff_base or "http://localhost:11434", timeout=max(1.5, min(timeout, 3.0)))
        if mods:
            return mods, f"Ditemukan {len(mods)} model Ollama lokal."
        return [], f"Ollama tidak aktif di {eff_base or 'http://localhost:11434'}."

    if not eff_key and p not in ("custom",):
        return [], "API Key / Token kosong. Masukkan kunci API terlebih dahulu."

    if p == "gemini":
        url = f"{eff_base or 'https://generativelanguage.googleapis.com/v1beta'}/models"
        try:
            req = urllib.request.Request(url, headers={"x-goog-api-key": eff_key}, method="GET")
            with urllib.request.urlopen(req, timeout=timeout) as resp:
                data = json.loads(resp.read().decode("utf-8"))
            mods = [
                str(m["name"]).replace("models/", "")
                for m in data.get("models", [])
                if "generateContent" in (m.get("supportedGenerationMethods") or [])
            ]
            mods.sort()
            return mods, f"OK: {len(mods)} model Gemini tersedia untuk key ini."
        except Exception as exc:
            return [], f"Gagal cek model Gemini: {_format_http_error(exc)}"

    if p == "copilot":
        # Try GitHub Models catalog first, fallback cleanly
        for cat_url in ("https://models.github.ai/catalog/models", f"{eff_base}/models"):
            try:
                req = urllib.request.Request(
                    cat_url,
                    headers={
                        "Authorization": f"Bearer {eff_key}",
                        "Accept": "application/vnd.github+json",
                        "X-GitHub-Api-Version": "2022-11-28",
                    },
                    method="GET",
                )
                with urllib.request.urlopen(req, timeout=timeout) as resp:
                    data = json.loads(resp.read().decode("utf-8"))
                items = data if isinstance(data, list) else data.get("data", [])
                mods = sorted({str(m.get("id") or m.get("name")) for m in items if isinstance(m, dict) and (m.get("id") or m.get("name"))})
                if mods:
                    return mods, f"OK: {len(mods)} model Copilot / GitHub Models tersedia."
            except Exception:
                continue
        return ["openai/gpt-4o", "openai/gpt-4.1", "meta/llama-3.3-70b-instruct", "deepseek/deepseek-r1"], (
            "Catalog endpoint terbatas; gunakan salah satu ID model standar GitHub Models di atas."
        )

    if not eff_base:
        return [], "Base URL kosong."

    url = eff_base + "/models"
    headers = {"Accept": "application/json", "User-Agent": "AutoXsheet/1.0"}
    if eff_key:
        headers["Authorization"] = f"Bearer {eff_key}"
    try:
        req = urllib.request.Request(url, headers=headers, method="GET")
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            data = json.loads(resp.read().decode("utf-8"))
        raw_items = data if isinstance(data, list) else (data.get("data") or data.get("models") or [])
        mods = sorted({str(m.get("id") or m.get("name")) for m in raw_items if isinstance(m, dict) and (m.get("id") or m.get("name"))})
        if mods:
            return mods, f"OK: {len(mods)} model tersedia ({preset.get('label', p)})."
        return [], f"Endpoint {url} merespons tanpa daftar model."
    except Exception as exc:
        return [], f"Gagal cek model ({preset.get('label', p)}): {_format_http_error(exc)}"


def _build_workbook_context(model: Any, sheet: str, row: int, col: int) -> str:
    max_r, max_c = model.sheet_dims.get(sheet, (1, 1))
    coord = f"{idx_to_col(col)}{row}"
    headers = [f"{idx_to_col(c)}:{model.col_headers.get((sheet, c), '')}" for c in range(1, min(max_c + 1, 26))]
    sample_rows = []
    for r in range(1, min(max_r + 1, 12)):
        vals = []
        for c in range(1, min(max_c + 1, 20)):
            ci = model.cells.get((sheet, f"{idx_to_col(c)}{r}"))
            if ci:
                v = ci.cached_value if (ci.is_formula or ci.spill_parent is not None) else ci.raw
                vals.append(f"{idx_to_col(c)}{r}={v}({ci.raw})" if ci.is_formula else f"{idx_to_col(c)}{r}={v}")
        if vals:
            sample_rows.append(" | ".join(vals))
    return (
        f"Sheets: {', '.join(model.sheets)}\n"
        f"Active Sheet: {sheet}, Active Cell: {coord}\n"
        f"Headers: {', '.join(headers)}\n"
        f"Sample Rows:\n" + "\n".join(sample_rows)
    )


def _summarize_sheet(model: Any, sheet: str, lang: str) -> AssistantReply:
    max_r, max_c = model.sheet_dims.get(sheet, (1, 1))
    sh_cells = [ci for (sh, _), ci in model.cells.items() if sh == sheet and ci.raw is not None]
    f_count = sum(1 for ci in sh_cells if ci.is_formula)
    err_cells = [ci for ci in sh_cells if ci.error_text]

    col_summaries: List[str] = []
    for c in range(1, max_c + 1):
        hdr = model.col_headers.get((sheet, c)) or f"Col {idx_to_col(c)}"
        nums = []
        for r in range(2, max_r + 1):
            ci = model.cells.get((sheet, f"{idx_to_col(c)}{r}"))
            a_ci = model.cells.get((sheet, f"A{r}"))
            if a_ci and isinstance(a_ci.raw, str) and a_ci.raw.strip().lower() in ("total", "grand total", "jumlah"):
                break
            if ci:
                v = ci.cached_value if ci.is_formula else ci.raw
                if isinstance(v, (int, float)) and not isinstance(v, bool):
                    nums.append(float(v))
        if len(nums) >= 2:
            col_summaries.append(
                f"- {hdr} ({idx_to_col(c)}): count={len(nums)}, sum={sum(nums):,.2f}, avg={sum(nums)/len(nums):,.2f}, min={min(nums):,.2f}, max={max(nums):,.2f}"
            )

    header_line = {
        "id": f"Ringkasan Sheet '{sheet}' ({len(sh_cells)} sel terisi, {f_count} rumus, {len(err_cells)} error):",
        "en": f"Summary of '{sheet}' ({len(sh_cells)} non-empty cells, {f_count} formulas, {len(err_cells)} errors):",
        "zh": f"工作表 '{sheet}' 摘要（{len(sh_cells)} 个非空单元格，{f_count} 个公式，{len(err_cells)} 个错误）：",
        "fr": f"Résumé de '{sheet}' ({len(sh_cells)} cellules remplies, {f_count} formules, {len(err_cells)} erreurs) :",
    }.get(lang, f"Summary of '{sheet}':")

    lines = [header_line]
    if col_summaries:
        lines.extend(col_summaries)
    else:
        lines.append("- No numeric columns detected." if lang == "en" else "- Belum ada kolom angka.")
    return AssistantReply(text="\n".join(lines), provider_used="Local Free AI")


def _check_errors(model: Any, sheet: str, lang: str) -> AssistantReply:
    errs = [ci for (sh, _), ci in model.cells.items() if sh == sheet and ci.error_text]
    if not errs:
        msg = {
            "id": f"Tidak ditemukan sel error pada sheet '{sheet}'.",
            "en": f"No formula errors found in '{sheet}'.",
            "zh": f"工作表 '{sheet}' 未发现公式错误。",
            "fr": f"Aucune erreur de formule détectée dans '{sheet}'.",
        }.get(lang, f"No errors in '{sheet}'.")
        return AssistantReply(text=msg)

    lines = [f"Found {len(errs)} error(s) in '{sheet}':"]
    for ci in errs[:12]:
        lines.append(f"- {ci.coord}: {ci.error_text} ({ci.raw})")
    return AssistantReply(
        text="\n".join(lines),
        action_id="protect_all_iferror",
        provider_used="Local Free AI",
    )


def _data_end_row(model: Any, sheet: str) -> int:
    max_r, _ = model.sheet_dims.get(sheet, (1, 1))
    end_r = 1
    for r in range(2, max_r + 1):
        a_ci = model.cells.get((sheet, f"A{r}"))
        if a_ci and isinstance(a_ci.raw, str) and a_ci.raw.strip().lower() in ("total", "grand total", "jumlah"):
            break
        end_r = r
    return max(2, end_r)


def _find_extreme(model: Any, sheet: str, highest: bool, query: str = "") -> AssistantReply:
    max_r, max_c = model.sheet_dims.get(sheet, (1, 1))
    ql = query.lower()
    # Prefer column whose header is mentioned in the query
    col_order = list(range(max_c, 0, -1))
    matched_cols = []
    for c in range(1, max_c + 1):
        hdr = (model.col_headers.get((sheet, c)) or "").lower()
        if hdr and (hdr in ql or any(len(t) >= 3 and re.search(rf"\b{re.escape(t)}\b", ql) for t in re.split(r"[^a-z0-9]+", hdr))):
            matched_cols.append(c)
    if matched_cols:
        col_order = matched_cols + [c for c in col_order if c not in matched_cols]

    best: Optional[Tuple[float, str, str, int]] = None
    for c in col_order:
        hdr = model.col_headers.get((sheet, c)) or f"Col {idx_to_col(c)}"
        vals = []
        for r in range(2, max_r + 1):
            a_ci = model.cells.get((sheet, f"A{r}"))
            if a_ci and isinstance(a_ci.raw, str) and a_ci.raw.strip().lower() in ("total", "grand total", "jumlah"):
                break
            ci = model.cells.get((sheet, f"{idx_to_col(c)}{r}"))
            if ci:
                v = ci.cached_value if (ci.is_formula or ci.spill_parent is not None) else ci.raw
                if isinstance(v, (int, float)) and not isinstance(v, bool):
                    b_ci = model.cells.get((sheet, f"B{r}")) or model.cells.get((sheet, f"A{r}"))
                    row_lbl = str(b_ci.raw) if b_ci else f"Row {r}"
                    vals.append((float(v), hdr, row_lbl, r))
        if vals:
            best = max(vals, key=lambda x: x[0]) if highest else min(vals, key=lambda x: x[0])
            break
    if not best:
        return AssistantReply(text="No numeric rows found to compare.")
    kind = "Highest" if highest else "Lowest"
    return AssistantReply(text=f"{kind} {best[1]}: {best[2]} (Row {best[3]}) = {best[0]:,.2f}")


def _handle_mcp_command(prompt: str, model: Any) -> Optional[AssistantReply]:
    s = prompt.strip()
    if not s.lower().startswith("/mcp"):
        return None
    from .mcp_client import mcp_call_tool, mcp_list_tools
    parts = s.split(None, 3)
    sub = parts[1].lower() if len(parts) > 1 else "list"
    srv_cfg = {"transport": "builtin", "name": "autoxsheet"}
    if sub == "list":
        tools = mcp_list_tools(srv_cfg, builtin_model=model)
        lines = ["AutoXsheet MCP (Enhanced) Tools:"]
        for t in tools:
            lines.append(f"- {t['name']}: {t['description']}")
        lines.append("Usage: /mcp call <tool_name> {\"arg\": ...}")
        return AssistantReply(text="\n".join(lines), provider_used="MCP Enhanced")
    if sub == "call" and len(parts) >= 3:
        tool_name = parts[2]
        args = {}
        if len(parts) >= 4:
            try:
                args = json.loads(parts[3])
            except Exception as exc:
                return AssistantReply(text=f"Invalid JSON arguments: {exc}", provider_used="MCP Enhanced")
        res = mcp_call_tool(srv_cfg, tool_name, args, builtin_model=model)
        txt = "\n".join(c.get("text", "") for c in res.get("content", [])) or json.dumps(res, indent=2)
        return AssistantReply(text=txt, provider_used=f"MCP Enhanced ({tool_name})")
    return AssistantReply(text="Usage: /mcp list | /mcp call <tool_name> [json_args]", provider_used="MCP Enhanced")


def ask_local_assistant(
    prompt: str,
    model: Any,
    sheet: str,
    row: int,
    col: int,
    lang: str = "id",
    persona_id: str = DEFAULT_PERSONA_ID,
    custom_persona: str = "",
) -> AssistantReply:
    """Deterministic offline Spreadsheet Helper (to-the-point, zero hallucination)."""
    q = prompt.strip()
    if not q:
        return AssistantReply(text="Enter a question, calculation goal, or command.")
    mcp_rep = _handle_mcp_command(q, model)
    if mcp_rep is not None:
        return mcp_rep
    meta_rep = _handle_meta_or_datetime_query(
        q, lang=lang, active_provider_label="Local Free AI", active_model_name="",
        persona_id=persona_id, custom_persona=custom_persona,
    )
    if meta_rep is not None:
        return meta_rep
    ql = q.lower()
    active_coord = f"{idx_to_col(col)}{row}"

    # 0. Greetings, thanks, and help queries (never trigger random formula suggestions)
    if re.fullmatch(r"(hi|hey|hello|halo|hai|yo|hola|bonjour|nihao|你好|apa kabar|good morning|good afternoon|good evening|selamat pagi|selamat siang|selamat malam|thanks|thank you|makasih|terima kasih)[!.? ]*", ql):
        max_r, max_c = model.sheet_dims.get(sheet, (1, 1))
        sh_cells = sum(1 for (sh, _), ci in model.cells.items() if sh == sheet and ci.raw is not None)
        if lang == "id":
            msg = (
                f"Halo! Saya Local Free AI (Offline, Tanpa Kredit).\n"
                f"Sheet aktif: '{sheet}' ({sh_cells} sel terisi) | Sel aktif: {sheet}!{active_coord}.\n"
                "Contoh perintah yang bisa Anda ketik:\n"
                "- 'ringkas sheet ini' / 'cari error'\n"
                "- 'jelaskan sel G2' / 'nilai tertinggi'\n"
                "- 'jika tier vip diskon 10%' / 'total jika vip'\n"
                "- 'tambah baris total' / 'unik kolom E'"
            )
        else:
            msg = (
                f"Hello! I am Local Free AI (Offline, Zero Credit).\n"
                f"Active sheet: '{sheet}' ({sh_cells} filled cells) | Active cell: {sheet}!{active_coord}.\n"
                "Try asking:\n"
                "- 'summarize sheet' / 'find errors'\n"
                "- 'explain cell G2' / 'highest value'\n"
                "- 'if tier vip 10% discount' / 'unique values'\n"
                "- 'add total row' / 'format table'"
            )
        return AssistantReply(text=msg, provider_used="Local Free AI")

    if ql in ("help", "bantuan", "menu", "what can you do", "bisa apa", "?"):
        return AssistantReply(
            text=(
                f"Active workspace: {sheet}!{active_coord} ({len(model.sheets)} sheet(s)).\n"
                "Supported requests: summarize sheet, check formula errors, highest/lowest row, "
                "explain any cell (e.g. 'explain G2'), build formulas from plain goals "
                "(e.g. 'multiply qty and price', 'if vip discount 10%', 'unique category'), "
                "or run sheet actions ('add total row', 'format table', 'protect iferror')."
            ),
            provider_used="Local Free AI",
        )

    # 1. Explicit cell explanation ("explain G2", "jelaskan B4", "apa isi H7")
    m_cell = re.search(r"\b([A-Za-z]{1,2}\d{1,4})\b", q)
    if any(k in ql for k in ("explain", "jelaskan", "arti", "what is", "解释", "expliquer")) and (
        m_cell or "cell" in ql or "sel" in ql or "ini" in ql or "this" in ql
    ):
        target_coord = m_cell.group(1).upper() if m_cell else active_coord
        ci = model.cells.get((sheet, target_coord))
        if not ci or ci.raw is None:
            return AssistantReply(text=f"{sheet}!{target_coord} is empty.")
        if ci.is_formula:
            try:
                ast = parse_formula(str(ci.raw))
                expl = explain_ast_lang(ast, lang, lambda sh, r: model.resolve_ref_label(sh, r, sheet))
            except Exception:
                expl = model.explain_cell(sheet, target_coord)
            return AssistantReply(
                text=f"{sheet}!{target_coord}\nFormula: {ci.raw}\nValue: {ci.cached_value}\nExplanation: {expl}"
            )
        return AssistantReply(text=f"{sheet}!{target_coord} = {ci.raw!r} (Input/Static)")

    # 2. Summary / Overview
    if any(k in ql for k in ("summary", "summarize", "ringkas", "ringkasan", "overview", "统计", "résumé", "total all")):
        return _summarize_sheet(model, sheet, lang)

    # 3. Direct IFERROR protection BEFORE generic 'error' check (prevents 'iferror'/'anti-error' shadowing)
    if any(k in ql for k in ("protect", "iferror", "lindungi", "anti error", "anti-error")):
        return AssistantReply(
            text="Ready to wrap unprotected formulas on this sheet with IFERROR(..., 0).",
            action_id="protect_all_iferror",
        )

    # 4. Error audit
    if any(k in ql for k in ("error", "kesalahan", "bug", "rusak", "错误", "erreur", "fix error", "perbaiki error")):
        return _check_errors(model, sheet, lang)

    # 5. Highest / Lowest row
    if any(k in ql for k in ("highest", "max", "largest", "terbesar", "tertinggi", "paling mahal", "最高")):
        return _find_extreme(model, sheet, highest=True, query=q)
    if any(k in ql for k in ("lowest", "min", "smallest", "terkecil", "terendah", "paling murah", "最低")):
        return _find_extreme(model, sheet, highest=False, query=q)

    # 6. Direct workbook actions
    if any(k in ql for k in ("add total", "total row", "baris total", "tambah total", "汇总行")):
        return AssistantReply(
            text="Ready to append a TOTAL row with =SUM(...) formulas for all numeric columns.",
            action_id="auto_total_row",
        )
    if any(k in ql for k in ("format table", "rapikan", "beautify", "clean table", "美化")):
        return AssistantReply(
            text="Ready to format header row, borders, and numeric formats on this sheet.",
            action_id="auto_format_table",
        )
    if any(k in ql for k in ("duplicate", "duplikat")):
        return AssistantReply(
            text=f"Ready to remove duplicate rows using column {idx_to_col(col)}.",
            action_id="remove_duplicates",
        )
    if any(k in ql for k in ("pivot", "rekap sheet", "summary sheet")):
        return AssistantReply(
            text="Opening Auto Pivot dialog to generate a SUMIF/COUNTIF summary sheet.",
            action_id="auto_pivot",
        )
    if any(k in ql for k in ("chart", "grafik", "plot", "graph", "图表")):
        return AssistantReply(
            text="Opening Chart Viewer for this sheet.",
            action_id="quick_chart",
        )
    if any(k in ql for k in ("slop", "quality", "kualitas", "audit")):
        from .pro_skills import audit_workbook_pro
        rep = audit_workbook_pro(model, sheet)
        top_msg = "\n".join(f"- [{i['severity']}] {i['coord']}: {i['message']}" for i in rep["issues"][:5])
        return AssistantReply(
            text=f"Quality Score ({sheet}): {rep['quality_score']}/100 ({rep['issue_count']} issue(s)).\n{top_msg or 'No issues detected.'}",
            action_id="quality_audit",
        )
    if any(k in ql for k in ("profile", "profil", "statistik kolom", "column stats")):
        from .pro_skills import profile_sheet_data
        prof = profile_sheet_data(model, sheet)
        lines = [f"Data Profile ({sheet}): {prof['row_count']} rows, {prof['col_count']} columns:"]
        for c in prof["columns"][:6]:
            lines.append(f"- {c['col']} ({c['header']}): {c['type']}, {c['non_null']} non-null, {c['unique']} unique")
        return AssistantReply(text="\n".join(lines), action_id="data_profile")
    if any(k in ql for k in ("wall street", "color code", "warna keuangan")):
        return AssistantReply(
            text="Ready to apply Wall Street Color Coding (Blue=Input, Black=Formula, Green=Cross-Sheet Link).",
            action_id="wall_street_colors",
        )
    if any(k in ql for k in ("debug", "precedent", "dependent", "lacak error", "trace")):
        return _run_formula_debug_skill(model, sheet, row, col)
    if any(k in ql for k in ("hygiene", "scan data", "clean audit", "cek data kotor")):
        return _run_data_clean_skill(model, sheet)
    if any(k in ql for k in ("sql query", "query sql", "jalankan sql")):
        return AssistantReply(text="Opening SQL Query Runner (query sheets via SQL or connect external SQLite DB).", action_id="open_sql_runner", provider_used="Local Free AI")
    if any(k in ql for k in ("rest api", "fetch json", "tarik api", "web json")):
        return AssistantReply(text="Opening REST API / Web JSON Connector.", action_id="open_rest_connector", provider_used="Local Free AI")
    if any(k in ql for k in ("transpile", "convert to python", "kode python", "kode sql", "buat vba", "generate vba")):
        from .code_transpiler import export_workbook_code
        tgt = "vba" if "vba" in ql else ("sql" if "sql" in ql else ("javascript" if "js" in ql or "javascript" in ql else "python"))
        code_txt = export_workbook_code(model, tgt)
        preview = "\n".join(code_txt.splitlines()[:18])
        return AssistantReply(text=f"Transpiled workbook to {tgt.upper()}:\n\n{preview}", action_id="export_py", provider_used="Local Free AI")

    stat_rep = _run_stats_skill_if_matched(ql, model, sheet, col)
    if stat_rep is not None:
        return stat_rep
    is_info_q = any(k in ql for k in ("what is", "apa itu", "explain", "jelaskan"))
    if not is_info_q:
        if any(k in ql for k in ("laporan keuangan", "neraca saldo", "validasi jurnal", "auto balance", "aging piutang", "payroll", "pph 21", "simulasi bep", "break even", "vat ", "gst ", "ifrs", "gaap")):
            return AssistantReply(
                text="Membuka Global Accounting & Tax Studio (IFRS/GAAP Journal Audit, Laporan 3-in-1, AR Aging, Pajak 43 Negara + RI Opsional, Payroll & BEP)." if lang == "id"
                else "Opening Global Accounting & Tax Studio (IFRS/GAAP Journal Audit, 3-in-1 Financials, AR Aging, 43-Country Tax, Payroll & BEP).",
                action_id="open_accounting_studio",
                provider_used="Local Free AI",
            )
        if "dcf" in ql:
            return AssistantReply(text="Creating 5-Year DCF Valuation Model with live NPV & Terminal Value formulas.", action_id="load_dcf")
        if "3 statement" in ql or "3-statement" in ql or "three statement" in ql:
            return AssistantReply(text="Creating Linked 3-Statement Model with automatic Balance Check.", action_id="load_3stmt")
        if "comps" in ql or "comparable" in ql:
            return AssistantReply(text="Creating Trading Comps Multiples Analysis (EV/EBITDA, EV/Revenue, P/E).", action_id="load_comps")

    # 7. Excel 2024 Dynamic Array shortcuts ("unique", "filter", "sort")
    if any(k in ql for k in ("unique", "unik", "distinct", "tanpa duplikat")):
        end_r = _data_end_row(model, sheet)
        _, max_c = model.sheet_dims.get(sheet, (1, 1))
        target_c = None
        for ch_idx in range(1, max_c + 1):
            hdr = (model.col_headers.get((sheet, ch_idx)) or "").lower()
            if hdr and hdr in ql:
                target_c = ch_idx
                break
        if target_c is None:
            target_c = col if col <= max_c else 1
        c_let = idx_to_col(target_c)
        f = f"=UNIQUE({c_let}2:{c_let}{end_r})"
        return AssistantReply(
            text=f"Dynamic Array Formula (Excel 2024):\nFormula: {f}\nSpills unique values from column {c_let}.",
            suggested_formula=f,
            provider_used="Local Free AI",
        )

    if any(re.search(rf"\b{k}\b", ql) for k in ("filter", "saring")) and model.sheet_dims.get(sheet, (1, 1))[0] >= 2:
        end_r = _data_end_row(model, sheet)
        _, max_c = model.sheet_dims.get(sheet, (2, 1))
        cond_val = None
        crit_col = None
        for (sh, _), ci in model.cells.items():
            if sh == sheet and 2 <= ci.row <= end_r and isinstance(ci.raw, str) and not ci.is_formula:
                cand = ci.raw.strip()
                if len(cand) >= 2 and re.search(rf"\b{re.escape(cand.lower())}\b", ql):
                    cond_val = cand
                    crit_col = idx_to_col(ci.col)
                    break
        if cond_val and crit_col:
            f = f'=FILTER(A2:{idx_to_col(max_c)}{end_r}, {crit_col}2:{crit_col}{end_r}="{cond_val}", "None")'
            return AssistantReply(
                text=f"Dynamic Array FILTER (Excel 2024):\nFormula: {f}",
                suggested_formula=f,
                provider_used="Local Free AI",
            )

    # 7. Formula synthesis & intent matching (supports EN & ID keywords)
    normalized_q = ql
    en_to_id_hints = {
        "multiply": "kalikan",
        "product": "kalikan",
        "discount": "diskon",
        "if ": "jika ",
        "when ": "jika ",
        "where ": "jika ",
        "average": "rata-rata",
        "mean": "rata-rata",
        "count": "hitung",
        "lookup": "cari data tabel lain",
        "loan": "cicilan",
        "installment": "cicilan",
        "payment": "cicilan",
        "date": "tanggal",
        "tax": "ppn",
    }
    for src, dst in en_to_id_hints.items():
        if src in normalized_q and dst not in normalized_q:
            normalized_q += f" {dst}"

    if _is_non_spreadsheet_general_question(ql, model, sheet):
        return AssistantReply(
            text=(
                f"Pertanyaan '{q}' belum cocok dengan aksi spreadsheet lokal karena bersifat pengetahuan umum/opini.\n"
                "Mode Built-in Local AI berjalan offline khusus untuk rumus & analisis data sheet.\n"
                "Untuk tanya-jawab umum, pilih LLM eksternal (Gemini / Groq / Kimi / Zhipu GLM / Ollama) di 'AI Engine' atau 'Atur API...'."
                if lang == "id" else
                f"'{q}' is a general-knowledge/opinion question not covered by offline workbook data.\n"
                "Built-in Local mode works offline for formulas, stats, and sheet automation only.\n"
                "Select an external LLM (Gemini / Groq / Kimi / Zhipu GLM / Ollama) via 'AI Engine' or 'Atur API...' for general Q&A."
            ),
            provider_used="Local Free AI",
        )

    if len(ql) >= 3 or ql in ("if", "or"):
        sugs = natural_goal_to_suggestions(normalized_q, model, sheet, row, col)
    else:
        sugs = []
    if sugs:
        top = sugs[0]
        try:
            ast = parse_formula(top.formula)
            expl = explain_ast_lang(ast, lang, lambda sh, r: model.resolve_ref_label(sh, r, sheet))
        except Exception:
            expl = top.subtitle
        lines = [
            f"Target Cell: {sheet}!{active_coord}",
            f"Formula: {top.formula}",
            f"Meaning: {expl}",
        ]
        if len(sugs) > 1:
            lines.append(f"Alternative: {sugs[1].formula}")
        return AssistantReply(
            text="\n".join(lines),
            suggested_formula=top.formula,
            can_fill_column=top.can_fill_column,
            provider_used="Local Free AI",
        )

    return AssistantReply(
        text=(
            f"Tidak ditemukan perintah atau konteks spreadsheet untuk '{q}'.\n"
            "Gunakan perintah sheet/rumus (misal: 'ringkas sheet', 'cari error', 'jelaskan G2', 'jika vip diskon 10%'), "
            "atau hubungkan API Key / Ollama untuk percakapan bebas."
            if lang == "id" else
            f"No matching local spreadsheet action or formula for '{q}'.\n"
            "Use a sheet/formula command (e.g. 'summarize sheet', 'find errors', 'explain G2'), "
            "or connect an external API / Ollama model for open-ended questions."
        ),
        provider_used="Local Free AI",
    )


def _build_ai_prompts(
    prompt: str,
    model: Any,
    sheet: str,
    row: int,
    col: int,
    lang: str,
    skill_id: str = "auto",
    persona_id: str = DEFAULT_PERSONA_ID,
    custom_persona: str = "",
) -> Tuple[str, str]:
    ctx = _build_workbook_context(model, sheet, row, col)
    skill_desc = next((s["prompt"] for s in EXCEL_JOB_SKILLS if s["id"] == skill_id), EXCEL_JOB_SKILLS[0]["prompt"])
    persona_inst = resolve_persona_instruction(persona_id, custom_persona)
    sys_msg = (
        "You are AutoXsheet AI, a spreadsheet, FP&A, Data Engineering, and SPSS/EViews/SmartPLS/AMOS assistant. "
        f"Persona Directive: {persona_inst} "
        f"Active Skill Focus: {skill_desc} "
        "Hard Grounding Rules: Never invent workbook numbers, sheet names, or cell coordinates not present in Context. "
        "For general-knowledge or custom user questions unrelated to the workbook, answer directly and honestly; if uncertain, say so. "
        f"Answer in language '{lang}'. If providing an Excel formula, include a line: FORMULA: =..."
    )
    user_msg = f"Context:\n{ctx}\n\nUser request: {prompt}"
    return sys_msg, user_msg


def _build_reply_from_llm_text(content: str, provider_used: str) -> AssistantReply:
    cleaned = (content or "").strip()
    m = re.search(r"FORMULA:\s*`?(=[^\n\r`]+)`?", cleaned, re.IGNORECASE)
    formula = m.group(1).strip().rstrip(".") if m else None
    is_row_formula = bool(
        formula and not re.match(r"^=(?:SUM|AVERAGE|COUNT|MAX|MIN|SUBTOTAL|UNIQUE|FILTER|SORT)\(", formula, re.I)
    )
    return AssistantReply(
        text=cleaned or f"Empty response from {provider_used}.",
        suggested_formula=formula,
        can_fill_column=is_row_formula,
        provider_used=provider_used,
    )


def _format_http_error(exc: Exception) -> str:
    if isinstance(exc, urllib.error.HTTPError):
        try:
            body = exc.read().decode("utf-8", errors="replace")[:240]
            return f"HTTP {exc.code}: {body or exc.reason}"
        except Exception:
            return f"HTTP {exc.code}: {exc.reason}"
    return str(exc)


def ask_ollama_assistant(
    prompt: str,
    model: Any,
    sheet: str,
    row: int,
    col: int,
    ollama_model: str,
    lang: str = "id",
    base_url: str = "http://localhost:11434",
    skill_id: str = "auto",
    persona_id: str = DEFAULT_PERSONA_ID,
    custom_persona: str = "",
) -> AssistantReply:
    """Queries a free local Ollama model grounded with the active workbook context."""
    sys_msg, user_msg = _build_ai_prompts(
        prompt, model, sheet, row, col, lang, skill_id=skill_id, persona_id=persona_id, custom_persona=custom_persona
    )
    payload = {
        "model": ollama_model,
        "stream": False,
        "messages": [
            {"role": "system", "content": sys_msg},
            {"role": "user", "content": user_msg},
        ],
    }
    try:
        req = urllib.request.Request(
            base_url.rstrip("/") + "/api/chat",
            data=json.dumps(payload).encode("utf-8"),
            headers={"Content-Type": "application/json"},
            method="POST",
        )
        with urllib.request.urlopen(req, timeout=20.0) as resp:
            data = json.loads(resp.read().decode("utf-8"))
        content = data.get("message", {}).get("content", "")
        return _build_reply_from_llm_text(content, f"Ollama ({ollama_model})")
    except Exception as exc:
        fallback = ask_local_assistant(prompt, model, sheet, row, col, lang, persona_id=persona_id, custom_persona=custom_persona)
        fallback.text = f"[Ollama unavailable ({_format_http_error(exc)}); used Local Free AI]\n\n" + fallback.text
        return fallback


def ask_gemini_assistant(
    prompt: str,
    model: Any,
    sheet: str,
    row: int,
    col: int,
    api_key: str = "",
    model_name: str = "gemini-2.5-flash",
    lang: str = "id",
    skill_id: str = "auto",
    persona_id: str = DEFAULT_PERSONA_ID,
    custom_persona: str = "",
) -> AssistantReply:
    """Queries Google Gemini API grounded with the active workbook context."""
    key = (api_key or os.environ.get("GEMINI_API_KEY", "")).strip()
    if not key:
        return AssistantReply(
            text="Google Gemini API Key belum diatur. Klik 'Atur API...' di panel AI atau set env GEMINI_API_KEY.",
            provider_used=f"Gemini ({model_name})",
        )
    sys_msg, user_msg = _build_ai_prompts(
        prompt, model, sheet, row, col, lang, skill_id=skill_id, persona_id=persona_id, custom_persona=custom_persona
    )
    payload = {
        "system_instruction": {"parts": [{"text": sys_msg}]},
        "contents": [{"role": "user", "parts": [{"text": user_msg}]}],
    }
    url = f"https://generativelanguage.googleapis.com/v1beta/models/{model_name}:generateContent"
    try:
        req = urllib.request.Request(
            url,
            data=json.dumps(payload).encode("utf-8"),
            headers={"Content-Type": "application/json", "x-goog-api-key": key},
            method="POST",
        )
        with urllib.request.urlopen(req, timeout=25.0) as resp:
            data = json.loads(resp.read().decode("utf-8"))
        cands = data.get("candidates") or []
        parts = (cands[0].get("content", {}).get("parts") or []) if cands else []
        content = "".join(str(p.get("text", "")) for p in parts)
        return _build_reply_from_llm_text(content, f"Gemini ({model_name})")
    except Exception as exc:
        fallback = ask_local_assistant(prompt, model, sheet, row, col, lang, persona_id=persona_id, custom_persona=custom_persona)
        fallback.text = f"[Gemini error ({_format_http_error(exc)}); fallback Local AI]\n\n" + fallback.text
        return fallback


def _ask_openai_compat_assistant(
    provider_label: str,
    endpoint_url: str,
    prompt: str,
    model: Any,
    sheet: str,
    row: int,
    col: int,
    api_key: str,
    model_name: str,
    lang: str = "id",
    extra_headers: Optional[dict] = None,
    skill_id: str = "auto",
    persona_id: str = DEFAULT_PERSONA_ID,
    custom_persona: str = "",
    allow_empty_key: bool = False,
) -> AssistantReply:
    if not api_key and not allow_empty_key:
        return AssistantReply(
            text=f"{provider_label} API Key / Token belum diatur. Klik 'Atur API...' di panel AI untuk mengisi kunci.",
            provider_used=f"{provider_label} ({model_name})",
        )
    sys_msg, user_msg = _build_ai_prompts(
        prompt, model, sheet, row, col, lang, skill_id=skill_id, persona_id=persona_id, custom_persona=custom_persona
    )
    payload = {
        "model": model_name,
        "messages": [
            {"role": "system", "content": sys_msg},
            {"role": "user", "content": user_msg},
        ],
    }
    headers = {"Content-Type": "application/json"}
    if api_key:
        headers["Authorization"] = f"Bearer {api_key}"
    if extra_headers:
        headers.update(extra_headers)
    try:
        safe_ep = _ensure_http_url(endpoint_url)
        req = urllib.request.Request(
            safe_ep,
            data=json.dumps(payload).encode("utf-8"),
            headers=headers,
            method="POST",
        )
        with urllib.request.urlopen(req, timeout=25.0) as resp:
            data = json.loads(resp.read().decode("utf-8"))
        choices = data.get("choices") or []
        content = choices[0].get("message", {}).get("content", "") if choices else ""
        return _build_reply_from_llm_text(content, f"{provider_label} ({model_name})")
    except Exception as exc:
        fallback = ask_local_assistant(prompt, model, sheet, row, col, lang, persona_id=persona_id, custom_persona=custom_persona)
        fallback.text = f"[{provider_label} error ({_format_http_error(exc)}); fallback Local AI]\n\n" + fallback.text
        return fallback


def ask_deepseek_assistant(
    prompt: str,
    model: Any,
    sheet: str,
    row: int,
    col: int,
    api_key: str = "",
    model_name: str = "deepseek-chat",
    lang: str = "id",
    skill_id: str = "auto",
    persona_id: str = DEFAULT_PERSONA_ID,
    custom_persona: str = "",
) -> AssistantReply:
    key = (api_key or os.environ.get("DEEPSEEK_API_KEY", "")).strip()
    return _ask_openai_compat_assistant(
        "DeepSeek", "https://api.deepseek.com/chat/completions",
        prompt, model, sheet, row, col, key, model_name, lang,
        skill_id=skill_id, persona_id=persona_id, custom_persona=custom_persona,
    )


def ask_copilot_assistant(
    prompt: str,
    model: Any,
    sheet: str,
    row: int,
    col: int,
    api_key: str = "",
    model_name: str = "openai/gpt-4o",
    lang: str = "id",
    skill_id: str = "auto",
    persona_id: str = DEFAULT_PERSONA_ID,
    custom_persona: str = "",
) -> AssistantReply:
    """Queries GitHub Copilot / GitHub Models inference API using a GitHub Token."""
    key = (api_key or os.environ.get("GITHUB_TOKEN", "") or os.environ.get("COPILOT_API_KEY", "")).strip()
    return _ask_openai_compat_assistant(
        "GitHub Copilot",
        "https://models.github.ai/inference/chat/completions",
        prompt, model, sheet, row, col, key, model_name, lang,
        extra_headers={"Accept": "application/vnd.github+json", "X-GitHub-Api-Version": "2022-11-28"},
        skill_id=skill_id, persona_id=persona_id, custom_persona=custom_persona,
    )


def ask_openai_assistant(
    prompt: str,
    model: Any,
    sheet: str,
    row: int,
    col: int,
    api_key: str = "",
    model_name: str = "gpt-4o-mini",
    lang: str = "id",
    skill_id: str = "auto",
    persona_id: str = DEFAULT_PERSONA_ID,
    custom_persona: str = "",
) -> AssistantReply:
    key = (api_key or os.environ.get("OPENAI_API_KEY", "")).strip()
    return _ask_openai_compat_assistant(
        "OpenAI", "https://api.openai.com/v1/chat/completions",
        prompt, model, sheet, row, col, key, model_name, lang,
        skill_id=skill_id, persona_id=persona_id, custom_persona=custom_persona,
    )


def ask_ai_provider(
    provider: str,
    prompt: str,
    model: Any,
    sheet: str,
    row: int,
    col: int,
    model_name: str = "",
    api_key: str = "",
    lang: str = "id",
    skill_id: str = "auto",
    base_url: str = "",
    provider_label: str = "",
    persona_id: str = DEFAULT_PERSONA_ID,
    custom_persona: str = "",
) -> AssistantReply:
    mcp_rep = _handle_mcp_command(prompt, model)
    if mcp_rep is not None:
        return mcp_rep
    p = (provider or "local").lower().strip()
    preset_info = AI_PROVIDER_PRESETS.get(p, {})
    eff_label = provider_label or preset_info.get("label") or ("Local Free AI" if p == "local" else p)
    eff_mod = model_name or preset_info.get("default_model", "")
    meta_rep = _handle_meta_or_datetime_query(
        prompt, lang=lang,
        active_provider_label=eff_label if p != "local" else "Local Free AI (Offline)",
        active_model_name=eff_mod if p != "local" else "",
        persona_id=persona_id, custom_persona=custom_persona,
    )
    if meta_rep is not None:
        return meta_rep

    if p == "ollama" and model_name:
        return ask_ollama_assistant(
            prompt, model, sheet, row, col, model_name, lang,
            base_url=base_url or "http://localhost:11434",
            skill_id=skill_id, persona_id=persona_id, custom_persona=custom_persona,
        )
    if p == "gemini":
        return ask_gemini_assistant(
            prompt, model, sheet, row, col, api_key=api_key, model_name=model_name or "gemini-2.5-flash",
            lang=lang, skill_id=skill_id, persona_id=persona_id, custom_persona=custom_persona,
        )
    if p == "deepseek" and not base_url:
        return ask_deepseek_assistant(
            prompt, model, sheet, row, col, api_key=api_key, model_name=model_name or "deepseek-chat",
            lang=lang, skill_id=skill_id, persona_id=persona_id, custom_persona=custom_persona,
        )
    if p == "copilot" and not base_url:
        return ask_copilot_assistant(
            prompt, model, sheet, row, col, api_key=api_key, model_name=model_name or "openai/gpt-4o",
            lang=lang, skill_id=skill_id, persona_id=persona_id, custom_persona=custom_persona,
        )
    if p == "openai" and not base_url:
        return ask_openai_assistant(
            prompt, model, sheet, row, col, api_key=api_key, model_name=model_name or "gpt-4o-mini",
            lang=lang, skill_id=skill_id, persona_id=persona_id, custom_persona=custom_persona,
        )

    if p in AI_PROVIDER_PRESETS:
        preset = AI_PROVIDER_PRESETS[p]
        eff_base = (base_url or preset["base_url"]).strip().rstrip("/")
        eff_key = (api_key or (os.environ.get(preset.get("env_var", ""), "") if preset.get("env_var") else "")).strip()
        eff_mod = model_name or preset["default_model"]
        lbl = provider_label or preset["label"]
        extra = {"Accept": "application/vnd.github+json", "X-GitHub-Api-Version": "2022-11-28"} if p == "copilot" else None
        if not eff_mod:
            return AssistantReply(text=f"Model untuk {lbl} belum dipilih. Klik 'Atur API' lalu 'Cek Model Tersedia'.", provider_used=lbl)
        return _ask_openai_compat_assistant(
            lbl, eff_base + "/chat/completions", prompt, model, sheet, row, col,
            eff_key, eff_mod, lang, extra_headers=extra,
            skill_id=skill_id, persona_id=persona_id, custom_persona=custom_persona,
            allow_empty_key=(p == "custom"),
        )

    if skill_id == "formula_debug":
        return (
            _run_formula_debug_skill(model, sheet, row, col)
            if prompt.strip().lower() in ("run", "audit", "cek", "check")
            else ask_local_assistant(prompt, model, sheet, row, col, lang, persona_id=persona_id, custom_persona=custom_persona)
        )
    if skill_id == "data_clean" and prompt.strip().lower() in ("run", "audit", "cek", "check"):
        return _run_data_clean_skill(model, sheet)
    return ask_local_assistant(prompt, model, sheet, row, col, lang, persona_id=persona_id, custom_persona=custom_persona)
