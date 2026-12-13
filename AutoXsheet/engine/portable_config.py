"""
Portable Configuration Persistence.
Stores settings (language, recent files, zoom, autosave) in portable_config.json
next to the executable or project root — zero registry or OS AppData writes.
"""

from __future__ import annotations
import json
import os
import sys
from typing import Any, Dict, List


def get_portable_base_dir() -> str:
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def get_config_path() -> str:
    return os.path.join(get_portable_base_dir(), "portable_config.json")


def load_portable_config() -> Dict[str, Any]:
    path = get_config_path()
    defaults: Dict[str, Any] = {
        "language": "id",
        "recent_files": [],
        "zoom": 100,
        "autosave": False,
        "fullscreen": False,
        "theme": "obsidian_pro",
        "icon_pack": "auto",
        "accounting_standard": "INTL",
        "enabled_addins": ["accounting", "statistics", "hr_payroll", "connectors"],
        "ai_provider": "local",
        "gemini_api_key": "",
        "gemini_model": "gemini-2.5-flash",
        "deepseek_api_key": "",
        "deepseek_model": "deepseek-chat",
        "copilot_api_key": "",
        "copilot_model": "openai/gpt-4o",
        "openai_api_key": "",
        "openai_model": "gpt-4o-mini",
        "ai_active_profile": "local",
        "ai_profiles": [],
        "ai_persona": "direct",
        "ai_custom_persona": "",
        "mcp_servers": [],
        "default_font": "Aptos Narrow",
        "default_font_size": 11,
        "user_name": "Local User",
        "live_explain": True,
        "auto_recalc": True,
        "error_checking": True,
        "show_formulas": False,
        "auto_coerce_numbers": True,
        "auto_trim": True,
        "audit_mode": False,
        "enter_direction": "down",
        "gridlines": True,
        "headings": True,
        "formula_bar_vis": True,
    }
    if not os.path.exists(path):
        return defaults
    try:
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
        if isinstance(data, dict):
            defaults.update(data)
    except Exception:
        pass
    legacy_map = {"dark_office": "obsidian_pro", "light_office": "emerald_modern"}
    cur_t = str(defaults.get("theme") or "obsidian_pro")
    defaults["theme"] = legacy_map.get(cur_t, cur_t)
    # Deduplicate (case-insensitive on Windows) and keep only existing recent files
    seen_norm = set()
    clean_recent: List[str] = []
    for p in defaults.get("recent_files", []):
        if isinstance(p, str) and p.strip():
            abs_p = os.path.abspath(p)
            key = os.path.normcase(abs_p)
            if key not in seen_norm and os.path.exists(abs_p):
                seen_norm.add(key)
                clean_recent.append(abs_p)
    defaults["recent_files"] = clean_recent[:8]
    return defaults


def save_portable_config(cfg: Dict[str, Any]) -> None:
    path = get_config_path()
    try:
        with open(path, "w", encoding="utf-8") as f:
            json.dump(cfg, f, indent=2, ensure_ascii=False)
    except Exception:
        pass


def push_recent_file(cfg: Dict[str, Any], file_path: str) -> List[str]:
    norm = os.path.abspath(file_path)
    norm_key = os.path.normcase(norm)
    recent: List[str] = [norm]
    seen = {norm_key}
    for p in cfg.get("recent_files", []):
        if isinstance(p, str) and p.strip():
            abs_p = os.path.abspath(p)
            k = os.path.normcase(abs_p)
            if k not in seen and os.path.exists(abs_p):
                seen.add(k)
                recent.append(abs_p)
    cfg["recent_files"] = recent[:8]
    save_portable_config(cfg)
    return cfg["recent_files"]
