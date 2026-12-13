"""
AutoXsheet ThemePack Engine (5 Curated Modern Themes):
- 'emerald_modern' (Light): Crisp Slate/White + Deep Emerald Header (#065f46 / #059669)
- 'obsidian_pro'   (Dark) : Deep Obsidian (#0c0e12 / #13161c) + Emerald Glow (#10b981)
- 'slate_minimal'  (Light): Clean Editorial White/Zinc (#ffffff / #fafafa) + Charcoal (#18181b)
- 'midnight_nord'  (Dark) : Arctic Nord Slate (#1b212c / #232a38) + Sky Cyan (#38bdf8)
- 'warm_paper'     (Light): Paper Cream (#f6f3ec / #fcfaf5) + Forest Sage (#1b4332 / #2d6a4f)

Explicit QPalette and popup rules prevent OS theme bleed into dropdowns, dialogs, or grids.
"""

from __future__ import annotations
from typing import Any, Dict, List, Tuple
from PySide6.QtGui import QColor, QPalette

EXCEL_GREEN = "#059669"
EXCEL_GREEN_BRIGHT = "#10B981"
EXCEL_GREEN_DARK = "#065F46"
EXCEL_GREEN_HOVER = "#047857"
EXCEL_GREEN_TINT = "#ECFDF5"
EXCEL_GREEN_HDR = "#D1FAE5"

AUDIT_ROLE_COLORS = {
    "input": QColor("#DBEAFE"),
    "formula": QColor("#EDE9FE"),
    "output": QColor("#DCFCE7"),
    "error": QColor("#FEE2E2"),
    "static": QColor("#FFFFFF"),
}

THEME_ORDER: List[str] = [
    "emerald_modern",
    "obsidian_pro",
    "slate_minimal",
    "midnight_nord",
    "warm_paper",
]

THEME_META: Dict[str, Dict[str, Any]] = {
    "emerald_modern": {
        "label": "Emerald Modern",
        "mode": "Light",
        "is_dark": False,
        "header_is_dark": True,
        "swatches": ("#065F46", "#059669", "#F8FAFC"),
    },
    "obsidian_pro": {
        "label": "Obsidian Pro",
        "mode": "Dark",
        "is_dark": True,
        "header_is_dark": True,
        "swatches": ("#0C0E12", "#10B981", "#1A1E26"),
    },
    "slate_minimal": {
        "label": "Slate Minimal",
        "mode": "Light",
        "is_dark": False,
        "header_is_dark": False,
        "swatches": ("#18181B", "#52525B", "#FAFAFA"),
    },
    "midnight_nord": {
        "label": "Midnight Nord",
        "mode": "Dark",
        "is_dark": True,
        "header_is_dark": True,
        "swatches": ("#1B212C", "#38BDF8", "#2B3446"),
    },
    "warm_paper": {
        "label": "Warm Paper",
        "mode": "Light",
        "is_dark": False,
        "header_is_dark": True,
        "swatches": ("#1B4332", "#2D6A4F", "#F6F3EC"),
    },
}

_LEGACY_THEME_ALIASES: Dict[str, str] = {
    "dark_office": "obsidian_pro",
    "light_office": "emerald_modern",
}

THEME_TOKENS: Dict[str, Dict[str, str]] = {
    "emerald_modern": {
        "name": "emerald_modern",
        "win_bg": "#F8FAFC",
        "win_fg": "#0F172A",
        "title_bg": "#065F46",
        "title_fg": "#FFFFFF",
        "title_subtle_bg": "rgba(255, 255, 255, 0.14)",
        "title_subtle_hover": "rgba(255, 255, 255, 0.22)",
        "title_subtle_border": "rgba(255, 255, 255, 0.28)",
        "search_bg": "rgba(255, 255, 255, 0.16)",
        "search_fg": "#FFFFFF",
        "search_border": "rgba(255, 255, 255, 0.25)",
        "tabbar_bg": "#FFFFFF",
        "tab_fg": "#475569",
        "tab_hover_bg": "#F1F5F9",
        "tab_active_bg": "#ECFDF5",
        "tab_active_fg": "#065F46",
        "tab_active_border": "#059669",
        "file_bg": "#047857",
        "file_hover": "#065F46",
        "file_fg": "#FFFFFF",
        "ribbon_outer": "#F8FAFC",
        "ribbon_card": "#FFFFFF",
        "ribbon_border": "#E2E8F0",
        "ribbon_fg": "#0F172A",
        "ribbon_muted": "#64748B",
        "ribbon_sep": "#E2E8F0",
        "ribbon_hover": "#F1F5F9",
        "ribbon_checked_bg": "#ECFDF5",
        "ribbon_checked_border": "#059669",
        "ribbon_checked_fg": "#065F46",
        "ctrl_bg": "#FFFFFF",
        "ctrl_border": "#CBD5E1",
        "fbar_bg": "#FFFFFF",
        "fbar_border": "#E2E8F0",
        "fbar_input_bg": "#FFFFFF",
        "fbar_input_fg": "#0F172A",
        "pill_bg": "#ECFDF5",
        "pill_fg": "#065F46",
        "pill_border": "#A7F3D0",
        "pane_bg": "#FFFFFF",
        "pane_card": "#F1F5F9",
        "pane_border": "#E2E8F0",
        "pane_fg": "#0F172A",
        "pane_muted": "#64748B",
        "pane_hdr_bg": "#FFFFFF",
        "suggest_bg": "#F8FAFC",
        "suggest_border": "#A7F3D0",
        "suggest_title": "#065F46",
        "chip_bg": "#ECFDF5",
        "chip_fg": "#065F46",
        "chip_border": "#A7F3D0",
        "bubble_user_bg": "#059669",
        "bubble_user_fg": "#FFFFFF",
        "bubble_ai_bg": "#F1F5F9",
        "bubble_ai_border": "#E2E8F0",
        "sheetbar_bg": "#FFFFFF",
        "sheettab_bg": "#F1F5F9",
        "sheettab_fg": "#475569",
        "sheettab_active_bg": "#ECFDF5",
        "sheettab_active_fg": "#065F46",
        "status_bg": "#064E3B",
        "status_fg": "#ECFDF5",
        "status_active_bg": "rgba(255, 255, 255, 0.20)",
        "popup_bg": "#FFFFFF",
        "popup_fg": "#0F172A",
        "popup_border": "#CBD5E1",
        "popup_sel_bg": "#ECFDF5",
        "popup_sel_fg": "#065F46",
        "grid_bg": "#FFFFFF",
        "grid_fg": "#0F172A",
        "grid_line": "#E5E7EB",
        "grid_hdr_bg": "#F8FAFC",
        "grid_hdr_fg": "#475569",
        "grid_hdr_active_bg": "#ECFDF5",
        "grid_hdr_active_fg": "#065F46",
        "grid_hdr_line": "#E2E8F0",
        "accent": "#059669",
        "accent_hover": "#047857",
        "accent_soft": "#ECFDF5",
        "accent_border": "#A7F3D0",
        "accent_text": "#065F46",
        "selection_bg": "rgba(5, 150, 105, 0.08)",
        "selection_border": "#059669",
        "tbl_hdr_bg": "#059669",
        "tbl_hdr_fg": "#FFFFFF",
        "total_row_bg": "#ECFDF5",
    },
    "obsidian_pro": {
        "name": "obsidian_pro",
        "win_bg": "#0C0E12",
        "win_fg": "#F1F5F9",
        "title_bg": "#0F1217",
        "title_fg": "#F8FAFC",
        "title_subtle_bg": "rgba(255, 255, 255, 0.08)",
        "title_subtle_hover": "rgba(255, 255, 255, 0.14)",
        "title_subtle_border": "#232834",
        "search_bg": "#1A1E26",
        "search_fg": "#F1F5F9",
        "search_border": "#232834",
        "tabbar_bg": "#13161C",
        "tab_fg": "#94A3B8",
        "tab_hover_bg": "#1A1E26",
        "tab_active_bg": "rgba(16, 185, 129, 0.14)",
        "tab_active_fg": "#34D399",
        "tab_active_border": "#10B981",
        "file_bg": "#065F46",
        "file_hover": "#047857",
        "file_fg": "#ECFDF5",
        "ribbon_outer": "#0C0E12",
        "ribbon_card": "#13161C",
        "ribbon_border": "#232834",
        "ribbon_fg": "#F1F5F9",
        "ribbon_muted": "#94A3B8",
        "ribbon_sep": "#232834",
        "ribbon_hover": "#242A35",
        "ribbon_checked_bg": "rgba(16, 185, 129, 0.16)",
        "ribbon_checked_border": "#10B981",
        "ribbon_checked_fg": "#34D399",
        "ctrl_bg": "#1A1E26",
        "ctrl_border": "#2B3240",
        "fbar_bg": "#13161C",
        "fbar_border": "#232834",
        "fbar_input_bg": "#0F1217",
        "fbar_input_fg": "#F1F5F9",
        "pill_bg": "#102A22",
        "pill_fg": "#34D399",
        "pill_border": "#1E5140",
        "pane_bg": "#13161C",
        "pane_card": "#1A1E26",
        "pane_border": "#232834",
        "pane_fg": "#F1F5F9",
        "pane_muted": "#94A3B8",
        "pane_hdr_bg": "#13161C",
        "suggest_bg": "#1A1E26",
        "suggest_border": "#1E5140",
        "suggest_title": "#34D399",
        "chip_bg": "#102A22",
        "chip_fg": "#34D399",
        "chip_border": "#1E5140",
        "bubble_user_bg": "#10B981",
        "bubble_user_fg": "#FFFFFF",
        "bubble_ai_bg": "#1A1E26",
        "bubble_ai_border": "#232834",
        "sheetbar_bg": "#13161C",
        "sheettab_bg": "#1A1E26",
        "sheettab_fg": "#94A3B8",
        "sheettab_active_bg": "#102A22",
        "sheettab_active_fg": "#34D399",
        "status_bg": "#090B0F",
        "status_fg": "#CBD5E1",
        "status_active_bg": "rgba(16, 185, 129, 0.25)",
        "popup_bg": "#1A1E26",
        "popup_fg": "#F1F5F9",
        "popup_border": "#2B3240",
        "popup_sel_bg": "#065F46",
        "popup_sel_fg": "#ECFDF5",
        "grid_bg": "#0F1217",
        "grid_fg": "#F1F5F9",
        "grid_line": "#1E232E",
        "grid_hdr_bg": "#161A22",
        "grid_hdr_fg": "#94A3B8",
        "grid_hdr_active_bg": "#242A35",
        "grid_hdr_active_fg": "#34D399",
        "grid_hdr_line": "#232834",
        "accent": "#10B981",
        "accent_hover": "#059669",
        "accent_soft": "#102A22",
        "accent_border": "#1E5140",
        "accent_text": "#34D399",
        "selection_bg": "rgba(16, 185, 129, 0.14)",
        "selection_border": "#10B981",
        "tbl_hdr_bg": "#065F46",
        "tbl_hdr_fg": "#ECFDF5",
        "total_row_bg": "#102A22",
    },
    "slate_minimal": {
        "name": "slate_minimal",
        "win_bg": "#FAFAFA",
        "win_fg": "#18181B",
        "title_bg": "#FFFFFF",
        "title_fg": "#18181B",
        "title_subtle_bg": "#F4F4F5",
        "title_subtle_hover": "#E4E4E7",
        "title_subtle_border": "#D4D4D8",
        "search_bg": "#F4F4F5",
        "search_fg": "#18181B",
        "search_border": "#E4E4E7",
        "tabbar_bg": "#FFFFFF",
        "tab_fg": "#52525B",
        "tab_hover_bg": "#F4F4F5",
        "tab_active_bg": "#F4F4F5",
        "tab_active_fg": "#18181B",
        "tab_active_border": "#18181B",
        "file_bg": "#18181B",
        "file_hover": "#27272A",
        "file_fg": "#FFFFFF",
        "ribbon_outer": "#FAFAFA",
        "ribbon_card": "#FFFFFF",
        "ribbon_border": "#E4E4E7",
        "ribbon_fg": "#18181B",
        "ribbon_muted": "#71717A",
        "ribbon_sep": "#E4E4E7",
        "ribbon_hover": "#F4F4F5",
        "ribbon_checked_bg": "#F4F4F5",
        "ribbon_checked_border": "#18181B",
        "ribbon_checked_fg": "#18181B",
        "ctrl_bg": "#FFFFFF",
        "ctrl_border": "#D4D4D8",
        "fbar_bg": "#FFFFFF",
        "fbar_border": "#E4E4E7",
        "fbar_input_bg": "#FFFFFF",
        "fbar_input_fg": "#18181B",
        "pill_bg": "#F4F4F5",
        "pill_fg": "#18181B",
        "pill_border": "#D4D4D8",
        "pane_bg": "#FFFFFF",
        "pane_card": "#F4F4F5",
        "pane_border": "#E4E4E7",
        "pane_fg": "#18181B",
        "pane_muted": "#71717A",
        "pane_hdr_bg": "#FFFFFF",
        "suggest_bg": "#FAFAFA",
        "suggest_border": "#D4D4D8",
        "suggest_title": "#18181B",
        "chip_bg": "#F4F4F5",
        "chip_fg": "#18181B",
        "chip_border": "#D4D4D8",
        "bubble_user_bg": "#18181B",
        "bubble_user_fg": "#FFFFFF",
        "bubble_ai_bg": "#F4F4F5",
        "bubble_ai_border": "#E4E4E7",
        "sheetbar_bg": "#FFFFFF",
        "sheettab_bg": "#F4F4F5",
        "sheettab_fg": "#52525B",
        "sheettab_active_bg": "#E4E4E7",
        "sheettab_active_fg": "#18181B",
        "status_bg": "#F4F4F5",
        "status_fg": "#3F3F46",
        "status_active_bg": "#E4E4E7",
        "popup_bg": "#FFFFFF",
        "popup_fg": "#18181B",
        "popup_border": "#D4D4D8",
        "popup_sel_bg": "#F4F4F5",
        "popup_sel_fg": "#18181B",
        "grid_bg": "#FFFFFF",
        "grid_fg": "#18181B",
        "grid_line": "#E4E4E7",
        "grid_hdr_bg": "#FAFAFA",
        "grid_hdr_fg": "#52525B",
        "grid_hdr_active_bg": "#F4F4F5",
        "grid_hdr_active_fg": "#18181B",
        "grid_hdr_line": "#E4E4E7",
        "accent": "#18181B",
        "accent_hover": "#27272A",
        "accent_soft": "#F4F4F5",
        "accent_border": "#D4D4D8",
        "accent_text": "#18181B",
        "selection_bg": "rgba(24, 24, 27, 0.06)",
        "selection_border": "#18181B",
        "tbl_hdr_bg": "#18181B",
        "tbl_hdr_fg": "#FFFFFF",
        "total_row_bg": "#F4F4F5",
    },
    "midnight_nord": {
        "name": "midnight_nord",
        "win_bg": "#1B212C",
        "win_fg": "#ECEFF4",
        "title_bg": "#1E2532",
        "title_fg": "#ECEFF4",
        "title_subtle_bg": "rgba(136, 192, 208, 0.12)",
        "title_subtle_hover": "rgba(136, 192, 208, 0.20)",
        "title_subtle_border": "#343F54",
        "search_bg": "#2B3446",
        "search_fg": "#ECEFF4",
        "search_border": "#343F54",
        "tabbar_bg": "#232A38",
        "tab_fg": "#B4BFD2",
        "tab_hover_bg": "#2B3446",
        "tab_active_bg": "rgba(56, 189, 248, 0.14)",
        "tab_active_fg": "#7DD3FC",
        "tab_active_border": "#38BDF8",
        "file_bg": "#0284C7",
        "file_hover": "#0369A1",
        "file_fg": "#FFFFFF",
        "ribbon_outer": "#1B212C",
        "ribbon_card": "#232A38",
        "ribbon_border": "#343F54",
        "ribbon_fg": "#ECEFF4",
        "ribbon_muted": "#8B9AB5",
        "ribbon_sep": "#343F54",
        "ribbon_hover": "#354056",
        "ribbon_checked_bg": "rgba(56, 189, 248, 0.15)",
        "ribbon_checked_border": "#38BDF8",
        "ribbon_checked_fg": "#7DD3FC",
        "ctrl_bg": "#2B3446",
        "ctrl_border": "#3E4B63",
        "fbar_bg": "#232A38",
        "fbar_border": "#343F54",
        "fbar_input_bg": "#1F2633",
        "fbar_input_fg": "#ECEFF4",
        "pill_bg": "#1E3548",
        "pill_fg": "#7DD3FC",
        "pill_border": "#2E5470",
        "pane_bg": "#232A38",
        "pane_card": "#2B3446",
        "pane_border": "#343F54",
        "pane_fg": "#ECEFF4",
        "pane_muted": "#9AA7BE",
        "pane_hdr_bg": "#232A38",
        "suggest_bg": "#2B3446",
        "suggest_border": "#2E5470",
        "suggest_title": "#7DD3FC",
        "chip_bg": "#1E3548",
        "chip_fg": "#7DD3FC",
        "chip_border": "#2E5470",
        "bubble_user_bg": "#0284C7",
        "bubble_user_fg": "#FFFFFF",
        "bubble_ai_bg": "#2B3446",
        "bubble_ai_border": "#343F54",
        "sheetbar_bg": "#232A38",
        "sheettab_bg": "#2B3446",
        "sheettab_fg": "#B4BFD2",
        "sheettab_active_bg": "#1E3548",
        "sheettab_active_fg": "#7DD3FC",
        "status_bg": "#171C26",
        "status_fg": "#CBD5E1",
        "status_active_bg": "rgba(56, 189, 248, 0.24)",
        "popup_bg": "#2B3446",
        "popup_fg": "#ECEFF4",
        "popup_border": "#3E4B63",
        "popup_sel_bg": "#1E3548",
        "popup_sel_fg": "#7DD3FC",
        "grid_bg": "#1F2633",
        "grid_fg": "#ECEFF4",
        "grid_line": "#2D374A",
        "grid_hdr_bg": "#262F3F",
        "grid_hdr_fg": "#B4BFD2",
        "grid_hdr_active_bg": "#354056",
        "grid_hdr_active_fg": "#7DD3FC",
        "grid_hdr_line": "#343F54",
        "accent": "#38BDF8",
        "accent_hover": "#0EA5E9",
        "accent_soft": "#1E3548",
        "accent_border": "#2E5470",
        "accent_text": "#7DD3FC",
        "selection_bg": "rgba(56, 189, 248, 0.14)",
        "selection_border": "#38BDF8",
        "tbl_hdr_bg": "#2E3B52",
        "tbl_hdr_fg": "#88C0D0",
        "total_row_bg": "#1E3548",
    },
    "warm_paper": {
        "name": "warm_paper",
        "win_bg": "#F6F3EC",
        "win_fg": "#24211C",
        "title_bg": "#1B4332",
        "title_fg": "#FCFAF5",
        "title_subtle_bg": "rgba(252, 250, 245, 0.14)",
        "title_subtle_hover": "rgba(252, 250, 245, 0.22)",
        "title_subtle_border": "rgba(252, 250, 245, 0.26)",
        "search_bg": "rgba(252, 250, 245, 0.16)",
        "search_fg": "#FCFAF5",
        "search_border": "rgba(252, 250, 245, 0.28)",
        "tabbar_bg": "#FCFAF5",
        "tab_fg": "#5C564C",
        "tab_hover_bg": "#EFEAE0",
        "tab_active_bg": "#E9F2EC",
        "tab_active_fg": "#1B4332",
        "tab_active_border": "#2D6A4F",
        "file_bg": "#2D6A4F",
        "file_hover": "#1B4332",
        "file_fg": "#FCFAF5",
        "ribbon_outer": "#F6F3EC",
        "ribbon_card": "#FCFAF5",
        "ribbon_border": "#E2DACB",
        "ribbon_fg": "#24211C",
        "ribbon_muted": "#7D7567",
        "ribbon_sep": "#E2DACB",
        "ribbon_hover": "#EFEAE0",
        "ribbon_checked_bg": "#E9F2EC",
        "ribbon_checked_border": "#2D6A4F",
        "ribbon_checked_fg": "#1B4332",
        "ctrl_bg": "#FCFAF5",
        "ctrl_border": "#D4CBBA",
        "fbar_bg": "#FCFAF5",
        "fbar_border": "#E2DACB",
        "fbar_input_bg": "#FCFAF5",
        "fbar_input_fg": "#24211C",
        "pill_bg": "#E9F2EC",
        "pill_fg": "#1B4332",
        "pill_border": "#B7D7C5",
        "pane_bg": "#FCFAF5",
        "pane_card": "#EFEAE0",
        "pane_border": "#E2DACB",
        "pane_fg": "#24211C",
        "pane_muted": "#6E6659",
        "pane_hdr_bg": "#FCFAF5",
        "suggest_bg": "#F6F3EC",
        "suggest_border": "#B7D7C5",
        "suggest_title": "#1B4332",
        "chip_bg": "#E9F2EC",
        "chip_fg": "#1B4332",
        "chip_border": "#B7D7C5",
        "bubble_user_bg": "#2D6A4F",
        "bubble_user_fg": "#FCFAF5",
        "bubble_ai_bg": "#EFEAE0",
        "bubble_ai_border": "#E2DACB",
        "sheetbar_bg": "#FCFAF5",
        "sheettab_bg": "#EFEAE0",
        "sheettab_fg": "#5C564C",
        "sheettab_active_bg": "#E9F2EC",
        "sheettab_active_fg": "#1B4332",
        "status_bg": "#1B4332",
        "status_fg": "#D8F3DC",
        "status_active_bg": "rgba(252, 250, 245, 0.20)",
        "popup_bg": "#FCFAF5",
        "popup_fg": "#24211C",
        "popup_border": "#D4CBBA",
        "popup_sel_bg": "#E9F2EC",
        "popup_sel_fg": "#1B4332",
        "grid_bg": "#FCFAF5",
        "grid_fg": "#24211C",
        "grid_line": "#E6DFD1",
        "grid_hdr_bg": "#F3EFE6",
        "grid_hdr_fg": "#5C564C",
        "grid_hdr_active_bg": "#E9F2EC",
        "grid_hdr_active_fg": "#1B4332",
        "grid_hdr_line": "#E2DACB",
        "accent": "#2D6A4F",
        "accent_hover": "#1B4332",
        "accent_soft": "#E9F2EC",
        "accent_border": "#B7D7C5",
        "accent_text": "#1B4332",
        "selection_bg": "rgba(45, 106, 79, 0.09)",
        "selection_border": "#2D6A4F",
        "tbl_hdr_bg": "#2D6A4F",
        "tbl_hdr_fg": "#FCFAF5",
        "total_row_bg": "#E9F2EC",
    },
}


def resolve_theme_key(theme: str = "obsidian_pro") -> str:
    k = (theme or "obsidian_pro").strip().lower()
    k = _LEGACY_THEME_ALIASES.get(k, k)
    return k if k in THEME_TOKENS else "obsidian_pro"


def is_dark_theme(theme: str = "obsidian_pro") -> bool:
    key = resolve_theme_key(theme)
    return bool(THEME_META[key]["is_dark"])


def is_header_dark(theme: str = "obsidian_pro") -> bool:
    key = resolve_theme_key(theme)
    return bool(THEME_META[key]["header_is_dark"])


def get_theme_tokens(theme: str = "obsidian_pro") -> Dict[str, str]:
    return THEME_TOKENS[resolve_theme_key(theme)]


def list_theme_packs() -> List[Tuple[str, str, str, Tuple[str, str, str]]]:
    return [
        (k, THEME_META[k]["label"], THEME_META[k]["mode"], THEME_META[k]["swatches"])
        for k in THEME_ORDER
    ]


def build_excel_palette(theme: str = "obsidian_pro") -> QPalette:
    t = get_theme_tokens(theme)
    pal = QPalette()
    win_bg = QColor(t["win_bg"])
    win_fg = QColor(t["win_fg"])
    base = QColor(t["popup_bg"])
    muted = QColor(t["pane_muted"])
    sel_bg = QColor(t["popup_sel_bg"])
    sel_fg = QColor(t["popup_sel_fg"])

    for group in (QPalette.ColorGroup.Active, QPalette.ColorGroup.Inactive, QPalette.ColorGroup.Disabled):
        fg = muted if group == QPalette.ColorGroup.Disabled else win_fg
        pal.setColor(group, QPalette.ColorRole.Window, win_bg)
        pal.setColor(group, QPalette.ColorRole.WindowText, fg)
        pal.setColor(group, QPalette.ColorRole.Base, base)
        pal.setColor(group, QPalette.ColorRole.AlternateBase, QColor(t["ribbon_card"]))
        pal.setColor(group, QPalette.ColorRole.ToolTipBase, base)
        pal.setColor(group, QPalette.ColorRole.ToolTipText, QColor(t["popup_fg"]))
        pal.setColor(group, QPalette.ColorRole.Text, fg)
        pal.setColor(group, QPalette.ColorRole.Button, QColor(t["ctrl_bg"]))
        pal.setColor(group, QPalette.ColorRole.ButtonText, fg)
        pal.setColor(group, QPalette.ColorRole.BrightText, QColor("#FFFFFF"))
        pal.setColor(group, QPalette.ColorRole.Highlight, sel_bg)
        pal.setColor(group, QPalette.ColorRole.HighlightedText, sel_fg)
        pal.setColor(group, QPalette.ColorRole.PlaceholderText, muted)
    return pal


def _contrast_fg(bg_hex: str) -> str:
    h = bg_hex.lstrip("#")
    if len(h) != 6:
        return "#FFFFFF"
    r, g, b = (int(h[i:i + 2], 16) / 255.0 for i in (0, 2, 4))
    def _lin(c: float) -> float:
        return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4
    lum = 0.2126 * _lin(r) + 0.7152 * _lin(g) + 0.0722 * _lin(b)
    return "#0B1215" if lum > 0.28 else "#FFFFFF"


def build_excel_qss(theme: str = "obsidian_pro") -> str:
    t = get_theme_tokens(theme)
    primary_fg = _contrast_fg(t["accent"])
    hover_fg = _contrast_fg(t["accent_hover"])
    return f"""
QMainWindow, QDialog, QMessageBox, QInputDialog {{
    background-color: {t["win_bg"]};
    color: {t["win_fg"]};
    font-family: "Segoe UI", "Inter", sans-serif;
    font-size: 12px;
}}
QDialog QLabel, QMessageBox QLabel, QInputDialog QLabel {{
    color: {t["win_fg"]};
}}
QDialog QCheckBox, QDialog QRadioButton {{
    color: {t["win_fg"]};
    spacing: 6px;
}}
QDialog QGroupBox {{
    color: {t["win_fg"]};
    border: 1px solid {t["ctrl_border"]};
    border-radius: 6px;
    margin-top: 10px;
    padding-top: 10px;
}}
QDialog QPushButton, QMessageBox QPushButton, QInputDialog QPushButton {{
    background-color: {t["ctrl_bg"]};
    color: {t["win_fg"]};
    border: 1px solid {t["ctrl_border"]};
    border-radius: 6px;
    padding: 5px 12px;
    min-height: 22px;
}}
QDialog QPushButton:hover, QMessageBox QPushButton:hover {{
    border-color: {t["accent"]};
    background-color: {t["ribbon_hover"]};
}}
QDialog QTabWidget::pane {{
    border: 1px solid {t["ctrl_border"]};
    background-color: {t["win_bg"]};
}}
QDialog QTabBar::tab {{
    background-color: {t["ribbon_card"]};
    color: {t["pane_muted"]};
    padding: 6px 12px;
    border: 1px solid {t["ctrl_border"]};
    border-bottom: none;
    border-top-left-radius: 5px;
    border-top-right-radius: 5px;
}}
QDialog QTabBar::tab:selected {{
    background-color: {t["win_bg"]};
    color: {t["win_fg"]};
    font-weight: 600;
}}
QDialog QLineEdit, QInputDialog QLineEdit, QDialog QSpinBox, QDialog QDoubleSpinBox, QDialog QComboBox, QDialog QTextEdit, QDialog QListWidget {{
    background-color: {t["ctrl_bg"]};
    color: {t["win_fg"]};
    border: 1px solid {t["ctrl_border"]};
    border-radius: 6px;
    padding: 4px 6px;
}}
QDialog QTableWidget, QDialog QTreeWidget {{
    background-color: {t["pane_card"]};
    color: {t["win_fg"]};
    gridline-color: {t["pane_border"]};
    border: 1px solid {t["ctrl_border"]};
    border-radius: 6px;
}}
QDialog QHeaderView::section, #AutomationTaskPane QHeaderView::section {{
    background-color: {t["ribbon_card"]};
    color: {t["win_fg"]};
    border: none;
    border-right: 1px solid {t["pane_border"]};
    border-bottom: 1px solid {t["pane_border"]};
    padding: 4px 6px;
    font-weight: 600;
    font-size: 11px;
}}

/* Global Popups, ComboBox Dropdowns, Menus, ToolTips */
QComboBox QAbstractItemView {{
    background-color: {t["popup_bg"]};
    color: {t["popup_fg"]};
    border: 1px solid {t["popup_border"]};
    border-radius: 6px;
    padding: 3px;
    outline: none;
    selection-background-color: {t["popup_sel_bg"]};
    selection-color: {t["popup_sel_fg"]};
}}
QComboBox QAbstractItemView::item {{
    min-height: 24px;
    padding: 3px 8px;
    color: {t["popup_fg"]};
    background-color: {t["popup_bg"]};
}}
QComboBox QAbstractItemView::item:hover,
QComboBox QAbstractItemView::item:selected {{
    background-color: {t["popup_sel_bg"]};
    color: {t["popup_sel_fg"]};
}}
QMenu {{
    background-color: {t["popup_bg"]};
    color: {t["popup_fg"]};
    border: 1px solid {t["popup_border"]};
    border-radius: 8px;
    padding: 4px;
}}
QMenu::item {{
    padding: 6px 24px 6px 12px;
    color: {t["popup_fg"]};
    border-radius: 5px;
}}
QMenu::item:selected {{
    background-color: {t["popup_sel_bg"]};
    color: {t["popup_sel_fg"]};
}}
QMenu::item:disabled {{
    color: {t["pane_muted"]};
}}
QMenu::separator {{
    height: 1px;
    background: {t["ribbon_sep"]};
    margin: 4px 8px;
}}
QToolTip {{
    background-color: {t["popup_bg"]};
    color: {t["popup_fg"]};
    border: 1px solid {t["popup_border"]};
    border-radius: 6px;
    padding: 5px 8px;
    font-size: 11px;
}}

/* Sleek Scrollbars */
QScrollBar:vertical {{
    background: {t["pane_bg"]};
    width: 7px;
    margin: 0px;
}}
QScrollBar::handle:vertical {{
    background: {t["ctrl_border"]};
    min-height: 24px;
    border-radius: 3px;
    margin: 2px;
}}
QScrollBar::handle:vertical:hover {{
    background: {t["pane_muted"]};
}}
QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {{
    height: 0px;
}}
QScrollBar:horizontal {{
    background: {t["ribbon_outer"]};
    height: 7px;
    margin: 0px;
}}
QScrollBar::handle:horizontal {{
    background: {t["ctrl_border"]};
    min-width: 28px;
    border-radius: 3px;
    margin: 1px 2px;
}}
QScrollBar::handle:horizontal:hover {{
    background: {t["pane_muted"]};
}}
QScrollBar::add-line:horizontal, QScrollBar::sub-line:horizontal {{
    width: 0px;
}}

/* Modern Top Header Bar */
#ExcelTitleBar {{
    background-color: {t["title_bg"]};
    color: {t["title_fg"]};
    border-bottom: 1px solid {t["ribbon_border"]};
}}
#ExcelTitleBar QLabel {{
    color: {t["title_fg"]};
    background: transparent;
}}
#ExcelTitleBar QToolButton {{
    background: transparent;
    color: {t["title_fg"]};
    border: none;
    border-radius: 6px;
    padding: 4px 7px;
}}
#ExcelTitleBar QToolButton:hover {{
    background-color: {t["title_subtle_hover"]};
}}
#ExcelTitleBar QToolButton:pressed {{
    background-color: {t["title_subtle_bg"]};
}}
#TitleLangCombo {{
    background-color: {t["title_subtle_bg"]};
    color: {t["title_fg"]};
    border: 1px solid {t["title_subtle_border"]};
    border-radius: 6px;
    padding: 2px 6px;
    font-size: 11px;
}}
#TitleLangCombo:hover {{
    background-color: {t["title_subtle_hover"]};
}}
#TitleLangCombo QAbstractItemView,
#TitleLangCombo QAbstractItemView::item {{
    background-color: {t["popup_bg"]};
    color: {t["popup_fg"]};
}}
#TitleLangCombo QAbstractItemView::item:hover,
#TitleLangCombo QAbstractItemView::item:selected {{
    background-color: {t["popup_sel_bg"]};
    color: {t["popup_sel_fg"]};
}}

#MicrosoftSearchBox {{
    background-color: {t["search_bg"]};
    color: {t["search_fg"]};
    border: 1px solid {t["search_border"]};
    border-radius: 8px;
    padding: 4px 12px;
    font-size: 12px;
}}
#MicrosoftSearchBox:focus {{
    border: 1px solid {t["accent"]};
}}

/* Modern Compact Ribbon Tab Strip */
#RibbonTabBar {{
    background-color: {t["tabbar_bg"]};
    border-bottom: 1px solid {t["ribbon_border"]};
}}
QPushButton#FileTabBtn {{
    background-color: {t["file_bg"]};
    color: {t["file_fg"]};
    border: none;
    border-radius: 6px;
    padding: 4px 13px;
    margin: 2px 2px;
    font-weight: 600;
    font-size: 11px;
}}
QPushButton#FileTabBtn:hover {{
    background-color: {t["file_hover"]};
}}
QPushButton[ribbonTab="true"] {{
    background-color: transparent;
    color: {t["tab_fg"]};
    border: none;
    border-bottom: 2px solid transparent;
    border-radius: 5px;
    padding: 4px 10px;
    margin: 2px 1px;
    font-size: 11px;
    font-weight: 500;
}}
QPushButton[ribbonTab="true"]:hover {{
    background-color: {t["tab_hover_bg"]};
    color: {t["ribbon_fg"]};
}}
QPushButton[ribbonTab="true"][activeTab="true"] {{
    background-color: {t["tab_active_bg"]};
    color: {t["tab_active_fg"]};
    font-weight: 700;
    border-bottom: 2px solid {t["tab_active_border"]};
}}

/* Ribbon Toolbar Surface */
#RibbonContainer {{
    background-color: {t["ribbon_outer"]};
    border-bottom: 1px solid {t["fbar_border"]};
}}
#RibbonCard {{
    background-color: {t["ribbon_card"]};
    border: 1px solid {t["ribbon_border"]};
    border-radius: 8px;
}}
QLabel[ribbonGroupLabel="true"] {{
    color: {t["ribbon_muted"]};
    font-size: 10px;
    min-height: 13px;
    background: transparent;
}}
QFrame[ribbonSep="true"] {{
    background-color: {t["ribbon_sep"]};
    max-width: 1px;
    min-width: 1px;
}}
#RibbonCard QToolButton {{
    background-color: transparent;
    color: {t["ribbon_fg"]};
    border: 1px solid transparent;
    border-radius: 6px;
    padding: 2px 5px;
    font-size: 11px;
}}
#RibbonCard QToolButton[largeRibbonBtn="true"] {{
    padding: 3px 6px;
}}
#RibbonCard QToolButton[compactIconBtn="true"] {{
    padding: 1px 2px;
}}
#RibbonCard QToolButton:hover {{
    background-color: {t["ribbon_hover"]};
    border: 1px solid {t["ctrl_border"]};
}}
#RibbonCard QToolButton:checked {{
    background-color: {t["ribbon_checked_bg"]};
    border: 1px solid {t["ribbon_checked_border"]};
    color: {t["ribbon_checked_fg"]};
    font-weight: 600;
}}
#RibbonCard QComboBox, #RibbonCard QSpinBox {{
    background-color: {t["ctrl_bg"]};
    color: {t["ribbon_fg"]};
    border: 1px solid {t["ctrl_border"]};
    border-radius: 5px;
    padding: 2px 6px;
    font-size: 11px;
}}
#RibbonCard QComboBox:hover {{
    border-color: {t["accent"]};
}}
#RibbonCard QCheckBox {{
    color: {t["ribbon_fg"]};
    font-size: 11px;
    spacing: 5px;
}}

/* Modern Formula Bar */
#FormulaBarWidget {{
    background-color: {t["fbar_bg"]};
    border-bottom: 1px solid {t["fbar_border"]};
}}
#NameBoxContainer {{
    background-color: {t["pane_card"]};
    border: 1px solid {t["ctrl_border"]};
    border-radius: 6px;
}}
#NameBoxInput {{
    background-color: transparent;
    color: {t["fbar_input_fg"]};
    border: none;
    padding: 2px 6px;
    font-family: "Consolas", "JetBrains Mono", monospace;
    font-size: 12px;
    font-weight: 600;
}}
#NameBoxDropArrow {{
    background: transparent;
    color: {t["pane_muted"]};
    border: none;
    font-size: 10px;
    padding: 0px 4px;
}}
#FormulaActionGroup {{
    background-color: {t["fbar_input_bg"]};
    border: 1px solid {t["ctrl_border"]};
    border-radius: 6px;
}}
#FormulaActionBtn {{
    background-color: transparent;
    border: none;
    border-radius: 4px;
    padding: 2px 5px;
}}
#FormulaActionBtn:hover {{
    background-color: {t["ribbon_hover"]};
}}
#FormulaInput {{
    background-color: {t["fbar_input_bg"]};
    color: {t["fbar_input_fg"]};
    border: 1px solid {t["ctrl_border"]};
    border-radius: 6px;
    padding: 3px 10px;
    font-family: "Consolas", "JetBrains Mono", "Segoe UI", monospace;
    font-size: 12px;
}}
#FormulaInput:focus {{
    border: 1px solid {t["accent"]};
}}
#FxButton {{
    background-color: {t["pill_bg"]};
    color: {t["pill_fg"]};
    border: 1px solid {t["pill_border"]};
    border-radius: 5px;
    font-family: "Georgia", serif;
    font-style: italic;
    font-weight: bold;
    font-size: 13px;
    padding: 1px 7px;
    margin: 2px;
}}
#FxButton:hover {{
    border-color: {t["accent"]};
}}
#HumanFormulaPill {{
    background-color: {t["pill_bg"]};
    color: {t["pill_fg"]};
    border: 1px solid {t["pill_border"]};
    border-radius: 6px;
    padding: 2px 8px;
    font-size: 11px;
}}

/* Modern Right AI Sidebar */
#AutomationTaskPane {{
    background-color: {t["pane_bg"]};
    border-left: 1px solid {t["fbar_border"]};
}}
#AutomationTaskPane QLabel {{
    color: {t["pane_fg"]};
}}
#AutomationTaskPane QTabWidget::pane {{
    border: none;
    border-top: 1px solid {t["pane_border"]};
    background-color: {t["pane_bg"]};
}}
#AutomationTaskPane QTabBar::tab {{
    background-color: {t["pane_bg"]};
    color: {t["pane_muted"]};
    padding: 7px 10px;
    border: none;
    border-bottom: 2px solid transparent;
    font-weight: 600;
    font-size: 11px;
}}
#AutomationTaskPane QTabBar::tab:selected {{
    background-color: {t["pane_bg"]};
    color: {t["accent_text"]};
    border-bottom: 2px solid {t["accent"]};
}}
#AutomationTaskPane QGroupBox {{
    background-color: {t["pane_card"]};
    border: 1px solid {t["pane_border"]};
    border-radius: 8px;
    margin-top: 12px;
    padding: 20px 8px 8px 8px;
    font-weight: 600;
    color: {t["accent_text"]};
    font-size: 11px;
}}
#AiConfigSummaryBar {{
    background-color: {t["pane_card"]};
    border: 1px solid {t["pane_border"]};
    border-radius: 8px;
}}
#AiConfigDrawer {{
    background-color: {t["pane_card"]};
    border: 1px solid {t["pane_border"]};
    border-radius: 8px;
}}
#AiChatInputBox {{
    background-color: {t["pane_card"]};
    border: 1px solid {t["pane_border"]};
    border-radius: 10px;
}}
#AutomationTaskPane QGroupBox::title {{
    subcontrol-origin: margin;
    left: 10px;
    padding: 0 4px;
}}
#AutomationTaskPane QScrollArea, #AutomationTaskPane QScrollArea > QWidget > QWidget {{
    background-color: {t["pane_bg"]};
}}
#PaneHeader {{
    background-color: {t["pane_hdr_bg"]};
    border-bottom: 1px solid {t["pane_border"]};
}}
#AutomationTaskPane QLabel#PaneTitleLabel {{
    color: {t["pane_fg"]};
    font-weight: 700;
}}
#AutomationTaskPane QLabel#PaneProBadge {{
    background-color: {t["accent_soft"]};
    color: {t["accent_text"]};
    border: 1px solid {t["accent_border"]};
    border-radius: 4px;
    padding: 1px 5px;
    font-size: 9px;
    font-weight: 700;
}}
#AutomationTaskPane QLabel#PaneMutedLabel {{
    color: {t["pane_muted"]};
    font-size: 11px;
}}
#PaneCloseBtn {{
    background: transparent;
    border: none;
    color: {t["pane_muted"]};
    font-size: 12px;
    font-weight: bold;
    padding: 4px 8px;
    border-radius: 6px;
}}
#PaneCloseBtn:hover {{
    background-color: {t["ribbon_hover"]};
    color: {t["win_fg"]};
}}
#AutomationTaskPane QLabel#PaneFormulaPreview {{
    background-color: {t["pill_bg"]};
    color: {t["pill_fg"]};
    border: 1px solid {t["pill_border"]};
    border-radius: 6px;
    padding: 4px 8px;
    font-weight: 700;
}}
#AutomationTaskPane QLabel#PaneExplainPill {{
    background-color: {t["pill_bg"]};
    color: {t["pill_fg"]};
    border: 1px solid {t["pill_border"]};
    border-radius: 6px;
    padding: 6px 8px;
    font-size: 11px;
}}
QPushButton[chipBtn="true"] {{
    background-color: {t["chip_bg"]};
    color: {t["chip_fg"]};
    border: 1px solid {t["chip_border"]};
    border-radius: 10px;
    padding: 3px 8px;
    font-size: 10px;
    font-weight: 600;
}}
QPushButton[chipBtn="true"]:hover {{
    border-color: {t["accent"]};
}}
QToolButton[pickerBtn="true"] {{
    background-color: {t["ctrl_bg"]};
    border: 1px solid {t["ctrl_border"]};
    border-radius: 5px;
    padding: 4px 6px;
}}
QToolButton[pickerBtn="true"]:checked {{
    background-color: {t["ribbon_checked_bg"]};
    border: 1px solid {t["accent"]};
}}
QFrame[suggestCard="true"] {{
    background-color: {t["suggest_bg"]};
    border: 1px solid {t["suggest_border"]};
    border-radius: 8px;
}}
#AutomationTaskPane QLabel[suggestTitle="true"] {{
    color: {t["suggest_title"]};
    font-weight: 700;
    border: none;
}}
#AutomationTaskPane QLabel[suggestCat="true"] {{
    background-color: {t["chip_bg"]};
    color: {t["chip_fg"]};
    font-size: 10px;
    padding: 2px 6px;
    border-radius: 8px;
    border: none;
}}
#AutomationTaskPane QLabel[suggestSub="true"] {{
    color: {t["pane_fg"]};
    font-size: 10px;
    border: none;
}}
QFrame[aiBubble="user"] {{
    background-color: {t["bubble_user_bg"]};
    border: none;
    border-radius: 10px;
}}
QFrame[aiBubble="assistant"] {{
    background-color: {t["bubble_ai_bg"]};
    border: 1px solid {t["bubble_ai_border"]};
    border-radius: 10px;
}}
#AutomationTaskPane QLabel[bubbleSender="user"] {{
    color: {t["bubble_user_fg"]};
    font-weight: 700;
    border: none;
}}
#AutomationTaskPane QLabel[bubbleSender="assistant"] {{
    color: {t["accent_text"]};
    font-weight: 700;
    border: none;
}}
#AutomationTaskPane QLabel[bubbleBody="true"] {{
    color: {t["pane_fg"]};
    font-size: 11px;
    border: none;
}}
#AutomationTaskPane QLabel[bubbleBody="user"] {{
    color: {t["bubble_user_fg"]};
    font-size: 11px;
    border: none;
}}
#SheetAddBtn {{
    border: 1px solid {t["ctrl_border"]};
    background-color: {t["pane_card"]};
    color: {t["accent_text"]};
    font-size: 13px;
    font-weight: bold;
    border-radius: 6px;
    min-width: 22px;
    max-height: 22px;
}}
#SheetAddBtn:hover {{
    border-color: {t["accent"]};
    background-color: {t["accent_soft"]};
}}
#AutomationTaskPane QLineEdit, #AutomationTaskPane QTextEdit,
#AutomationTaskPane QListWidget, #AutomationTaskPane QTreeWidget,
#AutomationTaskPane QComboBox {{
    background-color: {t["ctrl_bg"]};
    color: {t["pane_fg"]};
    border: 1px solid {t["ctrl_border"]};
    border-radius: 6px;
    padding: 3px 7px;
    selection-background-color: {t["popup_sel_bg"]};
    selection-color: {t["popup_sel_fg"]};
}}
#AutomationTaskPane QLineEdit:focus, #AutomationTaskPane QComboBox:focus {{
    border: 1px solid {t["accent"]};
}}
QPushButton[excelPrimary="true"] {{
    background-color: {t["accent"]};
    color: {primary_fg};
    border: 1px solid {t["accent_hover"]};
    border-radius: 6px;
    padding: 5px 12px;
    min-height: 22px;
    font-weight: 600;
}}
QPushButton[excelPrimary="true"]:hover {{
    background-color: {t["accent_hover"]};
    color: {hover_fg};
}}
QPushButton[excelSecondary="true"] {{
    background-color: {t["ctrl_bg"]};
    color: {t["win_fg"]};
    border: 1px solid {t["ctrl_border"]};
    border-radius: 6px;
    padding: 5px 12px;
    min-height: 22px;
    font-weight: 500;
}}
QPushButton[excelSecondary="true"]:hover {{
    border-color: {t["accent"]};
}}
QPushButton[excelPrimary="true"]:disabled, QPushButton[excelSecondary="true"]:disabled {{
    background-color: {t["ribbon_card"]};
    color: {t["pane_muted"]};
    border-color: {t["pane_border"]};
}}

/* Sheet Tab Bar */
#SheetTabBarWidget {{
    background-color: {t["sheetbar_bg"]};
    border-top: 1px solid {t["fbar_border"]};
}}
#SheetTabBarWidget QToolButton {{
    border: none;
    color: {t["sheettab_fg"]};
    background: transparent;
    padding: 2px 5px;
    font-weight: bold;
}}
#SheetTabBarWidget QToolButton:hover {{
    background-color: {t["ribbon_hover"]};
}}
QPushButton[sheetTab="true"] {{
    background-color: transparent;
    color: {t["sheettab_fg"]};
    border: none;
    border-radius: 5px;
    padding: 4px 12px;
    margin: 2px 2px;
    font-size: 11px;
    font-weight: 500;
}}
QPushButton[sheetTab="true"]:hover {{
    background-color: {t["ribbon_hover"]};
}}
QPushButton[sheetTab="true"][activeSheet="true"] {{
    background-color: {t["sheettab_active_bg"]};
    color: {t["sheettab_active_fg"]};
    font-weight: 700;
    border-bottom: 2px solid {t["accent"]};
}}

/* Bottom Status Bar */
#ExcelStatusBar {{
    background-color: {t["status_bg"]};
    color: {t["status_fg"]};
    border-top: 1px solid {t["fbar_border"]};
    font-size: 11px;
}}
#ExcelStatusBar QLabel {{
    color: {t["status_fg"]};
    background: transparent;
}}
#ExcelStatusBar QToolButton {{
    background: transparent;
    color: {t["status_fg"]};
    border: none;
    border-radius: 4px;
    padding: 2px 7px;
    font-size: 11px;
}}
#ExcelStatusBar QToolButton:hover {{
    background-color: {t["status_active_bg"]};
}}
#ExcelStatusBar QToolButton:checked {{
    background-color: {t["status_active_bg"]};
    font-weight: 700;
}}
"""
