"""
AutoXsheet Vector Brand Logo & 5-ThemePack SVG Icon Engine (PySide6 QSvgRenderer).
Supports 5 Icon ThemePacks: Fluent Duotone, Obsidian Dark, Multi-Color Office,
Minimal Monochrome, and Midnight Nord, plus AutoXsheet Analytics-X Brand Logo.
"""

from __future__ import annotations

from functools import lru_cache
from typing import Any, Dict, List, Optional, Tuple

from PySide6.QtCore import QByteArray, QPointF, QRectF, Qt
from PySide6.QtGui import (
    QColor, QIcon, QLinearGradient, QPainter, QPainterPath, QPen, QPixmap
)
from PySide6.QtSvg import QSvgRenderer
from PySide6.QtWidgets import QApplication


ICON_THEME_ORDER: Tuple[str, ...] = (
    "fluent",
    "obsidian",
    "multicolor",
    "monochrome",
    "nord",
)

ICON_THEMES: Dict[str, Dict[str, Any]] = {
    "fluent": {
        "id": "fluent",
        "name": "Excel 2024 Fluent",
        "short": "Fluent Duotone",
        "stroke": "#1E293B",
        "accent": "#107C41",
        "fill_opacity": 0.18,
        "multicolor": False,
        "colors": {
            "emerald": "#107C41", "blue": "#107C41", "amber": "#107C41",
            "purple": "#107C41", "red": "#DC2626",
        },
    },
    "obsidian": {
        "id": "obsidian",
        "name": "Obsidian Dark",
        "short": "Obsidian Dark",
        "stroke": "#E2E8F0",
        "accent": "#10B981",
        "fill_opacity": 0.22,
        "multicolor": False,
        "colors": {
            "emerald": "#10B981", "blue": "#38BDF8", "amber": "#10B981",
            "purple": "#34D399", "red": "#F87171",
        },
    },
    "multicolor": {
        "id": "multicolor",
        "name": "Multi-Color Office",
        "short": "Multi-Color",
        "stroke": "#1E293B",
        "accent": "#107C41",
        "fill_opacity": 0.22,
        "multicolor": True,
        "colors": {
            "emerald": "#107C41", "blue": "#2563EB", "amber": "#D97706",
            "purple": "#7C3AED", "red": "#DC2626",
        },
    },
    "monochrome": {
        "id": "monochrome",
        "name": "Minimal Monochrome",
        "short": "Monochrome",
        "stroke": "#18181B",
        "accent": "#18181B",
        "fill_opacity": 0.0,
        "multicolor": False,
        "colors": {
            "emerald": "#18181B", "blue": "#18181B", "amber": "#18181B",
            "purple": "#18181B", "red": "#18181B",
        },
    },
    "nord": {
        "id": "nord",
        "name": "Midnight Nord",
        "short": "Midnight Nord",
        "stroke": "#D8DEE9",
        "accent": "#88C0D0",
        "fill_opacity": 0.20,
        "multicolor": True,
        "colors": {
            "emerald": "#A3BE8C", "blue": "#88C0D0", "amber": "#EBCB8B",
            "purple": "#B48EAD", "red": "#BF616A",
        },
    },
}

THEME_TO_ICON_PACK: Dict[str, str] = {
    "emerald_modern": "fluent",
    "obsidian_pro": "obsidian",
    "slate_minimal": "monochrome",
    "midnight_nord": "nord",
    "warm_paper": "multicolor",
}

_ACTIVE_UI_THEME: str = "obsidian_pro"
_ACTIVE_ICON_OVERRIDE: str = "auto"


def resolve_icon_pack(icon_pack: Optional[str] = None, ui_theme: Optional[str] = None) -> str:
    pack = (icon_pack or _ACTIVE_ICON_OVERRIDE or "auto").strip().lower()
    if pack in ICON_THEMES:
        return pack
    ui = (ui_theme or _ACTIVE_UI_THEME or "obsidian_pro").strip().lower()
    return THEME_TO_ICON_PACK.get(ui, "obsidian")


def set_active_icon_theme(ui_theme: str, icon_pack: Optional[str] = None) -> str:
    global _ACTIVE_UI_THEME, _ACTIVE_ICON_OVERRIDE
    _ACTIVE_UI_THEME = (ui_theme or "obsidian_pro").strip().lower()
    if icon_pack is not None:
        _ACTIVE_ICON_OVERRIDE = (icon_pack or "auto").strip().lower()
    return resolve_icon_pack()


def list_icon_packs() -> List[Tuple[str, str, str]]:
    """Return (pack_id, display_name, accent_hex) for UI selectors."""
    return [
        (pid, ICON_THEMES[pid]["name"], ICON_THEMES[pid]["accent"])
        for pid in ICON_THEME_ORDER
    ]


def _rgba(hex_col: str, alpha: float) -> str:
    if alpha <= 0.0:
        return "none"
    c = QColor(hex_col)
    return f"rgba({c.red()},{c.green()},{c.blue()},{alpha:.2f})"


def _lighten_for_dark(hex_col: str) -> str:
    c = QColor(hex_col)
    if (0.299 * c.red() + 0.587 * c.green() + 0.114 * c.blue()) >= 145:
        return c.name()
    return c.lighter(155).name()


# ----------------------------------------------------------------------------
# BRAND LOGO: 3D Fluent Faceted Emerald 'X' with Crystal Grid Wings
# ----------------------------------------------------------------------------
def _draw_brand_logo(p: QPainter) -> None:
    """Draw the 3D Fluent faceted emerald 'X' brand emblem on a 24x24 transparent canvas."""
    p.save()
    p.setPen(Qt.PenStyle.NoPen)

    # Back X Layer: two deep intersecting emerald ribbons
    back_r = QPainterPath()
    back_r.moveTo(15.2, 2.2)
    back_r.lineTo(19.6, 2.2)
    back_r.lineTo(8.8, 21.8)
    back_r.lineTo(4.4, 21.8)
    back_r.closeSubpath()
    gb_r = QLinearGradient(18.0, 2.2, 5.0, 21.8)
    gb_r.setColorAt(0.0, QColor("#169B56"))
    gb_r.setColorAt(1.0, QColor("#0A5C32"))
    p.fillPath(back_r, gb_r)

    back_l = QPainterPath()
    back_l.moveTo(4.4, 2.2)
    back_l.lineTo(8.8, 2.2)
    back_l.lineTo(19.6, 21.8)
    back_l.lineTo(15.2, 21.8)
    back_l.closeSubpath()
    gb_l = QLinearGradient(5.0, 2.2, 18.0, 21.8)
    gb_l.setColorAt(0.0, QColor("#21B36B"))
    gb_l.setColorAt(0.5, QColor("#0E6E3D"))
    gb_l.setColorAt(1.0, QColor("#064E29"))
    p.fillPath(back_l, gb_l)

    # Front Left Chevron Wing '>' with subtle cell-grid etching
    wing_l = QPainterPath()
    wing_l.moveTo(2.0, 5.2)
    wing_l.lineTo(6.3, 5.2)
    wing_l.lineTo(11.6, 12.0)
    wing_l.lineTo(6.3, 18.8)
    wing_l.lineTo(2.0, 18.8)
    wing_l.lineTo(7.4, 12.0)
    wing_l.closeSubpath()
    gl = QLinearGradient(2.0, 5.2, 11.6, 18.8)
    gl.setColorAt(0.0, QColor("#0F7A43"))
    gl.setColorAt(0.55, QColor("#189F59"))
    gl.setColorAt(1.0, QColor("#084F2A"))
    p.fillPath(wing_l, gl)

    p.save()
    p.setClipPath(wing_l)
    p.setPen(QPen(QColor(167, 243, 208, 95), 0.55))
    for dy in (8.2, 12.0, 15.8):
        p.drawLine(QPointF(1.5, dy), QPointF(12.0, dy))
    p.drawLine(QPointF(4.4, 5.0), QPointF(9.6, 12.0))
    p.drawLine(QPointF(9.6, 12.0), QPointF(4.4, 19.0))
    p.restore()

    # Front Right Chevron Wing '<' (brighter luminous emerald/mint)
    wing_r = QPainterPath()
    wing_r.moveTo(22.0, 5.2)
    wing_r.lineTo(17.7, 5.2)
    wing_r.lineTo(12.4, 12.0)
    wing_r.lineTo(17.7, 18.8)
    wing_r.lineTo(22.0, 18.8)
    wing_r.lineTo(16.6, 12.0)
    wing_r.closeSubpath()
    gr = QLinearGradient(12.4, 5.2, 22.0, 18.8)
    gr.setColorAt(0.0, QColor("#6EE7B7"))
    gr.setColorAt(0.5, QColor("#22C55E"))
    gr.setColorAt(1.0, QColor("#107C41"))
    p.fillPath(wing_r, gr)

    p.save()
    p.setClipPath(wing_r)
    p.setPen(QPen(QColor(236, 253, 245, 125), 0.55))
    for dy in (8.2, 12.0, 15.8):
        p.drawLine(QPointF(12.0, dy), QPointF(22.5, dy))
    p.drawLine(QPointF(19.6, 5.0), QPointF(14.4, 12.0))
    p.drawLine(QPointF(14.4, 12.0), QPointF(19.6, 19.0))
    p.restore()

    # Crisp glass edge highlights on front wings
    p.setPen(QPen(QColor(167, 243, 208, 165), 0.55))
    p.drawPath(wing_l)
    p.drawPath(wing_r)
    p.restore()


def make_app_window_icon() -> QIcon:
    """Multi-resolution QIcon (16..256px) for Windows Taskbar, Alt+Tab & Titlebar."""
    icon = QIcon()
    for sz in (16, 24, 32, 48, 64, 128, 256):
        pm = QPixmap(sz, sz)
        pm.fill(Qt.GlobalColor.transparent)
        p = QPainter(pm)
        p.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        p.scale(sz / 24.0, sz / 24.0)
        _draw_brand_logo(p)
        p.end()
        icon.addPixmap(pm)
    return icon


# ----------------------------------------------------------------------------
# 53+ HANDCRAFTED SVG ICONS (from AutoXsheet Icon ThemePack Studio + Excel Ops)
# Tokens: {s} = stroke color, {a} = role accent color, {f} = accent tint fill
# ----------------------------------------------------------------------------
_SVG_ICONS: Dict[str, Tuple[str, str]] = {
    # File & Quick Access
    "new_doc": ("emerald", '<path d="M14 2H6a2 2 0 00-2 2v16a2 2 0 002 2h12a2 2 0 002-2V8z" fill="{f}" stroke="{s}"/><path d="M14 2v6h6" stroke="{s}"/><path d="M12 11v6M9 14h6" stroke="{a}"/>'),
    "open": ("amber", '<path d="M3 6a2 2 0 012-2h4.5l2 2H19a2 2 0 012 2v10a2 2 0 01-2 2H5a2 2 0 01-2-2V6z" fill="{f}" stroke="{s}"/><path d="M3 10h18" stroke="{a}"/>'),
    "save": ("emerald", '<path d="M19 21H5a2 2 0 01-2-2V5a2 2 0 012-2h11l5 5v11a2 2 0 01-2 2z" fill="{f}" stroke="{s}"/><path d="M17 21v-7H7v7" stroke="{a}"/><path d="M7 3v5h8" stroke="{s}"/>'),
    "undo": ("blue", '<path d="M9 14L4 9l5-5" stroke="{a}"/><path d="M4 9h10.5a5.5 5.5 0 010 11H11" stroke="{s}"/>'),
    "redo": ("blue", '<path d="M15 14l5-5-5-5" stroke="{a}"/><path d="M20 9H9.5a5.5 5.5 0 000 11H13" stroke="{s}"/>'),
    "export": ("emerald", '<path d="M21 15v4a2 2 0 01-2 2H5a2 2 0 01-2-2v-4" stroke="{s}"/><path d="M7 10l5-5 5 5" stroke="{a}"/><path d="M12 5v10" stroke="{a}"/>'),
    "print_pdf": ("blue", '<path d="M6 9V3h12v6" stroke="{s}"/><rect x="3" y="9" width="18" height="8" rx="2" fill="{f}" stroke="{s}"/><path d="M6 14h12v7H6z" fill="{f}" stroke="{a}"/>'),
    "autosave": ("emerald", '<rect x="2" y="7" width="20" height="10" rx="5" fill="{f}" stroke="{a}"/><circle cx="17" cy="12" r="3" fill="{a}" stroke="{a}"/>'),

    # Home & Formatting
    "cut": ("blue", '<circle cx="6" cy="6" r="3" fill="{f}" stroke="{a}"/><circle cx="6" cy="18" r="3" fill="{f}" stroke="{a}"/><path d="M20 4L8.12 15.88M14.47 14.48L20 20M8.12 8.12L12 12" stroke="{s}"/>'),
    "copy": ("blue", '<rect x="9" y="9" width="12" height="12" rx="2" fill="{f}" stroke="{a}"/><path d="M5 15H4a2 2 0 01-2-2V4a2 2 0 012-2h9a2 2 0 012 2v1" stroke="{s}"/>'),
    "paste": ("amber", '<path d="M16 4h2a2 2 0 012 2v14a2 2 0 01-2 2H6a2 2 0 01-2-2V6a2 2 0 012-2h2" fill="{f}" stroke="{s}"/><rect x="8" y="2" width="8" height="4" rx="1" stroke="{a}"/>'),
    "painter": ("amber", '<rect x="4" y="3" width="14" height="6" rx="1.5" fill="{f}" stroke="{a}"/><path d="M18 6h2a1 1 0 011 1v3a2 2 0 01-2 2h-7v3" stroke="{s}"/><rect x="10" y="15" width="4" height="6" rx="1" stroke="{s}"/>'),
    "fill_color": ("amber", '<path d="M19 11l-8-8-8.5 8.5a2.12 2.12 0 000 3l5 5a2.12 2.12 0 003 0L19 11z" fill="{f}" stroke="{s}"/><path d="M5 12h13" stroke="{s}"/><path d="M19 17c0 1.66-1.34 3-3 3s-3-1.34-3-3 3-4 3-4 3 2.34 3 4z" fill="{a}" stroke="{a}"/>'),
    "font_color": ("red", '<path d="M6 16L12 4l6 12M8.5 11.5h7" stroke="{s}"/><rect x="4" y="19" width="16" height="2.5" rx="1" fill="{a}" stroke="{a}"/>'),
    "borders": ("emerald", '<rect x="3" y="3" width="18" height="18" rx="2" fill="{f}" stroke="{s}"/><path d="M3 12h18M12 3v18" stroke="{a}"/>'),
    "align_left": ("blue", '<path d="M3 6h18M3 12h12M3 18h16" stroke="{s}"/>'),
    "align_center": ("blue", '<path d="M3 6h18M6 12h12M4 18h16" stroke="{s}"/>'),
    "align_right": ("blue", '<path d="M3 6h18M9 12h12M5 18h16" stroke="{s}"/>'),
    "align_top": ("blue", '<path d="M3 5h18M6 9h12M4 13h16" stroke="{s}"/>'),
    "align_middle": ("blue", '<path d="M3 8h18M6 12h12M4 16h16" stroke="{s}"/>'),
    "align_bottom": ("blue", '<path d="M3 11h18M6 15h12M4 19h16" stroke="{s}"/>'),
    "indent_inc": ("blue", '<path d="M11 6h10M11 12h10M11 18h10" stroke="{s}"/><path d="M4 9l3 3-3 3" stroke="{a}"/>'),
    "indent_dec": ("blue", '<path d="M11 6h10M11 12h10M11 18h10" stroke="{s}"/><path d="M7 9l-3 3 3 3" stroke="{a}"/>'),
    "wrap_text": ("blue", '<path d="M3 6h18M3 12h15a3 3 0 010 6h-5M3 18h5" stroke="{s}"/><path d="M15 16l-2 2 2 2" stroke="{a}"/>'),
    "merge_cells": ("emerald", '<rect x="3" y="4" width="18" height="16" rx="2" fill="{f}" stroke="{s}"/><path d="M7 12h10M10 9l-3 3 3 3M14 9l3 3-3 3" stroke="{a}"/>'),
    "money": ("amber", '<circle cx="12" cy="12" r="9" fill="{f}" stroke="{s}"/><path d="M12 7v10M14.5 9.5a2.5 2.5 0 00-5 0c0 2.5 5 2 5 4.5a2.5 2.5 0 01-5 0" stroke="{a}"/>'),
    "dec_increase": ("blue", '<circle cx="8" cy="12" r="2" stroke="{s}"/><circle cx="15" cy="12" r="2" stroke="{s}"/><path d="M6 18h12M15 16l3 2-3 2" stroke="{a}"/>'),
    "dec_decrease": ("blue", '<circle cx="8" cy="12" r="2" stroke="{s}"/><circle cx="15" cy="12" r="2" stroke="{s}"/><path d="M6 18h12M9 16l-3 2 3 2" stroke="{a}"/>'),
    "cond_fmt": ("red", '<rect x="3" y="4" width="18" height="16" rx="2" fill="{f}" stroke="{s}"/><path d="M6 9h7M6 14h11" stroke="{a}"/><path d="M3 12h18" stroke="{s}"/>'),
    "table_ins": ("emerald", '<rect x="3" y="4" width="18" height="16" rx="2" fill="{f}" stroke="{s}"/><path d="M3 9h18M3 14h18M9 9v11M15 9v11" stroke="{a}"/>'),
    "cell_styles": ("purple", '<rect x="4" y="4" width="10" height="10" rx="2" fill="{f}" stroke="{a}"/><rect x="10" y="10" width="10" height="10" rx="2" fill="{f}" stroke="{s}"/>'),
    "ins_cells": ("emerald", '<rect x="3" y="5" width="18" height="14" rx="2" fill="{f}" stroke="{s}"/><path d="M12 9v6M9 12h6" stroke="{a}"/>'),
    "del_cells": ("red", '<rect x="3" y="5" width="18" height="14" rx="2" fill="{f}" stroke="{s}"/><path d="M9 12h6" stroke="{a}"/>'),
    "fmt_cells": ("blue", '<rect x="3" y="4" width="18" height="16" rx="2" fill="{f}" stroke="{s}"/><path d="M3 10h18M9 4v16" stroke="{a}"/>'),
    "fill_down": ("blue", '<rect x="4" y="3" width="16" height="18" rx="2" fill="{f}" stroke="{s}"/><path d="M12 7v10M8.5 13.5L12 17l3.5-3.5" stroke="{a}"/>'),
    "clear_all": ("purple", '<path d="M16 4l4 4-9 9H7v-4l9-9z" fill="{f}" stroke="{a}"/><path d="M4 20h16" stroke="{s}"/>'),
    "sort_az": ("blue", '<path d="M15 4v16m0 0l-3-3m3 3l3-3" stroke="{a}"/><path d="M4 10l2.5-6L9 10M5 8.5h3M4 15h5l-5 5h5" stroke="{s}"/>'),
    "sort_za": ("blue", '<path d="M15 4v16m0 0l-3-3m3 3l3-3" stroke="{a}"/><path d="M4 4h5l-5 5h5M4 20l2.5-6L9 20M5 18.5h3" stroke="{s}"/>'),
    "filter": ("blue", '<path d="M3 4h18l-7 8v6l-4 2v-8L3 4z" fill="{f}" stroke="{a}"/>'),
    "text_cols": ("emerald", '<rect x="3" y="4" width="7" height="16" rx="1.5" fill="{f}" stroke="{s}"/><rect x="14" y="4" width="7" height="16" rx="1.5" fill="{f}" stroke="{a}"/><path d="M10 12h4" stroke="{a}"/>'),

    # Formulas & Function Library
    "fx": ("emerald", '<path d="M11 4c-2 0-3 1.5-3 4v12M5 10h6" stroke="{a}"/><path d="M14 11l6 8M20 11l-6 8" stroke="{s}"/>'),
    "autosum": ("blue", '<path d="M18 5H6l6 7-6 7h12" stroke="{a}"/>'),
    "logic": ("purple", '<rect x="9" y="3" width="6" height="5" rx="1" fill="{f}" stroke="{a}"/><rect x="3" y="16" width="6" height="5" rx="1" stroke="{s}"/><rect x="15" y="16" width="6" height="5" rx="1" stroke="{s}"/><path d="M12 8v4M6 16v-4h12v4" stroke="{s}"/>'),
    "textfn": ("blue", '<rect x="3" y="4" width="18" height="16" rx="2" fill="{f}" stroke="{s}"/><path d="M8 9h8M12 9v7" stroke="{a}"/>'),
    "calendar": ("blue", '<rect x="3" y="5" width="18" height="16" rx="2" fill="{f}" stroke="{s}"/><path d="M16 3v4M8 3v4M3 10h18" stroke="{a}"/><path d="M8 14h2M14 14h2" stroke="{s}"/>'),
    "lookup": ("purple", '<rect x="3" y="4" width="12" height="14" rx="2" fill="{f}" stroke="{s}"/><path d="M3 9h12M8 4v14" stroke="{s}"/><circle cx="16.5" cy="15.5" r="3.5" fill="{f}" stroke="{a}"/><path d="M19 18l2.5 2.5" stroke="{a}"/>'),
    "mathfn": ("emerald", '<rect x="3" y="3" width="18" height="18" rx="2" fill="{f}" stroke="{s}"/><path d="M6 13l2 3 3-7h7" stroke="{a}"/><path d="M14 13l3 3M17 13l-3 3" stroke="{s}"/>'),
    "name_mgr": ("amber", '<path d="M20.59 13.41l-7.17 7.17a2 2 0 01-2.83 0L2 12V2h10l8.59 8.59a2 2 0 010 2.82z" fill="{f}" stroke="{s}"/><circle cx="7" cy="7" r="1.5" fill="{a}" stroke="{a}"/>'),

    # Formula Auditing
    "trace_prec": ("blue", '<circle cx="6" cy="7" r="2.5" fill="{f}" stroke="{a}"/><circle cx="6" cy="17" r="2.5" fill="{f}" stroke="{a}"/><rect x="15" y="9.5" width="6" height="5" rx="1" stroke="{s}"/><path d="M8.5 8l6.5 3.5M8.5 16l6.5-3.5" stroke="{a}"/>'),
    "trace_dep": ("blue", '<rect x="3" y="9.5" width="6" height="5" rx="1" stroke="{s}"/><circle cx="18" cy="7" r="2.5" fill="{f}" stroke="{a}"/><circle cx="18" cy="17" r="2.5" fill="{f}" stroke="{a}"/><path d="M9 11.5L15.5 8M9 12.5L15.5 16" stroke="{a}"/>'),
    "remove_arrows": ("red", '<path d="M4 17l7-7M11 10H6m5 0v5" stroke="{s}"/><path d="M15 14l5 5M20 14l-5 5" stroke="{a}"/>'),
    "show_formulas": ("emerald", '<rect x="3" y="4" width="18" height="16" rx="2" fill="{f}" stroke="{s}"/><path d="M7 10h3m-3 4h5M14 9l3 6M17 9l-3 6" stroke="{a}"/>'),
    "shield": ("emerald", '<path d="M12 3l8 4v5c0 5-3.5 8.5-8 10-4.5-1.5-8-5-8-10V7l8-4z" fill="{f}" stroke="{s}"/><path d="M9 12l2 2 4-4" stroke="{a}"/>'),
    "watch": ("blue", '<path d="M2 12s3.5-6 10-6 10 6 10 6-3.5 6-10 6-10-6-10-6z" fill="{f}" stroke="{s}"/><circle cx="12" cy="12" r="3" stroke="{a}"/>'),
    "calc_now": ("amber", '<rect x="4" y="2" width="16" height="20" rx="2" fill="{f}" stroke="{s}"/><rect x="8" y="6" width="8" height="4" rx="1" stroke="{a}"/><path d="M8 14h.01M12 14h.01M16 14h.01M8 18h.01M12 18h.01M16 18h.01" stroke="{s}"/>'),
    "calc_opt": ("blue", '<circle cx="12" cy="12" r="3" fill="{f}" stroke="{a}"/><path d="M12 2v3M12 19v3M4.93 4.93l2.12 2.12M16.95 16.95l2.12 2.12M2 12h3M19 12h3M4.93 19.07l2.12-2.12M16.95 7.05l2.12-2.12" stroke="{s}"/>'),

    # AutoXsheet AI, Charts & System
    "ai": ("purple", '<path d="M12 3l2.2 5.8L20 11l-5.8 2.2L12 19l-2.2-5.8L4 11l5.8-2.2L12 3z" fill="{f}" stroke="{a}"/><path d="M19 4v3M17.5 5.5h3" stroke="{s}"/>'),
    "magic": ("emerald", '<path d="M13 2L4 14h7l-1 8 9-12h-7l1-8z" fill="{f}" stroke="{a}"/>'),
    "audit": ("blue", '<rect x="3" y="4" width="14" height="14" rx="2" fill="{f}" stroke="{s}"/><path d="M3 9h14M9 4v14" stroke="{s}"/><circle cx="17" cy="17" r="3.5" fill="{f}" stroke="{a}"/><path d="M19.5 19.5L22 22" stroke="{a}"/>'),
    "eraser": ("emerald", '<path d="M19 4l-7 7M12 11l-6 2 5 5 2-6" fill="{f}" stroke="{a}"/><path d="M5 19l2-2M9 20l1-1" stroke="{s}"/>'),
    "theme": ("purple", '<path d="M21 12.79A9 9 0 1111.21 3 7 7 0 0021 12.79z" fill="{f}" stroke="{a}"/>'),
    "fullscreen": ("blue", '<path d="M8 3H5a2 2 0 00-2 2v3M16 3h3a2 2 0 012 2v3M8 21H5a2 2 0 01-2-2v-3M16 21h3a2 2 0 002-2v-3" stroke="{s}"/>'),
    "settings": ("amber", '<circle cx="8" cy="15" r="4" fill="{f}" stroke="{a}"/><path d="M11 12l8-8M16 7l2 2M19 4l2 2" stroke="{s}"/>'),
    "bar_chart": ("emerald", '<rect x="4" y="13" width="3.5" height="7" rx="1" fill="{f}" stroke="{s}"/><rect x="10.2" y="8" width="3.5" height="12" rx="1" fill="{f}" stroke="{a}"/><rect x="16.5" y="4" width="3.5" height="16" rx="1" fill="{f}" stroke="{s}"/>'),
    "line_chart": ("blue", '<path d="M4 18V6M4 18h16" stroke="{s}"/><path d="M6 15l4-5 4 3 5-6" stroke="{a}"/>'),
    "pie_chart": ("amber", '<path d="M21 12A9 9 0 1112 3v9h9z" fill="{f}" stroke="{s}"/><path d="M12 3a9 9 0 019 9h-9V3z" fill="{a}" stroke="{a}"/>'),
    "sparkline": ("purple", '<path d="M3 16l4-6 4 3 5-7 5 4" stroke="{a}"/><path d="M3 19h18" stroke="{s}"/>'),
    "target": ("emerald", '<circle cx="12" cy="12" r="8" fill="{f}" stroke="{s}"/><circle cx="12" cy="12" r="4" stroke="{a}"/><circle cx="12" cy="12" r="1.2" fill="{a}" stroke="{a}"/>'),
    "zoom": ("blue", '<circle cx="11" cy="11" r="6.5" fill="{f}" stroke="{s}"/><path d="M20 20l-4-4M11 8v6M8 11h6" stroke="{a}"/>'),
    "home_icon": ("blue", '<path d="M3 10.5L12 3l9 7.5V20a1 1 0 01-1 1h-5v-6H9v6H4a1 1 0 01-1-1v-9.5z" fill="{f}" stroke="{s}"/>'),
    "info_icon": ("blue", '<circle cx="12" cy="12" r="9" fill="{f}" stroke="{s}"/><path d="M12 16v-4M12 8h.01" stroke="{a}"/>'),
    "highlighter": ("amber", '<path d="M16.5 3.5l4 4L9 19l-5 1 1-5 11.5-11.5z" fill="{f}" stroke="{a}"/><path d="M14 6l4 4" stroke="{s}"/>'),
    "pen_black": ("blue", '<path d="M17 3l4 4L8 20H4v-4L17 3z" fill="{f}" stroke="{s}"/><path d="M14 6l4 4" stroke="{s}"/>'),
    "pen_red": ("red", '<path d="M17 3l4 4L8 20H4v-4L17 3z" fill="{f}" stroke="#DC2626"/><path d="M14 6l4 4" stroke="{s}"/>'),
    "pen_pencil": ("amber", '<path d="M16.5 3.5l4 4L7.5 20.5 3 21l.5-4.5L16.5 3.5z" fill="{f}" stroke="{s}"/><path d="M14 6l4 4" stroke="{a}"/>'),
    "pen_blue": ("blue", '<path d="M17 3l4 4L8 20H4v-4L17 3z" fill="{f}" stroke="#2563EB"/><path d="M14 6l4 4" stroke="#2563EB"/>'),
    "pen_green": ("emerald", '<path d="M17 3l4 4L8 20H4v-4L17 3z" fill="{f}" stroke="#107C41"/><path d="M14 6l4 4" stroke="#107C41"/>'),
    "comment": ("amber", '<path d="M21 14a2 2 0 01-2 2H7l-4 4V5a2 2 0 012-2h14a2 2 0 012 2v9z" fill="{f}" stroke="{a}"/><path d="M8 8h8M8 12h5" stroke="{s}"/>'),
    "lock": ("amber", '<rect x="5" y="11" width="14" height="10" rx="2" fill="{f}" stroke="{s}"/><path d="M8 11V7a4 4 0 018 0v4" stroke="{a}"/>'),
    "freeze": ("blue", '<rect x="3" y="4" width="18" height="16" rx="2" fill="{f}" stroke="{s}"/><path d="M3 9h18" stroke="{a}"/><path d="M9 4v16" stroke="{a}"/>'),
    "help_book": ("blue", '<path d="M4 19.5A2.5 2.5 0 016.5 17H20M6.5 2H20v20H6.5A2.5 2.5 0 014 19.5v-15A2.5 2.5 0 016.5 2z" fill="{f}" stroke="{s}"/><path d="M9 7h7M9 11h5" stroke="{a}"/>'),
    "addins": ("purple", '<rect x="3" y="3" width="8" height="8" rx="1.5" fill="{f}" stroke="{s}"/><rect x="13" y="3" width="8" height="8" rx="1.5" fill="{f}" stroke="{a}"/><rect x="3" y="13" width="8" height="8" rx="1.5" fill="{f}" stroke="{s}"/><path d="M17 13v8M13 17h8" stroke="{a}"/>'),
    "cancel_x": ("red", '<path d="M6 6l12 12M18 6L6 18" stroke="{a}"/>'),
    "check_mark": ("emerald", '<path d="M4 12.5l5 5 11-11" stroke="{a}"/>'),
    "stats": ("purple", '<rect x="3" y="13" width="3.5" height="7" rx="1" fill="{f}" stroke="{a}"/><rect x="8.8" y="9" width="3.5" height="11" rx="1" fill="{f}" stroke="{s}"/><rect x="14.5" y="5" width="3.5" height="15" rx="1" fill="{f}" stroke="{a}"/><path d="M4 9l6-4 5 2 6-4" stroke="{a}"/>'),
}
_SVG_ICONS["chart"] = _SVG_ICONS["bar_chart"]


@lru_cache(maxsize=640)
def _render_svg_bytes(svg_bytes: bytes, size: int, app_id: int) -> QPixmap:
    _ = app_id
    dpr = 2
    pm = QPixmap(size * dpr, size * dpr)
    pm.fill(Qt.GlobalColor.transparent)
    renderer = QSvgRenderer(QByteArray(svg_bytes))
    p = QPainter(pm)
    renderer.render(p, QRectF(0.0, 0.0, float(size * dpr), float(size * dpr)))
    p.end()
    pm.setDevicePixelRatio(float(dpr))
    return pm


def make_excel_icon(
    kind: str,
    size: int = 24,
    on_dark: bool = False,
    theme_name: Optional[str] = None,
    icon_pack: Optional[str] = None,
) -> QIcon:
    """Render a crisp 2x HiDPI vector QIcon using the active Icon ThemePack."""
    if kind == "excel_logo":
        dpr = 2
        pm = QPixmap(size * dpr, size * dpr)
        pm.setDevicePixelRatio(float(dpr))
        pm.fill(Qt.GlobalColor.transparent)
        p = QPainter(pm)
        p.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        p.scale(size / 24.0, size / 24.0)
        _draw_brand_logo(p)
        p.end()
        return QIcon(pm)

    pack_key = resolve_icon_pack(icon_pack=icon_pack, ui_theme=theme_name)
    pack = ICON_THEMES[pack_key]
    role, body = _SVG_ICONS.get(kind, _SVG_ICONS["info_icon"])

    stroke_col = "#E2E8F0" if on_dark else pack["stroke"]
    raw_acc = pack["colors"].get(role, pack["accent"]) if pack["multicolor"] else pack["accent"]
    if role == "red" and pack_key != "monochrome":
        raw_acc = pack["colors"]["red"]
    accent_col = _lighten_for_dark(raw_acc) if on_dark else raw_acc
    fill_alpha = max(0.18, float(pack["fill_opacity"])) if (on_dark and pack_key != "monochrome") else float(pack["fill_opacity"])
    if on_dark and pack_key == "monochrome":
        stroke_col = "#F4F4F5"
        accent_col = "#FFFFFF"
        fill_alpha = 0.14
    fill_col = _rgba(accent_col, fill_alpha)

    inner = body.replace("{s}", stroke_col).replace("{a}", accent_col).replace("{f}", fill_col)
    svg = (
        f'<svg xmlns="http://www.w3.org/2000/svg" width="{size}" height="{size}" '
        f'viewBox="0 0 24 24" fill="none" stroke-width="1.75" '
        f'stroke-linecap="round" stroke-linejoin="round">{inner}</svg>'
    )
    return QIcon(_render_svg_bytes(svg.encode("utf-8"), size, id(QApplication.instance())))
