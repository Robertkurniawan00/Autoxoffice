"""
AutoXslide Vector Brand Logo & 5-ThemePack SVG Icon Engine (PySide6 QSvgRenderer).
Supports 5 Icon ThemePacks: fluent, obsidian, multicolor, monochrome, nord.
"""

from __future__ import annotations
from functools import lru_cache
from typing import Any, Dict, Tuple

from PySide6.QtCore import QByteArray, Qt
from PySide6.QtGui import QColor, QIcon, QLinearGradient, QPainter, QPainterPath, QPixmap
from PySide6.QtSvg import QSvgRenderer


ICON_THEME_ORDER: Tuple[str, ...] = ("fluent", "obsidian", "multicolor", "monochrome", "nord")

ICON_THEMES: Dict[str, Dict[str, Any]] = {
    "fluent": {
        "id": "fluent",
        "name": "PowerPoint 2024 Fluent",
        "stroke": "#1E293B",
        "accent": "#D24726",
        "fill_opacity": 0.18,
        "colors": {"coral": "#D24726", "blue": "#2563EB", "emerald": "#10B981", "amber": "#D97706", "purple": "#7C3AED"},
    },
    "obsidian": {
        "id": "obsidian",
        "name": "Obsidian Dark",
        "stroke": "#FFFFFF",
        "accent": "#FB923C",
        "fill_opacity": 0.24,
        "colors": {"coral": "#FB923C", "blue": "#38BDF8", "emerald": "#34D399", "amber": "#FBBF24", "purple": "#A78BFA"},
    },
    "multicolor": {
        "id": "multicolor",
        "name": "Multi-Color Office",
        "stroke": "#1E293B",
        "accent": "#D24726",
        "fill_opacity": 0.24,
        "colors": {"coral": "#D24726", "blue": "#2563EB", "emerald": "#059669", "amber": "#D97706", "purple": "#7C3AED"},
    },
    "monochrome": {
        "id": "monochrome",
        "name": "Minimal Monochrome",
        "stroke": "#18181B",
        "accent": "#18181B",
        "fill_opacity": 0.0,
        "colors": {"coral": "#18181B", "blue": "#18181B", "emerald": "#18181B", "amber": "#18181B", "purple": "#18181B"},
    },
    "nord": {
        "id": "nord",
        "name": "Arctic Nord",
        "stroke": "#F8FAFC",
        "accent": "#38BDF8",
        "fill_opacity": 0.22,
        "colors": {"coral": "#38BDF8", "blue": "#88C0D0", "emerald": "#A3BE8C", "amber": "#EBCB8B", "purple": "#B48EAD"},
    },
}

_ACTIVE_ICON_PACK = "fluent"


def resolve_icon_pack(icon_pack: str, app_theme: str) -> str:
    if icon_pack in ICON_THEMES:
        return icon_pack
    if app_theme in ("obsidian_pro",):
        return "obsidian"
    if app_theme == "midnight_nord":
        return "nord"
    if app_theme == "slate_minimal":
        return "monochrome"
    return "fluent"


def set_active_icon_pack(pack_id: str) -> None:
    global _ACTIVE_ICON_PACK
    if pack_id in ICON_THEMES:
        _ACTIVE_ICON_PACK = pack_id


def _draw_brand_logo(p: QPainter) -> None:
    """Draw the 3D Fluent folded-ribbon 'P' brand emblem on a 24x24 transparent canvas."""
    p.save()
    p.setPen(Qt.PenStyle.NoPen)

    # 1. Vertical Spine Pillar (deep crimson-terracotta -> vibrant coral)
    stem = QPainterPath()
    stem.moveTo(4.0, 4.4)
    stem.quadTo(4.0, 2.2, 6.2, 2.2)
    stem.lineTo(9.2, 2.2)
    stem.lineTo(9.2, 21.8)
    stem.lineTo(5.0, 21.8)
    stem.quadTo(4.0, 21.8, 4.0, 20.6)
    stem.closeSubpath()
    gs = QLinearGradient(4.0, 2.2, 9.2, 21.8)
    gs.setColorAt(0.0, QColor("#E04F26"))
    gs.setColorAt(0.55, QColor("#C2410C"))
    gs.setColorAt(1.0, QColor("#9A3412"))
    p.fillPath(stem, gs)

    # 2. Inner folded upper bridge & crescent bowl shadow
    bridge = QPainterPath()
    bridge.moveTo(4.0, 6.2)
    bridge.quadTo(6.2, 2.2, 12.6, 2.2)
    bridge.cubicTo(17.4, 2.2, 19.4, 5.0, 19.4, 9.2)
    bridge.lineTo(15.2, 9.2)
    bridge.cubicTo(15.2, 6.8, 13.8, 6.0, 11.4, 6.0)
    bridge.lineTo(7.4, 6.0)
    bridge.quadTo(5.0, 6.0, 4.0, 7.6)
    bridge.closeSubpath()
    gb = QLinearGradient(6.0, 2.2, 18.8, 9.6)
    gb.setColorAt(0.0, QColor("#C2410C"))
    gb.setColorAt(0.5, QColor("#EF5350"))
    gb.setColorAt(1.0, QColor("#F59E0B"))
    p.fillPath(bridge, gb)

    # Inner deep crimson bowl depth under upper arch
    inner_sh = QPainterPath()
    inner_sh.moveTo(12.6, 6.0)
    inner_sh.cubicTo(14.8, 6.0, 15.6, 7.4, 15.6, 9.4)
    inner_sh.cubicTo(15.6, 11.0, 14.4, 12.0, 12.6, 12.0)
    inner_sh.lineTo(14.4, 12.0)
    inner_sh.cubicTo(17.0, 12.0, 18.0, 9.6, 17.2, 6.6)
    inner_sh.cubicTo(16.4, 4.6, 14.6, 4.6, 12.6, 6.0)
    p.fillPath(inner_sh, QColor("#B91C1C"))

    # 3. Foreground S-Curved Sweeping Bowl Ribbon (coral -> warm amber gold)
    bowl = QPainterPath()
    bowl.moveTo(4.0, 20.6)
    bowl.cubicTo(4.2, 13.8, 6.8, 10.6, 11.8, 10.6)
    bowl.cubicTo(14.8, 10.6, 16.0, 9.4, 15.6, 6.8)
    bowl.cubicTo(15.2, 4.2, 13.4, 2.2, 11.2, 2.2)
    bowl.lineTo(13.8, 2.2)
    bowl.cubicTo(18.4, 2.2, 20.6, 5.2, 20.6, 9.6)
    bowl.cubicTo(20.6, 13.8, 17.6, 16.2, 12.2, 16.2)
    bowl.cubicTo(8.0, 16.2, 5.8, 18.2, 4.4, 21.4)
    bowl.closeSubpath()
    gw = QLinearGradient(4.2, 19.5, 20.4, 3.0)
    gw.setColorAt(0.0, QColor("#EA580C"))
    gw.setColorAt(0.55, QColor("#F97316"))
    gw.setColorAt(1.0, QColor("#FBBF24"))
    p.fillPath(bowl, gw)
    p.restore()


def make_app_window_icon() -> QIcon:
    ico = QIcon()
    for sz in (16, 24, 32, 48, 64, 128, 256):
        pm = QPixmap(sz, sz)
        pm.fill(Qt.GlobalColor.transparent)
        p = QPainter(pm)
        p.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        p.scale(sz / 24.0, sz / 24.0)
        _draw_brand_logo(p)
        p.end()
        ico.addPixmap(pm)
    return ico


def _svg_shapes(name: str, stroke: str, accent: str, c_map: Dict[str, str], fill_op: float) -> str:
    tint = f'fill="{accent}" fill-opacity="{fill_op}"' if fill_op > 0 else 'fill="none"'
    blue = c_map["blue"]
    green = c_map["emerald"]
    amber = c_map["amber"]
    purple = c_map["purple"]

    catalog: Dict[str, str] = {
        "new_slide": f'<rect x="3" y="4" width="18" height="14" rx="2.5" {tint} stroke="{stroke}" stroke-width="1.7"/><path d="M12 8v6M9 11h6" stroke="{accent}" stroke-width="1.9" stroke-linecap="round"/><path d="M8 21h8" stroke="{stroke}" stroke-width="1.6" stroke-linecap="round"/>',
        "duplicate": f'<rect x="4" y="7" width="12" height="12" rx="2" {tint} stroke="{stroke}" stroke-width="1.6"/><path d="M8 7V5a2 2 0 0 1 2-2h9a2 2 0 0 1 2 2v9a2 2 0 0 1-2 2h-2" fill="none" stroke="{accent}" stroke-width="1.6"/>',
        "delete": f'<path d="M4 7h16M9 7V4h6v3M6 7l1 13h10l1-13" fill="none" stroke="#EF4444" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round"/>',
        "layout": f'<rect x="3" y="4" width="18" height="16" rx="2" {tint} stroke="{stroke}" stroke-width="1.6"/><path d="M3 9h18M11 9v11" stroke="{accent}" stroke-width="1.5"/>',
        "textbox": f'<rect x="3" y="4" width="18" height="16" rx="2" fill="none" stroke="{stroke}" stroke-width="1.6" stroke-dasharray="2.5 2"/><path d="M8 9h8M12 9v8" stroke="{accent}" stroke-width="1.9" stroke-linecap="round"/>',
        "shapes": f'<circle cx="9" cy="10" r="4.5" {tint} stroke="{blue}" stroke-width="1.6"/><rect x="11.5" y="11" width="8" height="8" rx="1.5" fill="{amber}" fill-opacity="0.22" stroke="{amber}" stroke-width="1.6"/>',
        "table": f'<rect x="3" y="4" width="18" height="16" rx="2" {tint} stroke="{stroke}" stroke-width="1.6"/><path d="M3 9h18M3 14h18M9 9v11M15 9v11" stroke="{blue}" stroke-width="1.4"/>',
        "chart": f'<rect x="3" y="4" width="18" height="16" rx="2" fill="none" stroke="{stroke}" stroke-width="1.5"/><path d="M8 16v-4M12 16V8M16 16v-6" stroke="{green}" stroke-width="2.2" stroke-linecap="round"/>',
        "image": f'<rect x="3" y="4" width="18" height="16" rx="2" {tint} stroke="{stroke}" stroke-width="1.6"/><circle cx="8.5" cy="9.5" r="1.6" fill="{amber}"/><path d="M4.5 17l4.5-4.5 3.5 3 2.5-2.5 4.5 4" fill="none" stroke="{green}" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round"/>',
        "present": f'<rect x="3" y="4" width="18" height="13" rx="2" {tint} stroke="{accent}" stroke-width="1.7"/><polygon points="10,8 16,10.5 10,13" fill="{accent}"/><path d="M8 20h8M12 17v3" stroke="{stroke}" stroke-width="1.6" stroke-linecap="round"/>',
        "presenter_view": f'<rect x="2.5" y="4" width="11" height="9" rx="1.5" {tint} stroke="{accent}" stroke-width="1.6"/><rect x="15.5" y="4" width="6" height="5" rx="1" fill="none" stroke="{blue}" stroke-width="1.4"/><path d="M3 16h18M3 19.5h13" stroke="{stroke}" stroke-width="1.6" stroke-linecap="round"/>',
        "align": f'<path d="M4 5v14" stroke="{accent}" stroke-width="1.8" stroke-linecap="round"/><rect x="7" y="7" width="12" height="3.5" rx="1" {tint} stroke="{stroke}" stroke-width="1.4"/><rect x="7" y="13.5" width="8" height="3.5" rx="1" {tint} stroke="{stroke}" stroke-width="1.4"/>',
        "front": f'<rect x="8" y="8" width="11" height="11" rx="2" {tint} stroke="{accent}" stroke-width="1.7"/><path d="M15 8V6a2 2 0 0 0-2-2H6a2 2 0 0 0-2 2v7a2 2 0 0 0 2 2h2" fill="none" stroke="{stroke}" stroke-width="1.5"/>',
        "back": f'<rect x="5" y="5" width="11" height="11" rx="2" fill="none" stroke="{stroke}" stroke-width="1.5"/><rect x="9" y="9" width="10" height="10" rx="2" {tint} stroke="{accent}" stroke-width="1.7"/>',
        "pen": f'<path d="M4 20l4-1 10-10a2.1 2.1 0 0 0-3-3L5 16l-1 4z" {tint} stroke="{accent}" stroke-width="1.7" stroke-linejoin="round"/>',
        "eraser": f'<path d="M5 15l7-7 6 6-4 4H8L5 15z" {tint} stroke="{stroke}" stroke-width="1.7" stroke-linejoin="round"/><path d="M13 18h7" stroke="{accent}" stroke-width="1.7" stroke-linecap="round"/>',
        "audit": f'<circle cx="11" cy="11" r="7" {tint} stroke="{stroke}" stroke-width="1.6"/><path d="M8.5 11.2l1.8 1.8 3.7-3.7M16.2 16.2L20 20" fill="none" stroke="{green}" stroke-width="1.9" stroke-linecap="round"/>',
        "theme": f'<circle cx="12" cy="12" r="8.5" {tint} stroke="{stroke}" stroke-width="1.6"/><circle cx="9" cy="10" r="1.4" fill="{accent}"/><circle cx="14.5" cy="9" r="1.4" fill="{blue}"/><circle cx="15.5" cy="14" r="1.4" fill="{green}"/><circle cx="10" cy="15" r="1.4" fill="{amber}"/>',
        "mcp": f'<path d="M12 3l2.2 5.2L19.5 10l-5.3 1.8L12 17l-2.2-5.2L4.5 10l5.3-1.8L12 3z" {tint} stroke="{purple}" stroke-width="1.6" stroke-linejoin="round"/><circle cx="18.5" cy="18" r="2.2" fill="{accent}"/>',
        "recipes": f'<path d="M6 4h12v16H6z" {tint} stroke="{stroke}" stroke-width="1.6"/><path d="M9 9h6M9 13h6M9 17h4" stroke="{accent}" stroke-width="1.6" stroke-linecap="round"/>',
        "find_replace": f'<circle cx="10" cy="10" r="6" fill="none" stroke="{blue}" stroke-width="1.7"/><path d="M14.5 14.5L20 20M7.5 10h5" stroke="{accent}" stroke-width="1.8" stroke-linecap="round"/>',
        "save": f'<path d="M5 4h11l3 3v13H5V4z" {tint} stroke="{stroke}" stroke-width="1.6" stroke-linejoin="round"/><rect x="8" y="13" width="8" height="7" fill="none" stroke="{accent}" stroke-width="1.5"/>',
        "open": f'<path d="M3 7h6l2 2h10v10H3V7z" {tint} stroke="{amber}" stroke-width="1.6" stroke-linejoin="round"/>',
        "undo": f'<path d="M9 7L4 12l5 5M4 12h11a4 4 0 0 1 0 8h-3" fill="none" stroke="{stroke}" stroke-width="2.0" stroke-linecap="round" stroke-linejoin="round"/>',
        "redo": f'<path d="M15 7l5 5-5 5M20 12H9a4 4 0 0 0 0 8h3" fill="none" stroke="{stroke}" stroke-width="2.0" stroke-linecap="round" stroke-linejoin="round"/>',
        "copy": f'<rect x="8" y="8" width="11" height="12" rx="2" {tint} stroke="{stroke}" stroke-width="1.6"/><path d="M16 8V5a1.5 1.5 0 0 0-1.5-1.5H6.5A1.5 1.5 0 0 0 5 5v10" fill="none" stroke="{accent}" stroke-width="1.5"/>',
        "paste": f'<rect x="5" y="6" width="14" height="15" rx="2" {tint} stroke="{stroke}" stroke-width="1.6"/><rect x="9" y="3" width="6" height="4" rx="1" fill="{accent}"/>',
        "cut": f'<circle cx="7" cy="17" r="2.5" fill="none" stroke="{stroke}" stroke-width="1.6"/><circle cx="17" cy="17" r="2.5" fill="none" stroke="{stroke}" stroke-width="1.6"/><path d="M8.8 15L16 5M15.2 15L8 5" stroke="{accent}" stroke-width="1.6" stroke-linecap="round"/>',
        "export": f'<rect x="4" y="4" width="16" height="16" rx="2.5" {tint} stroke="{stroke}" stroke-width="1.6"/><path d="M12 15V7M8.5 10.5L12 7l3.5 3.5" fill="none" stroke="{green}" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/>',
        "options": f'<circle cx="12" cy="12" r="3" fill="none" stroke="{accent}" stroke-width="1.8"/><path d="M12 3v3M12 18v3M3 12h3M18 12h3M5.6 5.6l2.1 2.1M16.3 16.3l2.1 2.1M18.4 5.6l-2.1 2.1M7.7 16.3l-2.1 2.1" stroke="{stroke}" stroke-width="1.6" stroke-linecap="round"/>',
        "about": f'<circle cx="12" cy="12" r="9" {tint} stroke="{blue}" stroke-width="1.7"/><path d="M12 11v5M12 8h.01" stroke="{accent}" stroke-width="2.1" stroke-linecap="round"/>',
        "transition": f'<rect x="3" y="5" width="11" height="14" rx="2" fill="none" stroke="{stroke}" stroke-width="1.5"/><rect x="10" y="5" width="11" height="14" rx="2" {tint} stroke="{accent}" stroke-width="1.7"/>',
        "animation": f'<polygon points="12,3 14.5,9.5 21,10 16,14 17.5,20.5 12,17 6.5,20.5 8,14 3,10 9.5,9.5" {tint} stroke="{amber}" stroke-width="1.6" stroke-linejoin="round"/>',
        "format_painter": f'<rect x="4" y="4" width="14" height="5" rx="1.5" {tint} stroke="{amber}" stroke-width="1.6"/><path d="M18 6.5h2v4l-8 2.5V20" fill="none" stroke="{stroke}" stroke-width="1.7" stroke-linecap="round"/>',
        "reset": f'<path d="M4 12a8 8 0 1 1 2.3 5.6M4 17v-5h5" fill="none" stroke="{accent}" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/>',
        "smartart": f'<rect x="3" y="5" width="5" height="14" rx="1.5" {tint} stroke="{blue}" stroke-width="1.5"/><rect x="9.5" y="5" width="5" height="14" rx="1.5" {tint} stroke="{green}" stroke-width="1.5"/><rect x="16" y="5" width="5" height="14" rx="1.5" {tint} stroke="{accent}" stroke-width="1.5"/>',
        "header_footer": f'<rect x="4" y="3" width="16" height="18" rx="2" fill="none" stroke="{stroke}" stroke-width="1.5"/><path d="M7 17h10M15 19h2" stroke="{accent}" stroke-width="2.0" stroke-linecap="round"/>',
        "comments": f'<path d="M4 5h16v11H9l-5 4V5z" {tint} stroke="{amber}" stroke-width="1.6" stroke-linejoin="round"/><path d="M8 9h8M8 12.5h5" stroke="{stroke}" stroke-width="1.5" stroke-linecap="round"/>',
        "compare": f'<rect x="3" y="5" width="8" height="14" rx="1.5" fill="none" stroke="{blue}" stroke-width="1.6"/><rect x="13" y="5" width="8" height="14" rx="1.5" {tint} stroke="{accent}" stroke-width="1.6"/>',
        "rulers": f'<path d="M3 4h18v5H3z" {tint} stroke="{stroke}" stroke-width="1.5"/><path d="M7 4v2.5M11 4v2.5M15 4v2.5M19 4v2.5M3 9v11h5V9" fill="none" stroke="{accent}" stroke-width="1.5"/>',
        "word_count": f'<rect x="4" y="4" width="16" height="16" rx="2" {tint} stroke="{stroke}" stroke-width="1.6"/><path d="M8 9h8M8 13h5M8 17h7" stroke="{blue}" stroke-width="1.7" stroke-linecap="round"/>',
        "highlighter": f'<path d="M4 18l4-4 8-8 4 4-8 8-4 4H4z" fill="{amber}" fill-opacity="0.35" stroke="{amber}" stroke-width="1.6"/>',
        "timer": f'<circle cx="12" cy="13" r="7.5" {tint} stroke="{stroke}" stroke-width="1.6"/><path d="M12 9v4l3 2M9 3h6" stroke="{accent}" stroke-width="1.8" stroke-linecap="round"/>',
        "loop": f'<path d="M4 10a5 5 0 0 1 5-5h8l-2.5-2.5M20 14a5 5 0 0 1-5 5H7l2.5 2.5" fill="none" stroke="{green}" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/>',
        "shortcuts": f'<rect x="3" y="6" width="18" height="12" rx="2" {tint} stroke="{stroke}" stroke-width="1.6"/><path d="M6 10h2M10 10h2M14 10h4M7 14h10" stroke="{accent}" stroke-width="1.7" stroke-linecap="round"/>',
        "align_left": f'<path d="M4 6h16M4 10h10M4 14h14M4 18h9" stroke="{stroke}" stroke-width="1.8" stroke-linecap="round"/>',
        "align_center": f'<path d="M4 6h16M7 10h10M5 14h14M8 18h8" stroke="{stroke}" stroke-width="1.8" stroke-linecap="round"/>',
        "align_right": f'<path d="M4 6h16M10 10h10M6 14h14M11 18h9" stroke="{stroke}" stroke-width="1.8" stroke-linecap="round"/>',
        "align_justify": f'<path d="M4 6h16M4 10h16M4 14h16M4 18h16" stroke="{stroke}" stroke-width="1.8" stroke-linecap="round"/>',
        "bullets": f'<circle cx="5" cy="7" r="1.4" fill="{accent}"/><circle cx="5" cy="12" r="1.4" fill="{accent}"/><circle cx="5" cy="17" r="1.4" fill="{accent}"/><path d="M9 7h11M9 12h11M9 17h11" stroke="{stroke}" stroke-width="1.8" stroke-linecap="round"/>',
        "numbering": f'<path d="M4 6h2v4M4 10h3M4 14h2.5l-2 3h2.5" fill="none" stroke="{accent}" stroke-width="1.4" stroke-linecap="round"/><path d="M10 7h10M10 12h10M10 17h10" stroke="{stroke}" stroke-width="1.8" stroke-linecap="round"/>',
        "line_spacing": f'<path d="M5 5v14M3.5 7L5 5l1.5 2M3.5 17L5 19l1.5-2" fill="none" stroke="{blue}" stroke-width="1.5" stroke-linecap="round"/><path d="M10 7h10M10 12h10M10 17h10" stroke="{stroke}" stroke-width="1.8" stroke-linecap="round"/>',
        "group": f'<rect x="3" y="3" width="8" height="8" rx="1.5" {tint} stroke="{blue}" stroke-width="1.6"/><rect x="13" y="13" width="8" height="8" rx="1.5" {tint} stroke="{accent}" stroke-width="1.6"/><path d="M11 7h6v6M7 11v6h6" fill="none" stroke="{stroke}" stroke-width="1.3" stroke-dasharray="2 2"/>',
        "ungroup": f'<rect x="3" y="3" width="8" height="8" rx="1.5" fill="none" stroke="{blue}" stroke-width="1.6"/><rect x="13" y="13" width="8" height="8" rx="1.5" fill="none" stroke="{accent}" stroke-width="1.6"/>',
        "eyedropper": f'<path d="M15.5 4.5l4 4-2.5 2.5-1.2-1.2-7.5 7.5H5v-3.3l7.5-7.5-1.2-1.2 4.2-4.2z" {tint} stroke="{accent}" stroke-width="1.6" stroke-linejoin="round"/>',
        "section": f'<path d="M3 7h18v12H3z" {tint} stroke="{stroke}" stroke-width="1.6"/><path d="M3 7V5h7l2 2" fill="{accent}" stroke="{accent}" stroke-width="1.5"/>',
        "master": f'<rect x="3" y="4" width="18" height="16" rx="2" {tint} stroke="{purple}" stroke-width="1.7"/><path d="M3 9h18M8 9v11" stroke="{accent}" stroke-width="1.6"/>',
        "link": f'<path d="M10 14a4 4 0 0 0 5.6 0l2.8-2.8a4 4 0 0 0-5.6-5.6L11 7.4M14 10a4 4 0 0 0-5.6 0L5.6 12.8a4 4 0 0 0 5.6 5.6L13 16.6" fill="none" stroke="{blue}" stroke-width="1.8" stroke-linecap="round"/>',
        "equation": f'<path d="M17 6H8l4 6-4 6h9" fill="none" stroke="{accent}" stroke-width="2.0" stroke-linecap="round" stroke-linejoin="round"/>',
        "zoom_in": f'<circle cx="10.5" cy="10.5" r="6.5" {tint} stroke="{stroke}" stroke-width="1.7"/><path d="M15.5 15.5L20 20M10.5 7.5v6M7.5 10.5h6" stroke="{accent}" stroke-width="1.8" stroke-linecap="round"/>',
        "zoom_out": f'<circle cx="10.5" cy="10.5" r="6.5" {tint} stroke="{stroke}" stroke-width="1.7"/><path d="M15.5 15.5L20 20M7.5 10.5h6" stroke="{accent}" stroke-width="1.8" stroke-linecap="round"/>',
        "reading_view": f'<rect x="3" y="4" width="18" height="15" rx="2" {tint} stroke="{green}" stroke-width="1.7"/><path d="M12 4v15M6 9h3M15 9h3" stroke="{stroke}" stroke-width="1.5" stroke-linecap="round"/>',
        "selection_pane": f'<rect x="4" y="4" width="16" height="16" rx="2" fill="none" stroke="{stroke}" stroke-width="1.6"/><path d="M8 9h8M8 12.5h8M8 16h5" stroke="{accent}" stroke-width="1.8" stroke-linecap="round"/>',
    }
    return catalog.get(name, catalog["shapes"])


@lru_cache(maxsize=1024)
def _render_svg_icon_cached(name: str, resolved_pack: str, size: int) -> QIcon:
    pack = ICON_THEMES.get(resolved_pack, ICON_THEMES["fluent"])
    inner = _svg_shapes(name, pack["stroke"], pack["accent"], pack["colors"], pack["fill_opacity"])
    svg = f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24">{inner}</svg>'
    renderer = QSvgRenderer(QByteArray(svg.encode("utf-8")))
    pm = QPixmap(size, size)
    pm.fill(Qt.GlobalColor.transparent)
    p = QPainter(pm)
    renderer.render(p)
    p.end()
    return QIcon(pm)


def get_svg_icon(name: str, pack_id: Optional[str] = None, size: int = 24) -> QIcon:
    return _render_svg_icon_cached(name, pack_id or _ACTIVE_ICON_PACK, size)
