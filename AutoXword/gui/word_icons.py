"""
AutoXword Crisp Vector SVG Icon Engine + Brand Word Shield Emblem Generator.
Uses _render_svg_icon_cached(name, resolved_pack, size) so pack_id=None always honors
the active icon pack without dark/light icon cache pollution.
"""

from __future__ import annotations
from functools import lru_cache
from typing import Dict, Optional

from PySide6.QtCore import QByteArray, QPointF, QRectF, Qt
from PySide6.QtGui import QColor, QIcon, QLinearGradient, QPainter, QPen, QPixmap
from PySide6.QtSvg import QSvgRenderer


ICON_THEMES: Dict[str, Dict[str, str]] = {
    "fluent": {"label": "Fluent Office (Light)", "stroke": "#1E293B", "accent": "#185ABD"},
    "obsidian": {"label": "Obsidian Luminous (Dark)", "stroke": "#F8FAFC", "accent": "#3B82F6"},
    "multicolor": {"label": "Multicolor Classic", "stroke": "#1E293B", "accent": "#2563EB"},
    "monochrome": {"label": "Monochrome Minimal", "stroke": "#334155", "accent": "#475569"},
    "nord": {"label": "Nord Frost", "stroke": "#F8FAFC", "accent": "#38BDF8"},
}

ICON_THEME_ORDER = ["fluent", "obsidian", "multicolor", "monochrome", "nord"]
_ACTIVE_ICON_PACK = "obsidian"


def set_active_icon_pack(pack_id: str) -> None:
    global _ACTIVE_ICON_PACK
    if pack_id in ICON_THEMES:
        _ACTIVE_ICON_PACK = pack_id


def resolve_icon_pack(pref: str, ui_theme_id: str) -> str:
    if pref and pref != "auto" and pref in ICON_THEMES:
        return pref
    return "fluent" if ui_theme_id in ("word_blue", "emerald_focus") else "obsidian"


def _svg_body(name: str, stroke: str, accent: str) -> str:
    sw = "1.8"
    if name == "save":
        return f'<path d="M5 4h11l3 3v12a1 1 0 0 1-1 1H6a1 1 0 0 1-1-1V4z" stroke="{stroke}" stroke-width="{sw}" fill="none"/><rect x="8" y="4" width="6" height="5" stroke="{accent}" stroke-width="1.6" fill="none"/><rect x="8" y="13" width="8" height="7" stroke="{stroke}" stroke-width="1.4" fill="none"/>'
    if name == "undo":
        return f'<path d="M9 14L4 9l5-5" stroke="{stroke}" stroke-width="{sw}" fill="none" stroke-linecap="round" stroke-linejoin="round"/><path d="M4 9h10a5 5 0 1 1 0 10h-3" stroke="{stroke}" stroke-width="{sw}" fill="none" stroke-linecap="round"/>'
    if name == "redo":
        return f'<path d="M15 14l5-5-5-5" stroke="{stroke}" stroke-width="{sw}" fill="none" stroke-linecap="round" stroke-linejoin="round"/><path d="M20 9H10a5 5 0 1 0 0 10h3" stroke="{stroke}" stroke-width="{sw}" fill="none" stroke-linecap="round"/>'
    if name == "read_mode":
        return f'<path d="M3 5h8v14H3zM13 5h8v14h-8z" stroke="{stroke}" stroke-width="1.6" fill="none"/><path d="M5 9h4M5 12h4M15 9h4M15 12h4" stroke="{accent}" stroke-width="1.5" stroke-linecap="round"/>'
    if name == "cut":
        return f'<circle cx="6" cy="18" r="2.5" stroke="{stroke}" stroke-width="1.6" fill="none"/><circle cx="18" cy="18" r="2.5" stroke="{stroke}" stroke-width="1.6" fill="none"/><path d="M8 16L17 4M16 16L7 4" stroke="{stroke}" stroke-width="1.6" stroke-linecap="round"/>'
    if name == "copy":
        return f'<rect x="8" y="8" width="11" height="12" rx="2" stroke="{stroke}" stroke-width="1.7" fill="none"/><path d="M5 15V6a2 2 0 0 1 2-2h8" stroke="{accent}" stroke-width="1.7" fill="none" stroke-linecap="round"/>'
    if name == "paste":
        return f'<rect x="5" y="5" width="14" height="16" rx="2" stroke="{stroke}" stroke-width="1.7" fill="none"/><rect x="9" y="3" width="6" height="4" rx="1" stroke="{accent}" stroke-width="1.6" fill="{accent}"/>'
    if name == "format_painter":
        return f'<rect x="4" y="4" width="14" height="6" rx="1.5" stroke="{accent}" stroke-width="1.7" fill="none"/><path d="M18 7h2v5h-8v8" stroke="{stroke}" stroke-width="1.7" fill="none" stroke-linecap="round" stroke-linejoin="round"/>'
    if name == "new_doc":
        return f'<path d="M6 3h8l4 4v14H6V3z" stroke="{stroke}" stroke-width="1.7" fill="none"/><path d="M12 10v6M9 13h6" stroke="{accent}" stroke-width="1.9" stroke-linecap="round"/>'
    if name == "cover_page":
        return f'<rect x="5" y="3" width="14" height="18" rx="1.5" stroke="{stroke}" stroke-width="1.7" fill="none"/><rect x="8" y="6" width="8" height="4" fill="{accent}"/><path d="M8 13h8M8 16h6" stroke="{stroke}" stroke-width="1.5" stroke-linecap="round"/>'
    if name == "page_break":
        return f'<path d="M5 4h14v5H5zM5 15h14v5H5z" stroke="{stroke}" stroke-width="1.5" fill="none"/><path d="M3 12h18" stroke="{accent}" stroke-width="1.8" stroke-dasharray="3 2"/>'
    if name == "align_left":
        return f'<path d="M4 6h16M4 10h10M4 14h16M4 18h12" stroke="{stroke}" stroke-width="1.8" stroke-linecap="round"/>'
    if name == "align_center":
        return f'<path d="M4 6h16M7 10h10M4 14h16M6 18h12" stroke="{stroke}" stroke-width="1.8" stroke-linecap="round"/>'
    if name == "align_right":
        return f'<path d="M4 6h16M10 10h10M4 14h16M8 18h12" stroke="{stroke}" stroke-width="1.8" stroke-linecap="round"/>'
    if name == "align_justify":
        return f'<path d="M4 6h16M4 10h16M4 14h16M4 18h16" stroke="{stroke}" stroke-width="1.8" stroke-linecap="round"/>'
    if name == "bullets":
        return f'<circle cx="5" cy="7" r="1.4" fill="{accent}"/><circle cx="5" cy="12" r="1.4" fill="{accent}"/><circle cx="5" cy="17" r="1.4" fill="{accent}"/><path d="M9 7h11M9 12h11M9 17h11" stroke="{stroke}" stroke-width="1.8" stroke-linecap="round"/>'
    if name == "numbering":
        return f'<text x="3" y="8" font-size="6" font-weight="bold" fill="{accent}">1</text><text x="3" y="13" font-size="6" font-weight="bold" fill="{accent}">2</text><text x="3" y="18" font-size="6" font-weight="bold" fill="{accent}">3</text><path d="M9 7h11M9 12h11M9 17h11" stroke="{stroke}" stroke-width="1.7" stroke-linecap="round"/>'
    if name == "line_spacing":
        return f'<path d="M5 6v12M3 8l2-2 2 2M3 16l2 2 2-2" stroke="{accent}" stroke-width="1.5" fill="none" stroke-linecap="round"/><path d="M10 7h10M10 12h10M10 17h10" stroke="{stroke}" stroke-width="1.7" stroke-linecap="round"/>'
    if name == "indent_inc":
        return f'<path d="M4 6h16M10 10h10M10 14h10M4 18h16" stroke="{stroke}" stroke-width="1.7" stroke-linecap="round"/><path d="M4 10l3 2-3 2" stroke="{accent}" stroke-width="1.7" fill="none" stroke-linecap="round"/>'
    if name == "indent_dec":
        return f'<path d="M4 6h16M10 10h10M10 14h10M4 18h16" stroke="{stroke}" stroke-width="1.7" stroke-linecap="round"/><path d="M7 10l-3 2 3 2" stroke="{accent}" stroke-width="1.7" fill="none" stroke-linecap="round"/>'
    if name == "shading":
        return f'<path d="M5 11l7-7 6 6-7 7z" stroke="{stroke}" stroke-width="1.6" fill="none"/><path d="M4 20h16" stroke="{accent}" stroke-width="3" stroke-linecap="round"/>'
    if name == "table":
        return f'<rect x="4" y="4" width="16" height="16" rx="1.5" stroke="{stroke}" stroke-width="1.7" fill="none"/><path d="M4 9h16M4 14h16M10 9v11M15 9v11" stroke="{stroke}" stroke-width="1.4"/><rect x="4" y="4" width="16" height="5" fill="{accent}" opacity="0.35"/>'
    if name == "picture":
        return f'<rect x="4" y="4" width="16" height="16" rx="2" stroke="{stroke}" stroke-width="1.7" fill="none"/><circle cx="9" cy="9" r="1.6" fill="{accent}"/><path d="M5 17l4.5-4.5 3.5 3 2.5-2.5L19 17" stroke="{accent}" stroke-width="1.6" fill="none"/>'
    if name == "shapes":
        return f'<circle cx="9" cy="9" r="4.5" stroke="{accent}" stroke-width="1.7" fill="none"/><rect x="10" y="10" width="9" height="9" rx="1" stroke="{stroke}" stroke-width="1.7" fill="none"/>'
    if name == "hyperlink":
        return f'<path d="M10 14a4 4 0 0 0 6 0l2-2a4 4 0 0 0-6-6l-1 1M14 10a4 4 0 0 0-6 0l-2 2a4 4 0 0 0 6 6l1-1" stroke="{accent}" stroke-width="1.8" fill="none" stroke-linecap="round"/>'
    if name == "header":
        return f'<rect x="5" y="3" width="14" height="18" rx="1.5" stroke="{stroke}" stroke-width="1.6" fill="none"/><rect x="7" y="5" width="10" height="3.5" fill="{accent}"/><path d="M7 12h10M7 15h8" stroke="{stroke}" stroke-width="1.3" opacity="0.45"/>'
    if name == "footer":
        return f'<rect x="5" y="3" width="14" height="18" rx="1.5" stroke="{stroke}" stroke-width="1.6" fill="none"/><rect x="7" y="15.5" width="10" height="3.5" fill="{accent}"/><path d="M7 7h10M7 10h8" stroke="{stroke}" stroke-width="1.3" opacity="0.45"/>'
    if name == "page_number":
        return f'<rect x="5" y="3" width="14" height="18" rx="1.5" stroke="{stroke}" stroke-width="1.6" fill="none"/><text x="10" y="17" font-size="8" font-weight="bold" fill="{accent}">#</text>'
    if name == "equation":
        return f'<text x="3" y="16" font-size="11" font-weight="bold" fill="{accent}">πΣ</text><text x="15" y="15" font-size="9" font-weight="bold" fill="{stroke}">x</text>'
    if name == "toc":
        return f'<rect x="4" y="4" width="16" height="16" rx="1.5" stroke="{stroke}" stroke-width="1.6" fill="none"/><path d="M7 8h10M7 12h7M7 16h9" stroke="{accent}" stroke-width="1.8" stroke-linecap="round"/>'
    if name == "footnote":
        return f'<path d="M5 4h14v16H5z" stroke="{stroke}" stroke-width="1.6" fill="none"/><path d="M8 9h8M8 12h6" stroke="{stroke}" stroke-width="1.4"/><text x="8" y="18" font-size="7" font-weight="bold" fill="{accent}">1*</text>'
    if name == "citation":
        return f'<rect x="5" y="4" width="14" height="16" rx="2" stroke="{stroke}" stroke-width="1.6" fill="none"/><path d="M8 9h8M8 13h8" stroke="{accent}" stroke-width="1.6" stroke-linecap="round"/><path d="M8 4v4" stroke="{accent}" stroke-width="2"/>'
    if name == "mail_merge":
        return f'<rect x="3" y="6" width="14" height="10" rx="1.5" stroke="{stroke}" stroke-width="1.6" fill="none"/><path d="M3 7l7 5 7-5" stroke="{accent}" stroke-width="1.6" fill="none"/><rect x="7" y="10" width="14" height="9" rx="1.5" stroke="{accent}" stroke-width="1.4" fill="none"/>'
    if name == "watermark":
        return f'<rect x="5" y="3" width="14" height="18" rx="1.5" stroke="{stroke}" stroke-width="1.6" fill="none"/><path d="M8 15L16 8" stroke="{accent}" stroke-width="2.2" stroke-linecap="round"/>'
    if name == "margins":
        return f'<rect x="4" y="3" width="16" height="18" rx="1" stroke="{stroke}" stroke-width="1.6" fill="none"/><rect x="7.5" y="6.5" width="9" height="11" stroke="{accent}" stroke-width="1.3" stroke-dasharray="2 2" fill="none"/>'
    if name == "orientation":
        return f'<rect x="5" y="3" width="10" height="14" rx="1" stroke="{stroke}" stroke-width="1.5" fill="none"/><rect x="9" y="9" width="11" height="9" rx="1" stroke="{accent}" stroke-width="1.6" fill="none"/>'
    if name == "columns":
        return f'<rect x="4" y="4" width="7" height="16" rx="1" stroke="{stroke}" stroke-width="1.6" fill="none"/><rect x="13" y="4" width="7" height="16" rx="1" stroke="{accent}" stroke-width="1.6" fill="none"/>'
    if name == "audit":
        return f'<circle cx="11" cy="11" r="6" stroke="{stroke}" stroke-width="1.7" fill="none"/><path d="M8.5 11l2 2 3.5-3.5" stroke="{accent}" stroke-width="1.8" fill="none" stroke-linecap="round"/><path d="M15.5 15.5L20 20" stroke="{stroke}" stroke-width="1.8" stroke-linecap="round"/>'
    if name == "comment":
        return f'<path d="M4 5h16v11H9l-5 4V5z" stroke="{stroke}" stroke-width="1.7" fill="none"/><path d="M8 9h8M8 12h5" stroke="{accent}" stroke-width="1.6" stroke-linecap="round"/>'
    if name == "track_changes":
        return f'<path d="M4 19l3-1 10-10-2-2L5 16l-1 3z" stroke="{accent}" stroke-width="1.7" fill="none"/><path d="M4 6h8M4 10h6" stroke="{stroke}" stroke-width="1.6" stroke-linecap="round"/>'
    if name == "accept":
        return f'<circle cx="12" cy="12" r="8" stroke="{accent}" stroke-width="1.7" fill="none"/><path d="M8 12.5l3 3 5-6" stroke="{accent}" stroke-width="2" fill="none" stroke-linecap="round"/>'
    if name == "protect":
        return f'<rect x="6" y="10" width="12" height="10" rx="2" stroke="{stroke}" stroke-width="1.7" fill="none"/><path d="M8 10V7a4 4 0 0 1 8 0v3" stroke="{accent}" stroke-width="1.7" fill="none"/>'
    if name == "find":
        return f'<circle cx="10.5" cy="10.5" r="5.5" stroke="{stroke}" stroke-width="1.8" fill="none"/><path d="M15 15l5 5" stroke="{accent}" stroke-width="2" stroke-linecap="round"/>'
    if name == "word_count":
        return f'<path d="M4 6h16M4 11h12M4 16h8" stroke="{stroke}" stroke-width="1.7" stroke-linecap="round"/><text x="13" y="19" font-size="7" font-weight="bold" fill="{accent}">W</text>'
    if name == "ink":
        return f'<path d="M4 16c3-6 6 3 9-4s4 4 7 1" stroke="{accent}" stroke-width="2" fill="none" stroke-linecap="round"/><path d="M4 20h16" stroke="{stroke}" stroke-width="1.5"/>'
    if name == "theme_palette":
        return f'<circle cx="12" cy="12" r="8" stroke="{stroke}" stroke-width="1.7" fill="none"/><circle cx="9" cy="10" r="1.5" fill="{accent}"/><circle cx="14" cy="9" r="1.5" fill="#10B981"/><circle cx="15" cy="14" r="1.5" fill="#F59E0B"/>'
    if name == "ai_sparkles":
        return f'<path d="M12 3l1.8 5.2L19 10l-5.2 1.8L12 17l-1.8-5.2L5 10l5.2-1.8L12 3z" stroke="{accent}" stroke-width="1.7" fill="none"/><path d="M19 16l.8 2.2 2.2.8-2.2.8L19 22l-.8-2.2-2.2-.8 2.2-.8L19 16z" stroke="{stroke}" stroke-width="1.3" fill="none"/>'
    if name == "mcp_plug":
        return f'<path d="M8 7V4M16 7V4M6 7h12v4a6 6 0 0 1-12 0V7zM12 17v4" stroke="{accent}" stroke-width="1.8" fill="none" stroke-linecap="round"/>'
    if name == "recipe":
        return f'<path d="M13 3L5 14h6l-1 7 9-11h-6l0-7z" stroke="{accent}" stroke-width="1.8" fill="none" stroke-linejoin="round"/>'
    if name == "zoom_in":
        return f'<circle cx="10.5" cy="10.5" r="5.5" stroke="{stroke}" stroke-width="1.7" fill="none"/><path d="M10.5 8v5M8 10.5h5M15 15l4.5 4.5" stroke="{accent}" stroke-width="1.8" stroke-linecap="round"/>'
    if name == "zoom_out":
        return f'<circle cx="10.5" cy="10.5" r="5.5" stroke="{stroke}" stroke-width="1.7" fill="none"/><path d="M8 10.5h5M15 15l4.5 4.5" stroke="{accent}" stroke-width="1.8" stroke-linecap="round"/>'
    if name == "pilcrow":
        return f'<path d="M11 4v15M15 4v15M11 4a4.5 4.5 0 0 0 0 9h4" stroke="{accent}" stroke-width="1.8" fill="none" stroke-linecap="round"/><path d="M9 4h8" stroke="{stroke}" stroke-width="1.8" stroke-linecap="round"/>'
    if name == "sort_az":
        return f'<path d="M5 17l3-10 3 10M6 14h4" stroke="{stroke}" stroke-width="1.6" fill="none" stroke-linecap="round"/><path d="M17 5v14m-2.5-3L17 19l2.5-3" stroke="{accent}" stroke-width="1.7" fill="none" stroke-linecap="round"/>'
    if name == "page_border":
        return f'<rect x="4" y="3" width="16" height="18" rx="1" stroke="{accent}" stroke-width="2" fill="none"/><rect x="6.5" y="5.5" width="11" height="13" stroke="{stroke}" stroke-width="1" stroke-dasharray="2 1" fill="none"/>'
    if name == "drop_cap":
        return f'<text x="3" y="15" font-size="12" font-weight="bold" fill="{accent}">A</text><path d="M13 7h8M13 11h8M4 17h17M4 20h14" stroke="{stroke}" stroke-width="1.6" stroke-linecap="round"/>'
    if name == "chart":
        return f'<path d="M4 19h16M4 5v14" stroke="{stroke}" stroke-width="1.7" stroke-linecap="round"/><rect x="7" y="11" width="3" height="6" fill="{accent}"/><rect x="12" y="7" width="3" height="10" fill="{stroke}"/><rect x="17" y="9" width="2.5" height="8" fill="{accent}"/>'
    if name == "smartart":
        return f'<rect x="3" y="4" width="6" height="5" rx="1" stroke="{accent}" stroke-width="1.7" fill="none"/><rect x="15" y="4" width="6" height="5" rx="1" stroke="{stroke}" stroke-width="1.7" fill="none"/><rect x="9" y="15" width="6" height="5" rx="1" stroke="{accent}" stroke-width="1.7" fill="none"/><path d="M9 6.5h6M12 9v6" stroke="{stroke}" stroke-width="1.5"/>'
    if name == "spell_check":
        return f'<text x="4" y="12" font-size="9" font-weight="bold" fill="{stroke}">ABC</text><path d="M7 16l3 3 7-6" stroke="{accent}" stroke-width="2" fill="none" stroke-linecap="round"/>'
    if name == "thesaurus":
        return f'<path d="M5 4h11a2 2 0 0 1 2 2v13a1 1 0 0 1-1 1H6a2 2 0 0 1-2-2V5a1 1 0 0 1 1-1z" stroke="{stroke}" stroke-width="1.6" fill="none"/><path d="M8 9h7M8 13h5" stroke="{accent}" stroke-width="1.6" stroke-linecap="round"/>'
    if name == "accessibility":
        return f'<circle cx="12" cy="5.5" r="2" fill="{accent}"/><path d="M5 9h14M12 9v6l-3 5M12 15l3 5" stroke="{stroke}" stroke-width="1.7" fill="none" stroke-linecap="round"/>'
    if name == "bibliography":
        return f'<rect x="4" y="4" width="5" height="16" rx="1" stroke="{stroke}" stroke-width="1.6" fill="none"/><rect x="10" y="4" width="5" height="16" rx="1" stroke="{accent}" stroke-width="1.6" fill="none"/><rect x="16" y="6" width="4" height="14" rx="1" stroke="{stroke}" stroke-width="1.6" fill="none"/>'
    if name == "caption":
        return f'<rect x="4" y="4" width="16" height="10" rx="1.5" stroke="{stroke}" stroke-width="1.6" fill="none"/><path d="M5 18h14" stroke="{accent}" stroke-width="2.2" stroke-linecap="round"/>'
    if name == "gridlines":
        return f'<rect x="4" y="4" width="16" height="16" stroke="{stroke}" stroke-width="1.5" fill="none"/><path d="M9 4v16M15 4v16M4 9h16M4 15h16" stroke="{accent}" stroke-width="1.2" stroke-dasharray="2 1"/>'
    if name == "focus_mode":
        return f'<path d="M4 9V5h4M20 9V5h-4M4 15v4h4M20 15v4h-4" stroke="{accent}" stroke-width="2" fill="none" stroke-linecap="round"/><rect x="8" y="8" width="8" height="8" rx="1" stroke="{stroke}" stroke-width="1.5" fill="none"/>'
    if name == "translate":
        return f'<path d="M4 6h8M8 4v2c0 3-2 6-4 8M6 10c1.2 1.5 2.5 2.5 4 3" stroke="{accent}" stroke-width="1.6" fill="none" stroke-linecap="round"/><path d="M13 19l3.5-9L20 19M14.2 16.5h4.6" stroke="{stroke}" stroke-width="1.6" fill="none" stroke-linecap="round"/>'
    if name == "borders":
        return f'<rect x="4" y="4" width="16" height="16" stroke="{accent}" stroke-width="1.8" fill="none"/><path d="M12 4v16M4 12h16" stroke="{stroke}" stroke-width="1.3" stroke-dasharray="2 2"/>'
    return f'<rect x="5" y="5" width="14" height="14" rx="3" stroke="{stroke}" stroke-width="1.7" fill="none"/>'


@lru_cache(maxsize=512)
def _render_svg_icon_cached(name: str, pack: str, size: int) -> QIcon:
    th = ICON_THEMES.get(pack, ICON_THEMES["obsidian"])
    stroke = th["stroke"]
    accent = th["accent"]
    svg = (
        f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24">'
        f'{_svg_body(name, stroke, accent)}</svg>'
    )
    pm = QPixmap(size, size)
    pm.fill(Qt.GlobalColor.transparent)
    renderer = QSvgRenderer(QByteArray(svg.encode("utf-8")))
    p = QPainter(pm)
    renderer.render(p)
    p.end()
    return QIcon(pm)


def get_svg_icon(name: str, pack_id: Optional[str] = None, size: int = 24) -> QIcon:
    pack = pack_id if (pack_id and pack_id in ICON_THEMES) else _ACTIVE_ICON_PACK
    return _render_svg_icon_cached(name, pack, size)


def _draw_brand_logo(painter: QPainter) -> None:
    """Draw the unified AutoX Office brand emblem (AutoXword Sapphire Document) on a 24x24 canvas."""
    bg_grad = QLinearGradient(2.0, 2.0, 22.0, 22.0)
    bg_grad.setColorAt(0.0, QColor("#3B82F6"))
    bg_grad.setColorAt(0.55, QColor("#185ABD"))
    bg_grad.setColorAt(1.0, QColor("#103A7E"))
    painter.setPen(QPen(QColor("#93C5FD"), 0.85))
    painter.setBrush(bg_grad)
    painter.drawRoundedRect(QRectF(2.0, 2.0, 20.0, 20.0), 5.0, 5.0)

    # Top luminous sheen highlight
    painter.setPen(Qt.PenStyle.NoPen)
    painter.setBrush(QColor(255, 255, 255, 32))
    painter.drawRoundedRect(QRectF(3.2, 2.7, 17.6, 5.0), 3.0, 3.0)

    # Right domain glyph: clean crisp document lines inside a subtle page panel
    painter.setPen(QPen(QColor(255, 255, 255, 195), 1.45, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap))
    painter.drawLine(QPointF(13.4, 7.2), QPointF(20.0, 7.2))
    painter.drawLine(QPointF(13.4, 10.4), QPointF(20.0, 10.4))
    painter.drawLine(QPointF(13.4, 13.6), QPointF(20.0, 13.6))
    painter.drawLine(QPointF(13.4, 16.8), QPointF(17.8, 16.8))

    # Shared left floating AutoX monogram badge + bold crisp "X"
    tile_grad = QLinearGradient(1.6, 5.2, 12.0, 18.8)
    tile_grad.setColorAt(0.0, QColor("#1E293B"))
    tile_grad.setColorAt(1.0, QColor("#0B1120"))
    painter.setPen(QPen(QColor("#93C5FD"), 0.75))
    painter.setBrush(tile_grad)
    painter.drawRoundedRect(QRectF(1.6, 5.2, 10.4, 13.6), 3.0, 3.0)

    x_pen = QPen(QColor("#FFFFFF"), 1.85, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap, Qt.PenJoinStyle.RoundJoin)
    painter.setPen(x_pen)
    painter.drawLine(QPointF(4.4, 8.4), QPointF(9.2, 15.6))
    painter.drawLine(QPointF(9.2, 8.4), QPointF(4.4, 15.6))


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
