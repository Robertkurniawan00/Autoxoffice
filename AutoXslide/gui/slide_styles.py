"""
AutoXslide ThemePack Engine (5 Curated Modern Themes):
- 'coral_modern'  (Light): Crisp Slate/White + Signature PowerPoint Coral (#B7472A / #D24726)
- 'obsidian_pro'  (Dark) : Deep Obsidian (#0C0E12 / #13161C) + Coral-Amber Glow (#F97316)
- 'slate_minimal' (Light): Clean Editorial White/Zinc (#FFFFFF / #FAFAFA) + Charcoal (#18181B)
- 'midnight_nord' (Dark) : Arctic Nord Slate (#1B212C / #232A38) + Sky Cyan (#38BDF8)
- 'warm_paper'    (Light): Warm Ivory (#F6F3EC / #FCFAF5) + Burnt Sienna (#9A3412)
"""

from __future__ import annotations
from typing import Any, Dict, List, Optional
from PySide6.QtCore import QSize, Qt
from PySide6.QtGui import QColor, QPalette
from PySide6.QtWidgets import (
    QAbstractItemView, QComboBox, QStyle, QStyleOptionViewItem, QStyledItemDelegate, QWidget,
)


THEME_ORDER: List[str] = [
    "coral_modern",
    "obsidian_pro",
    "slate_minimal",
    "midnight_nord",
    "warm_paper",
]

THEME_META: Dict[str, Dict[str, Any]] = {
    "coral_modern": {
        "label": "PowerPoint Coral",
        "mode": "Light",
        "is_dark": False,
        "header_is_dark": True,
        "swatches": ("#B7472A", "#D24726", "#F8FAFC"),
    },
    "obsidian_pro": {
        "label": "Obsidian Studio",
        "mode": "Dark",
        "is_dark": True,
        "header_is_dark": True,
        "swatches": ("#0C0E12", "#F97316", "#1A1E26"),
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
        "swatches": ("#9A3412", "#C2410C", "#F6F3EC"),
    },
}

THEME_TOKENS: Dict[str, Dict[str, str]] = {
    "coral_modern": {
        "name": "coral_modern",
        "win_bg": "#F3F4F6",
        "win_fg": "#0F172A",
        "title_bg": "#B7472A",
        "title_fg": "#FFFFFF",
        "title_subtle_bg": "rgba(255, 255, 255, 0.16)",
        "title_subtle_hover": "rgba(255, 255, 255, 0.24)",
        "title_subtle_border": "rgba(255, 255, 255, 0.30)",
        "search_bg": "rgba(255, 255, 255, 0.18)",
        "search_fg": "#FFFFFF",
        "search_border": "rgba(255, 255, 255, 0.28)",
        "tabbar_bg": "#FFFFFF",
        "tab_fg": "#475569",
        "tab_hover_bg": "#F1F5F9",
        "tab_active_bg": "#FFF5F2",
        "tab_active_fg": "#B7472A",
        "tab_active_border": "#D24726",
        "file_bg": "#9A3412",
        "file_hover": "#7C2D12",
        "file_fg": "#FFFFFF",
        "ribbon_outer": "#F8FAFC",
        "ribbon_card": "#FFFFFF",
        "ribbon_border": "#E2E8F0",
        "ribbon_fg": "#0F172A",
        "ribbon_muted": "#64748B",
        "ribbon_sep": "#E2E8F0",
        "ribbon_hover": "#FFF5F2",
        "ribbon_checked_bg": "#FFEDE8",
        "ribbon_checked_border": "#D24726",
        "ribbon_checked_fg": "#9A3412",
        "ctrl_bg": "#FFFFFF",
        "ctrl_border": "#CBD5E1",
        "stage_bg": "#E5E7EB",
        "sorter_bg": "#F8FAFC",
        "sorter_item_bg": "#FFFFFF",
        "sorter_sel_border": "#D24726",
        "pane_bg": "#FFFFFF",
        "pane_card_bg": "#F8FAFC",
        "pane_border": "#E2E8F0",
        "pane_fg": "#0F172A",
        "pane_muted": "#64748B",
        "accent": "#D24726",
        "accent_hover": "#B7472A",
        "accent_soft": "#FFF5F2",
        "status_bg": "#9A3412",
        "status_fg": "#FFF7ED",
        "status_hover": "rgba(255, 255, 255, 0.16)",
    },
    "obsidian_pro": {
        "name": "obsidian_pro",
        "win_bg": "#0C0E12",
        "win_fg": "#F1F5F9",
        "title_bg": "#11141B",
        "title_fg": "#F8FAFC",
        "title_subtle_bg": "#1D222D",
        "title_subtle_hover": "#272E3D",
        "title_subtle_border": "#333C4F",
        "search_bg": "#161B24",
        "search_fg": "#F1F5F9",
        "search_border": "#2B3344",
        "tabbar_bg": "#13161C",
        "tab_fg": "#94A3B8",
        "tab_hover_bg": "#1C212B",
        "tab_active_bg": "rgba(249, 115, 22, 0.15)",
        "tab_active_fg": "#FB923C",
        "tab_active_border": "#F97316",
        "file_bg": "#C2410C",
        "file_hover": "#EA580C",
        "file_fg": "#FFFFFF",
        "ribbon_outer": "#0F1218",
        "ribbon_card": "#161A22",
        "ribbon_border": "#252C38",
        "ribbon_fg": "#F1F5F9",
        "ribbon_muted": "#94A3B8",
        "ribbon_sep": "#252C38",
        "ribbon_hover": "#1F2633",
        "ribbon_checked_bg": "rgba(249, 115, 22, 0.18)",
        "ribbon_checked_border": "#F97316",
        "ribbon_checked_fg": "#FDBA74",
        "ctrl_bg": "#1A1F29",
        "ctrl_border": "#2F3747",
        "stage_bg": "#090B0F",
        "sorter_bg": "#11151C",
        "sorter_item_bg": "#171C26",
        "sorter_sel_border": "#F97316",
        "pane_bg": "#13161C",
        "pane_card_bg": "#1A1F29",
        "pane_border": "#252C38",
        "pane_fg": "#F1F5F9",
        "pane_muted": "#94A3B8",
        "accent": "#F97316",
        "accent_hover": "#EA580C",
        "accent_soft": "rgba(249, 115, 22, 0.15)",
        "status_bg": "#080A0D",
        "status_fg": "#94A3B8",
        "status_hover": "#1B2029",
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
        "search_border": "#D4D4D8",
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
        "ribbon_checked_bg": "#E4E4E7",
        "ribbon_checked_border": "#18181B",
        "ribbon_checked_fg": "#18181B",
        "ctrl_bg": "#FFFFFF",
        "ctrl_border": "#D4D4D8",
        "stage_bg": "#E4E4E7",
        "sorter_bg": "#F4F4F5",
        "sorter_item_bg": "#FFFFFF",
        "sorter_sel_border": "#18181B",
        "pane_bg": "#FFFFFF",
        "pane_card_bg": "#F4F4F5",
        "pane_border": "#E4E4E7",
        "pane_fg": "#18181B",
        "pane_muted": "#71717A",
        "accent": "#18181B",
        "accent_hover": "#27272A",
        "accent_soft": "#F4F4F5",
        "status_bg": "#18181B",
        "status_fg": "#F4F4F5",
        "status_hover": "#27272A",
    },
    "midnight_nord": {
        "name": "midnight_nord",
        "win_bg": "#1B212C",
        "win_fg": "#ECEFF4",
        "title_bg": "#171C26",
        "title_fg": "#ECEFF4",
        "title_subtle_bg": "#252D3C",
        "title_subtle_hover": "#2E384B",
        "title_subtle_border": "#3B475E",
        "search_bg": "#232A38",
        "search_fg": "#ECEFF4",
        "search_border": "#3B475E",
        "tabbar_bg": "#1E2532",
        "tab_fg": "#9AA7BD",
        "tab_hover_bg": "#283142",
        "tab_active_bg": "rgba(56, 189, 248, 0.14)",
        "tab_active_fg": "#38BDF8",
        "tab_active_border": "#38BDF8",
        "file_bg": "#0284C7",
        "file_hover": "#0369A1",
        "file_fg": "#FFFFFF",
        "ribbon_outer": "#1B212C",
        "ribbon_card": "#232A38",
        "ribbon_border": "#343F54",
        "ribbon_fg": "#ECEFF4",
        "ribbon_muted": "#9AA7BD",
        "ribbon_sep": "#343F54",
        "ribbon_hover": "#2D3648",
        "ribbon_checked_bg": "rgba(56, 189, 248, 0.18)",
        "ribbon_checked_border": "#38BDF8",
        "ribbon_checked_fg": "#7DD3FC",
        "ctrl_bg": "#2B3446",
        "ctrl_border": "#3B475E",
        "stage_bg": "#141923",
        "sorter_bg": "#1E2532",
        "sorter_item_bg": "#252E3E",
        "sorter_sel_border": "#38BDF8",
        "pane_bg": "#232A38",
        "pane_card_bg": "#2B3446",
        "pane_border": "#343F54",
        "pane_fg": "#ECEFF4",
        "pane_muted": "#9AA7BD",
        "accent": "#38BDF8",
        "accent_hover": "#0EA5E9",
        "accent_soft": "rgba(56, 189, 248, 0.14)",
        "status_bg": "#151A24",
        "status_fg": "#9AA7BD",
        "status_hover": "#252D3C",
    },
    "warm_paper": {
        "name": "warm_paper",
        "win_bg": "#F6F3EC",
        "win_fg": "#292524",
        "title_bg": "#9A3412",
        "title_fg": "#FFFBEB",
        "title_subtle_bg": "rgba(255, 255, 255, 0.16)",
        "title_subtle_hover": "rgba(255, 255, 255, 0.25)",
        "title_subtle_border": "rgba(255, 255, 255, 0.28)",
        "search_bg": "rgba(255, 255, 255, 0.18)",
        "search_fg": "#FFFBEB",
        "search_border": "rgba(255, 255, 255, 0.28)",
        "tabbar_bg": "#FCFAF5",
        "tab_fg": "#57534E",
        "tab_hover_bg": "#EFE9DC",
        "tab_active_bg": "#FFEDD5",
        "tab_active_fg": "#9A3412",
        "tab_active_border": "#C2410C",
        "file_bg": "#7C2D12",
        "file_hover": "#65220C",
        "file_fg": "#FFFBEB",
        "ribbon_outer": "#F6F3EC",
        "ribbon_card": "#FCFAF5",
        "ribbon_border": "#E5DEC9",
        "ribbon_fg": "#292524",
        "ribbon_muted": "#78716C",
        "ribbon_sep": "#E5DEC9",
        "ribbon_hover": "#F2ECE0",
        "ribbon_checked_bg": "#FFEDD5",
        "ribbon_checked_border": "#C2410C",
        "ribbon_checked_fg": "#9A3412",
        "ctrl_bg": "#FFFFFF",
        "ctrl_border": "#D6CFC0",
        "stage_bg": "#EAE3D3",
        "sorter_bg": "#F6F3EC",
        "sorter_item_bg": "#FCFAF5",
        "sorter_sel_border": "#C2410C",
        "pane_bg": "#FCFAF5",
        "pane_card_bg": "#F3EFE4",
        "pane_border": "#E5DEC9",
        "pane_fg": "#292524",
        "pane_muted": "#78716C",
        "accent": "#C2410C",
        "accent_hover": "#9A3412",
        "accent_soft": "#FFEDD5",
        "status_bg": "#7C2D12",
        "status_fg": "#FEF3C7",
        "status_hover": "rgba(255, 255, 255, 0.16)",
    },
}


def get_theme_tokens(theme_id: str) -> Dict[str, str]:
    return THEME_TOKENS.get(theme_id, THEME_TOKENS["obsidian_pro"])


class _ThemedComboDelegate(QStyledItemDelegate):
    """Paints QComboBox / QCompleter popup items explicitly so colored headers never bleed white-on-white."""

    def __init__(self, parent: Optional[QWidget] = None, theme_id: str = "obsidian_pro"):
        super().__init__(parent)
        self.theme_id = theme_id

    def sizeHint(self, option: QStyleOptionViewItem, index: Any) -> QSize:
        sz = super().sizeHint(option, index)
        return QSize(sz.width() + 18, max(26, sz.height()))

    def paint(self, painter, option: QStyleOptionViewItem, index: Any) -> None:
        t = get_theme_tokens(self.theme_id)
        selected = bool(option.state & (QStyle.StateFlag.State_Selected | QStyle.StateFlag.State_MouseOver))
        bg = QColor(t["accent_soft"] if selected else t["pane_bg"])
        fg = QColor(t["accent"] if selected else t["win_fg"])
        painter.save()
        painter.fillRect(option.rect, bg)
        painter.setPen(fg)
        painter.setFont(option.font)
        label = index.data(Qt.ItemDataRole.UserRole + 10) or index.data() or ""
        painter.drawText(
            option.rect.adjusted(10, 0, -10, 0),
            int(Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft),
            str(label),
        )
        painter.restore()


def apply_item_view_theme(view: Optional[QAbstractItemView], theme_id: str) -> None:
    """Apply high-contrast popup palette and _ThemedComboDelegate to a dropdown QAbstractItemView."""
    if view is None:
        return
    t = get_theme_tokens(theme_id)
    dlg = view.itemDelegate()
    if isinstance(dlg, _ThemedComboDelegate):
        dlg.theme_id = theme_id
    else:
        view.setItemDelegate(_ThemedComboDelegate(view, theme_id))

    pal = QPalette()
    bg = QColor(t["pane_bg"])
    fg = QColor(t["win_fg"])
    sel_bg = QColor(t["accent_soft"])
    sel_fg = QColor(t["win_fg"])
    for grp in (QPalette.ColorGroup.Active, QPalette.ColorGroup.Inactive, QPalette.ColorGroup.Disabled):
        pal.setColor(grp, QPalette.ColorRole.Base, bg)
        pal.setColor(grp, QPalette.ColorRole.Window, bg)
        pal.setColor(grp, QPalette.ColorRole.AlternateBase, bg)
        pal.setColor(grp, QPalette.ColorRole.Text, fg)
        pal.setColor(grp, QPalette.ColorRole.WindowText, fg)
        pal.setColor(grp, QPalette.ColorRole.Button, bg)
        pal.setColor(grp, QPalette.ColorRole.ButtonText, fg)
        pal.setColor(grp, QPalette.ColorRole.Highlight, sel_bg)
        pal.setColor(grp, QPalette.ColorRole.HighlightedText, sel_fg)
    view.setAutoFillBackground(True)
    view.setPalette(pal)
    if view.viewport() is not None:
        view.viewport().setAutoFillBackground(True)
        view.viewport().setPalette(pal)
    view.setStyleSheet(
        f"QAbstractItemView {{ background-color: {t['pane_bg']}; color: {t['win_fg']}; "
        f"border: 1px solid {t['ctrl_border']}; outline: none; }}"
    )


def apply_combo_theme(cmb: QComboBox, theme_id: str) -> None:
    """Apply _ThemedComboDelegate and high-contrast popup styling to a QComboBox."""
    dlg = cmb.itemDelegate()
    if isinstance(dlg, _ThemedComboDelegate):
        dlg.theme_id = theme_id
    else:
        cmb.setItemDelegate(_ThemedComboDelegate(cmb, theme_id))
    apply_item_view_theme(cmb.view(), theme_id)
    vw = cmb.view()
    if vw is not None and vw.parentWidget() is not None:
        t = get_theme_tokens(theme_id)
        container = vw.parentWidget()
        container.setAutoFillBackground(True)
        container.setPalette(vw.palette())
        container.setStyleSheet(
            f"background-color: {t['pane_bg']}; color: {t['win_fg']}; border: 1px solid {t['ctrl_border']};"
        )


def _contrast_fg(bg_hex: str) -> str:
    h = (bg_hex or "").strip().lstrip("#")
    if len(h) == 6:
        try:
            r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
            lum = (0.299 * r + 0.587 * g + 0.114 * b) / 255.0
            return "#0B1215" if lum > 0.58 else "#FFFFFF"
        except Exception:
            pass
    return "#FFFFFF"


def build_slide_palette(theme_id: str) -> QPalette:
    t = get_theme_tokens(theme_id)
    pal = QPalette()
    win_bg = QColor(t["win_bg"])
    win_fg = QColor(t["win_fg"])
    base = QColor(t["pane_bg"])
    muted = QColor(t["pane_muted"])
    sel_bg = QColor(t["accent"])
    sel_fg = QColor(_contrast_fg(t["accent"]))
    for grp in (QPalette.ColorGroup.Active, QPalette.ColorGroup.Inactive, QPalette.ColorGroup.Disabled):
        fg = muted if grp == QPalette.ColorGroup.Disabled else win_fg
        pal.setColor(grp, QPalette.ColorRole.Window, win_bg)
        pal.setColor(grp, QPalette.ColorRole.WindowText, fg)
        pal.setColor(grp, QPalette.ColorRole.Base, base)
        pal.setColor(grp, QPalette.ColorRole.AlternateBase, QColor(t["pane_card_bg"]))
        pal.setColor(grp, QPalette.ColorRole.ToolTipBase, base)
        pal.setColor(grp, QPalette.ColorRole.ToolTipText, win_fg)
        pal.setColor(grp, QPalette.ColorRole.Text, fg)
        pal.setColor(grp, QPalette.ColorRole.Button, QColor(t["ctrl_bg"]))
        pal.setColor(grp, QPalette.ColorRole.ButtonText, fg)
        pal.setColor(grp, QPalette.ColorRole.BrightText, QColor("#FFFFFF"))
        pal.setColor(grp, QPalette.ColorRole.Highlight, sel_bg)
        pal.setColor(grp, QPalette.ColorRole.HighlightedText, sel_fg)
        pal.setColor(grp, QPalette.ColorRole.PlaceholderText, muted)
    return pal


def build_slide_qss(theme_id: str) -> str:
    t = get_theme_tokens(theme_id)
    primary_fg = _contrast_fg(t["accent"])
    return f"""
QMainWindow, QDialog {{
    background-color: {t["win_bg"]};
    color: {t["win_fg"]};
    font-family: 'Segoe UI', 'Inter', sans-serif;
    font-size: 9pt;
}}
QWidget#TopTitleBar {{
    background-color: {t["title_bg"]};
    color: {t["title_fg"]};
    border-bottom: 1px solid {t["ribbon_border"]};
}}
QLabel#TitleDocLabel {{
    color: {t["title_fg"]};
    font-weight: 600;
    font-size: 9.5pt;
}}
QToolButton#TitleQuickBtn, QPushButton#TitleActionBtn {{
    background-color: {t["title_subtle_bg"]};
    color: {t["title_fg"]};
    border: 1px solid {t["title_subtle_border"]};
    border-radius: 5px;
    padding: 3px 8px;
    font-size: 8.5pt;
}}
QToolButton#TitleQuickBtn:hover, QPushButton#TitleActionBtn:hover {{
    background-color: {t["title_subtle_hover"]};
}}
QToolButton#TitleQuickBtn:checked {{
    background-color: {t["accent"]};
    color: {primary_fg};
    border-color: {t["accent"]};
}}
QLineEdit#TitleSearch {{
    background-color: {t["search_bg"]};
    color: {t["search_fg"]};
    border: 1px solid {t["search_border"]};
    border-radius: 6px;
    padding: 4px 10px;
}}
QComboBox#TitleCombo {{
    background-color: {t["title_subtle_bg"]};
    color: {t["title_fg"]};
    border: 1px solid {t["title_subtle_border"]};
    border-radius: 5px;
    padding: 3px 8px;
}}
QWidget#RibbonTabStrip {{
    background-color: {t["tabbar_bg"]};
    border-bottom: 1px solid {t["ribbon_border"]};
}}
QPushButton#FileTabBtn {{
    background-color: {t["file_bg"]};
    color: {t["file_fg"]};
    border: none;
    border-radius: 5px;
    padding: 5px 14px;
    font-weight: 700;
}}
QPushButton#FileTabBtn:hover {{
    background-color: {t["file_hover"]};
}}
QPushButton#RibbonTabBtn {{
    background-color: transparent;
    color: {t["tab_fg"]};
    border: none;
    border-bottom: 2px solid transparent;
    padding: 5px 10px;
    font-weight: 500;
}}
QPushButton#RibbonTabBtn:hover {{
    background-color: {t["tab_hover_bg"]};
}}
QPushButton#RibbonTabBtn:checked {{
    background-color: {t["tab_active_bg"]};
    color: {t["tab_active_fg"]};
    border-bottom: 2px solid {t["tab_active_border"]};
    font-weight: 700;
}}
QStackedWidget#RibbonPages {{
    background-color: {t["ribbon_outer"]};
    border-bottom: 1px solid {t["ribbon_border"]};
}}
QFrame#RibbonGroupCard {{
    background-color: {t["ribbon_card"]};
    border: 1px solid {t["ribbon_border"]};
    border-radius: 6px;
}}
QLabel#RibbonGroupTitle {{
    color: {t["ribbon_muted"]};
    font-size: 7.5pt;
    font-weight: 600;
}}
QToolButton#RibbonBtn {{
    background-color: transparent;
    color: {t["ribbon_fg"]};
    border: 1px solid transparent;
    border-radius: 5px;
    padding: 3px 6px;
}}
QToolButton#RibbonBtn:hover {{
    background-color: {t["ribbon_hover"]};
    border-color: {t["ribbon_border"]};
}}
QToolButton#RibbonBtn:checked {{
    background-color: {t["ribbon_checked_bg"]};
    border-color: {t["ribbon_checked_border"]};
    color: {t["ribbon_checked_fg"]};
}}
QWidget#SorterPane {{
    background-color: {t["sorter_bg"]};
    border-right: 1px solid {t["pane_border"]};
}}
QWidget#AssistantPane {{
    background-color: {t["pane_bg"]};
    border-left: 1px solid {t["pane_border"]};
}}
QFrame#PaneCard {{
    background-color: {t["pane_card_bg"]};
    border: 1px solid {t["pane_border"]};
    border-radius: 8px;
}}
QWidget#NotesBar {{
    background-color: {t["pane_bg"]};
    border-top: 1px solid {t["pane_border"]};
}}
QWidget#StatusBar {{
    background-color: {t["status_bg"]};
    color: {t["status_fg"]};
}}
#StatusBar QLabel {{
    color: {t["status_fg"]};
    background: transparent;
}}
QPushButton#StatusBtn {{
    background: transparent;
    color: {t["status_fg"]};
    border: none;
    padding: 2px 8px;
    border-radius: 3px;
    font-size: 8.5pt;
}}
QPushButton#StatusBtn:hover {{
    background-color: {t["status_hover"]};
}}
QPushButton#StatusBtn:checked {{
    background-color: {t["accent"]};
    color: {primary_fg};
    font-weight: 700;
}}
QLineEdit, QPlainTextEdit, QTextEdit, QComboBox, QSpinBox, QDoubleSpinBox {{
    background-color: {t["ctrl_bg"]};
    color: {t["win_fg"]};
    border: 1px solid {t["ctrl_border"]};
    border-radius: 5px;
    padding: 4px 6px;
}}
QComboBox QAbstractItemView,
QComboBox#TitleCombo QAbstractItemView {{
    background-color: {t["pane_bg"]};
    color: {t["win_fg"]};
    border: 1px solid {t["ctrl_border"]};
    border-radius: 4px;
    padding: 3px;
    outline: none;
    selection-background-color: {t["accent_soft"]};
    selection-color: {t["win_fg"]};
}}
QComboBox QAbstractItemView::item,
QComboBox#TitleCombo QAbstractItemView::item {{
    min-height: 24px;
    padding: 3px 10px;
    background-color: {t["pane_bg"]};
    color: {t["win_fg"]};
}}
QComboBox QAbstractItemView::item:hover,
QComboBox QAbstractItemView::item:selected,
QComboBox#TitleCombo QAbstractItemView::item:hover,
QComboBox#TitleCombo QAbstractItemView::item:selected {{
    background-color: {t["accent_soft"]};
    color: {t["accent"]};
}}
QToolTip {{
    background-color: {t["pane_bg"]};
    color: {t["win_fg"]};
    border: 1px solid {t["ctrl_border"]};
    border-radius: 4px;
    padding: 4px 8px;
}}
QFrame#AiConfigSummaryBar {{
    background-color: {t["pane_card_bg"]};
    border: 1px solid {t["pane_border"]};
    border-radius: 6px;
}}
QFrame[aiBubble="user"] {{
    background-color: {t["ctrl_bg"]};
    border: 1px solid {t["pane_border"]};
    border-radius: 8px;
}}
QFrame[aiBubble="assistant"] {{
    background-color: {t["pane_card_bg"]};
    border: 1px solid {t["accent"]};
    border-radius: 8px;
}}
QLabel[bubbleSender="user"] {{ color: {t["pane_muted"]}; font-weight: 700; font-size: 8pt; }}
QLabel[bubbleSender="assistant"] {{ color: {t["accent"]}; font-weight: 700; font-size: 8pt; }}
QLabel[bubbleBody="true"] {{ color: {t["pane_fg"]}; font-size: 9pt; }}
QMenu {{
    background-color: {t["pane_bg"]};
    color: {t["win_fg"]};
    border: 1px solid {t["pane_border"]};
    padding: 4px;
}}
QMenu::item {{
    padding: 6px 18px;
    border-radius: 4px;
}}
QMenu::item:selected {{
    background-color: {t["accent_soft"]};
    color: {t["win_fg"]};
}}
QTabWidget::pane {{
    border: 1px solid {t["pane_border"]};
    background-color: {t["pane_bg"]};
    border-radius: 6px;
}}
QTabBar::tab {{
    background-color: {t["pane_card_bg"]};
    color: {t["pane_muted"]};
    border: 1px solid {t["pane_border"]};
    padding: 5px 10px;
    border-top-left-radius: 5px;
    border-top-right-radius: 5px;
}}
QTabBar::tab:selected {{
    background-color: {t["pane_bg"]};
    color: {t["accent"]};
    border-bottom-color: {t["pane_bg"]};
    font-weight: 700;
}}
QDialog QPushButton, QPushButton#slideSecondary,
#AssistantPane QPushButton, #SorterPane QPushButton {{
    background-color: {t["ctrl_bg"]};
    color: {t["win_fg"]};
    border: 1px solid {t["ctrl_border"]};
    border-radius: 6px;
    padding: 4px 10px;
    min-height: 20px;
}}
#RibbonGroupCard QPushButton {{
    background-color: {t["ctrl_bg"]};
    color: {t["win_fg"]};
    border: 1px solid {t["ctrl_border"]};
    border-radius: 5px;
    padding: 2px 4px;
    min-height: 18px;
}}
QDialog QPushButton:hover, QPushButton#slideSecondary:hover,
#AssistantPane QPushButton:hover, #RibbonGroupCard QPushButton:hover, #SorterPane QPushButton:hover {{
    border-color: {t["accent"]};
    background-color: {t["ribbon_hover"]};
}}
QPushButton#slidePrimary, QDialog QPushButton#slidePrimary, #AssistantPane QPushButton#slidePrimary {{
    background-color: {t["accent"]};
    color: {primary_fg};
    border: 1px solid {t["accent"]};
    border-radius: 6px;
    padding: 5px 12px;
    min-height: 22px;
    font-weight: 600;
}}
QPushButton#slidePrimary:hover, #AssistantPane QPushButton#slidePrimary:hover {{
    background-color: {t["accent_hover"]};
}}
#RibbonGroupCard QSpinBox {{
    padding: 2px 4px;
}}
QPushButton:disabled {{
    opacity: 0.48;
}}
"""
