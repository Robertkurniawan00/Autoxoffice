"""
AutoXword Fluent Themes & QSS Palettes (Microsoft Word 2024 Blue + Dark Studio Themes).
"""

from __future__ import annotations
from typing import Any, Dict, Optional
from PySide6.QtCore import QSize, Qt
from PySide6.QtGui import QColor, QPalette
from PySide6.QtWidgets import (
    QAbstractItemView, QComboBox, QStyle, QStyleOptionViewItem, QStyledItemDelegate, QWidget,
)


THEMES: Dict[str, Dict[str, str]] = {
    "obsidian_pro": {
        "label": "Obsidian Word (Dark)",
        "win_bg": "#0F172A", "win_fg": "#F1F5F9",
        "title_bg": "#0B1120", "title_fg": "#FFFFFF",
        "ribbon_bg": "#151E32", "ribbon_tab_bg": "#0F172A", "ribbon_border": "#26334D",
        "pane_bg": "#111827", "pane_fg": "#E2E8F0", "pane_border": "#26334D",
        "pane_card_bg": "#1A2334", "pane_muted": "#94A3B8",
        "popup_bg": "#1E293B", "popup_fg": "#F8FAFC", "popup_border": "#334155",
        "popup_sel_bg": "#2563EB", "popup_sel_fg": "#FFFFFF",
        "bubble_user_bg": "#1E293B", "bubble_ai_bg": "#172135", "bubble_ai_border": "#2563EB",
        "stage_bg": "#080D18", "input_bg": "#1E293B", "input_fg": "#F8FAFC",
        "accent": "#2563EB", "accent_hover": "#3B82F6", "accent_soft": "rgba(37, 99, 235, 0.22)",
        "status_bg": "#0B1120", "status_fg": "#CBD5E1",
        "paper_desk": "#090E1A", "ruler_bg": "#1E293B", "ruler_fg": "#94A3B8",
    },
    "word_blue": {
        "label": "Microsoft Word Blue (Light)",
        "win_bg": "#F3F6FA", "win_fg": "#0F172A",
        "title_bg": "#185ABD", "title_fg": "#FFFFFF",
        "ribbon_bg": "#FFFFFF", "ribbon_tab_bg": "#F1F5F9", "ribbon_border": "#CBD5E1",
        "pane_bg": "#F8FAFC", "pane_fg": "#1E293B", "pane_border": "#CBD5E1",
        "pane_card_bg": "#FFFFFF", "pane_muted": "#64748B",
        "popup_bg": "#FFFFFF", "popup_fg": "#0F172A", "popup_border": "#CBD5E1",
        "popup_sel_bg": "#DBEAFE", "popup_sel_fg": "#1E3A8A",
        "bubble_user_bg": "#EFF6FF", "bubble_ai_bg": "#FFFFFF", "bubble_ai_border": "#93C5FD",
        "stage_bg": "#E2E8F0", "input_bg": "#FFFFFF", "input_fg": "#0F172A",
        "accent": "#185ABD", "accent_hover": "#1D4ED8", "accent_soft": "#DBEAFE",
        "status_bg": "#185ABD", "status_fg": "#FFFFFF",
        "paper_desk": "#E2E8F0", "ruler_bg": "#F1F5F9", "ruler_fg": "#475569",
    },
    "slate_gray": {
        "label": "Classic Slate (Dark)",
        "win_bg": "#1F2937", "win_fg": "#F3F4F6",
        "title_bg": "#111827", "title_fg": "#FFFFFF",
        "ribbon_bg": "#273244", "ribbon_tab_bg": "#1F2937", "ribbon_border": "#374151",
        "pane_bg": "#1E2736", "pane_fg": "#E5E7EB", "pane_border": "#374151",
        "pane_card_bg": "#283345", "pane_muted": "#9CA3AF",
        "popup_bg": "#2B3544", "popup_fg": "#F9FAFB", "popup_border": "#4B5563",
        "popup_sel_bg": "#3B82F6", "popup_sel_fg": "#FFFFFF",
        "bubble_user_bg": "#2B3544", "bubble_ai_bg": "#1E2B3E", "bubble_ai_border": "#3B82F6",
        "stage_bg": "#111827", "input_bg": "#374151", "input_fg": "#F9FAFB",
        "accent": "#3B82F6", "accent_hover": "#60A5FA", "accent_soft": "rgba(59, 130, 246, 0.2)",
        "status_bg": "#185ABD", "status_fg": "#FFFFFF",
        "paper_desk": "#111827", "ruler_bg": "#374151", "ruler_fg": "#D1D5DB",
    },
    "nordic_navy": {
        "label": "Nordic Frost (Dark)",
        "win_bg": "#1A2232", "win_fg": "#ECEFF4",
        "title_bg": "#131926", "title_fg": "#ECEFF4",
        "ribbon_bg": "#222C3F", "ribbon_tab_bg": "#1A2232", "ribbon_border": "#334155",
        "pane_bg": "#1D2637", "pane_fg": "#E5E9F0", "pane_border": "#334155",
        "pane_card_bg": "#253044", "pane_muted": "#94A3B8",
        "popup_bg": "#242F44", "popup_fg": "#ECEFF4", "popup_border": "#475569",
        "popup_sel_bg": "#0284C7", "popup_sel_fg": "#FFFFFF",
        "bubble_user_bg": "#253044", "bubble_ai_bg": "#1A283B", "bubble_ai_border": "#38BDF8",
        "stage_bg": "#111724", "input_bg": "#2B364B", "input_fg": "#ECEFF4",
        "accent": "#38BDF8", "accent_hover": "#7DD3FC", "accent_soft": "rgba(56, 189, 248, 0.18)",
        "status_bg": "#0F172A", "status_fg": "#BAE6FD",
        "paper_desk": "#131926", "ruler_bg": "#2B364B", "ruler_fg": "#94A3B8",
    },
    "emerald_focus": {
        "label": "Parchment Paper (Light)",
        "win_bg": "#F4F6F5", "win_fg": "#111827",
        "title_bg": "#065F46", "title_fg": "#FFFFFF",
        "ribbon_bg": "#FFFFFF", "ribbon_tab_bg": "#ECFDF5", "ribbon_border": "#D1D5DB",
        "pane_bg": "#FAFAFA", "pane_fg": "#1F2937", "pane_border": "#D1D5DB",
        "pane_card_bg": "#FFFFFF", "pane_muted": "#6B7280",
        "popup_bg": "#FFFFFF", "popup_fg": "#111827", "popup_border": "#CBD5E1",
        "popup_sel_bg": "#D1FAE5", "popup_sel_fg": "#065F46",
        "bubble_user_bg": "#ECFDF5", "bubble_ai_bg": "#FFFFFF", "bubble_ai_border": "#6EE7B7",
        "stage_bg": "#E5E7EB", "input_bg": "#FFFFFF", "input_fg": "#111827",
        "accent": "#059669", "accent_hover": "#10B981", "accent_soft": "#D1FAE5",
        "status_bg": "#065F46", "status_fg": "#FFFFFF",
        "paper_desk": "#E5E7EB", "ruler_bg": "#F3F4F6", "ruler_fg": "#4B5563",
    },
}

THEME_ORDER = ["obsidian_pro", "word_blue", "slate_gray", "nordic_navy", "emerald_focus"]


def get_theme_tokens(theme_id: str) -> Dict[str, str]:
    return THEMES.get(theme_id, THEMES["obsidian_pro"])


class _ThemedComboDelegate(QStyledItemDelegate):
    """Paints QComboBox / QCompleter popup items explicitly so header colors never bleed into popups."""

    def __init__(self, parent: Optional[QWidget] = None, theme_id: str = "obsidian_pro"):
        super().__init__(parent)
        self.theme_id = theme_id

    def sizeHint(self, option: QStyleOptionViewItem, index: Any) -> QSize:
        sz = super().sizeHint(option, index)
        return QSize(sz.width() + 18, max(26, sz.height()))

    def paint(self, painter, option: QStyleOptionViewItem, index: Any) -> None:
        t = get_theme_tokens(self.theme_id)
        selected = bool(option.state & (QStyle.StateFlag.State_Selected | QStyle.StateFlag.State_MouseOver))
        bg = QColor(t["popup_sel_bg"] if selected else t["popup_bg"])
        fg = QColor(t["popup_sel_fg"] if selected else t["popup_fg"])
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
    """Force explicit popup background/text palette and item delegate on any dropdown QAbstractItemView."""
    if view is None:
        return
    t = get_theme_tokens(theme_id)
    dlg = view.itemDelegate()
    if isinstance(dlg, _ThemedComboDelegate):
        dlg.theme_id = theme_id
    else:
        view.setItemDelegate(_ThemedComboDelegate(view, theme_id))

    pal = QPalette()
    bg = QColor(t["popup_bg"])
    fg = QColor(t["popup_fg"])
    sel_bg = QColor(t["popup_sel_bg"])
    sel_fg = QColor(t["popup_sel_fg"])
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
        f"QAbstractItemView {{ background-color: {t['popup_bg']}; color: {t['popup_fg']}; "
        f"border: 1px solid {t['popup_border']}; outline: none; }}"
    )


def apply_combo_theme(cmb: QComboBox, theme_id: str) -> None:
    """Apply _ThemedComboDelegate and high-contrast popup palette to a QComboBox."""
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
            f"background-color: {t['popup_bg']}; color: {t['popup_fg']}; border: 1px solid {t['popup_border']};"
        )


def build_word_palette(theme_id: str) -> QPalette:
    t = get_theme_tokens(theme_id)
    pal = QPalette()
    win_bg = QColor(t["win_bg"])
    win_fg = QColor(t["win_fg"])
    base = QColor(t["popup_bg"])
    muted = QColor(t["pane_muted"])
    sel_bg = QColor(t["popup_sel_bg"])
    sel_fg = QColor(t["popup_sel_fg"])
    for grp in (QPalette.ColorGroup.Active, QPalette.ColorGroup.Inactive, QPalette.ColorGroup.Disabled):
        fg = muted if grp == QPalette.ColorGroup.Disabled else win_fg
        pal.setColor(grp, QPalette.ColorRole.Window, win_bg)
        pal.setColor(grp, QPalette.ColorRole.WindowText, fg)
        pal.setColor(grp, QPalette.ColorRole.Base, base)
        pal.setColor(grp, QPalette.ColorRole.AlternateBase, QColor(t["pane_card_bg"]))
        pal.setColor(grp, QPalette.ColorRole.ToolTipBase, base)
        pal.setColor(grp, QPalette.ColorRole.ToolTipText, QColor(t["popup_fg"]))
        pal.setColor(grp, QPalette.ColorRole.Text, QColor(t["popup_fg"]) if grp != QPalette.ColorGroup.Disabled else muted)
        pal.setColor(grp, QPalette.ColorRole.Button, QColor(t["ribbon_bg"]))
        pal.setColor(grp, QPalette.ColorRole.ButtonText, fg)
        pal.setColor(grp, QPalette.ColorRole.BrightText, QColor("#FFFFFF"))
        pal.setColor(grp, QPalette.ColorRole.Highlight, sel_bg)
        pal.setColor(grp, QPalette.ColorRole.HighlightedText, sel_fg)
        pal.setColor(grp, QPalette.ColorRole.PlaceholderText, muted)
    return pal


def build_word_qss(theme_id: str) -> str:
    t = get_theme_tokens(theme_id)
    return f"""
    QMainWindow, QDialog {{
        background: {t['win_bg']};
        color: {t['win_fg']};
        font-family: 'Segoe UI', 'Inter', sans-serif;
        font-size: 9pt;
    }}
    QWidget {{ color: {t['win_fg']}; }}
    QWidget#TopTitleBar {{
        background: {t['title_bg']};
        color: {t['title_fg']};
        border-bottom: 1px solid {t['ribbon_border']};
    }}
    QWidget#TopTitleBar QLabel {{ color: {t['title_fg']}; }}
    QWidget#TopTitleBar QPushButton, QWidget#TopTitleBar QToolButton {{
        background: rgba(255,255,255,0.10);
        color: {t['title_fg']};
        border: 1px solid rgba(255,255,255,0.16);
        border-radius: 5px;
        padding: 3px 7px;
    }}
    QWidget#TopTitleBar QPushButton:hover, QWidget#TopTitleBar QToolButton:hover {{
        background: rgba(255,255,255,0.20);
    }}
    QWidget#TopTitleBar QLineEdit, QWidget#TopTitleBar QComboBox {{
        background: rgba(255,255,255,0.12);
        color: {t['title_fg']};
        border: 1px solid rgba(255,255,255,0.22);
        border-radius: 5px;
        padding: 3px 7px;
    }}
    QWidget#RibbonTabStrip {{
        background: {t['ribbon_tab_bg']};
        border-bottom: 1px solid {t['ribbon_border']};
    }}
    QPushButton#FileTabBtn {{
        background: {t['accent']};
        color: #FFFFFF;
        font-weight: 700;
        border: none;
        border-radius: 4px;
        padding: 4px 12px;
    }}
    QPushButton#FileTabBtn:hover {{ background: {t['accent_hover']}; }}
    QPushButton#RibbonTabBtn {{
        background: transparent;
        border: none;
        border-bottom: 2px solid transparent;
        padding: 4px 9px;
        font-weight: 500;
    }}
    QPushButton#RibbonTabBtn:hover {{ background: {t['accent_soft']}; border-radius: 4px; }}
    QPushButton#RibbonTabBtn:checked {{
        border-bottom: 2px solid {t['accent']};
        color: {t['accent']};
        font-weight: 700;
    }}
    QWidget#RibbonPages {{
        background: {t['ribbon_bg']};
        border-bottom: 1px solid {t['ribbon_border']};
    }}
    QFrame#RibbonGroup {{
        background: transparent;
        border: 1px solid {t['ribbon_border']};
        border-radius: 6px;
    }}
    QToolButton#RibbonBtn {{
        background: transparent;
        border: 1px solid transparent;
        border-radius: 5px;
        padding: 2px 5px;
    }}
    QToolButton#RibbonBtn:hover {{
        background: {t['accent_soft']};
        border: 1px solid {t['accent']};
    }}
    QToolButton#RibbonBtn:checked {{
        background: {t['accent']};
        color: #FFFFFF;
    }}
    QWidget#NavPane, QWidget#AssistantPane {{
        background: {t['pane_bg']};
        border-color: {t['pane_border']};
    }}
    QWidget#WordStatusBar {{
        background: {t['status_bg']};
        color: {t['status_fg']};
    }}
    QWidget#WordStatusBar QLabel, QWidget#WordStatusBar QPushButton {{
        color: {t['status_fg']};
        background: transparent;
        border: none;
        padding: 2px 6px;
    }}
    QWidget#WordStatusBar QPushButton:checked {{
        background: rgba(255,255,255,0.22);
        border-radius: 3px;
        font-weight: 700;
    }}
    QLineEdit, QPlainTextEdit, QComboBox, QSpinBox, QDoubleSpinBox {{
        background: {t['input_bg']};
        color: {t['input_fg']};
        border: 1px solid {t['pane_border']};
        border-radius: 5px;
        padding: 3px 6px;
    }}
    QComboBox QAbstractItemView,
    QWidget#TopTitleBar QComboBox QAbstractItemView {{
        background-color: {t['popup_bg']};
        color: {t['popup_fg']};
        border: 1px solid {t['popup_border']};
        border-radius: 4px;
        padding: 3px;
        outline: none;
        selection-background-color: {t['popup_sel_bg']};
        selection-color: {t['popup_sel_fg']};
    }}
    QComboBox QAbstractItemView::item,
    QWidget#TopTitleBar QComboBox QAbstractItemView::item {{
        min-height: 24px;
        padding: 3px 10px;
        background-color: {t['popup_bg']};
        color: {t['popup_fg']};
    }}
    QComboBox QAbstractItemView::item:hover,
    QComboBox QAbstractItemView::item:selected,
    QWidget#TopTitleBar QComboBox QAbstractItemView::item:hover,
    QWidget#TopTitleBar QComboBox QAbstractItemView::item:selected {{
        background-color: {t['popup_sel_bg']};
        color: {t['popup_sel_fg']};
    }}
    QMenu {{
        background-color: {t['popup_bg']};
        color: {t['popup_fg']};
        border: 1px solid {t['popup_border']};
        border-radius: 6px;
        padding: 4px;
    }}
    QMenu::item {{
        padding: 6px 20px 6px 12px;
        color: {t['popup_fg']};
        border-radius: 4px;
    }}
    QMenu::item:selected {{
        background-color: {t['popup_sel_bg']};
        color: {t['popup_sel_fg']};
    }}
    QToolTip {{
        background-color: {t['popup_bg']};
        color: {t['popup_fg']};
        border: 1px solid {t['popup_border']};
        border-radius: 4px;
        padding: 4px 8px;
    }}
    QListWidget, QTreeWidget {{
        background-color: {t['input_bg']};
        color: {t['input_fg']};
        border: 1px solid {t['pane_border']};
        border-radius: 4px;
    }}
    QFrame#AiConfigSummaryBar {{
        background-color: {t['pane_card_bg']};
        border: 1px solid {t['pane_border']};
        border-radius: 6px;
    }}
    QFrame[aiBubble="user"] {{
        background-color: {t['bubble_user_bg']};
        border: 1px solid {t['pane_border']};
        border-radius: 8px;
    }}
    QFrame[aiBubble="assistant"] {{
        background-color: {t['bubble_ai_bg']};
        border: 1px solid {t['bubble_ai_border']};
        border-radius: 8px;
    }}
    QLabel[bubbleSender="user"] {{ color: {t['pane_muted']}; font-weight: 700; font-size: 8pt; }}
    QLabel[bubbleSender="assistant"] {{ color: {t['accent']}; font-weight: 700; font-size: 8pt; }}
    QLabel[bubbleBody="true"] {{ color: {t['pane_fg']}; font-size: 9pt; }}
    QPushButton {{
        background: {t['ribbon_bg']};
        border: 1px solid {t['pane_border']};
        border-radius: 5px;
        padding: 5px 10px;
    }}
    QPushButton:hover {{ border-color: {t['accent']}; background: {t['accent_soft']}; }}
    QPushButton#wordPrimary {{
        background: {t['accent']};
        color: #FFFFFF;
        font-weight: 600;
        border: none;
    }}
    QPushButton#wordPrimary:hover {{ background: {t['accent_hover']}; }}
    QTabWidget::pane {{ border: 1px solid {t['pane_border']}; background: {t['pane_bg']}; }}
    QTabBar::tab {{
        background: {t['ribbon_tab_bg']};
        padding: 5px 10px;
        border-top-left-radius: 4px;
        border-top-right-radius: 4px;
        margin-right: 2px;
    }}
    QTabBar::tab:selected {{ background: {t['accent']}; color: #FFFFFF; font-weight: 600; }}
    QScrollArea {{ border: none; background: transparent; }}
    """
