"""
AutoXsheet Fluent Title Bar, 10-Tab Ribbon, Collapsible Ribbon Card, and Formula Bar.
Tabs: File | Home | Insert | Draw | Page Layout | Formulas | Data | Review | View | Help | Automate
Zero dead controls, zero emojis.
"""

from __future__ import annotations
from typing import Callable, Dict, List, Optional, Tuple
import shiboken6
from PySide6.QtCore import QEvent, QSize, Qt, Signal
from PySide6.QtGui import QColor, QFont, QFontDatabase, QFontMetrics, QIcon, QKeyEvent, QPainter, QPixmap
from PySide6.QtWidgets import (
    QCheckBox, QColorDialog, QComboBox, QCompleter, QFrame, QGridLayout, QHBoxLayout, QLabel,
    QLineEdit, QMenu, QPushButton, QScrollArea, QSizePolicy, QStackedWidget, QStyle,
    QStyleOptionViewItem, QStyledItemDelegate, QToolButton,
    QVBoxLayout, QWidget, QWidgetAction
)

from .excel_icons import list_icon_packs, make_excel_icon, set_active_icon_theme
from .excel_styles import (
    THEME_META, get_theme_tokens, is_dark_theme, is_header_dark,
    list_theme_packs, resolve_theme_key,
)
from engine.formula_kb import FUNCTION_KB
from engine.i18n import SUPPORTED_LANGUAGES, tr


def _make_theme_swatch_icon(swatches: Tuple[str, str, str]) -> QIcon:
    pm = QPixmap(36, 14)
    pm.fill(Qt.GlobalColor.transparent)
    p = QPainter(pm)
    p.setRenderHint(QPainter.RenderHint.Antialiasing, True)
    for i, hex_col in enumerate(swatches[:3]):
        p.setPen(QColor(255, 255, 255, 110))
        p.setBrush(QColor(hex_col))
        p.drawEllipse(i * 10 + 1, 1, 11, 11)
    p.end()
    return QIcon(pm)


class _TitleComboDelegate(QStyledItemDelegate):
    """Paints QComboBox popup items using explicit theme tokens so parent titlebar white text never bleeds into light popups."""

    def __init__(self, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.theme_name: str = "obsidian_pro"

    def sizeHint(self, option: QStyleOptionViewItem, index) -> QSize:
        sz = super().sizeHint(option, index)
        return QSize(sz.width() + 16, max(26, sz.height()))

    def paint(self, painter, option: QStyleOptionViewItem, index) -> None:
        t = get_theme_tokens(self.theme_name)
        selected = bool(option.state & (QStyle.StateFlag.State_Selected | QStyle.StateFlag.State_MouseOver))
        bg = QColor(t["popup_sel_bg"] if selected else t["popup_bg"])
        fg = QColor(t["popup_sel_fg"] if selected else t["popup_fg"])
        painter.save()
        painter.fillRect(option.rect, bg)
        painter.setPen(fg)
        painter.setFont(option.font)
        painter.drawText(
            option.rect.adjusted(10, 0, -10, 0),
            int(Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft),
            str(index.data() or ""),
        )
        painter.restore()


OFFICE_SWATCHES = [
    ("#FFFFFF", "White"),
    ("#000000", "Black"),
    ("#107C41", "Excel Green"),
    ("#D2E8DC", "Soft Green"),
    ("#0078D4", "Office Blue"),
    ("#DBEAFE", "Soft Blue"),
    ("#FACC15", "Yellow"),
    ("#FEF08A", "Soft Yellow"),
    ("#D97706", "Orange"),
    ("#FFEDD5", "Soft Orange"),
    ("#C42B1C", "Red"),
    ("#FEE2E2", "Soft Red"),
    ("#744DA9", "Purple"),
    ("#F3F2F1", "Light Gray"),
]


def _sep() -> QFrame:
    f = QFrame()
    f.setProperty("ribbonSep", True)
    f.setFrameShape(QFrame.Shape.VLine)
    return f


def _make_group(title: str, content_widget: QWidget) -> QWidget:
    box = QWidget()
    lay = QVBoxLayout(box)
    lay.setContentsMargins(5, 2, 5, 2)
    lay.setSpacing(2)
    lay.addWidget(content_widget, 1)
    lbl = QLabel(title)
    lbl.setProperty("ribbonGroupLabel", True)
    lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
    lay.addWidget(lbl, 0)
    return box


def _wrap_ribbon_tab(inner: QWidget) -> QScrollArea:
    sa = QScrollArea()
    sa.setWidgetResizable(True)
    sa.setFrameShape(QFrame.Shape.NoFrame)
    sa.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
    sa.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)
    sa.setStyleSheet("QScrollArea, QScrollArea > QWidget > QWidget { background: transparent; }")
    sa.setWidget(inner)
    return sa


def _make_color_swatch_menu(parent: QWidget, allow_clear: bool, on_pick: Callable[[Optional[str]], None]) -> QMenu:
    menu = QMenu(parent)
    panel = QWidget()
    pl = QVBoxLayout(panel)
    pl.setContentsMargins(8, 8, 8, 8)
    pl.setSpacing(6)

    lbl = QLabel("Theme Colors")
    lbl.setStyleSheet("font-size: 10px; font-weight: 600;")
    pl.addWidget(lbl)

    grid = QGridLayout()
    grid.setSpacing(4)
    for idx, (hex_col, name) in enumerate(OFFICE_SWATCHES):
        b = QToolButton()
        b.setFixedSize(22, 22)
        b.setToolTip(name)
        b.setStyleSheet(
            f"QToolButton {{ background-color: {hex_col}; border: 1px solid #8A8886; border-radius: 3px; }}"
            f"QToolButton:hover {{ border: 2px solid #21A366; }}"
        )
        b.clicked.connect(lambda _=False, c=hex_col, m=menu: (m.close(), on_pick(c)))
        grid.addWidget(b, idx // 7, idx % 7)
    pl.addLayout(grid)

    if allow_clear:
        b_none = QPushButton("No Fill")
        b_none.setProperty("excelSecondary", True)
        b_none.clicked.connect(lambda _=False, m=menu: (m.close(), on_pick(None)))
        pl.addWidget(b_none)

    b_more = QPushButton("More Colors...")
    b_more.setProperty("excelSecondary", True)

    def pick_custom():
        menu.close()
        from PySide6.QtGui import QColor
        col = QColorDialog.getColor(QColor("#107C41"), parent, "Pick Color")
        if col.isValid():
            on_pick(col.name())

    b_more.clicked.connect(pick_custom)
    pl.addWidget(b_more)

    wa = QWidgetAction(menu)
    wa.setDefaultWidget(panel)
    menu.addAction(wa)
    return menu


class ExcelTitleAndRibbon(QWidget):
    """AutoXsheet Top Title Bar + QAT + Search + 10 Ribbon Tabs + Collapsible Card."""

    commandTriggered = Signal(str, object)
    fileTabClicked = Signal()

    def __init__(self, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self._lang: str = "id"
        self._i18n_groups: List[Tuple[str, QLabel]] = []
        self._addin_buttons: Dict[str, List[QToolButton]] = {}
        self._tab_buttons: List[Tuple[str, QPushButton]] = []
        self._icon_btns: List[Tuple[QToolButton, str, int, bool]] = []  # (btn, icon_kind, px, follow_theme)
        self._draw_btns: Dict[str, QToolButton] = {}
        self._ribbon_collapsed = False
        self._on_dark = True
        self._last_fill_color: Optional[str] = "#FEF08A"
        self._last_font_color: str = "#C42B1C"

        root = QVBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)

        root.addWidget(self._build_title_bar())
        root.addWidget(self._build_tab_strip())
        root.addWidget(self._build_ribbon_container())

    def _grp(self, key: str, content: QWidget) -> QWidget:
        title = tr(self._lang, key)
        box = _make_group(title, content)
        for lbl in box.findChildren(QLabel):
            if lbl.text() == title:
                self._i18n_groups.append((key, lbl))
                break
        return box

    def _reg_icon(self, btn: QToolButton, icon_kind: str, px: int, follow_theme: bool = True) -> None:
        on_dark = self._on_dark if follow_theme else True
        btn.setIcon(make_excel_icon(icon_kind, px, on_dark=on_dark))
        btn.setIconSize(QSize(px, px))
        self._icon_btns.append((btn, icon_kind, px, follow_theme))

    @staticmethod
    def _measure_lines_width(widget: QWidget, text: str) -> int:
        f = QFont(widget.font())
        f.setPixelSize(12)
        fm = QFontMetrics(f)
        lines = (text or "").splitlines() or [""]
        return max(fm.horizontalAdvance(ln) for ln in lines)

    def _large_btn(self, text: str, icon_kind: str, tooltip: str = "", checkable: bool = False) -> QToolButton:
        btn = QToolButton()
        btn.setText(text)
        self._reg_icon(btn, icon_kind, 22, True)
        btn.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextUnderIcon)
        btn.setProperty("largeRibbonBtn", True)
        min_w = max(58, self._measure_lines_width(btn, text) + 22)
        btn.setMinimumSize(min_w, 66)
        btn.setCheckable(checkable)
        if tooltip:
            btn.setToolTip(tooltip)
        return btn

    def _small_btn(self, text: str, icon_kind: Optional[str] = None, tooltip: str = "", checkable: bool = False) -> QToolButton:
        btn = QToolButton()
        btn.setText(text)
        if icon_kind:
            self._reg_icon(btn, icon_kind, 15, True)
            btn.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextBesideIcon if text else Qt.ToolButtonStyle.ToolButtonIconOnly)
        if text:
            extra = 20 + (18 if icon_kind else 0)
            btn.setMinimumWidth(max(24, self._measure_lines_width(btn, text) + extra))
        btn.setCheckable(checkable)
        btn.setMinimumHeight(23)
        if tooltip:
            btn.setToolTip(tooltip)
        return btn

    def _menu_btn(self, text: str, icon_kind: str, tip: str, entries: List[Tuple[str, str, object]]) -> QToolButton:
        btn = self._large_btn(text, icon_kind, tip)
        btn.setPopupMode(QToolButton.ToolButtonPopupMode.InstantPopup)
        btn.setMinimumWidth(max(66, self._measure_lines_width(btn, text) + 32))
        menu = QMenu(btn)
        for lbl, cmd, arg in entries:
            if lbl == "---":
                menu.addSeparator()
                continue
            act = menu.addAction(lbl)
            act.triggered.connect(lambda _=False, c=cmd, a=arg: self._emit(c, a))
        btn.setMenu(menu)
        return btn

    def _small_menu_btn(
        self,
        text: str,
        icon_kind: str,
        tip: str,
        entries: List[Tuple[str, str, object]],
        default_cmd: Optional[Tuple[str, object]] = None,
    ) -> QToolButton:
        btn = self._small_btn(text, icon_kind, tip)
        if default_cmd is not None:
            btn.setPopupMode(QToolButton.ToolButtonPopupMode.MenuButtonPopup)
            btn.clicked.connect(lambda _=False, c=default_cmd[0], a=default_cmd[1]: self._emit(c, a))
            arrow_w = 16
        else:
            btn.setPopupMode(QToolButton.ToolButtonPopupMode.InstantPopup)
            arrow_w = 12
        if text:
            btn.setMinimumWidth(max(btn.minimumWidth(), self._measure_lines_width(btn, text) + 14 + 18 + arrow_w))
        menu = QMenu(btn)
        for lbl, cmd, arg in entries:
            if lbl == "---":
                menu.addSeparator()
                continue
            act = menu.addAction(lbl)
            act.triggered.connect(lambda _=False, c=cmd, a=arg: self._emit(c, a))
        btn.setMenu(menu)
        return btn

    def apply_theme(self, theme_name: str, icon_pack: Optional[str] = None) -> None:
        key = resolve_theme_key(theme_name)
        set_active_icon_theme(key, icon_pack)
        self._on_dark = is_dark_theme(key)
        hdr_dark = is_header_dark(key)
        t = get_theme_tokens(key)
        if hasattr(self, "lbl_logo"):
            self.lbl_logo.setPixmap(make_excel_icon("excel_logo", 22).pixmap(22, 22))
        if hasattr(self, "_lang_delegate"):
            self._lang_delegate.theme_name = key
            v = self.cmb_lang.view()
            v.setStyleSheet(f"QListView {{ background-color: {t['popup_bg']}; border: 1px solid {t['popup_border']}; padding: 2px; }}")
            v.viewport().update()
        for btn, kind, px, follow in self._icon_btns:
            if shiboken6.isValid(btn):
                btn.setIcon(make_excel_icon(kind, px, on_dark=(self._on_dark if follow else hdr_dark)))
        if hasattr(self, "btn_autosave"):
            self.btn_autosave.setStyleSheet(
                f"QToolButton {{ background: {t['title_subtle_bg']}; color: {t['title_fg']}; "
                f"border: 1px solid {t['title_subtle_border']}; border-radius: 10px; padding: 2px 10px; font-size: 11px; }}"
                f"QToolButton:checked {{ background: {t['accent']}; color: #FFFFFF; border-color: {t['accent']}; font-weight: 700; }}"
            )
        if hasattr(self, "btn_toggle_pane"):
            self.btn_toggle_pane.setStyleSheet(
                f"QToolButton {{ background: {t['title_subtle_bg']}; color: {t['title_fg']}; border-radius: 6px; padding: 3px 10px; font-weight: 600; font-size: 11px; }}"
                f"QToolButton:checked {{ background: {t['accent']}; color: #FFFFFF; }}"
            )
        if hasattr(self, "btn_collapse"):
            self.btn_collapse.setStyleSheet(f"color: {t['tab_fg']}; border: none; padding: 2px 8px; font-weight: 600; font-size: 11px;")
        if hasattr(self, "btn_theme_toggle"):
            meta = THEME_META[key]
            self.btn_theme_toggle.setText(meta["label"])
            self.btn_theme_toggle.setMinimumWidth(self.btn_theme_toggle.sizeHint().width() + 4)
            self.btn_theme_toggle.setToolTip(f"Active ThemePack: {meta['label']} ({meta['mode']}) — click to switch")
            self.btn_theme_toggle.setStyleSheet(
                f"QToolButton {{ background: {t['title_subtle_bg']}; color: {t['title_fg']}; "
                f"border: 1px solid {t['title_subtle_border']}; border-radius: 6px; padding: 3px 9px; font-size: 11px; font-weight: 600; }}"
                f"QToolButton:hover {{ background: {t['title_subtle_hover']}; }}"
            )
        if hasattr(self, "cmb_theme_pl"):
            self.cmb_theme_pl.blockSignals(True)
            idx = self.cmb_theme_pl.findData(key)
            if idx >= 0:
                self.cmb_theme_pl.setCurrentIndex(idx)
            self.cmb_theme_pl.blockSignals(False)

    # ------------------------------------------------------------------
    # TITLE BAR + QAT + SEARCH
    # ------------------------------------------------------------------
    def _build_title_bar(self) -> QWidget:
        bar = QWidget()
        bar.setObjectName("ExcelTitleBar")
        bar.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)
        bar.setFixedHeight(38)
        lay = QHBoxLayout(bar)
        lay.setContentsMargins(10, 4, 10, 4)
        lay.setSpacing(6)

        self.lbl_logo = QLabel()
        self.lbl_logo.setPixmap(make_excel_icon("excel_logo", 22).pixmap(22, 22))
        lay.addWidget(self.lbl_logo)

        self.btn_autosave = QToolButton()
        self.btn_autosave.setText("AutoSave: Off")
        self.btn_autosave.setCheckable(True)
        self.btn_autosave.setSizePolicy(QSizePolicy.Policy.Fixed, QSizePolicy.Policy.Fixed)
        self.btn_autosave.setStyleSheet(
            "QToolButton { background: rgba(255,255,255,0.14); color: #FFFFFF; border-radius: 10px; padding: 2px 10px; font-size: 11px; }"
            "QToolButton:checked { background: #21A366; color: #FFFFFF; font-weight: 700; }"
        )
        self.btn_autosave.toggled.connect(self._on_autosave_toggled)
        lay.addWidget(self.btn_autosave)

        for icon_k, tip, cmd in [
            ("save", "Save (Ctrl+S)", "save"),
            ("undo", "Undo (Ctrl+Z)", "undo"),
            ("redo", "Redo (Ctrl+Y)", "redo"),
            ("open", "Open Workbook (Ctrl+O)", "open"),
            ("new_doc", "New Blank Workbook (Ctrl+N)", "new"),
        ]:
            b = QToolButton()
            self._reg_icon(b, icon_k, 16, follow_theme=False)
            b.setToolTip(tip)
            b.clicked.connect(lambda _=False, c=cmd: self._emit(c))
            lay.addWidget(b)

        self.lbl_doc_title = QLabel("Book1.xlsx - AutoXsheet")
        self.lbl_doc_title.setFont(QFont("Segoe UI", 10, QFont.Weight.DemiBold))
        self.lbl_doc_title.setContentsMargins(8, 0, 8, 0)
        self.lbl_doc_title.setSizePolicy(QSizePolicy.Policy.Preferred, QSizePolicy.Policy.Preferred)
        self.lbl_doc_title.setMinimumWidth(140)
        self.lbl_doc_title.setMaximumWidth(260)
        lay.addWidget(self.lbl_doc_title)

        lay.addSpacing(6)
        self.txt_search = QLineEdit()
        self.txt_search.setObjectName("MicrosoftSearchBox")
        self.txt_search.setPlaceholderText("Cari perintah / ketik tujuan rumus...")
        self.txt_search.setMinimumWidth(110)
        self.txt_search.setMaximumWidth(460)
        self.txt_search.returnPressed.connect(
            lambda: self._emit("search_goal", self.txt_search.text())
        )
        lay.addWidget(self.txt_search, 1)
        lay.addSpacing(6)

        self.cmb_lang = QComboBox()
        self.cmb_lang.setObjectName("TitleLangCombo")
        self._lang_delegate = _TitleComboDelegate(self.cmb_lang)
        self.cmb_lang.setItemDelegate(self._lang_delegate)
        for code, label in SUPPORTED_LANGUAGES:
            self.cmb_lang.addItem(label, code)
        self.cmb_lang.setFixedWidth(104)
        self.cmb_lang.currentIndexChanged.connect(
            lambda _i: self._emit("set_language", self.cmb_lang.currentData())
        )
        lay.addWidget(self.cmb_lang)

        self.btn_theme_toggle = QToolButton()
        self._reg_icon(self.btn_theme_toggle, "theme", 15, follow_theme=False)
        self.btn_theme_toggle.setText("Obsidian Pro")
        self.btn_theme_toggle.setSizePolicy(QSizePolicy.Policy.Fixed, QSizePolicy.Policy.Fixed)
        self.btn_theme_toggle.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextBesideIcon)
        self.btn_theme_toggle.setPopupMode(QToolButton.ToolButtonPopupMode.InstantPopup)
        theme_menu = QMenu(self.btn_theme_toggle)
        for tid, tlabel, tmode, swatches in list_theme_packs():
            act = theme_menu.addAction(_make_theme_swatch_icon(swatches), f"{tlabel}  ({tmode})")
            act.triggered.connect(lambda _=False, k=tid: self._emit("set_theme", k))
        theme_menu.addSeparator()
        icon_sub = theme_menu.addMenu("Icon ThemePack")
        act_auto_ic = icon_sub.addAction("Auto (Ikut Tema UI)")
        act_auto_ic.triggered.connect(lambda _=False: self._emit("set_icon_pack", "auto"))
        for pid, pname, pacc in list_icon_packs():
            act_ic = icon_sub.addAction(_make_theme_swatch_icon((pacc, pacc, pacc)), pname)
            act_ic.triggered.connect(lambda _=False, p=pid: self._emit("set_icon_pack", p))
        self.btn_theme_toggle.setMenu(theme_menu)
        lay.addWidget(self.btn_theme_toggle)

        self.btn_fullscreen = QToolButton()
        self._reg_icon(self.btn_fullscreen, "fullscreen", 16, follow_theme=False)
        self.btn_fullscreen.setToolTip("Full Screen Mode (F11)")
        self.btn_fullscreen.setCheckable(True)
        self.btn_fullscreen.clicked.connect(lambda chk: self._emit("fullscreen", chk))
        lay.addWidget(self.btn_fullscreen)

        self.btn_toggle_pane = QToolButton()
        self.btn_toggle_pane.setText("Asisten")
        self.btn_toggle_pane.setCheckable(True)
        self.btn_toggle_pane.setChecked(True)
        self.btn_toggle_pane.setStyleSheet(
            "QToolButton { background: #107C41; color: #FFFFFF; border-radius: 5px; padding: 3px 10px; font-weight: 600; font-size: 11px; }"
            "QToolButton:checked { background: #21A366; }"
        )
        self.btn_toggle_pane.clicked.connect(lambda chk: self._emit("task_pane_vis", chk))
        lay.addWidget(self.btn_toggle_pane)

        return bar

    # ------------------------------------------------------------------
    # TAB STRIP (1:1 Excel 2024 Tab Order)
    # ------------------------------------------------------------------
    def _build_tab_strip(self) -> QWidget:
        strip = QWidget()
        strip.setObjectName("RibbonTabBar")
        strip.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)
        strip.setFixedHeight(28)
        lay = QHBoxLayout(strip)
        lay.setContentsMargins(10, 0, 10, 0)
        lay.setSpacing(2)

        self.btn_file = QPushButton("File")
        self.btn_file.setObjectName("FileTabBtn")
        self.btn_file.clicked.connect(self.fileTabClicked.emit)
        lay.addWidget(self.btn_file)

        tabs = [
            ("home", "Home", 0),
            ("insert", "Insert", 1),
            ("draw", "Draw", 2),
            ("page_layout", "Page Layout", 3),
            ("formulas", "Formulas", 4),
            ("data", "Data", 5),
            ("review", "Review", 6),
            ("view", "View", 7),
            ("help", "Help", 8),
            ("automate", "Automate", 9),
        ]
        for key, label, idx in tabs:
            btn = QPushButton(label)
            btn.setProperty("ribbonTab", True)
            btn.setProperty("activeTab", idx == 0)
            btn.clicked.connect(lambda _=False, i=idx: self.select_tab(i))
            lay.addWidget(btn)
            self._tab_buttons.append((key, btn))

        lay.addStretch()

        self.btn_collapse = QToolButton()
        self.btn_collapse.setText("Ringkas ^")
        self.btn_collapse.setToolTip("Collapse / Expand Ribbon")
        self.btn_collapse.clicked.connect(self._toggle_ribbon)
        lay.addWidget(self.btn_collapse)

        return strip

    def select_tab(self, idx: int) -> None:
        if self._ribbon_collapsed:
            self._toggle_ribbon()
        self.ribbon_stack.setCurrentIndex(idx)
        for i, (_lbl, btn) in enumerate(self._tab_buttons):
            btn.setProperty("activeTab", i == idx)
            btn.style().unpolish(btn)
            btn.style().polish(btn)

    def _toggle_ribbon(self) -> None:
        self._ribbon_collapsed = not self._ribbon_collapsed
        self.ribbon_container.setVisible(not self._ribbon_collapsed)
        self.btn_collapse.setText(tr(self._lang, "expand_rib" if self._ribbon_collapsed else "collapse_rib"))

    def _build_ribbon_container(self) -> QWidget:
        self.ribbon_container = QWidget()
        self.ribbon_container.setObjectName("RibbonContainer")
        self.ribbon_container.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)
        outer = QVBoxLayout(self.ribbon_container)
        outer.setContentsMargins(8, 4, 8, 5)

        card = QFrame()
        card.setObjectName("RibbonCard")
        card_lay = QVBoxLayout(card)
        card_lay.setContentsMargins(4, 2, 4, 2)

        self.ribbon_stack = QStackedWidget()
        self.ribbon_stack.setFixedHeight(128)
        self.ribbon_stack.addWidget(_wrap_ribbon_tab(self._build_home_tab()))         # 0
        self.ribbon_stack.addWidget(_wrap_ribbon_tab(self._build_insert_tab()))       # 1
        self.ribbon_stack.addWidget(_wrap_ribbon_tab(self._build_draw_tab()))         # 2
        self.ribbon_stack.addWidget(_wrap_ribbon_tab(self._build_page_layout_tab()))  # 3
        self.ribbon_stack.addWidget(_wrap_ribbon_tab(self._build_formulas_tab()))     # 4
        self.ribbon_stack.addWidget(_wrap_ribbon_tab(self._build_data_tab()))         # 5
        self.ribbon_stack.addWidget(_wrap_ribbon_tab(self._build_review_tab()))       # 6
        self.ribbon_stack.addWidget(_wrap_ribbon_tab(self._build_view_tab()))         # 7
        self.ribbon_stack.addWidget(_wrap_ribbon_tab(self._build_help_tab()))         # 8
        self.ribbon_stack.addWidget(_wrap_ribbon_tab(self._build_automate_tab()))     # 9
        card_lay.addWidget(self.ribbon_stack)

        outer.addWidget(card)
        return self.ribbon_container

    def _emit(self, cmd: str, arg: object = None) -> None:
        self.commandTriggered.emit(cmd, arg)

    # ------------------------------------------------------------------
    # TAB 0: HOME
    # ------------------------------------------------------------------
    def _build_home_tab(self) -> QWidget:
        w = QWidget()
        lay = QHBoxLayout(w)
        lay.setContentsMargins(2, 0, 2, 0)
        lay.setSpacing(2)

        # 1. Clipboard
        clip = QWidget()
        cl = QHBoxLayout(clip)
        cl.setContentsMargins(0, 0, 0, 0)
        cl.setSpacing(2)
        b_paste = self._large_btn("Paste", "paste", "Paste (Ctrl+V)")
        b_paste.setPopupMode(QToolButton.ToolButtonPopupMode.MenuButtonPopup)
        b_paste.clicked.connect(lambda: self._emit("paste"))
        paste_menu = QMenu(b_paste)
        for lbl, cmd in [
            ("Paste (Ctrl+V)", "paste"),
            ("Paste Values Only", "paste_values"),
            ("Paste Formulas Only", "paste_formulas"),
            ("Paste Transpose (Rows <-> Cols)", "paste_transpose"),
            ("Copy Visible Cells Only", "copy_visible"),
            ("Copy as Markdown Table (Ctrl+Shift+C)", "copy_markdown"),
        ]:
            act = paste_menu.addAction(lbl)
            act.triggered.connect(lambda _=False, c=cmd: self._emit(c))
        b_paste.setMenu(paste_menu)
        cl.addWidget(b_paste)

        col_c = QVBoxLayout()
        col_c.setSpacing(1)
        for txt, ic, cmd in [("Cut", "cut", "cut"), ("Copy", "copy", "copy")]:
            sb = self._small_btn(txt, ic, txt)
            sb.clicked.connect(lambda _=False, c=cmd: self._emit(c))
            col_c.addWidget(sb)
        self.btn_fmt_painter = self._small_btn("Painter", "painter", "Format Painter (Copy formatting)", checkable=True)
        self.btn_fmt_painter.clicked.connect(lambda chk: self._emit("format_painter", chk))
        col_c.addWidget(self.btn_fmt_painter)
        cl.addLayout(col_c)
        lay.addWidget(self._grp("grp_clipboard", clip))
        lay.addWidget(_sep())

        # 2. Font
        font_w = QWidget()
        fl = QVBoxLayout(font_w)
        fl.setContentsMargins(0, 2, 0, 0)
        fl.setSpacing(3)
        row1 = QHBoxLayout()
        row1.setSpacing(3)
        self.cmb_font = QComboBox()
        office_fonts = [
            "Aptos Narrow", "Aptos", "Calibri", "Calibri Light", "Cambria", "Candara",
            "Cascadia Code", "Cascadia Mono", "Comic Sans MS", "Consolas", "Constantia",
            "Corbel", "Courier New", "Franklin Gothic Medium", "Garamond", "Georgia",
            "Impact", "Lucida Console", "Palatino Linotype", "Segoe UI", "Segoe UI Semibold",
            "Tahoma", "Times New Roman", "Trebuchet MS", "Verdana",
        ]
        sys_fonts = sorted(set(QFontDatabase.families()))
        ordered_fonts = list(office_fonts) + [f for f in sys_fonts if f not in office_fonts]
        self.cmb_font.addItems(ordered_fonts)
        self.cmb_font.setFixedWidth(122)
        self.cmb_font.view().setMinimumWidth(220)
        self.cmb_font.currentTextChanged.connect(lambda f: self._emit("font_family", f))

        self.cmb_size = QComboBox()
        self.cmb_size.addItems(["8", "9", "10", "11", "12", "14", "16", "18", "20", "22", "24", "26", "28", "36", "48", "72"])
        self.cmb_size.setCurrentText("11")
        self.cmb_size.setFixedWidth(48)
        self.cmb_size.currentTextChanged.connect(lambda s: self._emit("font_size", int(s)))
        row1.addWidget(self.cmb_font)
        row1.addWidget(self.cmb_size)
        for lbl, cmd, tip in [("A+", "font_inc", "Increase Font Size"), ("A-", "font_dec", "Decrease Font Size")]:
            b = self._small_btn(lbl, None, tip)
            b.setProperty("compactIconBtn", True)
            b.setFixedWidth(30)
            b.clicked.connect(lambda _=False, c=cmd: self._emit(c))
            row1.addWidget(b)
        fl.addLayout(row1)

        row2 = QHBoxLayout()
        row2.setSpacing(2)
        self.btn_bold = self._small_btn("B", None, "Bold (Ctrl+B)", checkable=True)
        self.btn_bold.setProperty("compactIconBtn", True)
        self.btn_bold.setFont(QFont("Segoe UI", 9, QFont.Weight.Bold))
        self.btn_bold.setFixedWidth(26)
        self.btn_bold.clicked.connect(lambda chk: self._emit("bold", chk))

        self.btn_italic = self._small_btn("I", None, "Italic (Ctrl+I)", checkable=True)
        self.btn_italic.setProperty("compactIconBtn", True)
        self.btn_italic.setFont(QFont("Segoe UI", 9, italic=True))
        self.btn_italic.setFixedWidth(26)
        self.btn_italic.clicked.connect(lambda chk: self._emit("italic", chk))

        self.btn_under = self._small_btn("U", None, "Underline (Ctrl+U)", checkable=True)
        self.btn_under.setProperty("compactIconBtn", True)
        f_u = QFont("Segoe UI", 9)
        f_u.setUnderline(True)
        self.btn_under.setFont(f_u)
        self.btn_under.setFixedWidth(26)
        self.btn_under.clicked.connect(lambda chk: self._emit("underline", chk))

        self.btn_strike = self._small_btn("S", None, "Strikethrough", checkable=True)
        self.btn_strike.setProperty("compactIconBtn", True)
        f_s = QFont("Segoe UI", 9)
        f_s.setStrikeOut(True)
        self.btn_strike.setFont(f_s)
        self.btn_strike.setFixedWidth(26)
        self.btn_strike.clicked.connect(lambda chk: self._emit("strike", chk))

        b_bord = self._small_btn("", "borders", "Cell Borders")
        b_bord.setProperty("compactIconBtn", True)
        b_bord.setMinimumWidth(34)
        b_bord.setPopupMode(QToolButton.ToolButtonPopupMode.MenuButtonPopup)
        b_bord.clicked.connect(lambda: self._emit("border_mode", "all"))
        bord_menu = QMenu(b_bord)
        for mode, lbl in [
            ("all", "All Borders"),
            ("bottom", "Bottom Border"),
            ("double_bottom", "Top && Double Bottom Border (Total)"),
            ("none", "No Border"),
        ]:
            act = bord_menu.addAction(lbl)
            act.triggered.connect(lambda _=False, m=mode: self._emit("border_mode", m))
        b_bord.setMenu(bord_menu)

        b_fill = self._small_btn("", "fill_color", "Fill Color")
        b_fill.setProperty("compactIconBtn", True)
        b_fill.setMinimumWidth(34)
        b_fill.setPopupMode(QToolButton.ToolButtonPopupMode.MenuButtonPopup)
        b_fill.clicked.connect(lambda: self._emit("fill_color", self._last_fill_color))
        b_fill.setMenu(_make_color_swatch_menu(b_fill, True, self._apply_fill_color))

        b_fcol = self._small_btn("", "font_color", "Font Color")
        b_fcol.setProperty("compactIconBtn", True)
        b_fcol.setMinimumWidth(34)
        b_fcol.setPopupMode(QToolButton.ToolButtonPopupMode.MenuButtonPopup)
        b_fcol.clicked.connect(lambda: self._emit("font_color", self._last_font_color))
        b_fcol.setMenu(_make_color_swatch_menu(b_fcol, False, self._apply_font_color))

        for b in (self.btn_bold, self.btn_italic, self.btn_under, self.btn_strike, b_bord, b_fill, b_fcol):
            row2.addWidget(b)
        fl.addLayout(row2)
        lay.addWidget(self._grp("grp_font", font_w))
        lay.addWidget(_sep())

        # 3. Alignment (Crisp vector icons + stacked Wrap & Merge like Excel 2024)
        align_w = QWidget()
        al_outer = QHBoxLayout(align_w)
        al_outer.setContentsMargins(0, 2, 0, 0)
        al_outer.setSpacing(4)

        al_icons = QVBoxLayout()
        al_icons.setSpacing(3)
        ar1 = QHBoxLayout()
        ar1.setSpacing(2)
        for ic, mode, tip in [
            ("align_top", "top", "Top Align"),
            ("align_middle", "center", "Middle Align"),
            ("align_bottom", "bottom", "Bottom Align"),
        ]:
            b = self._small_btn("", ic, tip)
            b.setProperty("compactIconBtn", True)
            b.setFixedWidth(26)
            b.clicked.connect(lambda _=False, m=mode: self._emit("align_v", m))
            ar1.addWidget(b)
        b_ind_m = self._small_btn("", "indent_dec", "Decrease Indent")
        b_ind_m.setProperty("compactIconBtn", True)
        b_ind_m.setFixedWidth(26)
        b_ind_m.clicked.connect(lambda: self._emit("indent_delta", -1))
        b_ind_p = self._small_btn("", "indent_inc", "Increase Indent")
        b_ind_p.setProperty("compactIconBtn", True)
        b_ind_p.setFixedWidth(26)
        b_ind_p.clicked.connect(lambda: self._emit("indent_delta", 1))
        ar1.addWidget(b_ind_m)
        ar1.addWidget(b_ind_p)
        al_icons.addLayout(ar1)

        ar2 = QHBoxLayout()
        ar2.setSpacing(2)
        for ic, mode, tip in [
            ("align_left", "left", "Align Left"),
            ("align_center", "center", "Align Center"),
            ("align_right", "right", "Align Right"),
        ]:
            b = self._small_btn("", ic, tip)
            b.setProperty("compactIconBtn", True)
            b.setFixedWidth(26)
            b.clicked.connect(lambda _=False, m=mode: self._emit("align_h", m))
            ar2.addWidget(b)
        b_auto_al = self._small_btn("Auto", None, "Auto Align (Numbers Right, Text Left)")
        b_auto_al.setProperty("compactIconBtn", True)
        b_auto_al.setFixedWidth(44)
        b_auto_al.clicked.connect(lambda: self._emit("align_h", "auto"))
        ar2.addWidget(b_auto_al)
        al_icons.addLayout(ar2)
        al_outer.addLayout(al_icons)

        al_right = QVBoxLayout()
        al_right.setSpacing(3)
        self.btn_wrap = self._small_btn("Wrap Text", "wrap_text", "Wrap Text", checkable=True)
        self.btn_wrap.clicked.connect(lambda chk: self._emit("wrap_text", chk))
        b_merge = self._small_menu_btn(
            "Merge && Center", "merge_cells", "Merge & Center Selected Range",
            [("Merge && Center", "merge_center", None), ("Unmerge Cells", "unmerge_cells", None)],
            default_cmd=("merge_center", None),
        )
        al_right.addWidget(self.btn_wrap)
        al_right.addWidget(b_merge)
        al_outer.addLayout(al_right)
        lay.addWidget(self._grp("grp_alignment", align_w))
        lay.addWidget(_sep())

        # 4. Number
        num_w = QWidget()
        nl = QVBoxLayout(num_w)
        nl.setContentsMargins(0, 2, 0, 0)
        nl.setSpacing(3)
        self.cmb_numfmt = QComboBox()
        self.cmb_numfmt.addItems(["General", "$ #,##0.00", "€ #,##0.00", '"Rp "#,##0', "0%", "#,##0", "0.00", "yyyy-mm-dd", '0.00"x"'])
        self.cmb_numfmt.setFixedWidth(116)
        self.cmb_numfmt.currentTextChanged.connect(lambda fmt: self._emit("num_fmt", fmt))
        nl.addWidget(self.cmb_numfmt)
        nr2 = QHBoxLayout()
        nr2.setSpacing(2)
        b_acct = self._small_menu_btn(
            "", "money", "Accounting Number Format ($ USD / EUR / Rp)",
            [("$ USD", "num_fmt", "$ #,##0.00"), ("EUR", "num_fmt", "€ #,##0.00"), ("Rp Indonesia", "num_fmt", '"Rp "#,##0')],
            default_cmd=("num_fmt", "$ #,##0.00"),
        )
        b_acct.setProperty("compactIconBtn", True)
        b_acct.setFixedWidth(38)
        nr2.addWidget(b_acct)
        for lbl, fmt, tip in [("%", "0%", "Percent Style"), (",", "#,##0", "Comma Style")]:
            b = self._small_btn(lbl, None, tip)
            b.setProperty("compactIconBtn", True)
            b.setFixedWidth(25)
            b.clicked.connect(lambda _=False, f=fmt: self._emit("num_fmt", f))
            nr2.addWidget(b)
        b_inc_dec = self._small_btn("", "dec_increase", "Increase Decimal")
        b_inc_dec.setProperty("compactIconBtn", True)
        b_inc_dec.setFixedWidth(26)
        b_inc_dec.clicked.connect(lambda: self._emit("decimal_delta", 1))
        b_dec_dec = self._small_btn("", "dec_decrease", "Decrease Decimal")
        b_dec_dec.setProperty("compactIconBtn", True)
        b_dec_dec.setFixedWidth(26)
        b_dec_dec.clicked.connect(lambda: self._emit("decimal_delta", -1))
        nr2.addWidget(b_inc_dec)
        nr2.addWidget(b_dec_dec)
        nl.addLayout(nr2)
        lay.addWidget(self._grp("grp_number", num_w))
        lay.addWidget(_sep())

        # 5. Styles
        sty_w = QWidget()
        sl = QHBoxLayout(sty_w)
        sl.setContentsMargins(0, 0, 0, 0)
        sl.setSpacing(2)
        b_cond = self._menu_btn(
            "Conditional\nFormatting", "cond_fmt", "Conditional Formatting (AutoXsheet)",
            [
                ("Data Bars (Green Gradient)", "cond_format", "databar"),
                ("Color Scale (Red - Yellow - Green)", "cond_format", "colorscale"),
                ("Highlight Duplicate Values", "cond_format", "duplicate"),
                ("---", "", None),
                ("Highlight Greater Than...", "cond_format", "gt_dialog"),
                ("Highlight Less Than...", "cond_format", "lt_dialog"),
                ("Highlight Text Contains...", "cond_format", "contains_dialog"),
                ("---", "", None),
                ("Clear Rules on Sheet", "cond_format", "clear"),
            ],
        )
        b_fmt_tbl = self._menu_btn(
            "Format as\nTable", "table_ins", "Pro Table Themes (IB Navy, SaaS, Engineering, Classic Green)",
            [
                ("Investment Banking (IB Navy)", "apply_table_theme", "ib"),
                ("SaaS && Tech Metrics (Aptos)", "apply_table_theme", "saas"),
                ("Engineering (Consolas SI)", "apply_table_theme", "engineering"),
                ("Classic Green Table", "apply_table_theme", "excel_green"),
            ],
        )
        b_cstyle = self._menu_btn(
            "Cell\nStyles", "cell_styles", "Quick Table & Financial Cell Styles",
            [
                ("Wall Street Color Coding (Blue/Black/Green)", "wall_street_colors", None),
                ("---", "", None),
                ("Header (Green Bold)", "preset_style", "header"),
                ("Total Row Style (Top + Double Bottom)", "preset_style", "total"),
                ("Good (Soft Green)", "preset_style", "good"),
                ("Neutral (Soft Amber)", "preset_style", "neutral"),
                ("Bad (Soft Red)", "preset_style", "bad"),
                ("Clear Cell Formatting", "preset_style", "reset"),
            ],
        )
        sl.addWidget(b_cond)
        sl.addWidget(b_fmt_tbl)
        sl.addWidget(b_cstyle)
        lay.addWidget(self._grp("grp_styles", sty_w))
        lay.addWidget(_sep())

        # 6. Cells (Compact 3-row menu stack matching Excel 2024)
        cells_w = QWidget()
        cel = QVBoxLayout(cells_w)
        cel.setContentsMargins(0, 1, 0, 1)
        cel.setSpacing(1)
        b_ins = self._small_menu_btn(
            "Insert", "ins_cells", "Insert Rows / Columns / Sheet",
            [
                ("Insert Sheet Row Above", "insert_row", None),
                ("Insert Sheet Column Left", "insert_col", None),
                ("Insert New Sheet", "add_sheet", None),
            ],
        )
        b_del = self._small_menu_btn(
            "Delete", "del_cells", "Delete Rows / Columns / Sheet",
            [
                ("Delete Sheet Row", "delete_row", None),
                ("Delete Sheet Column", "delete_col", None),
                ("Delete Active Sheet", "delete_sheet", None),
            ],
        )
        b_fmt = self._small_menu_btn(
            "Format", "fmt_cells", "Row Height, Column Width, Sheet & Protection",
            [
                ("AutoFit Column Width", "autofit", None),
                ("AutoFit Row Height", "fit_row_height", None),
                ("---", "", None),
                ("Set Row Height...", "set_row_height", None),
                ("Set Column Width...", "set_col_width", None),
                ("---", "", None),
                ("Rename Active Sheet", "rename_sheet", None),
                ("Protect / Unprotect Sheet", "protect_sheet_toggle", None),
            ],
        )
        for _b in (b_ins, b_del, b_fmt):
            _b.setMinimumWidth(78)
        cel.addWidget(b_ins)
        cel.addWidget(b_del)
        cel.addWidget(b_fmt)
        lay.addWidget(self._grp("grp_cells", cells_w))
        lay.addWidget(_sep())

        # 7. Editing (Compact stack: AutoSum / Fill / Clear + Large Sort & Filter / Find & Select)
        ed_w = QWidget()
        el = QHBoxLayout(ed_w)
        el.setContentsMargins(0, 0, 0, 0)
        el.setSpacing(2)

        ed_stack = QVBoxLayout()
        ed_stack.setSpacing(1)
        b_sum = self._small_menu_btn(
            "AutoSum", "autosum", "AutoSum (Alt+=)",
            [("Sum", "autosum", "SUM"), ("Average", "autosum", "AVERAGE"), ("Count Numbers", "autosum", "COUNT"), ("Max", "autosum", "MAX"), ("Min", "autosum", "MIN")],
            default_cmd=("autosum", "SUM"),
        )
        b_fill = self._small_menu_btn(
            "Fill", "fill_down", "Auto-fill Formula / Series Down Column",
            [
                ("Fill Down Formula (Smart Fill)", "smart_fill", None),
                ("Add Automated TOTAL Row", "auto_total_row", None),
                ("Remove Duplicate Rows", "remove_duplicates", None),
            ],
        )
        b_clear = self._small_menu_btn(
            "Clear", "clear_all", "Clear Values, Formatting or Comments",
            [
                ("Clear All (Contents + Formats)", "clear_all", None),
                ("Clear Contents", "clear", None),
                ("Clear Formatting Only", "clear_formats", None),
                ("Clear Comments", "clear_comments", None),
            ],
        )
        for _b in (b_sum, b_fill, b_clear):
            _b.setMinimumWidth(84)
        ed_stack.addWidget(b_sum)
        ed_stack.addWidget(b_fill)
        ed_stack.addWidget(b_clear)
        el.addLayout(ed_stack)

        b_sortf = self._menu_btn(
            "Sort &&\nFilter", "filter", "Sort & Filter Active Table",
            [
                ("Sort A to Z", "sort", True),
                ("Sort Z to A", "sort", False),
                ("---", "", None),
                ("Filter / Toggle AutoFilter", "toggle_autofilter_toggle", None),
                ("Clear All Filters", "clear_filter", None),
            ],
        )
        el.addWidget(b_sortf)

        b_find_sel = self._large_btn("Find &&\nSelect", "lookup", "Find, Replace, Go To & Select Special")
        b_find_sel.setPopupMode(QToolButton.ToolButtonPopupMode.InstantPopup)
        fs_menu = QMenu(b_find_sel)
        for lbl, cmd, arg in [
            ("Find && Replace... (Ctrl+F)", "find_replace", None),
            ("Go To Cell... (Ctrl+G)", "goto_dialog", None),
            ("---", "", None),
            ("Select All Formulas", "select_formulas", None),
            ("Select Formula Errors", "select_errors", None),
            ("Select Blank Cells", "select_blanks", None),
            ("Select Constants (Non-Formula)", "select_constants", None),
            ("Select Visible Cells Only", "select_visible", None),
            ("---", "", None),
            ("Convert Selected Formulas -> Values", "convert_to_values", None),
            ("Fill Blank Cells Down in Selection", "fill_blanks_sel", None),
            ("Text Selection -> UPPERCASE", "transform_sel", "upper"),
            ("Text Selection -> Title Case", "transform_sel", "proper"),
            ("Scale Selected Numbers (Divide by 1,000)", "transform_sel", "div1000"),
            ("Scale Selected Numbers (Divide by 1,000,000)", "transform_sel", "div1m"),
        ]:
            if lbl == "---":
                fs_menu.addSeparator()
                continue
            act = fs_menu.addAction(lbl)
            act.triggered.connect(lambda _=False, c=cmd, a=arg: self._emit(c, a))
        fs_menu.addSeparator()
        self.btn_audit_colors = fs_menu.addAction("Audit Color Coding (Input/Formula/Error)")
        self.btn_audit_colors.setCheckable(True)
        self.btn_audit_colors.triggered.connect(lambda chk: self._emit("audit_mode", chk))
        b_find_sel.setMenu(fs_menu)
        el.addWidget(b_find_sel)

        lay.addWidget(self._grp("grp_editing", ed_w))
        lay.addWidget(_sep())

        # 8. Add-ins & Zero-Formula AI
        sm_w = QWidget()
        sml = QHBoxLayout(sm_w)
        sml.setContentsMargins(0, 0, 0, 0)
        sml.setSpacing(2)
        b_addins = self._menu_btn(
            "Add-ins", "addins", "Automation Add-ins, Financial Audit & Profiler",
            [
                ("Add-in Manager (Plugin Opsional)...", "open_addin_manager", None),
                ("---", "", None),
                ("Guided Formula Wizard", "open_wizard", ""),
                ("Free Local AI / Ollama Assistant", "open_ai_assistant", None),
                ("---", "", None),
                ("Workbook Quality Audit & Auto-Fix", "workbook_audit", None),
                ("Tabular Data Profiler", "data_profile", None),
                ("Auto-Wrap IFERROR on Errors", "wrap_iferror_sheet", None),
            ],
        )
        b_wiz = self._large_btn("Formula\nWizard", "magic", "Guided Formula Builder")
        b_wiz.clicked.connect(lambda: self._emit("open_wizard", ""))
        b_ai = self._large_btn("AI\nAssistant", "ai", "Free Local AI Assistant / Ollama")
        b_ai.clicked.connect(lambda: self._emit("open_ai_assistant"))
        sml.addWidget(b_addins)
        sml.addWidget(b_wiz)
        sml.addWidget(b_ai)
        lay.addWidget(self._grp("grp_addins", sm_w))

        lay.addStretch()
        return w

    # ------------------------------------------------------------------
    # TAB 1: INSERT (1:1 Excel 2024: Tables, Charts, Sparklines, Instant Formulas, Symbols)
    # ------------------------------------------------------------------
    def _build_insert_tab(self) -> QWidget:
        w = QWidget()
        lay = QHBoxLayout(w)
        lay.setContentsMargins(2, 0, 2, 0)
        lay.setSpacing(4)

        g1 = QWidget()
        l1 = QHBoxLayout(g1)
        b_piv = self._large_btn("PivotTable", "table_ins", "Create Auto Pivot Summary sheet")
        b_piv.clicked.connect(lambda: self._emit("auto_pivot"))
        b_tpl = self._menu_btn(
            "Templates", "table_ins", "Insert ready-made office, admin, & institutional models",
            [
                ("Sales && Discounts", "load_template", "sales"),
                ("Cashbook Ledger", "load_template", "cashbook"),
                ("Inventory Control", "load_template", "inventory"),
                ("AR Invoice Aging", "load_template", "ar_aging"),
                ("Loan Simulation (PMT)", "load_template", "loan"),
                ("Payroll && Overtime", "load_template", "payroll"),
                ("---", "", None),
                ("DCF Valuation Model (5Y FCF + NPV)", "load_template", "dcf"),
                ("3-Statement Model (Linked + Balance Check)", "load_template", "three_statement"),
                ("Trading Comps (EV/EBITDA && P/E)", "load_template", "comps"),
            ],
        )
        b_tbl = self._large_btn("Table", "table_ins", "Format table automatically")
        b_tbl.clicked.connect(lambda: self._emit("auto_format_table"))
        l1.addWidget(b_piv)
        l1.addWidget(b_tpl)
        l1.addWidget(b_tbl)
        lay.addWidget(_make_group("Tables", g1))
        lay.addWidget(_sep())

        g2 = QWidget()
        l2 = QHBoxLayout(g2)
        for lbl, ic, chart_t, tip in [
            ("Column\nChart", "bar_chart", "Column", "Open interactive Column Chart"),
            ("Line\nChart", "line_chart", "Line", "Open interactive Line Chart"),
            ("Pie\nChart", "pie_chart", "Pie", "Open interactive Pie Chart"),
        ]:
            b = self._large_btn(lbl, ic, tip)
            b.clicked.connect(lambda _=False, t=chart_t: self._emit("quick_chart", t))
            l2.addWidget(b)
        lay.addWidget(_make_group("Charts", g2))
        lay.addWidget(_sep())

        g3 = QWidget()
        l3 = QHBoxLayout(g3)
        for lbl, ic, kind, tip in [
            ("Line\nSpark", "sparkline", "line", "Insert mini Line Sparkline inside active cell"),
            ("Column\nSpark", "bar_chart", "column", "Insert mini Column Sparkline inside active cell"),
            ("Win/Loss\nSpark", "chart", "winloss", "Insert Win/Loss Sparkline inside active cell"),
        ]:
            b = self._large_btn(lbl, ic, tip)
            b.clicked.connect(lambda _=False, k=kind: self._emit("insert_sparkline", k))
            l3.addWidget(b)
        b_clsp = self._large_btn("Clear\nSparks", "clear_all", "Clear Sparklines on current sheet")
        b_clsp.clicked.connect(lambda: self._emit("clear_sparklines"))
        l3.addWidget(b_clsp)
        lay.addWidget(_make_group("Sparklines", g3))
        lay.addWidget(_sep())

        g4 = QWidget()
        l4 = QHBoxLayout(g4)
        for lbl, ic, fn, tip in [
            ("XLOOKUP", "lookup", "XLOOKUP", "Lookup wizard"),
            ("IF Logic", "logic", "IF", "IF decision wizard"),
            ("SUMIF", "autosum", "SUMIF", "Conditional sum wizard"),
            ("DATEDIF", "calendar", "DATEDIF", "Date diff wizard"),
            ("PMT", "money", "PMT", "Loan payment wizard"),
        ]:
            b = self._large_btn(lbl, ic, tip)
            b.clicked.connect(lambda _=False, f=fn: self._emit("open_wizard", f))
            l4.addWidget(b)
        lay.addWidget(_make_group("Instant Formulas", g4))
        lay.addWidget(_sep())

        g5 = QWidget()
        l5 = QHBoxLayout(g5)
        b_sym = self._menu_btn(
            "Symbols", "fx", "Insert mathematical or currency symbol into active cell",
            [(f"{s}  ({name})", "insert_symbol", s) for s, name in [
                ("±", "Plus-Minus"), ("≤", "Less or Equal"), ("≥", "Greater or Equal"),
                ("≠", "Not Equal"), ("×", "Multiply"), ("÷", "Divide"),
                ("€", "Euro"), ("£", "Pound"), ("¥", "Yen"), ("°", "Degree"), ("∑", "Sigma"), ("π", "Pi"),
            ]],
        )
        b_cmt = self._large_btn("Comment", "comment", "Insert Cell Comment")
        b_cmt.clicked.connect(lambda: self._emit("add_comment"))
        l5.addWidget(b_cmt)
        l5.addWidget(b_sym)
        lay.addWidget(_make_group("Annotations & Symbols", g5))

        lay.addStretch()
        return w

    # ------------------------------------------------------------------
    # TAB 2: DRAW (1:1 Excel 2024 Real Canvas Ink Overlay)
    # ------------------------------------------------------------------
    def _build_draw_tab(self) -> QWidget:
        w = QWidget()
        lay = QHBoxLayout(w)
        lay.setContentsMargins(2, 0, 2, 0)
        lay.setSpacing(4)

        g1 = QWidget()
        l1 = QHBoxLayout(g1)
        tools = [
            ("Select", "lookup", "select", "Normal cell cursor mode"),
            ("Eraser", "eraser", "eraser", "Erase ink strokes on grid"),
            ("Black Pen", "pen_black", "pen_black", "Draw with Black Pen"),
            ("Red Pen", "pen_red", "pen_red", "Draw with Red Pen"),
            ("Pencil", "pen_pencil", "pen_pencil", "Sketch with Pencil"),
            ("Highlighter", "highlighter", "highlighter", "Yellow translucent Highlighter"),
            ("Blue Pen", "pen_blue", "pen_blue", "Draw with Blue Pen"),
            ("Green Pen", "pen_green", "pen_green", "Draw with Green Pen"),
        ]
        for lbl, ic, tid, tip in tools:
            b = self._large_btn(lbl, ic, tip, checkable=True)
            if tid == "select":
                b.setChecked(True)
            b.clicked.connect(lambda _=False, k=tid: self._select_draw_tool(k))
            self._draw_btns[tid] = b
            l1.addWidget(b)
        lay.addWidget(_make_group("Drawing Tools (Freehand Ink on Sheet)", g1))
        lay.addWidget(_sep())

        g2 = QWidget()
        l2 = QHBoxLayout(g2)
        b_rep = self._large_btn("Ink\nReplay", "audit", "Animate ink drawing replay on current sheet")
        b_rep.clicked.connect(lambda: self._emit("ink_replay"))
        b_clr = self._large_btn("Clear\nAll Ink", "eraser", "Remove all ink strokes from sheet")
        b_clr.clicked.connect(lambda: self._emit("clear_ink"))
        l2.addWidget(b_rep)
        l2.addWidget(b_clr)
        lay.addWidget(_make_group("Replay & Manage", g2))
        lay.addStretch()
        return w

    def _select_draw_tool(self, tool_id: str) -> None:
        for tid, btn in self._draw_btns.items():
            btn.setChecked(tid == tool_id)
        self._emit("draw_tool", tool_id)

    # ------------------------------------------------------------------
    # TAB 3: PAGE LAYOUT (1:1 Excel 2024)
    # ------------------------------------------------------------------
    def _build_page_layout_tab(self) -> QWidget:
        w = QWidget()
        lay = QHBoxLayout(w)
        lay.setContentsMargins(2, 0, 2, 0)
        lay.setSpacing(4)

        g1 = QWidget()
        l1 = QVBoxLayout(g1)
        l1.setContentsMargins(0, 4, 0, 2)
        self.cmb_theme_pl = QComboBox()
        for tid, tlabel, tmode, _sw in list_theme_packs():
            self.cmb_theme_pl.addItem(f"{tlabel} ({tmode})", tid)
        self.cmb_theme_pl.setFixedWidth(185)
        self.cmb_theme_pl.currentIndexChanged.connect(
            lambda _i: self._emit("set_theme", self.cmb_theme_pl.currentData())
        )
        b_thm = self._small_btn("Toggle Dark / Light Theme", "theme", "Switch AutoXsheet Theme")
        b_thm.clicked.connect(lambda: self._emit("toggle_theme"))
        l1.addWidget(self.cmb_theme_pl)
        l1.addWidget(b_thm)
        lay.addWidget(_make_group("Themes", g1))
        lay.addWidget(_sep())

        g2 = QWidget()
        l2 = QHBoxLayout(g2)
        b_mgn = self._menu_btn(
            "Margins", "print_pdf", "Page margins for PDF export",
            [("Normal (15mm)", "page_margins", "normal"), ("Narrow (8mm)", "page_margins", "narrow"), ("Wide (25mm)", "page_margins", "wide")],
        )
        b_ori = self._menu_btn(
            "Orientation", "print_pdf", "Page orientation for printing/PDF",
            [("Portrait", "page_orientation", "portrait"), ("Landscape", "page_orientation", "landscape")],
        )
        b_pa = self._menu_btn(
            "Print Area", "table_ins", "Set or clear visual Print Area boundary",
            [("Set Print Area (Selection)", "set_print_area", None), ("Clear Print Area", "clear_print_area", None)],
        )
        b_pdf = self._large_btn("Print /\nExport PDF", "print_pdf", "Export active sheet or entire workbook to PDF document")
        b_pdf.setPopupMode(QToolButton.ToolButtonPopupMode.MenuButtonPopup)
        b_pdf.clicked.connect(lambda: self._emit("export_pdf"))
        pdf_m = QMenu(b_pdf)
        a_pdf1 = pdf_m.addAction("Export Active Sheet PDF...")
        a_pdf1.triggered.connect(lambda: self._emit("export_pdf"))
        a_pdf_all = pdf_m.addAction("Export Entire Workbook (All Sheets) PDF...")
        a_pdf_all.triggered.connect(lambda: self._emit("export_pdf_all"))
        b_pdf.setMenu(pdf_m)
        l2.addWidget(b_mgn)
        l2.addWidget(b_ori)
        l2.addWidget(b_pa)
        l2.addWidget(b_pdf)
        lay.addWidget(_make_group("Page Setup & Print", g2))
        lay.addWidget(_sep())

        g3 = QWidget()
        l3 = QVBoxLayout(g3)
        self.chk_pl_grid = QCheckBox("View Gridlines")
        self.chk_pl_grid.setChecked(True)
        self.chk_pl_grid.toggled.connect(lambda c: self._emit("gridlines", c))
        self.chk_pl_hdr = QCheckBox("View Headings")
        self.chk_pl_hdr.setChecked(True)
        self.chk_pl_hdr.toggled.connect(lambda c: self._emit("headings", c))
        l3.addWidget(self.chk_pl_grid)
        l3.addWidget(self.chk_pl_hdr)
        lay.addWidget(_make_group("Sheet Options", g3))

        lay.addStretch()
        return w

    # ------------------------------------------------------------------
    # TAB 4: FORMULAS
    # ------------------------------------------------------------------
    def _build_formulas_tab(self) -> QWidget:
        w = QWidget()
        lay = QHBoxLayout(w)
        lay.setContentsMargins(2, 0, 2, 0)
        lay.setSpacing(4)

        g1 = QWidget()
        l1 = QHBoxLayout(g1)
        b_fx = self._large_btn("Insert\nFunction", "fx", "Open Guided Formula Wizard")
        b_fx.clicked.connect(lambda: self._emit("open_wizard", ""))
        b_as = self._large_btn("AutoSum", "autosum", "AutoSum active column/row")
        b_as.clicked.connect(lambda: self._emit("autosum", "SUM"))
        l1.addWidget(b_fx)
        l1.addWidget(b_as)

        cats = [
            ("Financial", "money", [("PMT (Cicilan)", "PMT"), ("FV (Nilai Depan)", "FV"), ("PV (Nilai Kini)", "PV"), ("NPV", "NPV"), ("IRR", "IRR"), ("XNPV", "XNPV"), ("XIRR", "XIRR")]),
            ("Logical", "logic", [("IF", "IF"), ("IFS", "IFS"), ("AND", "AND"), ("OR", "OR"), ("IFERROR", "IFERROR"), ("LAMBDA", "LAMBDA"), ("ISOMITTED", "ISOMITTED")]),
            ("Text", "textfn", [("TEXTSPLIT", "TEXTSPLIT"), ("TEXTBEFORE", "TEXTBEFORE"), ("TEXTAFTER", "TEXTAFTER"), ("REGEXTEST", "REGEXTEST"), ("REGEXEXTRACT", "REGEXEXTRACT"), ("CONCAT", "CONCAT"), ("TRIM", "TRIM")]),
            ("Date", "calendar", [("DATEDIF", "DATEDIF"), ("EOMONTH", "EOMONTH"), ("NETWORKDAYS", "NETWORKDAYS"), ("TODAY", "TODAY")]),
            ("Lookup", "lookup", [("XLOOKUP", "XLOOKUP"), ("VLOOKUP", "VLOOKUP"), ("INDEX", "INDEX"), ("UNIQUE", "UNIQUE"), ("FILTER", "FILTER"), ("SORT", "SORT"), ("SORTBY", "SORTBY"), ("TRANSPOSE", "TRANSPOSE"), ("EXPAND", "EXPAND"), ("GROUPBY", "GROUPBY"), ("PIVOTBY", "PIVOTBY"), ("MAP", "MAP"), ("REDUCE", "REDUCE"), ("SCAN", "SCAN"), ("BYROW", "BYROW"), ("BYCOL", "BYCOL")]),
            ("Math/Stat", "mathfn", [("SUMIFS", "SUMIFS"), ("MAXIFS", "MAXIFS"), ("MINIFS", "MINIFS"), ("SEQUENCE", "SEQUENCE"), ("MAKEARRAY", "MAKEARRAY"), ("RANDARRAY", "RANDARRAY"), ("RANDBETWEEN", "RANDBETWEEN"), ("LET", "LET"), ("ROUND", "ROUND")]),
        ]
        for lbl, ic, fns in cats:
            l1.addWidget(self._menu_btn(lbl, ic, f"Insert {lbl} formula", [(name, "open_wizard", fid) for name, fid in fns]))
        lay.addWidget(_make_group("Function Library", g1))
        lay.addWidget(_sep())

        g_nm = QWidget()
        lnm = QHBoxLayout(g_nm)
        b_nm = self._large_btn("Name\nManager", "name_mgr", "Define & manage named cells/ranges")
        b_nm.clicked.connect(lambda: self._emit("name_manager"))
        lnm.addWidget(b_nm)
        lay.addWidget(_make_group("Defined Names", g_nm))
        lay.addWidget(_sep())

        g2 = QWidget()
        l2 = QHBoxLayout(g2)
        b_prec = self._large_btn("Trace\nPrecedents", "trace_prec", "Blue arrows to formula sources")
        b_prec.clicked.connect(lambda: self._emit("trace_precedents"))
        b_dep = self._large_btn("Trace\nDependents", "trace_dep", "Purple arrows to dependent cells")
        b_dep.clicked.connect(lambda: self._emit("trace_dependents"))
        col_a = QVBoxLayout()
        col_a.setSpacing(2)
        b_clr = self._small_btn("Remove Arrows", "remove_arrows", "Clear trace arrows")
        b_clr.clicked.connect(lambda: self._emit("clear_trace"))
        self.btn_show_formulas = self._small_btn("Show Formulas", "fx", "Toggle formulas display", checkable=True)
        self.btn_show_formulas.clicked.connect(lambda chk: self._emit("show_formulas", chk))
        b_errchk = self._small_btn("Error Checking", "shield", "Jump to next formula error")
        b_errchk.clicked.connect(lambda: self._emit("error_checking"))
        col_a.addWidget(b_clr)
        col_a.addWidget(self.btn_show_formulas)
        col_a.addWidget(b_errchk)
        b_watch = self._large_btn("Watch\nWindow", "watch", "Pin & watch live cell values across sheets")
        b_watch.clicked.connect(lambda: self._emit("watch_window"))
        b_eval = self._large_btn("Evaluate\nFormula", "audit", "Step-by-step Formula AST Debugger")
        b_eval.clicked.connect(lambda: self._emit("evaluate_formula"))
        l2.addWidget(b_prec)
        l2.addWidget(b_dep)
        l2.addLayout(col_a)
        l2.addWidget(b_watch)
        l2.addWidget(b_eval)
        lay.addWidget(_make_group("Formula Auditing", g2))
        lay.addWidget(_sep())

        g3 = QWidget()
        l3 = QHBoxLayout(g3)
        b_calc = self._large_btn("Calculate\nNow (F9)", "calc_now", "Recalculate all workbook formulas")
        b_calc.clicked.connect(lambda: self._emit("recalc"))
        b_copt = self._menu_btn(
            "Calc\nOptions", "calc_opt", "Switch Automatic or Manual calculation",
            [("Automatic (Default)", "set_auto_calc", True), ("Manual (Use F9)", "set_auto_calc", False)],
        )
        l3.addWidget(b_calc)
        l3.addWidget(b_copt)
        lay.addWidget(_make_group("Calculation", g3))

        lay.addStretch()
        return w

    # ------------------------------------------------------------------
    # TAB 5: DATA
    # ------------------------------------------------------------------
    def _build_data_tab(self) -> QWidget:
        w = QWidget()
        lay = QHBoxLayout(w)
        lay.setContentsMargins(2, 0, 2, 0)
        lay.setSpacing(4)

        g0 = QWidget()
        l0 = QHBoxLayout(g0)
        b_get = self._menu_btn(
            "Get Data", "open", "Import CSV/TSV, JSON Table, REST API, SQL Query, or SQLite DB",
            [
                ("From Text / CSV / TSV (Auto Delimiter)", "import_csv", None),
                ("From JSON Records (.json)", "import_json", None),
                ("From SQLite Database (.db / .sqlite)", "import_sqlite", None),
                ("From Live REST API / Web JSON...", "open_rest_connector", None),
                ("SQL Query Workbench (Live Sheets / DB)...", "open_sql_runner", None),
                ("---", "", None),
                ("Export Workbook to SQLite (.db)", "export_sqlite", None),
            ],
        )
        b_ref = self._large_btn("Refresh\nAll", "calc_now", "Recalculate & refresh pivots/spills/rules")
        b_ref.clicked.connect(lambda: self._emit("recalc"))
        l0.addWidget(b_get)
        l0.addWidget(b_ref)
        lay.addWidget(_make_group("Get Data & Refresh", g0))
        lay.addWidget(_sep())

        g1 = QWidget()
        l1 = QHBoxLayout(g1)
        b_az = self._large_btn("Sort A->Z", "sort_az", "Sort ascending by active column")
        b_az.clicked.connect(lambda: self._emit("sort", True))
        b_za = self._large_btn("Sort Z->A", "sort_za", "Sort descending by active column")
        b_za.clicked.connect(lambda: self._emit("sort", False))
        self.btn_autofilter = self._large_btn("Filter", "filter", "Toggle AutoFilter & filter active column", checkable=True)
        self.btn_autofilter.clicked.connect(lambda chk: self._emit("toggle_autofilter", chk))
        b_clrf = self._large_btn("Clear\nFilter", "clear_all", "Show all filtered rows")
        b_clrf.clicked.connect(lambda: self._emit("clear_filter"))
        l1.addWidget(b_az)
        l1.addWidget(b_za)
        l1.addWidget(self.btn_autofilter)
        l1.addWidget(b_clrf)
        lay.addWidget(_make_group("Sort & Filter", g1))
        lay.addWidget(_sep())

        g2 = QWidget()
        l2 = QHBoxLayout(g2)
        b_t2c = self._large_btn("Text to\nColumns", "text_cols", "Split delimited column into multiple columns")
        b_t2c.clicked.connect(lambda: self._emit("text_to_columns"))
        b_clean = self._large_btn("Clean &\nStandardize", "magic", "Standardize Currency, Dates, Case, Fill-Down Blanks & PII")
        b_clean.clicked.connect(lambda: self._emit("clean_office_data"))
        b_merge = self._large_btn("Merge /\nXLOOKUP", "lookup", "1-Click pull columns from another sheet via XLOOKUP")
        b_merge.clicked.connect(lambda: self._emit("lookup_merge"))
        b_rec = self._large_btn("Reconcile\n2 Sheets", "trace_prec", "Compare Invoice vs Bank or 2 sheets with Variance & Status")
        b_rec.clicked.connect(lambda: self._emit("reconcile_sheets"))
        b_dup = self._large_btn("Remove\nDuplicates", "table_ins", "Remove duplicate rows")
        b_dup.clicked.connect(lambda: self._emit("remove_duplicates"))
        b_ff = self._large_btn("Flash\nFill", "fill_down", "Infer pattern from example cell & fill column")
        b_ff.clicked.connect(lambda: self._emit("flash_fill"))
        b_val = self._large_btn("Data\nValidation", "shield", "Set dropdown, numeric, date, length, or custom formula rules")
        b_val.clicked.connect(lambda: self._emit("data_validation"))
        b_prof = self._large_btn("Profile\nData", "stats", "Analyze column types, nulls, stats, and top values")
        b_prof.clicked.connect(lambda: self._emit("data_profile"))
        for _w in (b_t2c, b_clean, b_merge, b_rec, b_dup, b_ff, b_val, b_prof):
            l2.addWidget(_w)
        lay.addWidget(_make_group("Office Data Tools", g2))
        lay.addWidget(_sep())

        g3 = QWidget()
        l3 = QHBoxLayout(g3)
        b_split = self._menu_btn(
            "Split &&\nCombine", "export", "Split, combine, regex, fuzzy dedup, unpivot & diff",
            [
                ("Unpivot Columns to Rows...", "unpivot_sheet", None),
                ("Combine CSV / XLSX Folder...", "combine_folder", None),
                ("Compare 2 Sheets (Cell-by-Cell Diff)...", "compare_sheets", None),
                ("Combine Selected Columns (=TEXTJOIN)...", "combine_columns_wizard", None),
                ("Regex Extract Column (=REGEXEXTRACT)...", "regex_extract_wizard", None),
                ("Find Near-Duplicates (Fuzzy Scan)", "fuzzy_duplicates", None),
                ("Sort All Sheet Tabs (A -> Z)", "sort_sheets_az", None),
                ("---", "", None),
                ("Split Active Sheet by Active Column", "split_by_col", None),
                ("Consolidate All Sheets into Master", "consolidate_sheets", None),
                ("Fill / Auto-Fill Column Pattern", "smart_fill", None),
                ("Trim Extra Spaces on Sheet", "trim_clean", None),
            ],
        )
        b_gs = self._large_btn("Goal\nSeek", "target", "What-If Goal Seek")
        b_gs.clicked.connect(lambda: self._emit("goal_seek"))
        b_sens = self._large_btn("Sensitivity\nTable", "audit", "1D Sensitivity simulation")
        b_sens.clicked.connect(lambda: self._emit("sensitivity_1d"))
        b_mc = self._large_btn("Monte\nCarlo", "target", "Probabilistic Monte Carlo Risk Simulation")
        b_mc.clicked.connect(lambda: self._emit("open_monte_carlo"))
        b_sol = self._large_btn("Solver &\nScenarios", "calc_opt", "Constrained Multi-Variable Solver & What-If Scenarios")
        b_sol.clicked.connect(lambda: self._emit("open_solver_scenarios"))
        b_stats = self._large_btn("Research\nStats", "stats", "SPSS, SmartPLS (PLS-SEM), AMOS (CFA) & EViews Studio")
        b_stats.clicked.connect(lambda: self._emit("open_stats_studio"))
        b_tot = self._large_btn("Subtotal /\nTotal Row", "autosum", "Add automated TOTAL row")
        b_tot.clicked.connect(lambda: self._emit("auto_total_row"))
        l3.addWidget(b_split)
        l3.addWidget(b_gs)
        l3.addWidget(b_sens)
        l3.addWidget(b_mc)
        l3.addWidget(b_sol)
        l3.addWidget(b_stats)
        l3.addWidget(b_tot)
        lay.addWidget(_make_group("Forecast, Research & Analytics", g3))

        lay.addStretch()
        return w

    # ------------------------------------------------------------------
    # TAB 6: REVIEW (1:1 Excel 2024)
    # ------------------------------------------------------------------
    def _build_review_tab(self) -> QWidget:
        w = QWidget()
        lay = QHBoxLayout(w)
        lay.setContentsMargins(2, 0, 2, 0)
        lay.setSpacing(4)

        g1 = QWidget()
        l1 = QHBoxLayout(g1)
        b_st = self._large_btn("Workbook\nStatistics", "stats", "View cells, formulas, spills, comments, and tables count")
        b_st.clicked.connect(lambda: self._emit("workbook_stats"))
        b_qa = self._large_btn("Quality\nAudit", "shield", "Workbook Quality Score & Auto-Fix")
        b_qa.clicked.connect(lambda: self._emit("quality_audit"))
        b_acc = self._large_btn("Check\nAccessibility", "shield", "Audit sheet for errors, missing headers, merged cells")
        b_acc.clicked.connect(lambda: self._emit("accessibility_check"))
        b_dis = self._large_btn("Explain\nFormula", "audit", "Explain active cell formula in selected language")
        b_dis.clicked.connect(lambda: self._emit("dissect_cell"))
        l1.addWidget(b_st)
        l1.addWidget(b_qa)
        l1.addWidget(b_acc)
        l1.addWidget(b_dis)
        lay.addWidget(_make_group("Proofing, Stats & Language", g1))
        lay.addWidget(_sep())

        g2 = QWidget()
        l2 = QHBoxLayout(g2)
        b_acmt = self._large_btn("New\nComment", "comment", "Add or edit note/comment on active cell")
        b_acmt.clicked.connect(lambda: self._emit("add_comment"))
        b_dcmt = self._large_btn("Delete\nComment", "eraser", "Delete comment on active cell")
        b_dcmt.clicked.connect(lambda: self._emit("del_comment"))
        b_scmt = self._large_btn("Show All\nComments", "comment", "List all comments in workbook")
        b_scmt.clicked.connect(lambda: self._emit("list_comments"))
        l2.addWidget(b_acmt)
        l2.addWidget(b_dcmt)
        l2.addWidget(b_scmt)
        lay.addWidget(_make_group("Comments", g2))
        lay.addWidget(_sep())

        g3 = QWidget()
        l3 = QHBoxLayout(g3)
        self.btn_protect_sheet = self._large_btn("Protect\nSheet", "lock", "Lock/unlock cell editing on active sheet", checkable=True)
        self.btn_protect_sheet.clicked.connect(lambda chk: self._emit("protect_sheet", chk))
        b_iferr = self._large_btn("IFERROR\nShield", "shield", "Wrap all sheet formulas with IFERROR(..., 0)")
        b_iferr.clicked.connect(lambda: self._emit("protect_all_iferror"))
        l3.addWidget(self.btn_protect_sheet)
        l3.addWidget(b_iferr)
        lay.addWidget(_make_group("Protect", g3))
        lay.addWidget(_sep())

        g4 = QWidget()
        l4 = QHBoxLayout(g4)
        b_md = self._large_btn("Export\nBlueprint", "export", "Export workbook documentation Markdown")
        b_md.clicked.connect(lambda: self._emit("export_md"))
        b_py = self._large_btn("Export\nCode", "export", "Export workbook to Python/JS/TS/SQL/C#/VBA")
        b_py.clicked.connect(lambda: self._emit("export_py"))
        l4.addWidget(b_md)
        l4.addWidget(b_py)
        lay.addWidget(_make_group("Reverse Engineer", g4))

        lay.addStretch()
        return w

    # ------------------------------------------------------------------
    # TAB 7: VIEW
    # ------------------------------------------------------------------
    def _build_view_tab(self) -> QWidget:
        w = QWidget()
        lay = QHBoxLayout(w)
        lay.setContentsMargins(2, 0, 2, 0)
        lay.setSpacing(4)

        g1 = QWidget()
        l1 = QHBoxLayout(g1)
        self.btn_view_norm = self._large_btn("Normal", "table_ins", "Normal AutoXsheet view", checkable=True)
        self.btn_view_norm.setChecked(True)
        self.btn_view_audit = self._large_btn("Audit\nColors", "magic", "Highlight Input / Formula / Output / Error", checkable=True)
        self.btn_view_norm.clicked.connect(lambda: self._emit("audit_mode", False))
        self.btn_view_audit.clicked.connect(lambda: self._emit("audit_mode", True))
        l1.addWidget(self.btn_view_norm)
        l1.addWidget(self.btn_view_audit)
        lay.addWidget(_make_group("Workbook Views", g1))
        lay.addWidget(_sep())

        g2 = QWidget()
        l2 = QVBoxLayout(g2)
        self.btn_gridlines = self._small_btn("Gridlines", None, "Show/Hide Gridlines", checkable=True)
        self.btn_gridlines.setChecked(True)
        self.btn_gridlines.clicked.connect(lambda chk: self._emit("gridlines", chk))
        self.btn_headings = self._small_btn("Headings", None, "Show/Hide Column & Row Headings", checkable=True)
        self.btn_headings.setChecked(True)
        self.btn_headings.clicked.connect(lambda chk: self._emit("headings", chk))
        self.btn_fbar = self._small_btn("Formula Bar", None, "Show/Hide Formula Bar", checkable=True)
        self.btn_fbar.setChecked(True)
        self.btn_fbar.clicked.connect(lambda chk: self._emit("formula_bar_vis", chk))
        l2.addWidget(self.btn_gridlines)
        l2.addWidget(self.btn_headings)
        l2.addWidget(self.btn_fbar)
        lay.addWidget(_make_group("Show", g2))
        lay.addWidget(_sep())

        g3 = QWidget()
        l3 = QHBoxLayout(g3)
        b_z100 = self._large_btn("100%\nZoom", "zoom", "Reset zoom to 100%")
        b_z100.clicked.connect(lambda: self._emit("set_zoom", 100))
        b_zsel = self._large_btn("Zoom to\nSelection", "zoom", "Fit selected cells horizontally")
        b_zsel.clicked.connect(lambda: self._emit("zoom_to_selection"))
        l3.addWidget(b_z100)
        l3.addWidget(b_zsel)
        lay.addWidget(_make_group("Zoom", g3))
        lay.addWidget(_sep())

        g4 = QWidget()
        l4 = QHBoxLayout(g4)
        self.btn_freeze_top = self._large_btn("Freeze\nPanes", "freeze", "Freeze Top Row, First Column, or Unfreeze", checkable=False)
        self.btn_freeze_top.setPopupMode(QToolButton.ToolButtonPopupMode.MenuButtonPopup)
        self.btn_freeze_top.clicked.connect(lambda: self._emit("freeze_mode", "top_row"))
        frz_m = QMenu(self.btn_freeze_top)
        for mode, lbl in [
            ("at_cursor", "Freeze Panes at Active Cell"),
            ("top_row", "Freeze Top Row (A2)"),
            ("first_col", "Freeze First Column (B1)"),
            ("both", "Freeze Row 1 + Col A (B2)"),
            ("none", "Unfreeze Panes"),
        ]:
            act = frz_m.addAction(lbl)
            act.triggered.connect(lambda _=False, m=mode: self._emit("freeze_mode", m))
        self.btn_freeze_top.setMenu(frz_m)

        self.btn_view_fs = self._large_btn("Full\nScreen", "fullscreen", "Full Screen Mode (F11)", checkable=True)
        self.btn_view_fs.clicked.connect(lambda chk: self._emit("fullscreen", chk))
        b_thm_v = self._large_btn("Switch\nTheme", "theme", "Toggle AutoXsheet Dark / Light Theme")
        b_thm_v.clicked.connect(lambda: self._emit("toggle_theme"))
        l4.addWidget(self.btn_freeze_top)
        l4.addWidget(self.btn_view_fs)
        l4.addWidget(b_thm_v)
        lay.addWidget(_make_group("Window & Theme", g4))

        lay.addStretch()
        return w

    # ------------------------------------------------------------------
    # TAB 8: HELP (1:1 Excel 2024)
    # ------------------------------------------------------------------
    def _build_help_tab(self) -> QWidget:
        w = QWidget()
        lay = QHBoxLayout(w)
        lay.setContentsMargins(2, 0, 2, 0)
        lay.setSpacing(4)

        g1 = QWidget()
        l1 = QHBoxLayout(g1)
        b_dict = self._large_btn("Function\nDictionary", "help_book", "Searchable AutoXsheet Function Reference")
        b_dict.clicked.connect(lambda: self._emit("function_help"))
        b_keys = self._large_btn("Keyboard\nShortcuts", "help_book", "View AutoXsheet shortcut keys")
        b_keys.clicked.connect(lambda: self._emit("shortcuts_help"))
        b_ai = self._large_btn("AI Formula\nAssistant", "ai", "Open AI & Local Formula Assistant")
        b_ai.clicked.connect(lambda: self._emit("open_ai_assistant"))
        b_about = self._large_btn("About &&\nNotices", "info_icon", "AutoXsheet Version & Open-Source Notices")
        b_about.clicked.connect(lambda: self._emit("about_licenses"))
        l1.addWidget(b_dict)
        l1.addWidget(b_keys)
        l1.addWidget(b_ai)
        l1.addWidget(b_about)
        lay.addWidget(_make_group("Help & Training", g1))
        lay.addStretch()
        return w

    # ------------------------------------------------------------------
    # TAB 9: AUTOMATE (Zero-Memorization Center)
    # ------------------------------------------------------------------
    def _build_automate_tab(self) -> QWidget:
        w = QWidget()
        lay = QHBoxLayout(w)
        lay.setContentsMargins(2, 0, 2, 0)
        lay.setSpacing(4)

        g_core = QWidget()
        l_core = QHBoxLayout(g_core)
        for lbl, ic, cmd, arg, tip in [
            ("AI\nAssistant", "ai", "open_ai_assistant", None, "Spreadsheet AI Assistant"),
            ("Formula\nWizard", "magic", "open_wizard", "", "Guided formula builder"),
            ("Rule\nBuilder", "logic", "open_rule_builder", None, "Visual IF / ELSE IF / ELSE column rule builder"),
            ("Auto-Fill\nBaris", "fill_down", "smart_fill", None, "Fill column formula down table"),
            ("Baris\nTotal", "autosum", "auto_total_row", None, "Insert TOTAL row"),
            ("Lindungi\nRumus", "shield", "protect_all_iferror", None, "Wrap all formulas with IFERROR"),
            ("Rapikan\nTabel", "table_ins", "auto_format_table", None, "Format header, borders, numbers"),
            ("Bedah\nRumus", "audit", "dissect_cell", None, "Explain active formula"),
            ("Macro\nRecipes", "calc_now", "automation_recipes", None, "Save & replay table cleaning pipelines"),
            ("Export\nCode", "export", "export_py", None, "Export workbook logic to Python/JS/TS/SQL/C#/VBA"),
            ("Add-ins /\nPlugins", "addins", "open_addin_manager", None, "Manage Optional Domain Add-ins (Accounting & 43-Country Tax, Statistics, Payroll, MCP)"),
        ]:
            b = self._large_btn(lbl, ic, tip)
            b.clicked.connect(lambda _=False, c=cmd, a=arg: self._emit(c, a))
            l_core.addWidget(b)
        lay.addWidget(self._grp("grp_core", g_core))

        self._plugins_sep = _sep()
        lay.addWidget(self._plugins_sep)

        g_plugins = QWidget()
        l_plugins = QHBoxLayout(g_plugins)
        for addin_id, lbl, ic, cmd, arg, tip in [
            ("accounting", "Accounting &&\nGlobal Tax", "money", "open_accounting_studio", None, "IFRS / GAAP Journal Audit, 3-in-1 Financials, AR Aging, 43-Country Tax & CSV Export"),
            ("statistics", "Statistik\nSPSS/PLS", "stats", "open_stats_studio", None, "SPSS, SmartPLS, AMOS & EViews Studio"),
            ("hr_payroll", "Payroll &&\nBEP", "money", "open_payroll_bep", None, "Global Payroll Tax, Social Security, Net Pay & BEP (43 Countries)"),
            ("connectors", "SQL /\nREST API", "open", "open_sql_runner", None, "Query workbook via SQL or fetch REST JSON"),
            ("connectors", "MCP\nHub", "ai", "open_mcp_hub", None, "AutoXsheet MCP Server & Client"),
        ]:
            b = self._large_btn(lbl, ic, tip)
            b.clicked.connect(lambda _=False, c=cmd, a=arg: self._emit(c, a))
            l_plugins.addWidget(b)
            self._addin_buttons.setdefault(addin_id, []).append(b)
        self._plugins_grp = self._grp("grp_plugins", g_plugins)
        lay.addWidget(self._plugins_grp)
        lay.addStretch()
        return w

    def sync_addins(self, enabled: List[str]) -> None:
        enabled_set = set(enabled or [])
        any_visible = False
        for key, btns in self._addin_buttons.items():
            vis = key in enabled_set
            if vis:
                any_visible = True
            for b in btns:
                if shiboken6.isValid(b):
                    b.setVisible(vis)
        if hasattr(self, "_plugins_grp") and shiboken6.isValid(self._plugins_grp):
            self._plugins_grp.setVisible(any_visible)
        if hasattr(self, "_plugins_sep") and shiboken6.isValid(self._plugins_sep):
            self._plugins_sep.setVisible(any_visible)

    # Helpers
    def _apply_fill_color(self, hex_col: Optional[str]) -> None:
        self._last_fill_color = hex_col
        self._emit("fill_color", hex_col)

    def _apply_font_color(self, hex_col: str) -> None:
        self._last_font_color = hex_col
        self._emit("font_color", hex_col)

    def sync_style_buttons(self, bold: bool, italic: bool, underline: bool, wrap: bool, font_family: str, font_size: int, num_fmt: str, strike: bool = False) -> None:
        self.btn_bold.setChecked(bold)
        self.btn_italic.setChecked(italic)
        self.btn_under.setChecked(underline)
        self.btn_strike.setChecked(strike)
        self.btn_wrap.setChecked(wrap)
        self.cmb_font.blockSignals(True)
        self.cmb_font.setCurrentText(font_family or "Aptos Narrow")
        self.cmb_font.blockSignals(False)
        self.cmb_size.blockSignals(True)
        self.cmb_size.setCurrentText(str(font_size or 11))
        self.cmb_size.blockSignals(False)
        self.cmb_numfmt.blockSignals(True)
        idx = self.cmb_numfmt.findText(num_fmt)
        self.cmb_numfmt.setCurrentIndex(idx if idx >= 0 else 0)
        self.cmb_numfmt.blockSignals(False)

    def _on_autosave_toggled(self, chk: bool) -> None:
        self.btn_autosave.setText(tr(self._lang, "auto_on" if chk else "auto_off"))
        self._emit("autosave", chk)

    def sync_view_toggles(self, audit_mode: bool, show_formulas: bool) -> None:
        self.btn_audit_colors.setChecked(audit_mode)
        self.btn_view_audit.setChecked(audit_mode)
        self.btn_view_norm.setChecked(not audit_mode)
        self.btn_show_formulas.setChecked(show_formulas)

    def sync_sheet_toggles(self, gridlines: bool, headings: bool, autofilter: bool) -> None:
        for w, val in (
            (self.chk_pl_grid, gridlines),
            (self.btn_gridlines, gridlines),
            (self.chk_pl_hdr, headings),
            (self.btn_headings, headings),
            (self.btn_autofilter, autofilter),
        ):
            w.blockSignals(True)
            w.setChecked(val)
            w.blockSignals(False)

    def sync_fullscreen(self, is_fs: bool) -> None:
        self.btn_fullscreen.setChecked(is_fs)
        self.btn_view_fs.setChecked(is_fs)

    def set_language(self, lang: str) -> None:
        self._lang = lang
        self.btn_file.setText(tr(lang, "file"))
        for key, btn in self._tab_buttons:
            btn.setText(tr(lang, key))
        for g_key, g_lbl in self._i18n_groups:
            if shiboken6.isValid(g_lbl):
                g_lbl.setText(tr(lang, g_key))
        self.txt_search.setPlaceholderText(tr(lang, "search_ph"))
        self.btn_autosave.setText(tr(lang, "auto_on" if self.btn_autosave.isChecked() else "auto_off"))
        self.btn_collapse.setText(tr(lang, "expand_rib" if self._ribbon_collapsed else "collapse_rib"))
        self.btn_toggle_pane.setText(tr(lang, "panel_toggle"))
        self.btn_fullscreen.setToolTip(tr(lang, "fullscreen"))
        self.cmb_lang.blockSignals(True)
        idx = self.cmb_lang.findData(lang)
        if idx >= 0:
            self.cmb_lang.setCurrentIndex(idx)
        self.cmb_lang.blockSignals(False)


class ExcelFormulaBar(QWidget):
    """1:1 Excel 2024 Name Box + Cancel/Enter/fx + Formula Input + Plain-Language Translation Pill."""

    nameBoxSubmitted = Signal(str)
    nameBoxDropClicked = Signal()
    formulaSubmitted = Signal(str)
    formulaLiveEdited = Signal(str)
    fxClicked = Signal()
    cancelClicked = Signal()

    def __init__(self, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setObjectName("FormulaBarWidget")
        self.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)
        self.setFixedHeight(34)
        self._on_dark = True
        self._lang = "id"
        lay = QHBoxLayout(self)
        lay.setContentsMargins(8, 3, 8, 3)
        lay.setSpacing(6)

        nb_box = QFrame()
        nb_box.setObjectName("NameBoxContainer")
        nb_box.setFixedWidth(98)
        nb_l = QHBoxLayout(nb_box)
        nb_l.setContentsMargins(4, 1, 2, 1)
        nb_l.setSpacing(0)
        self.txt_name_box = QLineEdit("A1")
        self.txt_name_box.setObjectName("NameBoxInput")
        self.txt_name_box.setAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
        self.txt_name_box.setToolTip("Name Box: Type cell ref (e.g. H7 or Ringkasan!B2) + Enter")
        self.txt_name_box.returnPressed.connect(lambda: self.nameBoxSubmitted.emit(self.txt_name_box.text()))
        self.btn_nb_drop = QToolButton()
        self.btn_nb_drop.setObjectName("NameBoxDropArrow")
        self.btn_nb_drop.setText("v")
        self.btn_nb_drop.setToolTip("Jump to Cell / Defined Name")
        self.btn_nb_drop.clicked.connect(self.nameBoxDropClicked.emit)
        nb_l.addWidget(self.txt_name_box, 1)
        nb_l.addWidget(self.btn_nb_drop)
        lay.addWidget(nb_box)

        grip = QLabel(":")
        grip.setStyleSheet("color: #6B7280; font-weight: bold; padding: 0 2px;")
        lay.addWidget(grip)

        act_grp = QFrame()
        act_grp.setObjectName("FormulaActionGroup")
        agl = QHBoxLayout(act_grp)
        agl.setContentsMargins(3, 1, 3, 1)
        agl.setSpacing(2)

        self.btn_cancel = QToolButton()
        self.btn_cancel.setObjectName("FormulaActionBtn")
        self.btn_cancel.setToolTip("Cancel edit (Esc)")
        self.btn_cancel.clicked.connect(self.cancelClicked.emit)

        self.btn_enter = QToolButton()
        self.btn_enter.setObjectName("FormulaActionBtn")
        self.btn_enter.setToolTip("Commit value/formula (Enter)")
        self.btn_enter.clicked.connect(lambda: self.formulaSubmitted.emit(self.txt_formula.text()))

        btn_fx = QPushButton("fx")
        btn_fx.setObjectName("FxButton")
        btn_fx.setToolTip("Open Guided Formula Wizard")
        btn_fx.clicked.connect(self.fxClicked.emit)

        agl.addWidget(self.btn_cancel)
        agl.addWidget(self.btn_enter)
        agl.addWidget(btn_fx)
        lay.addWidget(act_grp)

        self.txt_formula = QLineEdit()
        self.txt_formula.setObjectName("FormulaInput")
        self.txt_formula.setPlaceholderText("Cell value or click fx / Assistant Panel to build a formula...")
        self.txt_formula.textEdited.connect(self._on_formula_autocomplete_update)
        self.txt_formula.returnPressed.connect(lambda: self.formulaSubmitted.emit(self.txt_formula.text()))
        self.txt_formula.installEventFilter(self)
        self._formula_completer = QCompleter([f"={fn}(" for fn in sorted(FUNCTION_KB.keys())], self)
        self._formula_completer.setCaseSensitivity(Qt.CaseSensitivity.CaseInsensitive)
        self._formula_completer.setFilterMode(Qt.MatchFlag.MatchContains)
        self._formula_completer.activated.connect(self._on_completer_picked)
        self.txt_formula.setCompleter(self._formula_completer)
        lay.addWidget(self.txt_formula, 2)

        self.lbl_human_pill = QLabel("Ready - Click any cell for live meaning & suggestions")
        self.lbl_human_pill.setObjectName("HumanFormulaPill")
        self.lbl_human_pill.setMaximumWidth(420)
        lay.addWidget(self.lbl_human_pill, 1)
        self.apply_theme("obsidian_pro")

    def _on_formula_autocomplete_update(self, text: str) -> None:
        if not text.startswith("="):
            if self._formula_completer.popup() and self._formula_completer.popup().isVisible():
                self._formula_completer.popup().hide()
        self.formulaLiveEdited.emit(text)

    def _on_completer_picked(self, text: str) -> None:
        self.txt_formula.setText(text)
        self.formulaLiveEdited.emit(text)

    def eventFilter(self, obj, event) -> bool:
        if obj is getattr(self, "txt_formula", None) and event.type() == QEvent.Type.KeyPress and isinstance(event, QKeyEvent):
            if event.key() == Qt.Key.Key_Escape:
                self.cancelClicked.emit()
                return True
        return super().eventFilter(obj, event)

    def apply_theme(self, theme_name: str) -> None:
        self._on_dark = is_dark_theme(theme_name)
        self.btn_cancel.setIcon(make_excel_icon("cancel_x", 14, on_dark=self._on_dark))
        self.btn_cancel.setIconSize(QSize(14, 14))
        self.btn_enter.setIcon(make_excel_icon("check_mark", 14, on_dark=self._on_dark))
        self.btn_enter.setIconSize(QSize(14, 14))

    def set_language(self, lang: str) -> None:
        self._lang = lang
        self.txt_formula.setPlaceholderText(tr(lang, "formula_ph"))
