"""
AutoXslide PowerPoint 2024 Fluent Title Bar + Multi-Tab Ribbon Navigation.
Responsive horizontally scrollable ribbon pages guarantee zero clipping in 1024x680 windowed mode.
"""

from __future__ import annotations
from typing import Any, Dict, List, Optional, Tuple

from PySide6.QtCore import QSize, Qt, Signal
from PySide6.QtWidgets import (
    QButtonGroup, QComboBox, QCompleter, QDoubleSpinBox, QFrame, QGridLayout,
    QHBoxLayout, QLabel, QLineEdit, QMenu, QPushButton, QScrollArea,
    QSizePolicy, QSpinBox, QStackedWidget, QToolButton, QVBoxLayout, QWidget,
)

from engine.deck_model import ANIMATIONS, DECK_THEMES, SLIDE_LAYOUTS, TRANSITIONS
from engine.i18n import SUPPORTED_LANGUAGES, tr
from .slide_icons import get_svg_icon, make_app_window_icon
from .slide_styles import THEME_META, THEME_ORDER, apply_combo_theme, apply_item_view_theme


class TopTitleBar(QWidget):
    """PowerPoint-style title bar with quick access, command search, language, theme & assistant toggles."""

    commandTriggered = Signal(str, dict)
    searchSubmitted = Signal(str)
    languageChanged = Signal(str)
    themeChanged = Signal(str)
    fullscreenToggled = Signal()
    assistantToggled = Signal()

    def __init__(self, lang: str = "en", theme_id: str = "obsidian_pro", parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setObjectName("TopTitleBar")
        self.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)
        self.setFixedHeight(40)
        self.lang = lang
        self.theme_id = theme_id

        lay = QHBoxLayout(self)
        lay.setContentsMargins(6, 3, 6, 3)
        lay.setSpacing(3)

        self.lbl_logo = QLabel()
        self.lbl_logo.setPixmap(make_app_window_icon().pixmap(22, 22))
        lay.addWidget(self.lbl_logo)

        self.btn_autosave = QToolButton()
        self.btn_autosave.setObjectName("TitleQuickBtn")
        self.btn_autosave.setCheckable(True)
        self.btn_autosave.clicked.connect(lambda ch: self.commandTriggered.emit("toggle_autosave", {"enabled": ch}))
        lay.addWidget(self.btn_autosave)

        self.btn_save = self._qbtn("save", "Save (Ctrl+S)", "save_deck")
        self.btn_undo = self._qbtn("undo", "Undo (Ctrl+Z)", "undo")
        self.btn_redo = self._qbtn("redo", "Redo (Ctrl+Y)", "redo")
        self.btn_present = self._qbtn("present", "Start Slide Show (F5)", "present_start")
        for b in (self.btn_save, self.btn_undo, self.btn_redo, self.btn_present):
            lay.addWidget(b)

        self.lbl_doc_title = QLabel("FY2026 Growth & Operations Review — AutoXslide")
        self.lbl_doc_title.setObjectName("TitleDocLabel")
        self.lbl_doc_title.setMinimumWidth(20)
        self.lbl_doc_title.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Preferred)
        lay.addWidget(self.lbl_doc_title, 1)

        self.search_edit = QLineEdit()
        self.search_edit.setObjectName("TitleSearch")
        self.search_edit.setMaximumWidth(155)
        self.search_edit.setMinimumWidth(45)
        self.search_edit.setSizePolicy(QSizePolicy.Policy.Preferred, QSizePolicy.Policy.Fixed)
        self.search_edit.returnPressed.connect(self._on_search)
        lay.addWidget(self.search_edit)

        self.cmb_lang = QComboBox()
        self.cmb_lang.setObjectName("TitleCombo")
        self.cmb_lang.setSizeAdjustPolicy(QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon)
        self.cmb_lang.setMinimumContentsLength(2)
        self.cmb_lang.setMaximumWidth(56)
        for code, lbl in SUPPORTED_LANGUAGES:
            self.cmb_lang.addItem(code.upper(), code)
            idx_item = self.cmb_lang.count() - 1
            self.cmb_lang.setItemData(idx_item, lbl, Qt.ItemDataRole.ToolTipRole)
            pop_lbl = lbl if lbl.upper().startswith(code.upper()) else f"{code.upper()} — {lbl}"
            self.cmb_lang.setItemData(idx_item, pop_lbl, Qt.ItemDataRole.UserRole + 10)
        self.cmb_lang.view().setMinimumWidth(205)
        self.cmb_lang.currentIndexChanged.connect(lambda: self.languageChanged.emit(self.cmb_lang.currentData()))
        lay.addWidget(self.cmb_lang)

        self.cmb_theme = QComboBox()
        self.cmb_theme.setObjectName("TitleCombo")
        self.cmb_theme.setSizeAdjustPolicy(QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon)
        self.cmb_theme.setMinimumContentsLength(6)
        self.cmb_theme.setMaximumWidth(142)
        for tid in THEME_ORDER:
            meta = THEME_META[tid]
            self.cmb_theme.addItem(f"{meta['label']}", tid)
        self.cmb_theme.view().setMinimumWidth(185)
        self.cmb_theme.currentIndexChanged.connect(lambda: self.themeChanged.emit(self.cmb_theme.currentData()))
        lay.addWidget(self.cmb_theme)

        self.btn_fs = QToolButton()
        self.btn_fs.setObjectName("TitleQuickBtn")
        self.btn_fs.setText("F11")
        self.btn_fs.clicked.connect(self.fullscreenToggled.emit)
        lay.addWidget(self.btn_fs)

        self.btn_ai = QPushButton()
        self.btn_ai.setObjectName("TitleActionBtn")
        self.btn_ai.clicked.connect(self.assistantToggled.emit)
        lay.addWidget(self.btn_ai)

        self.set_language(lang)
        self.set_theme(theme_id)

    def _qbtn(self, icon_name: str, tip: str, cmd: str) -> QToolButton:
        b = QToolButton()
        b.setObjectName("TitleQuickBtn")
        b.setIcon(get_svg_icon(icon_name))
        b.setIconSize(QSize(16, 16))
        b.setToolTip(tip)
        b.clicked.connect(lambda: self.commandTriggered.emit(cmd, {}))
        return b

    def set_completer_commands(self, items: List[Tuple[str, str]]) -> None:
        self._cmd_map = {label.lower(): cmd for label, cmd in items}
        comp = QCompleter([lbl for lbl, _ in items], self)
        comp.setCaseSensitivity(Qt.CaseSensitivity.CaseInsensitive)
        comp.setFilterMode(Qt.MatchFlag.MatchContains)
        apply_item_view_theme(comp.popup(), self.theme_id)
        self.search_edit.setCompleter(comp)

    def _on_search(self) -> None:
        txt = self.search_edit.text().strip()
        if not txt:
            return
        cmd = getattr(self, "_cmd_map", {}).get(txt.lower())
        if cmd:
            self.commandTriggered.emit(cmd, {})
        else:
            self.searchSubmitted.emit(txt)
        self.search_edit.clear()

    def set_language(self, lang: str) -> None:
        self.lang = lang
        idx = self.cmb_lang.findData(lang)
        if idx >= 0:
            self.cmb_lang.blockSignals(True)
            self.cmb_lang.setCurrentIndex(idx)
            self.cmb_lang.blockSignals(False)
        self.search_edit.setPlaceholderText(tr(lang, "search_ph"))
        self.btn_autosave.setText(tr(lang, "auto_on" if self.btn_autosave.isChecked() else "auto_off"))
        self.btn_ai.setText(tr(lang, "panel_toggle"))
        self.btn_fs.setToolTip(tr(lang, "fullscreen"))

    def set_theme(self, theme_id: str) -> None:
        self.theme_id = theme_id
        apply_combo_theme(self.cmb_lang, theme_id)
        apply_combo_theme(self.cmb_theme, theme_id)
        comp = self.search_edit.completer()
        if comp is not None:
            apply_item_view_theme(comp.popup(), theme_id)
        idx = self.cmb_theme.findData(theme_id)
        if idx >= 0:
            self.cmb_theme.blockSignals(True)
            self.cmb_theme.setCurrentIndex(idx)
            self.cmb_theme.blockSignals(False)
        self.refresh_icons()

    def refresh_icons(self) -> None:
        header_dark = bool(THEME_META.get(self.theme_id, {}).get("header_is_dark", True))
        hdr_pack = "obsidian" if header_dark else "fluent"
        self.btn_save.setIcon(get_svg_icon("save", pack_id=hdr_pack))
        self.btn_undo.setIcon(get_svg_icon("undo", pack_id=hdr_pack))
        self.btn_redo.setIcon(get_svg_icon("redo", pack_id=hdr_pack))
        self.btn_present.setIcon(get_svg_icon("present", pack_id=hdr_pack))


class SlideRibbonBar(QWidget):
    """Office / PowerPoint 2024 Fluent Ribbon Bar with horizontal scroll protection."""

    commandTriggered = Signal(str, dict)
    fileTabClicked = Signal()

    def __init__(self, lang: str = "en", parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.lang = lang
        self._collapsed = False
        self._tab_buttons: Dict[str, QPushButton] = {}
        self._tab_pages: Dict[str, int] = {}
        self._action_buttons: List[Tuple[QToolButton, str, str]] = []  # btn, icon_name, label_key
        self._group_labels: List[Tuple[QLabel, str]] = []
        self._btn_group = QButtonGroup(self)
        self._btn_group.setExclusive(True)

        root = QVBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)

        # Tab strip (scrollable center prevents clipping/overflow in 1024x680 windowed mode)
        self.tab_strip = QWidget()
        self.tab_strip.setObjectName("RibbonTabStrip")
        self.tab_strip.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)
        self.tab_strip.setFixedHeight(34)
        tlay = QHBoxLayout(self.tab_strip)
        tlay.setContentsMargins(8, 2, 8, 2)
        tlay.setSpacing(4)

        self.btn_file = QPushButton("File")
        self.btn_file.setObjectName("FileTabBtn")
        self.btn_file.clicked.connect(self.fileTabClicked.emit)
        tlay.addWidget(self.btn_file)

        tab_scroll = QScrollArea()
        tab_scroll.setWidgetResizable(True)
        tab_scroll.setFrameShape(QScrollArea.Shape.NoFrame)
        tab_scroll.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        tab_scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        tab_scroll.setMinimumWidth(120)
        tab_inner = QWidget()
        tab_inner_lay = QHBoxLayout(tab_inner)
        tab_inner_lay.setContentsMargins(0, 0, 0, 0)
        tab_inner_lay.setSpacing(2)

        self.tab_keys = [
            "home", "insert", "draw", "design", "transitions",
            "animations", "slideshow", "review", "view", "automate", "help",
        ]
        for key in self.tab_keys:
            b = QPushButton(tr(lang, key))
            b.setObjectName("RibbonTabBtn")
            b.setCheckable(True)
            b.clicked.connect(lambda _=False, k=key: self._select_tab(k))
            self._btn_group.addButton(b)
            self._tab_buttons[key] = b
            tab_inner_lay.addWidget(b)
        tab_inner_lay.addStretch(1)
        tab_scroll.setWidget(tab_inner)
        tlay.addWidget(tab_scroll, 1)

        self.btn_collapse = QPushButton(tr(lang, "collapse_rib"))
        self.btn_collapse.setObjectName("RibbonTabBtn")
        self.btn_collapse.clicked.connect(self._toggle_collapse)
        tlay.addWidget(self.btn_collapse)
        root.addWidget(self.tab_strip)

        # Stacked Ribbon pages
        self.ribbon_stack = QStackedWidget()
        self.ribbon_stack.setObjectName("RibbonPages")
        self.ribbon_stack.setFixedHeight(112)
        root.addWidget(self.ribbon_stack)

        self._build_all_pages()
        self._select_tab("home")

    def _select_tab(self, key: str) -> None:
        if key in self._tab_buttons:
            self._tab_buttons[key].setChecked(True)
        if key in self._tab_pages:
            self.ribbon_stack.setCurrentIndex(self._tab_pages[key])
        if self._collapsed:
            self._toggle_collapse()

    def _toggle_collapse(self) -> None:
        self._collapsed = not self._collapsed
        self.ribbon_stack.setVisible(not self._collapsed)
        self.btn_collapse.setText(tr(self.lang, "expand_rib" if self._collapsed else "collapse_rib"))

    def _make_page_scroll(self, key: str) -> Tuple[QHBoxLayout, QWidget]:
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)
        scroll.setFrameShape(QScrollArea.Shape.NoFrame)
        inner = QWidget()
        hlay = QHBoxLayout(inner)
        hlay.setContentsMargins(8, 6, 8, 6)
        hlay.setSpacing(8)
        scroll.setWidget(inner)
        idx = self.ribbon_stack.addWidget(scroll)
        self._tab_pages[key] = idx
        return hlay, inner

    def _make_group(self, title_key: str) -> Tuple[QFrame, QHBoxLayout]:
        card = QFrame()
        card.setObjectName("RibbonGroupCard")
        vlay = QVBoxLayout(card)
        vlay.setContentsMargins(6, 4, 6, 3)
        vlay.setSpacing(2)
        body = QHBoxLayout()
        body.setSpacing(4)
        vlay.addLayout(body, 1)
        lbl = QLabel(tr(self.lang, title_key))
        lbl.setObjectName("RibbonGroupTitle")
        lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
        vlay.addWidget(lbl)
        self._group_labels.append((lbl, title_key))
        return card, body

    def _rbtn(self, label_key_or_text: str, icon_name: str, cmd: str, params: Optional[Dict[str, Any]] = None, is_key: bool = True, checkable: bool = False) -> QToolButton:
        b = QToolButton()
        b.setObjectName("RibbonBtn")
        b.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextUnderIcon)
        b.setIcon(get_svg_icon(icon_name))
        b.setIconSize(QSize(24, 24))
        b.setMinimumWidth(68)
        b.setMaximumHeight(82)
        b.setCheckable(checkable)
        txt = tr(self.lang, label_key_or_text) if is_key else label_key_or_text
        b.setText(txt)
        p = dict(params or {})
        if checkable:
            b.clicked.connect(lambda ch, c=cmd, par=p: self.commandTriggered.emit(c, {**par, "checked": ch}))
        else:
            b.clicked.connect(lambda _=False, c=cmd, par=p: self.commandTriggered.emit(c, par))
        if is_key:
            self._action_buttons.append((b, icon_name, label_key_or_text))
        else:
            self._action_buttons.append((b, icon_name, ""))
        return b

    def _mbtn(self, label: str, icon_name: str, menu_items: List[Tuple[str, str, Dict[str, Any]]], label_key: str = "") -> QToolButton:
        b = QToolButton()
        b.setObjectName("RibbonBtn")
        b.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextUnderIcon)
        b.setIcon(get_svg_icon(icon_name))
        b.setIconSize(QSize(24, 24))
        b.setMinimumWidth(68)
        b.setMaximumHeight(82)
        b.setText(label)
        b.setPopupMode(QToolButton.ToolButtonPopupMode.InstantPopup)
        m = QMenu(b)
        for m_lbl, m_cmd, m_par in menu_items:
            act = m.addAction(m_lbl)
            act.triggered.connect(lambda _=False, c=m_cmd, p=dict(m_par): self.commandTriggered.emit(c, p))
        b.setMenu(m)
        self._action_buttons.append((b, icon_name, label_key))
        return b

    def _build_all_pages(self) -> None:
        # 1. HOME TAB (1:1 PowerPoint Home Ribbon)
        h_lay, _ = self._make_page_scroll("home")

        c_sl, g_sl = self._make_group("grp_slides")
        layout_items = [(lt.replace("_", " ").title(), "new_slide_layout", {"layout": lt}) for lt in SLIDE_LAYOUTS]
        btn_new = self._mbtn(tr(self.lang, "new_slide"), "new_slide", layout_items, label_key="new_slide")
        lay_switch_items = [(lt.replace("_", " ").title(), "set_slide_layout", {"layout": lt}) for lt in SLIDE_LAYOUTS]
        btn_lay = self._mbtn(tr(self.lang, "layout"), "layout", lay_switch_items, label_key="layout")
        btn_reset = self._rbtn("Reset", "reset", "reset_slide", is_key=False)
        btn_sec = self._rbtn("Section", "section", "open_sections", is_key=False)
        btn_dup = self._rbtn("dup_slide", "duplicate", "duplicate_slide")
        btn_del = self._rbtn("del_slide", "delete", "delete_slide")
        for w in (btn_new, btn_lay, btn_reset, btn_sec, btn_dup, btn_del):
            g_sl.addWidget(w)
        g_sl.addWidget(self._rbtn("AI Slide\nMaker", "mcp", "open_ai_slide_maker", is_key=False))
        h_lay.addWidget(c_sl)

        c_cb, g_cb = self._make_group("grp_clipboard")
        g_cb.addWidget(self._rbtn("Cut", "cut", "cut_element", is_key=False))
        g_cb.addWidget(self._rbtn("Copy", "copy", "copy_element", is_key=False))
        g_cb.addWidget(self._rbtn("Paste", "paste", "paste_element", is_key=False))
        g_cb.addWidget(self._rbtn("Format\nPainter", "format_painter", "toggle_format_painter", is_key=False))
        h_lay.addWidget(c_cb)

        c_fn, g_fn = self._make_group("grp_font")
        fn_grid = QGridLayout()
        fn_grid.setSpacing(3)
        self.cmb_font_family = QComboBox()
        self.cmb_font_family.addItems(["Segoe UI", "Inter", "Arial", "Calibri", "Georgia", "Consolas"])
        self.cmb_font_family.setFixedWidth(104)
        self.cmb_font_family.currentTextChanged.connect(lambda ff: self.commandTriggered.emit("set_font_family", {"font_family": ff}))
        self.spn_font_size = QSpinBox()
        self.spn_font_size.setRange(8, 96)
        self.spn_font_size.setValue(18)
        self.spn_font_size.setFixedWidth(58)
        self.spn_font_size.valueChanged.connect(lambda sz: self.commandTriggered.emit("set_font_size", {"font_size": sz}))
        b_inc = QPushButton("A+")
        b_inc.setFixedSize(30, 24)
        b_inc.clicked.connect(lambda: self.commandTriggered.emit("step_font_size", {"delta": 2}))
        b_dec = QPushButton("A-")
        b_dec.setFixedSize(30, 24)
        b_dec.clicked.connect(lambda: self.commandTriggered.emit("step_font_size", {"delta": -2}))
        fn_grid.addWidget(self.cmb_font_family, 0, 0, 1, 3)
        fn_grid.addWidget(self.spn_font_size, 0, 3, 1, 2)
        fn_grid.addWidget(b_inc, 0, 5)
        fn_grid.addWidget(b_dec, 0, 6)

        for ci, (lbl, cmd) in enumerate([
            ("B", "toggle_bold"), ("I", "toggle_italic"), ("U", "toggle_underline"),
            ("S", "toggle_strike"), ("Aa", "cycle_case"), ("A", "pick_text_color"), ("Clr", "clear_formatting"),
        ]):
            fb = QPushButton(lbl)
            fb.setFixedSize(30 if len(lbl) > 1 else 26, 24)
            if lbl == "B":
                fb.setStyleSheet("font-weight:800;")
            elif lbl == "I":
                fb.setStyleSheet("font-style:italic; font-weight:700;")
            elif lbl == "U":
                fb.setStyleSheet("text-decoration:underline; font-weight:700;")
            elif lbl == "S":
                fb.setStyleSheet("text-decoration:line-through; font-weight:700;")
            fb.clicked.connect(lambda _=False, c=cmd: self.commandTriggered.emit(c, {}))
            fn_grid.addWidget(fb, 1, ci)
        g_fn.addLayout(fn_grid)
        h_lay.addWidget(c_fn)

        c_pr, g_pr = self._make_group("grp_paragraph")
        pr_grid = QGridLayout()
        pr_grid.setSpacing(3)
        for ci, (iname, al) in enumerate([
            ("align_left", "left"), ("align_center", "center"),
            ("align_right", "right"), ("align_justify", "justify"),
        ]):
            ab = QPushButton()
            ab.setIcon(get_svg_icon(iname, size=16))
            ab.setIconSize(QSize(14, 14))
            ab.setFixedSize(26, 24)
            ab.setToolTip(f"Align {al.title()}")
            ab.clicked.connect(lambda _=False, a=al: self.commandTriggered.emit("set_align", {"align": a}))
            self._action_buttons.append((ab, iname, ""))
            pr_grid.addWidget(ab, 0, ci)

        b_bul = QPushButton()
        b_bul.setIcon(get_svg_icon("bullets", size=16))
        b_bul.setIconSize(QSize(14, 14))
        b_bul.setFixedSize(26, 24)
        b_bul.setToolTip("Toggle Bullets")
        b_bul.clicked.connect(lambda: self.commandTriggered.emit("toggle_list", {"style": "bullet"}))
        self._action_buttons.append((b_bul, "bullets", ""))
        pr_grid.addWidget(b_bul, 0, 4)

        b_num = QPushButton()
        b_num.setIcon(get_svg_icon("numbering", size=16))
        b_num.setIconSize(QSize(14, 14))
        b_num.setFixedSize(26, 24)
        b_num.setToolTip("Toggle Numbering")
        b_num.clicked.connect(lambda: self.commandTriggered.emit("toggle_list", {"style": "number"}))
        self._action_buttons.append((b_num, "numbering", ""))
        pr_grid.addWidget(b_num, 0, 5)

        for ci, (lbl, va) in enumerate([("Top", "top"), ("Mid", "middle"), ("Bot", "bottom")]):
            vb = QPushButton(lbl)
            vb.setFixedHeight(24)
            vb.clicked.connect(lambda _=False, v=va: self.commandTriggered.emit("set_valign", {"valign": v}))
            pr_grid.addWidget(vb, 1, ci)

        b_sp = QToolButton()
        b_sp.setObjectName("RibbonBtn")
        b_sp.setIcon(get_svg_icon("line_spacing", size=16))
        b_sp.setIconSize(QSize(15, 15))
        b_sp.setFixedSize(32, 24)
        b_sp.setToolTip("Line Spacing")
        b_sp.setPopupMode(QToolButton.ToolButtonPopupMode.InstantPopup)
        sp_menu = QMenu(b_sp)
        for sp_v in (1.0, 1.15, 1.5, 2.0):
            act = sp_menu.addAction(f"Spacing {sp_v:.2f}")
            act.triggered.connect(lambda _=False, v=sp_v: self.commandTriggered.emit("set_line_spacing", {"spacing": v}))
        b_sp.setMenu(sp_menu)
        self._action_buttons.append((b_sp, "line_spacing", ""))
        pr_grid.addWidget(b_sp, 1, 3)

        b_ind_dec = QPushButton("<-")
        b_ind_dec.setFixedSize(26, 24)
        b_ind_dec.setToolTip("Decrease List Level")
        b_ind_dec.clicked.connect(lambda: self.commandTriggered.emit("step_indent", {"delta": -1}))
        b_ind_inc = QPushButton("->")
        b_ind_inc.setFixedSize(26, 24)
        b_ind_inc.setToolTip("Increase List Level")
        b_ind_inc.clicked.connect(lambda: self.commandTriggered.emit("step_indent", {"delta": 1}))
        pr_grid.addWidget(b_ind_dec, 1, 4)
        pr_grid.addWidget(b_ind_inc, 1, 5)

        g_pr.addLayout(pr_grid)
        h_lay.addWidget(c_pr)

        c_dr, g_dr = self._make_group("grp_drawing")
        g_dr.addWidget(self._rbtn("textbox", "textbox", "insert_element", {"kind": "text"}))
        shape_items = [
            ("Rectangle", "insert_element", {"kind": "rect"}),
            ("Rounded Rect", "insert_element", {"kind": "round_rect"}),
            ("Oval / Circle", "insert_element", {"kind": "ellipse"}),
            ("Triangle", "insert_element", {"kind": "triangle"}),
            ("Diamond", "insert_element", {"kind": "diamond"}),
            ("Trapezoid", "insert_element", {"kind": "trapezoid"}),
            ("Parallelogram", "insert_element", {"kind": "parallelogram"}),
            ("Cylinder / Database", "insert_element", {"kind": "cylinder"}),
            ("Pentagon", "insert_element", {"kind": "pentagon"}),
            ("Hexagon", "insert_element", {"kind": "hexagon"}),
            ("5-Point Star", "insert_element", {"kind": "star_5"}),
            ("Chevron Arrow", "insert_element", {"kind": "chevron"}),
            ("Plus / Cross", "insert_element", {"kind": "plus_cross"}),
            ("Cloud", "insert_element", {"kind": "cloud"}),
            ("Heart", "insert_element", {"kind": "heart"}),
            ("Right Arrow", "insert_element", {"kind": "arrow_right"}),
            ("Line", "insert_element", {"kind": "line"}),
            ("Callout Bubble", "insert_element", {"kind": "callout"}),
            ("Rounded Callout", "insert_element", {"kind": "callout_round"}),
            ("Left Brace {", "insert_element", {"kind": "brace_left"}),
            ("Right Brace }", "insert_element", {"kind": "brace_right"}),
        ]
        g_dr.addWidget(self._mbtn("Shapes", "shapes", shape_items))
        fill_items = [
            ("Pick Fill Color...", "pick_fill_color", {}),
            ("Eyedropper Sample Fill", "start_eyedropper", {"target": "fill_color"}),
            ("No Fill (Transparent)", "clear_fill_color", {}),
            ("Pick Outline Color...", "pick_border_color", {}),
            ("Eyedropper Sample Outline", "start_eyedropper", {"target": "border_color"}),
            ("Eyedropper Sample Text", "start_eyedropper", {"target": "text_color"}),
            ("No Outline", "clear_border_color", {}),
            ("Outline: Solid", "set_border_dash", {"dash": "solid"}),
            ("Outline: Dashed", "set_border_dash", {"dash": "dash"}),
            ("Outline: Dotted", "set_border_dash", {"dash": "dot"}),
            ("Toggle Drop Shadow", "toggle_shadow", {}),
        ]
        g_dr.addWidget(self._mbtn("Fill &\nOutline", "eyedropper", fill_items))
        h_lay.addWidget(c_dr)

        c_ar, g_ar = self._make_group("grp_arrange")
        align_items = [
            ("Align Left", "align_element", {"mode": "left"}),
            ("Align Center", "align_element", {"mode": "center_h"}),
            ("Align Right", "align_element", {"mode": "right"}),
            ("Align Top", "align_element", {"mode": "top"}),
            ("Align Middle", "align_element", {"mode": "middle_v"}),
            ("Align Bottom", "align_element", {"mode": "bottom"}),
            ("Distribute Horizontally", "distribute_elements", {"axis": "horizontal"}),
            ("Distribute Vertically", "distribute_elements", {"axis": "vertical"}),
        ]
        g_ar.addWidget(self._mbtn("Align", "align", align_items))
        grp_items = [
            ("Group Selected (Ctrl+G)", "group_selected", {}),
            ("Ungroup (Ctrl+Shift+G)", "ungroup_selected", {}),
            ("Bring to Front", "z_order", {"action": "front"}),
            ("Bring Forward", "z_order", {"action": "forward"}),
            ("Send Backward", "z_order", {"action": "backward"}),
            ("Send to Back", "z_order", {"action": "back"}),
            ("Flip Horizontal", "flip_element", {"axis": "h"}),
            ("Flip Vertical", "flip_element", {"axis": "v"}),
        ]
        g_ar.addWidget(self._mbtn("Group &\nOrder", "group", grp_items))
        g_ar.addWidget(self._rbtn("Selection\nPane", "selection_pane", "open_selection_pane", is_key=False))
        g_ar.addWidget(self._rbtn("Replace\nFonts", "find_replace", "open_replace_fonts", is_key=False))
        h_lay.addWidget(c_ar)
        h_lay.addStretch(1)

        # 2. INSERT TAB (1:1 PowerPoint Insert Ribbon)
        i_lay, _ = self._make_page_scroll("insert")
        c_is, g_is = self._make_group("grp_slides")
        g_is.addWidget(self._rbtn("new_slide", "new_slide", "new_slide"))
        g_is.addWidget(self._rbtn("Reuse\nSlides", "open", "reuse_slides", is_key=False))
        i_lay.addWidget(c_is)

        c_it, g_it = self._make_group("grp_tables")
        tbl_items = [
            ("Insert 3x3 Table", "insert_table", {"rows": 3, "cols": 3}),
            ("Insert 4x4 Table", "insert_table", {"rows": 4, "cols": 4}),
            ("Insert 5x4 Financial Table", "insert_table", {"rows": 5, "cols": 4}),
        ]
        g_it.addWidget(self._mbtn(tr(self.lang, "table"), "table", tbl_items, label_key="table"))
        i_lay.addWidget(c_it)

        c_im, g_im = self._make_group("grp_images")
        g_im.addWidget(self._rbtn("image", "image", "insert_image"))
        g_im.addWidget(self._rbtn("Image\nPalette", "theme", "open_image_palette", is_key=False))
        i_lay.addWidget(c_im)

        c_sh, g_sh = self._make_group("grp_drawing")
        g_sh.addWidget(self._mbtn("Shapes", "shapes", shape_items))
        smartart_items = [
            ("3-Step Process Flow", "insert_smartart", {"diagram": "process_3step"}),
            ("3-Tier Pyramid Hierarchy", "insert_smartart", {"diagram": "pyramid_hierarchy"}),
            ("4-Quadrant Cycle Matrix", "insert_smartart", {"diagram": "cycle_matrix"}),
            ("Q1-Q4 Milestone Timeline", "insert_smartart", {"diagram": "timeline_4"}),
        ]
        g_sh.addWidget(self._mbtn("SmartArt", "smartart", smartart_items))
        g_sh.addWidget(self._rbtn("KPI Card", "shapes", "insert_element", {"kind": "kpi_card"}, is_key=False))
        g_sh.addWidget(self._rbtn("Badge", "shapes", "insert_element", {"kind": "badge"}, is_key=False))
        i_lay.addWidget(c_sh)

        c_ch, g_ch = self._make_group("grp_charts")
        g_ch.addWidget(self._rbtn("Bar Chart", "chart", "insert_chart", {"kind": "chart_bar"}, is_key=False))
        g_ch.addWidget(self._rbtn("Line Chart", "chart", "insert_chart", {"kind": "chart_line"}, is_key=False))
        g_ch.addWidget(self._rbtn("Pie Chart", "chart", "insert_chart", {"kind": "chart_pie"}, is_key=False))
        more_charts = [
            ("Horizontal Bar Chart", "insert_chart", {"kind": "chart_hbar"}),
            ("Stacked Bar Chart", "insert_chart", {"kind": "chart_stacked"}),
            ("Area Chart", "insert_chart", {"kind": "chart_area"}),
            ("Doughnut Chart", "insert_chart", {"kind": "chart_doughnut"}),
        ]
        g_ch.addWidget(self._mbtn("More\nCharts", "chart", more_charts))
        i_lay.addWidget(c_ch)

        c_tx, g_tx = self._make_group("grp_text_links")
        g_tx.addWidget(self._rbtn("textbox", "textbox", "insert_element", {"kind": "text"}))
        g_tx.addWidget(self._rbtn("WordArt", "textbox", "insert_wordart", is_key=False))
        g_tx.addWidget(self._rbtn("Equation", "equation", "open_equation_symbols", is_key=False))
        g_tx.addWidget(self._rbtn("Link", "link", "open_insert_link", is_key=False))
        g_tx.addWidget(self._rbtn("Summary\nZoom", "smartart", "insert_summary_zoom", is_key=False))
        g_tx.addWidget(self._rbtn("Header &&\nFooter", "header_footer", "open_header_footer", is_key=False))
        g_tx.addWidget(self._rbtn("Comment", "comments", "open_comments", is_key=False))
        i_lay.addWidget(c_tx)
        i_lay.addStretch(1)

        # 3. DRAW TAB
        d_lay, _ = self._make_page_scroll("draw")
        c_dw, g_dw = self._make_group("grp_draw_tools")
        self.btn_draw_toggle = self._rbtn("Ink Pen", "pen", "toggle_draw_mode", {"mode": "pen"}, is_key=False, checkable=True)
        self.btn_hl_toggle = self._rbtn("Highlighter", "highlighter", "toggle_draw_mode", {"mode": "highlighter"}, is_key=False, checkable=True)
        g_dw.addWidget(self.btn_draw_toggle)
        g_dw.addWidget(self.btn_hl_toggle)
        g_dw.addWidget(self._rbtn("Pen Color", "theme", "pick_draw_color", is_key=False))
        g_dw.addWidget(self._rbtn("Red Pen", "pen", "set_draw_preset", {"color": "#EF4444", "width": 3.0}, is_key=False))
        g_dw.addWidget(self._rbtn("Blue Pen", "pen", "set_draw_preset", {"color": "#2563EB", "width": 3.0}, is_key=False))
        g_dw.addWidget(self._rbtn("Clear Ink", "eraser", "clear_slide_ink", is_key=False))
        d_lay.addWidget(c_dw)
        d_lay.addStretch(1)

        # 4. DESIGN TAB
        ds_lay, _ = self._make_page_scroll("design")
        c_dt, g_dt = self._make_group("grp_themes")
        for tid, preset in DECK_THEMES.items():
            tb = QToolButton()
            tb.setObjectName("RibbonBtn")
            tb.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextUnderIcon)
            tb.setIcon(get_svg_icon("theme"))
            tb.setIconSize(QSize(22, 22))
            tb.setMinimumWidth(64)
            tb.setText(preset.name.replace(" ", "\n"))
            tb.clicked.connect(lambda _=False, t=tid: self.commandTriggered.emit("apply_deck_theme", {"theme_id": t}))
            self._action_buttons.append((tb, "theme", ""))
            g_dt.addWidget(tb)
        ds_lay.addWidget(c_dt)

        c_dc, g_dc = self._make_group("grp_customize")
        size_items = [
            ("Widescreen 16:9", "set_aspect", {"aspect": "16:9"}),
            ("Standard 4:3", "set_aspect", {"aspect": "4:3"}),
            ("Custom Slide Size...", "open_custom_slide_size", {}),
        ]
        g_dc.addWidget(self._mbtn("Slide Size", "layout", size_items))
        g_dc.addWidget(self._rbtn("Slide BG", "theme", "pick_slide_bg", is_key=False))
        g_dc.addWidget(self._rbtn("Slide\nMaster", "master", "open_slide_master", is_key=False))
        ds_lay.addWidget(c_dc)
        ds_lay.addStretch(1)

        # 5. TRANSITIONS TAB
        tr_lay, _ = self._make_page_scroll("transitions")
        c_tr, g_tr = self._make_group("grp_transition")
        self.cmb_transition = QComboBox()
        for tname in TRANSITIONS:
            self.cmb_transition.addItem(tname.replace("_", " ").title(), tname)
        self.cmb_transition.currentIndexChanged.connect(
            lambda: self.commandTriggered.emit("set_transition", {"transition": self.cmb_transition.currentData()})
        )
        g_tr.addWidget(self.cmb_transition)
        g_tr.addWidget(QLabel("Auto (s):"))
        self.spn_auto_adv = QDoubleSpinBox()
        self.spn_auto_adv.setRange(0.0, 120.0)
        self.spn_auto_adv.setSingleStep(1.0)
        self.spn_auto_adv.setValue(0.0)
        self.spn_auto_adv.setFixedWidth(62)
        self.spn_auto_adv.valueChanged.connect(lambda v: self.commandTriggered.emit("set_auto_advance", {"sec": v}))
        g_tr.addWidget(self.spn_auto_adv)
        g_tr.addWidget(self._rbtn("Apply All", "transition", "apply_transition_all", is_key=False))
        g_tr.addWidget(self._rbtn("Preview", "present", "present_current", is_key=False))
        tr_lay.addWidget(c_tr)
        tr_lay.addStretch(1)

        # 6. ANIMATIONS TAB
        an_lay, _ = self._make_page_scroll("animations")
        c_an, g_an = self._make_group("grp_anim")
        self.cmb_anim = QComboBox()
        for aname in ANIMATIONS:
            self.cmb_anim.addItem(aname.replace("_", " ").title(), aname)
        self.cmb_anim.currentIndexChanged.connect(
            lambda: self.commandTriggered.emit("set_animation", {"animation": self.cmb_anim.currentData()})
        )
        g_an.addWidget(self.cmb_anim)
        g_an.addWidget(self._rbtn("Clear Anim", "reset", "set_animation", {"animation": "none"}, is_key=False))
        g_an.addWidget(self._rbtn("Present (F5)", "present", "present_start", is_key=False))
        an_lay.addWidget(c_an)
        an_lay.addStretch(1)

        # 7. SLIDE SHOW TAB
        ss_lay, _ = self._make_page_scroll("slideshow")
        c_ss, g_ss = self._make_group("grp_start_show")
        g_ss.addWidget(self._rbtn("present_start", "present", "present_start"))
        g_ss.addWidget(self._rbtn("present_curr", "present", "present_current"))
        g_ss.addWidget(self._rbtn("presenter_view", "presenter_view", "open_presenter_view"))
        g_ss.addWidget(self._rbtn("Rehearse\nTimings", "timer", "rehearse_timings", is_key=False))
        g_ss.addWidget(self._rbtn("Timing\nReport", "word_count", "open_rehearsal_report", is_key=False))
        self.btn_loop_toggle = self._rbtn("Loop\nShow", "loop", "toggle_loop_show", is_key=False, checkable=True)
        g_ss.addWidget(self.btn_loop_toggle)
        g_ss.addWidget(self._rbtn("Hide Slide", "layout", "toggle_hide_slide", is_key=False))
        ss_lay.addWidget(c_ss)
        ss_lay.addStretch(1)

        # 8. REVIEW TAB
        rv_lay, _ = self._make_page_scroll("review")
        c_rv, g_rv = self._make_group("grp_audit")
        g_rv.addWidget(self._rbtn("quality_audit", "audit", "open_deck_audit"))
        g_rv.addWidget(self._rbtn("Auto-Fix\nDeck", "reset", "auto_audit_fix", is_key=False))
        g_rv.addWidget(self._rbtn("Word Count", "word_count", "open_word_count", is_key=False))
        g_rv.addWidget(self._rbtn("find_replace", "find_replace", "open_find_replace"))
        g_rv.addWidget(self._rbtn("Comments", "comments", "open_comments", is_key=False))
        g_rv.addWidget(self._rbtn("Compare\n.pptx", "compare", "open_compare_decks", is_key=False))
        rv_lay.addWidget(c_rv)
        rv_lay.addStretch(1)

        # 9. VIEW TAB
        vw_lay, _ = self._make_page_scroll("view")
        c_vw, g_vw = self._make_group("grp_views")
        g_vw.addWidget(self._rbtn("Normal", "layout", "set_view_mode", {"mode": "normal"}, is_key=False))
        g_vw.addWidget(self._rbtn("Slide Sorter", "duplicate", "set_view_mode", {"mode": "sorter"}, is_key=False))
        g_vw.addWidget(self._rbtn("Notes Page", "recipes", "set_view_mode", {"mode": "notes_page"}, is_key=False))
        g_vw.addWidget(self._rbtn("Reading View", "reading_view", "set_view_mode", {"mode": "reading"}, is_key=False))
        g_vw.addWidget(self._rbtn("Slide Master", "master", "open_slide_master", is_key=False))
        g_vw.addWidget(self._rbtn("Gridlines", "table", "toggle_grid", is_key=False))
        g_vw.addWidget(self._rbtn("Rulers", "rulers", "toggle_rulers", is_key=False))
        g_vw.addWidget(self._rbtn("Notes Bar", "comments", "toggle_notes", is_key=False))
        g_vw.addWidget(self._rbtn("Fit Stage", "present", "zoom_fit", is_key=False))
        g_vw.addWidget(self._rbtn("Zoom +", "zoom_in", "zoom_step", {"delta": 15}, is_key=False))
        g_vw.addWidget(self._rbtn("Zoom -", "zoom_out", "zoom_step", {"delta": -15}, is_key=False))
        vw_lay.addWidget(c_vw)
        vw_lay.addStretch(1)

        # 10. AUTOMATE TAB
        au_lay, _ = self._make_page_scroll("automate")
        c_au, g_au = self._make_group("grp_mcp")
        g_au.addWidget(self._rbtn("recipes_btn", "recipes", "open_recipes"))
        g_au.addWidget(self._rbtn("AI Slide\nMaker", "mcp", "open_ai_slide_maker", is_key=False))
        g_au.addWidget(self._rbtn("Outline\nto Deck", "smartart", "open_outline_generator", is_key=False))
        g_au.addWidget(self._rbtn("CSV to\nTable", "table", "import_csv_table", is_key=False))
        g_au.addWidget(self._rbtn("CSV to\nChart", "chart", "import_csv_chart", is_key=False))
        g_au.addWidget(self._rbtn("mcp_hub", "mcp", "open_mcp_hub"))
        g_au.addWidget(self._rbtn("Export PDF", "export", "export_pdf", is_key=False))
        handout_items = [
            ("2 Slides per Page", "export_handout_pdf", {"per_page": 2}),
            ("4 Slides per Page", "export_handout_pdf", {"per_page": 4}),
            ("6 Slides per Page", "export_handout_pdf", {"per_page": 6}),
        ]
        g_au.addWidget(self._mbtn("Handout\nPDF", "export", handout_items))
        g_au.addWidget(self._rbtn("Export HTML5", "export", "export_html", is_key=False))
        g_au.addWidget(self._rbtn("Script .txt", "word_count", "export_script_txt", is_key=False))
        au_lay.addWidget(c_au)
        au_lay.addStretch(1)

        # 11. HELP TAB
        hl_lay, _ = self._make_page_scroll("help")
        c_hl, g_hl = self._make_group("grp_help")
        g_hl.addWidget(self._rbtn("options_btn", "options", "open_options"))
        g_hl.addWidget(self._rbtn("Shortcuts", "shortcuts", "open_shortcuts", is_key=False))
        g_hl.addWidget(self._rbtn("about_btn", "about", "open_about"))
        hl_lay.addWidget(c_hl)
        hl_lay.addStretch(1)

    def command_catalog(self) -> List[Tuple[str, str]]:
        return [
            ("New Slide (Ctrl+M)", "new_slide"),
            ("Reset Slide Layout", "reset_slide"),
            ("Duplicate Slide", "duplicate_slide"),
            ("Delete Slide", "delete_slide"),
            ("Format Painter", "toggle_format_painter"),
            ("Insert Text Box", "insert_text"),
            ("Insert WordArt Title", "insert_wordart"),
            ("Insert SmartArt Diagram", "insert_smartart"),
            ("Header & Footer / Slide Numbers", "open_header_footer"),
            ("Insert Bar Chart", "insert_chart_bar"),
            ("Insert Horizontal Bar Chart", "insert_chart_hbar"),
            ("Insert Stacked Bar Chart", "insert_chart_stacked"),
            ("Insert Line Chart", "insert_chart_line"),
            ("Insert Area Chart", "insert_chart_area"),
            ("Insert Pie Chart", "insert_chart_pie"),
            ("Insert Doughnut Chart", "insert_chart_doughnut"),
            ("Flip Horizontal", "flip_h"),
            ("Flip Vertical", "flip_v"),
            ("Insert Table", "insert_table"),
            ("Insert Picture", "insert_image"),
            ("Start Slide Show (F5)", "present_start"),
            ("From Current Slide (Shift+F5)", "present_current"),
            ("Presenter View", "open_presenter_view"),
            ("Rehearse Timings", "rehearse_timings"),
            ("Deck Quality Audit", "open_deck_audit"),
            ("Word Count & Statistics", "open_word_count"),
            ("Slide Comments", "open_comments"),
            ("Compare Presentations (.pptx)", "open_compare_decks"),
            ("Find and Replace", "open_find_replace"),
            ("Replace Fonts", "open_replace_fonts"),
            ("Manage Slide Sections", "open_sections"),
            ("Group Selected (Ctrl+G)", "group_selected"),
            ("Ungroup Selected (Ctrl+Shift+G)", "ungroup_selected"),
            ("Selection Pane", "open_selection_pane"),
            ("Slide Master Studio", "open_slide_master"),
            ("Custom Slide Size", "open_custom_slide_size"),
            ("Equation & Symbols", "open_equation_symbols"),
            ("Insert Action Link", "open_insert_link"),
            ("Summary Zoom Slide", "insert_summary_zoom"),
            ("Notes Page View", "set_view_mode_notes"),
            ("Reading View", "set_view_mode_reading"),
            ("Toggle Rulers", "toggle_rulers"),
            ("Automation Recipes", "open_recipes"),
            ("AI Slide Maker (Unlimited / Docx to Deck)", "open_ai_slide_maker"),
            ("Outline to Deck Generator", "open_outline_generator"),
            ("Import CSV to Table", "import_csv_table"),
            ("Import CSV to Chart", "import_csv_chart"),
            ("MCP Hub Studio", "open_mcp_hub"),
            ("Export PDF", "export_pdf"),
            ("Export Handout PDF", "export_handout_pdf"),
            ("Export HTML5", "export_html"),
            ("Export Speaker Script (.txt)", "export_script_txt"),
            ("Keyboard Shortcuts", "open_shortcuts"),
            ("Options & Themes", "open_options"),
            ("About AutoXslide", "open_about"),
        ]

    def set_language(self, lang: str) -> None:
        self.lang = lang
        self.btn_file.setText(tr(lang, "file"))
        for k, b in self._tab_buttons.items():
            b.setText(tr(lang, k))
        self.btn_collapse.setText(tr(lang, "expand_rib" if self._collapsed else "collapse_rib"))
        for lbl, key in self._group_labels:
            lbl.setText(tr(lang, key))
        for btn, _iname, key in self._action_buttons:
            if key:
                btn.setText(tr(lang, key))

    def refresh_icons(self) -> None:
        for btn, iname, _key in self._action_buttons:
            btn.setIcon(get_svg_icon(iname))
