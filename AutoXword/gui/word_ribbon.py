"""
AutoXword Microsoft Word 2024 Fluent TitleBar + 11-Tab Scroll-Safe Ribbon Bar.
All buttons emit structured commands handled in WordMainWindow with crisp theme-aware SVG icons.
"""

from __future__ import annotations
from functools import partial
from typing import Any, Dict, List, Optional, Tuple

from PySide6.QtCore import QSize, Qt, Signal
from PySide6.QtGui import QFont
from PySide6.QtWidgets import (
    QButtonGroup, QComboBox, QCompleter, QFrame, QHBoxLayout,
    QLabel, QLineEdit, QMenu, QPushButton, QScrollArea, QSizePolicy, QSpinBox, QStackedWidget,
    QToolButton, QVBoxLayout, QWidget,
)

from engine.i18n import SUPPORTED_LANGUAGES, tr
from .word_icons import get_svg_icon, make_app_window_icon
from .word_styles import THEMES, THEME_ORDER, apply_combo_theme, apply_item_view_theme


class TopTitleBar(QWidget):
    """Word 2024 Blue/Dark Top TitleBar with Quick Access Toolbar, Search, Lang, Theme & Assistant."""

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
        lay.setContentsMargins(8, 4, 8, 4)
        lay.setSpacing(5)

        self.lbl_logo = QLabel()
        self.lbl_logo.setPixmap(make_app_window_icon().pixmap(22, 22))
        lay.addWidget(self.lbl_logo)

        self.btn_autosave = QPushButton(tr(lang, "autosave_off"))
        self.btn_autosave.setCheckable(True)
        self.btn_autosave.setFixedHeight(26)
        self.btn_autosave.clicked.connect(
            lambda chk: self.commandTriggered.emit("toggle_autosave", {"checked": chk})
        )
        lay.addWidget(self.btn_autosave)

        self.btn_save = self._qbtn("save", "Save (Ctrl+S)", "save_docx")
        self.btn_undo = self._qbtn("undo", "Undo (Ctrl+Z)", "undo")
        self.btn_redo = self._qbtn("redo", "Redo (Ctrl+Y)", "redo")
        self.btn_read = self._qbtn("read_mode", "Read Mode", "set_view_read")
        for b in (self.btn_save, self.btn_undo, self.btn_redo, self.btn_read):
            lay.addWidget(b)

        self.lbl_doc_title = QLabel("Q4_Operations_Briefing_2026 — AutoXword")
        self.lbl_doc_title.setStyleSheet("font-weight:700; font-size:9.5pt;")
        self.lbl_doc_title.setMinimumWidth(40)
        self.lbl_doc_title.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Fixed)
        lay.addWidget(self.lbl_doc_title, 1)

        self.search_edit = QLineEdit()
        self.search_edit.setPlaceholderText(tr(lang, "search_hint"))
        self.search_edit.setMinimumWidth(75)
        self.search_edit.setMaximumWidth(160)
        self.search_edit.returnPressed.connect(self._on_search)
        lay.addWidget(self.search_edit)

        self.cmb_lang = QComboBox()
        self.cmb_lang.setObjectName("TitleCombo")
        self.cmb_lang.setMaximumWidth(64)
        for code, lbl in SUPPORTED_LANGUAGES:
            self.cmb_lang.addItem(code.upper(), code)
            idx_item = self.cmb_lang.count() - 1
            self.cmb_lang.setItemData(idx_item, lbl, Qt.ItemDataRole.ToolTipRole)
            pop_lbl = lbl if lbl.upper().startswith(code.upper()) else f"{code.upper()} — {lbl}"
            self.cmb_lang.setItemData(idx_item, pop_lbl, Qt.ItemDataRole.UserRole + 10)
        idx_l = self.cmb_lang.findData(lang)
        if idx_l >= 0:
            self.cmb_lang.setCurrentIndex(idx_l)
        self.cmb_lang.currentIndexChanged.connect(
            lambda: self.languageChanged.emit(str(self.cmb_lang.currentData() or "en"))
        )
        self.cmb_lang.view().setMinimumWidth(205)
        apply_combo_theme(self.cmb_lang, self.theme_id)
        lay.addWidget(self.cmb_lang)

        self.cmb_theme = QComboBox()
        self.cmb_theme.setObjectName("TitleCombo")
        self.cmb_theme.setMaximumWidth(148)
        for tid in THEME_ORDER:
            self.cmb_theme.addItem(THEMES[tid]["label"], tid)
        idx_t = self.cmb_theme.findData(theme_id)
        if idx_t >= 0:
            self.cmb_theme.setCurrentIndex(idx_t)
        self.cmb_theme.currentIndexChanged.connect(
            lambda: self.themeChanged.emit(str(self.cmb_theme.currentData() or "obsidian_pro"))
        )
        self.cmb_theme.view().setMinimumWidth(210)
        apply_combo_theme(self.cmb_theme, self.theme_id)
        lay.addWidget(self.cmb_theme)

        self.btn_fs = QPushButton(tr(lang, "fullscreen"))
        self.btn_fs.setFixedHeight(26)
        self.btn_fs.clicked.connect(self.fullscreenToggled.emit)
        lay.addWidget(self.btn_fs)

        self.btn_ast = QPushButton(tr(lang, "assistant"))
        self.btn_ast.setFixedHeight(26)
        self.btn_ast.clicked.connect(self.assistantToggled.emit)
        lay.addWidget(self.btn_ast)

        self._cmd_map: Dict[str, Tuple[str, Dict[str, Any]]] = {}
        self.refresh_icons()

    def _qbtn(self, icon_name: str, tip: str, cmd: str) -> QToolButton:
        b = QToolButton()
        b.setIconSize(QSize(16, 16))
        b.setFixedSize(26, 26)
        b.setToolTip(tip)
        b.clicked.connect(lambda: self.commandTriggered.emit(cmd, {}))
        return b

    def minimumSizeHint(self) -> QSize:
        return QSize(720, 40)

    def set_completer_commands(self, items: List[Tuple[str, str, Dict[str, Any]]]) -> None:
        self._cmd_map = {lbl.lower(): (cmd, params) for lbl, cmd, params in items}
        comp = QCompleter([lbl for lbl, _c, _p in items], self)
        comp.setCaseSensitivity(Qt.CaseSensitivity.CaseInsensitive)
        comp.setFilterMode(Qt.MatchFlag.MatchContains)
        apply_item_view_theme(comp.popup(), self.theme_id)
        self.search_edit.setCompleter(comp)

    def _on_search(self) -> None:
        q = self.search_edit.text().strip()
        if not q:
            return
        self.search_edit.clear()
        match = self._cmd_map.get(q.lower())
        if match:
            self.commandTriggered.emit(match[0], dict(match[1]))
        else:
            self.searchSubmitted.emit(q)

    def set_autosave_checked(self, on: bool) -> None:
        self.btn_autosave.blockSignals(True)
        self.btn_autosave.setChecked(on)
        self.btn_autosave.setText(tr(self.lang, "autosave_on" if on else "autosave_off"))
        self.btn_autosave.blockSignals(False)

    def set_language(self, lang: str) -> None:
        self.lang = lang
        self.search_edit.setPlaceholderText(tr(lang, "search_hint"))
        self.set_autosave_checked(self.btn_autosave.isChecked())
        self.btn_ast.setText(tr(lang, "assistant"))
        self.btn_fs.setText(tr(lang, "fullscreen"))
        idx = self.cmb_lang.findData(lang)
        if idx >= 0:
            self.cmb_lang.blockSignals(True)
            self.cmb_lang.setCurrentIndex(idx)
            self.cmb_lang.blockSignals(False)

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

    def refresh_icons(self) -> None:
        # TopTitleBar uses crisp white header icons across all themes
        self.btn_save.setIcon(get_svg_icon("save", pack_id="obsidian"))
        self.btn_undo.setIcon(get_svg_icon("undo", pack_id="obsidian"))
        self.btn_redo.setIcon(get_svg_icon("redo", pack_id="obsidian"))
        self.btn_read.setIcon(get_svg_icon("read_mode", pack_id="obsidian"))


class WordRibbonBar(QWidget):
    """Authentic 11-Tab Microsoft Word 2024 Fluent Ribbon Bar."""

    commandTriggered = Signal(str, dict)
    fileTabClicked = Signal()

    def __init__(self, lang: str = "en", parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.lang = lang
        self._collapsed = False
        self._tab_buttons: Dict[str, QPushButton] = {}
        self._tab_pages: Dict[str, int] = {}
        self._action_buttons: List[Tuple[QToolButton, str]] = []
        self._group_labels: List[Tuple[QLabel, str]] = []
        self._btn_group = QButtonGroup(self)
        self._btn_group.setExclusive(True)

        root = QVBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)

        self.tab_strip = QWidget()
        self.tab_strip.setObjectName("RibbonTabStrip")
        self.tab_strip.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)
        self.tab_strip.setFixedHeight(32)
        tlay = QHBoxLayout(self.tab_strip)
        tlay.setContentsMargins(8, 2, 8, 2)
        tlay.setSpacing(4)

        self.btn_file = QPushButton(tr(lang, "file"))
        self.btn_file.setObjectName("FileTabBtn")
        self.btn_file.clicked.connect(self.fileTabClicked.emit)
        tlay.addWidget(self.btn_file)

        tab_scroll = QScrollArea()
        tab_scroll.setWidgetResizable(True)
        tab_scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        tab_scroll.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        tab_holder = QWidget()
        self.tab_btn_layout = QHBoxLayout(tab_holder)
        self.tab_btn_layout.setContentsMargins(2, 0, 2, 0)
        self.tab_btn_layout.setSpacing(2)
        tab_scroll.setWidget(tab_holder)
        tlay.addWidget(tab_scroll, 1)

        self.btn_collapse = QPushButton(tr(lang, "collapse_ribbon"))
        self.btn_collapse.clicked.connect(self._toggle_collapse)
        tlay.addWidget(self.btn_collapse)
        root.addWidget(self.tab_strip)

        self.pages_host = QWidget()
        self.pages_host.setObjectName("RibbonPages")
        self.pages_host.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)
        self.pages_host.setFixedHeight(108)
        ph_lay = QVBoxLayout(self.pages_host)
        ph_lay.setContentsMargins(4, 2, 4, 2)
        self.stack = QStackedWidget()
        ph_lay.addWidget(self.stack)
        root.addWidget(self.pages_host)

        self._build_tabs()

    def _toggle_collapse(self) -> None:
        self._collapsed = not self._collapsed
        self.pages_host.setVisible(not self._collapsed)
        self.btn_collapse.setText(tr(self.lang, "expand_ribbon" if self._collapsed else "collapse_ribbon"))

    def _add_tab(self, tab_id: str, page_widget: QWidget) -> None:
        b = QPushButton(tr(self.lang, tab_id))
        b.setObjectName("RibbonTabBtn")
        b.setCheckable(True)
        idx = self.stack.addWidget(self._scroll_wrap(page_widget))
        self._tab_pages[tab_id] = idx
        self._tab_buttons[tab_id] = b
        self._btn_group.addButton(b)
        b.clicked.connect(partial(self.stack.setCurrentIndex, idx))
        self.tab_btn_layout.addWidget(b)
        if tab_id == "home":
            b.setChecked(True)
            self.stack.setCurrentIndex(idx)

    @staticmethod
    def _scroll_wrap(w: QWidget) -> QScrollArea:
        sc = QScrollArea()
        sc.setWidgetResizable(True)
        sc.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        sc.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)
        sc.setFrameShape(QFrame.Shape.NoFrame)
        sc.setWidget(w)
        return sc

    def _make_group(self, title_key: str) -> Tuple[QFrame, QHBoxLayout]:
        fr = QFrame()
        fr.setObjectName("RibbonGroup")
        v = QVBoxLayout(fr)
        v.setContentsMargins(6, 4, 6, 2)
        v.setSpacing(2)
        row = QHBoxLayout()
        row.setSpacing(3)
        v.addLayout(row, 1)
        lbl = QLabel(tr(self.lang, title_key))
        lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
        lbl.setStyleSheet("font-size:7.5pt; opacity:0.75;")
        self._group_labels.append((lbl, title_key))
        v.addWidget(lbl)
        return fr, row

    def _rbtn(
        self, label: str, icon_name: str, cmd: str, params: Optional[Dict[str, Any]] = None,
        large: bool = True, checkable: bool = False,
    ) -> QToolButton:
        b = QToolButton()
        b.setObjectName("RibbonBtn")
        b.setText(label)
        b.setCheckable(checkable)
        b.setIcon(get_svg_icon(icon_name, size=22 if large else 16))
        if large:
            b.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextUnderIcon)
            b.setIconSize(QSize(22, 22))
            b.setMinimumHeight(70)
            if len(label) >= 5:
                b.setMinimumWidth(56)
        else:
            b.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextBesideIcon if label else Qt.ToolButtonStyle.ToolButtonIconOnly)
            b.setIconSize(QSize(15, 15))
            b.setFixedHeight(26)
            if label:
                b.setMinimumWidth(max(58, len(label) * 7 + 26))
        payload = dict(params or {})
        if checkable:
            b.clicked.connect(lambda chk, c=cmd, p=payload: self.commandTriggered.emit(c, {**p, "checked": chk}))
        else:
            b.clicked.connect(lambda _=False, c=cmd, p=payload: self.commandTriggered.emit(c, p))
        self._action_buttons.append((b, icon_name))
        return b

    def _sbtn(self, text: str, tip: str, cmd: str, params: Optional[Dict[str, Any]] = None, bold: bool = False) -> QToolButton:
        b = QToolButton()
        b.setObjectName("RibbonBtn")
        b.setText(text)
        b.setToolTip(tip)
        b.setFixedHeight(25)
        b.setMinimumWidth(max(28, len(text) * 8 + 14))
        if bold:
            f = QFont(b.font())
            f.setBold(True)
            b.setFont(f)
        p = dict(params or {})
        b.clicked.connect(lambda _=False, c=cmd, pl=p: self.commandTriggered.emit(c, pl))
        return b

    @staticmethod
    def _wrap_col(*widgets: QWidget) -> QWidget:
        w = QWidget()
        v = QVBoxLayout(w)
        v.setContentsMargins(0, 0, 0, 0)
        v.setSpacing(2)
        for wg in widgets:
            v.addWidget(wg)
        return w

    def _build_tabs(self) -> None:
        # 1. HOME
        home_p = QWidget()
        hlay = QHBoxLayout(home_p)
        hlay.setContentsMargins(4, 2, 4, 2)
        hlay.setSpacing(5)

        g_clip, r_clip = self._make_group("grp_clipboard")
        b_paste = self._rbtn("Paste", "paste", "paste_doc", {}, large=True)
        m_paste = QMenu(b_paste)
        m_paste.addAction("Keep Source Formatting", partial(self.commandTriggered.emit, "paste_doc", {}))
        m_paste.addAction("Paste Plain Text Only", partial(self.commandTriggered.emit, "paste_plain", {}))
        b_paste.setMenu(m_paste)
        b_paste.setPopupMode(QToolButton.ToolButtonPopupMode.MenuButtonPopup)
        r_clip.addWidget(b_paste)
        r_clip.addWidget(self._wrap_col(
            self._rbtn("Cut", "cut", "cut_doc", {}, large=False),
            self._rbtn("Copy", "copy", "copy_doc", {}, large=False),
            self._rbtn("Painter", "format_painter", "toggle_format_painter", {}, large=False),
        ))
        hlay.addWidget(g_clip)

        g_font, r_font = self._make_group("grp_font")
        f_top = QHBoxLayout()
        f_top.setSpacing(2)
        self.cmb_font = QComboBox()
        self.cmb_font.addItems(["Calibri", "Segoe UI", "Inter", "Arial", "Georgia", "Times New Roman", "Consolas"])
        self.cmb_font.setMaximumWidth(96)
        self.cmb_font.activated.connect(lambda: self.commandTriggered.emit("set_font_family", {"font_family": self.cmb_font.currentText()}))
        apply_combo_theme(self.cmb_font, "obsidian_pro")
        self.spn_size = QSpinBox()
        self.spn_size.setRange(8, 72)
        self.spn_size.setValue(11)
        self.spn_size.setButtonSymbols(QSpinBox.ButtonSymbols.NoButtons)
        self.spn_size.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.spn_size.setFixedWidth(38)
        self.spn_size.valueChanged.connect(lambda val: self.commandTriggered.emit("set_font_size", {"font_size": val}))
        f_top.addWidget(self.cmb_font)
        f_top.addWidget(self.spn_size)
        f_top.addWidget(self._sbtn("A+", "Increase Font Size", "step_font_size", {"delta": 2}))
        f_top.addWidget(self._sbtn("A-", "Decrease Font Size", "step_font_size", {"delta": -2}))
        b_case = self._sbtn("Aa", "Change Case", "cycle_case", {"mode": "cycle"})
        m_case = QMenu(b_case)
        for lbl_c, md_c in (
            ("Sentence case.", "sentence"), ("lowercase", "lower"),
            ("UPPERCASE", "upper"), ("Capitalize Each Word", "title"), ("tOGGLE cASE", "toggle"),
        ):
            m_case.addAction(lbl_c, partial(self.commandTriggered.emit, "cycle_case", {"mode": md_c}))
        b_case.setMenu(m_case)
        b_case.setPopupMode(QToolButton.ToolButtonPopupMode.MenuButtonPopup)
        b_case.setMinimumWidth(42)
        f_top.addWidget(b_case)
        f_top.addWidget(self._sbtn("Clr", "Clear All Formatting", "clear_formatting", {}))

        f_bot = QHBoxLayout()
        f_bot.setSpacing(2)
        f_bot.addWidget(self._sbtn("B", "Bold (Ctrl+B)", "toggle_bold", {}, bold=True))
        f_bot.addWidget(self._sbtn("I", "Italic (Ctrl+I)", "toggle_italic", {}))
        f_bot.addWidget(self._sbtn("U", "Underline (Ctrl+U)", "toggle_underline", {}))
        f_bot.addWidget(self._sbtn("S", "Strikethrough", "toggle_strike", {}))
        f_bot.addWidget(self._sbtn("x₂", "Subscript", "toggle_subscript", {}))
        f_bot.addWidget(self._sbtn("x²", "Superscript", "toggle_superscript", {}))
        f_bot.addWidget(self._sbtn("HL", "Highlight Color", "pick_highlight_color", {}))
        f_bot.addWidget(self._sbtn("A", "Font Color", "pick_text_color", {}, bold=True))

        f_col = QWidget()
        fv = QVBoxLayout(f_col)
        fv.setContentsMargins(0, 0, 0, 0)
        fv.setSpacing(4)
        fv.addLayout(f_top)
        fv.addLayout(f_bot)
        r_font.addWidget(f_col)
        hlay.addWidget(g_font)

        g_para, r_para = self._make_group("grp_paragraph")
        p_top = QHBoxLayout()
        p_top.setSpacing(2)
        p_top.addWidget(self._rbtn("", "bullets", "toggle_bullets", {}, large=False))
        p_top.addWidget(self._rbtn("", "numbering", "toggle_numbering", {}, large=False))
        p_top.addWidget(self._rbtn("", "indent_dec", "step_indent", {"delta": -1}, large=False))
        p_top.addWidget(self._rbtn("", "indent_inc", "step_indent", {"delta": 1}, large=False))
        b_shd = self._rbtn("", "shading", "pick_paragraph_shading", {}, large=False)
        p_top.addWidget(b_shd)
        b_sort = self._rbtn("", "sort_az", "sort_paragraphs", {"desc": False}, large=False)
        m_sort = QMenu(b_sort)
        m_sort.addAction("Sort A -> Z (Ascending)", partial(self.commandTriggered.emit, "sort_paragraphs", {"desc": False}))
        m_sort.addAction("Sort Z -> A (Descending)", partial(self.commandTriggered.emit, "sort_paragraphs", {"desc": True}))
        b_sort.setMenu(m_sort)
        b_sort.setPopupMode(QToolButton.ToolButtonPopupMode.MenuButtonPopup)
        p_top.addWidget(b_sort)
        self.btn_pilcrow = self._rbtn("", "pilcrow", "toggle_formatting_marks", {}, large=False, checkable=True)
        self.btn_pilcrow.setToolTip("Show/Hide Formatting Marks (¶)")
        p_top.addWidget(self.btn_pilcrow)

        p_bot = QHBoxLayout()
        p_bot.setSpacing(2)
        p_bot.addWidget(self._rbtn("", "align_left", "set_align", {"align": "left"}, large=False))
        p_bot.addWidget(self._rbtn("", "align_center", "set_align", {"align": "center"}, large=False))
        p_bot.addWidget(self._rbtn("", "align_right", "set_align", {"align": "right"}, large=False))
        p_bot.addWidget(self._rbtn("", "align_justify", "set_align", {"align": "justify"}, large=False))
        b_lsp = self._rbtn("", "line_spacing", "set_line_spacing", {"spacing": 1.15}, large=False)
        m_lsp = QMenu(b_lsp)
        for sp in (1.0, 1.15, 1.5, 2.0):
            m_lsp.addAction(f"Line Spacing {sp}", partial(self.commandTriggered.emit, "set_line_spacing", {"spacing": sp}))
        m_lsp.addSeparator()
        m_lsp.addAction("Remove Space After Paragraph (0pt)", partial(self.commandTriggered.emit, "set_space_after", {"pts": 0.0}))
        m_lsp.addAction("Add Space After Paragraph (8pt)", partial(self.commandTriggered.emit, "set_space_after", {"pts": 8.0}))
        b_lsp.setMenu(m_lsp)
        b_lsp.setPopupMode(QToolButton.ToolButtonPopupMode.MenuButtonPopup)
        p_bot.addWidget(b_lsp)

        p_col = QWidget()
        pv = QVBoxLayout(p_col)
        pv.setContentsMargins(0, 0, 0, 0)
        pv.setSpacing(4)
        pv.addLayout(p_top)
        pv.addLayout(p_bot)
        r_para.addWidget(p_col)
        hlay.addWidget(g_para)

        g_sty, r_sty = self._make_group("grp_styles")
        s_grid1 = QHBoxLayout()
        s_grid1.setSpacing(2)
        s_grid2 = QHBoxLayout()
        s_grid2.setSpacing(2)
        s_grid1.addWidget(self._sbtn("Normal", "Normal Style", "apply_style", {"style": "normal"}))
        s_grid1.addWidget(self._sbtn("NoSp", "No Spacing Style", "apply_style", {"style": "no_spacing"}))
        s_grid1.addWidget(self._sbtn("Title", "Document Title", "apply_style", {"style": "title"}))
        s_grid1.addWidget(self._sbtn("H1", "Heading 1", "apply_style", {"style": "h1"}, bold=True))
        s_grid2.addWidget(self._sbtn("H2", "Heading 2", "apply_style", {"style": "h2"}, bold=True))
        s_grid2.addWidget(self._sbtn("H3", "Heading 3", "apply_style", {"style": "h3"}))
        s_grid2.addWidget(self._sbtn("Quote", "Quote / Intense Quote", "apply_style", {"style": "intense_quote"}))
        s_grid2.addWidget(self._sbtn("Code", "Monospace Code Block", "apply_style", {"style": "code"}))
        st_col = QWidget()
        stv = QVBoxLayout(st_col)
        stv.setContentsMargins(0, 0, 0, 0)
        stv.setSpacing(4)
        stv.addLayout(s_grid1)
        stv.addLayout(s_grid2)
        r_sty.addWidget(st_col)
        hlay.addWidget(g_sty)

        g_ed, r_ed = self._make_group("grp_editing")
        r_ed.addWidget(self._rbtn("Find\nReplace", "find", "open_find_replace", {}, large=True))
        r_ed.addWidget(self._wrap_col(
            self._rbtn("Word Count", "word_count", "open_word_count", {}, large=False),
            self._rbtn("Select All", "align_justify", "select_all_doc", {}, large=False),
        ))
        hlay.addWidget(g_ed)
        hlay.addStretch(1)
        self._add_tab("home", home_p)

        # 2. INSERT
        ins_p = QWidget()
        ilay = QHBoxLayout(ins_p)
        ilay.setContentsMargins(4, 2, 4, 2)
        ilay.setSpacing(5)
        g_pg, r_pg = self._make_group("grp_pages")
        b_cov = self._rbtn("Cover Page", "cover_page", "insert_cover_page", {"style": "executive"}, large=True)
        m_cov = QMenu(b_cov)
        m_cov.addAction("Executive Corporate Cover", partial(self.commandTriggered.emit, "insert_cover_page", {"style": "executive"}))
        m_cov.addAction("Minimalist Clean Cover", partial(self.commandTriggered.emit, "insert_cover_page", {"style": "minimal"}))
        m_cov.addAction("Academic Title Page", partial(self.commandTriggered.emit, "insert_cover_page", {"style": "academic"}))
        b_cov.setMenu(m_cov)
        b_cov.setPopupMode(QToolButton.ToolButtonPopupMode.MenuButtonPopup)
        r_pg.addWidget(b_cov)
        r_pg.addWidget(self._rbtn("Blank Page", "new_doc", "insert_blank_page", {}, large=True))
        r_pg.addWidget(self._rbtn("Page Break", "page_break", "insert_page_break", {}, large=True))
        ilay.addWidget(g_pg)

        g_tbl, r_tbl = self._make_group("grp_tables")
        b_tbl = self._rbtn("Table", "table", "open_insert_table", {}, large=True)
        m_tbl = QMenu(b_tbl)
        m_tbl.addAction("Insert Custom Table (R x C)...", partial(self.commandTriggered.emit, "open_insert_table", {}))
        m_tbl.addAction("Quick KPI Comparison Table", partial(self.commandTriggered.emit, "insert_quick_table", {"preset": "kpi"}))
        m_tbl.addAction("Quick Budget Schedule Table", partial(self.commandTriggered.emit, "insert_quick_table", {"preset": "budget"}))
        m_tbl.addSeparator()
        m_tbl.addAction("Table Row: Insert Below", partial(self.commandTriggered.emit, "table_action", {"op": "add_row"}))
        m_tbl.addAction("Table Col: Insert Right", partial(self.commandTriggered.emit, "table_action", {"op": "add_col"}))
        m_tbl.addAction("Table Row: Delete Current", partial(self.commandTriggered.emit, "table_action", {"op": "del_row"}))
        m_tbl.addAction("Table Col: Delete Current", partial(self.commandTriggered.emit, "table_action", {"op": "del_col"}))
        b_tbl.setMenu(m_tbl)
        b_tbl.setPopupMode(QToolButton.ToolButtonPopupMode.MenuButtonPopup)
        r_tbl.addWidget(b_tbl)
        ilay.addWidget(g_tbl)

        g_med, r_med = self._make_group("grp_illustrations")
        r_med.addWidget(self._rbtn("Picture", "picture", "insert_image", {}, large=True))
        b_shp = self._rbtn("Shapes", "shapes", "insert_shape", {"kind": "card"}, large=True)
        m_shp = QMenu(b_shp)
        m_shp.addAction("Process Arrow Banner", partial(self.commandTriggered.emit, "insert_shape", {"kind": "arrow"}))
        m_shp.addAction("Rounded KPI Callout Box", partial(self.commandTriggered.emit, "insert_shape", {"kind": "card"}))
        m_shp.addAction("Status Pill Badge", partial(self.commandTriggered.emit, "insert_shape", {"kind": "badge"}))
        m_shp.addAction("Text Callout Highlight", partial(self.commandTriggered.emit, "insert_callout", {}))
        m_shp.addAction("Horizontal Rule Divider", partial(self.commandTriggered.emit, "insert_hr", {}))
        b_shp.setMenu(m_shp)
        b_shp.setPopupMode(QToolButton.ToolButtonPopupMode.MenuButtonPopup)
        r_med.addWidget(b_shp)

        b_sma = self._rbtn("SmartArt", "smartart", "insert_smartart", {"kind": "process_3"}, large=True)
        m_sma = QMenu(b_sma)
        m_sma.addAction("3-Step Execution Process", partial(self.commandTriggered.emit, "insert_smartart", {"kind": "process_3"}))
        m_sma.addAction("Strategy Hierarchy Pyramid", partial(self.commandTriggered.emit, "insert_smartart", {"kind": "pyramid"}))
        m_sma.addAction("2x2 SWOT / Strategic Matrix", partial(self.commandTriggered.emit, "insert_smartart", {"kind": "matrix"}))
        b_sma.setMenu(m_sma)
        b_sma.setPopupMode(QToolButton.ToolButtonPopupMode.MenuButtonPopup)
        r_med.addWidget(b_sma)
        r_med.addWidget(self._rbtn("Chart", "chart", "open_chart_insert", {}, large=True))
        ilay.addWidget(g_med)

        g_lnk, r_lnk = self._make_group("grp_links")
        r_lnk.addWidget(self._rbtn("Hyperlink", "hyperlink", "open_hyperlink", {}, large=True))
        r_lnk.addWidget(self._wrap_col(
            self._rbtn("Bookmark", "bookmark", "insert_bookmark", {}, large=False),
            self._rbtn("Cross-Ref", "toc", "open_cross_ref", {}, large=False),
        ))
        ilay.addWidget(g_lnk)

        g_hf, r_hf = self._make_group("grp_header_footer")
        r_hf.addWidget(self._rbtn("Header/Footer", "header", "open_header_footer", {}, large=True))
        r_hf.addWidget(self._rbtn("Page #", "page_number", "toggle_page_numbers", {}, large=True))
        r_hf.addWidget(self._wrap_col(
            self._rbtn("Drop Cap", "drop_cap", "apply_drop_cap", {}, large=False),
            self._rbtn("Clause Library", "toc", "open_clause_library", {}, large=False),
            self._rbtn("Sign-Off", "accept", "insert_quick_signoff", {}, large=False),
        ))
        ilay.addWidget(g_hf)

        g_sym, r_sym = self._make_group("grp_symbols")
        r_sym.addWidget(self._rbtn("Equation / Ω", "equation", "open_equation_symbols", {}, large=True))
        r_sym.addWidget(self._rbtn("Date/Time", "footer", "insert_datetime", {}, large=True))
        ilay.addWidget(g_sym)
        ilay.addStretch(1)
        self._add_tab("insert", ins_p)

        # 3. DRAW
        drw_p = QWidget()
        dlay = QHBoxLayout(drw_p)
        dlay.setContentsMargins(4, 2, 4, 2)
        g_dr, r_dr = self._make_group("grp_draw")
        r_dr.addWidget(self._rbtn("Ink Signature / Sketch...", "ink", "open_signature_sketch", {}, large=True))
        r_dr.addWidget(self._rbtn("Insert Horizontal Rule", "shapes", "insert_hr", {}, large=True))
        dlay.addWidget(g_dr)
        dlay.addStretch(1)
        self._add_tab("draw", drw_p)

        # 4. DESIGN
        des_p = QWidget()
        ds_lay = QHBoxLayout(des_p)
        ds_lay.setContentsMargins(4, 2, 4, 2)
        g_dth, r_dth = self._make_group("grp_doc_themes")
        for tid, lbl in (
            ("office_blue", "Office Blue"),
            ("modern_slate", "Exec Slate"),
            ("academic_serif", "Academic Serif"),
            ("emerald_corp", "Emerald"),
            ("nordic_clean", "Nordic"),
            ("burgundy_editorial", "Burgundy"),
        ):
            r_dth.addWidget(self._rbtn(lbl, "theme_palette", "apply_doc_theme", {"theme_id": tid}, large=True))
        b_dsp = self._rbtn("Para Space", "line_spacing", "set_line_spacing", {"spacing": 1.15}, large=True)
        m_dsp = QMenu(b_dsp)
        m_dsp.addAction("Compact (1.0)", partial(self.commandTriggered.emit, "set_line_spacing", {"spacing": 1.0}))
        m_dsp.addAction("Default Word (1.15)", partial(self.commandTriggered.emit, "set_line_spacing", {"spacing": 1.15}))
        m_dsp.addAction("Relaxed (1.5)", partial(self.commandTriggered.emit, "set_line_spacing", {"spacing": 1.5}))
        m_dsp.addAction("Double (2.0)", partial(self.commandTriggered.emit, "set_line_spacing", {"spacing": 2.0}))
        b_dsp.setMenu(m_dsp)
        b_dsp.setPopupMode(QToolButton.ToolButtonPopupMode.MenuButtonPopup)
        r_dth.addWidget(b_dsp)
        ds_lay.addWidget(g_dth)

        g_pbg, r_pbg = self._make_group("grp_page_bg")
        r_pbg.addWidget(self._rbtn("Watermark...", "watermark", "open_watermark", {}, large=True))
        r_pbg.addWidget(self._rbtn("Page Color", "shading", "pick_page_color", {}, large=True))
        b_pbdr = self._rbtn("Page Borders", "page_border", "set_page_border", {"border": "thin"}, large=True)
        m_pbdr = QMenu(b_pbdr)
        for blbl, bval in (("None", "none"), ("Thin Box Border", "thin"), ("Formal Double Blue", "double"), ("Accent Frame", "accent")):
            m_pbdr.addAction(blbl, partial(self.commandTriggered.emit, "set_page_border", {"border": bval}))
        b_pbdr.setMenu(m_pbdr)
        b_pbdr.setPopupMode(QToolButton.ToolButtonPopupMode.MenuButtonPopup)
        r_pbg.addWidget(b_pbdr)
        ds_lay.addWidget(g_pbg)
        ds_lay.addStretch(1)
        self._add_tab("design", des_p)

        # 5. LAYOUT
        lay_p = QWidget()
        llay = QHBoxLayout(lay_p)
        llay.setContentsMargins(4, 2, 4, 2)
        g_ps, r_ps = self._make_group("grp_page_setup")
        b_mar = self._rbtn("Margins", "margins", "open_page_setup", {}, large=True)
        m_mar = QMenu(b_mar)
        m_mar.addAction("Skripsi 4-4-3-3 cm (40/30 mm A4)", partial(self.commandTriggered.emit, "set_margins_preset", {"preset": "thesis_4433"}))
        m_mar.addSeparator()
        m_mar.addAction("Normal (25.4 mm)", partial(self.commandTriggered.emit, "set_margins_preset", {"preset": "normal"}))
        m_mar.addAction("Narrow (12.7 mm)", partial(self.commandTriggered.emit, "set_margins_preset", {"preset": "narrow"}))
        m_mar.addAction("Moderate (19.1 mm)", partial(self.commandTriggered.emit, "set_margins_preset", {"preset": "moderate"}))
        m_mar.addAction("Wide (50.8 mm L/R)", partial(self.commandTriggered.emit, "set_margins_preset", {"preset": "wide"}))
        m_mar.addSeparator()
        m_mar.addAction("Custom Page Setup...", partial(self.commandTriggered.emit, "open_page_setup", {}))
        b_mar.setMenu(m_mar)
        b_mar.setPopupMode(QToolButton.ToolButtonPopupMode.MenuButtonPopup)
        r_ps.addWidget(b_mar)

        r_ps.addWidget(self._rbtn("Orientation", "orientation", "toggle_orientation", {}, large=True))

        b_sz = self._rbtn("Size", "cover_page", "set_page_size", {"size": "A4"}, large=True)
        m_sz = QMenu(b_sz)
        for sz in ("A4", "A5", "Letter", "Legal", "Executive"):
            m_sz.addAction(sz, partial(self.commandTriggered.emit, "set_page_size", {"size": sz}))
        b_sz.setMenu(m_sz)
        b_sz.setPopupMode(QToolButton.ToolButtonPopupMode.MenuButtonPopup)
        r_ps.addWidget(b_sz)

        b_cols = self._rbtn("Columns", "columns", "set_columns", {"columns": 1}, large=True)
        m_cols = QMenu(b_cols)
        for nc in (1, 2, 3):
            m_cols.addAction(f"{nc} Column(s)", partial(self.commandTriggered.emit, "set_columns", {"columns": nc}))
        b_cols.setMenu(m_cols)
        b_cols.setPopupMode(QToolButton.ToolButtonPopupMode.MenuButtonPopup)
        r_ps.addWidget(b_cols)

        r_ps.addWidget(self._rbtn("Page Break", "page_break", "insert_page_break", {}, large=True))
        self.btn_line_nums = self._rbtn("Line #", "numbering", "toggle_line_numbers", {}, large=True, checkable=True)
        r_ps.addWidget(self.btn_line_nums)
        llay.addWidget(g_ps)
        llay.addStretch(1)
        self._add_tab("layout", lay_p)

        # 6. REFERENCES
        ref_p = QWidget()
        rlay = QHBoxLayout(ref_p)
        rlay.setContentsMargins(4, 2, 4, 2)
        g_toc, r_toc = self._make_group("grp_toc")
        r_toc.addWidget(self._rbtn("Insert / Update TOC", "toc", "insert_toc", {}, large=True))
        rlay.addWidget(g_toc)

        g_cit, r_cit = self._make_group("grp_citations")
        r_cit.addWidget(self._rbtn("Footnote", "footnote", "insert_footnote", {}, large=True))
        r_cit.addWidget(self._rbtn("Endnote", "footnote", "insert_endnote", {}, large=True))
        r_cit.addWidget(self._rbtn("Render Notes", "align_left", "render_notes_block", {}, large=True))
        r_cit.addWidget(self._rbtn("Citation Studio", "citation", "insert_citation", {}, large=True))
        b_bib = self._rbtn("Bibliography", "bibliography", "insert_bibliography", {"style": "APA"}, large=True)
        m_bib = QMenu(b_bib)
        for cst in ("APA", "IEEE", "MLA", "Chicago", "Harvard"):
            m_bib.addAction(f"Insert References ({cst} Style)", partial(self.commandTriggered.emit, "insert_bibliography", {"style": cst}))
        b_bib.setMenu(m_bib)
        b_bib.setPopupMode(QToolButton.ToolButtonPopupMode.MenuButtonPopup)
        r_cit.addWidget(b_bib)
        r_cit.addWidget(self._rbtn("Caption", "caption", "insert_caption", {}, large=True))
        r_cit.addWidget(self._wrap_col(
            self._rbtn("Table of Figs", "toc", "insert_tof", {}, large=False),
            self._rbtn("Mark Index", "bookmark", "mark_index_term", {}, large=False),
            self._rbtn("Insert Index", "sort_az", "insert_index", {}, large=False),
        ))
        rlay.addWidget(g_cit)
        rlay.addStretch(1)
        self._add_tab("references", ref_p)

        # 7. MAILINGS
        ml_p = QWidget()
        mlay = QHBoxLayout(ml_p)
        mlay.setContentsMargins(4, 2, 4, 2)
        g_ms, r_ms = self._make_group("grp_mail_start")
        r_ms.addWidget(self._rbtn("Mail Merge Studio...", "mail_merge", "open_mail_merge", {}, large=True))
        b_mf = self._rbtn("Insert Field", "hyperlink", "insert_merge_field", {"field": ""}, large=True)
        m_mf = QMenu(b_mf)
        for mf_name in ("FirstName", "LastName", "Company", "Email", "Amount", "Date"):
            m_mf.addAction(f"{{{{{mf_name}}}}}", partial(self.commandTriggered.emit, "insert_merge_field", {"field": mf_name}))
        m_mf.addSeparator()
        m_mf.addAction("Custom Field Name...", partial(self.commandTriggered.emit, "insert_merge_field", {"field": ""}))
        b_mf.setMenu(m_mf)
        b_mf.setPopupMode(QToolButton.ToolButtonPopupMode.MenuButtonPopup)
        r_ms.addWidget(b_mf)
        mlay.addWidget(g_ms)
        mlay.addStretch(1)
        self._add_tab("mailings", ml_p)

        # 8. REVIEW
        rev_p = QWidget()
        rv_lay = QHBoxLayout(rev_p)
        rv_lay.setContentsMargins(4, 2, 4, 2)
        g_prf, r_prf = self._make_group("grp_proofing")
        r_prf.addWidget(self._rbtn("Spelling", "spell_check", "open_spell_check", {}, large=True))
        r_prf.addWidget(self._rbtn("Thesaurus", "thesaurus", "open_thesaurus", {}, large=True))
        r_prf.addWidget(self._rbtn("Accessibility", "accessibility", "open_accessibility", {}, large=True))
        r_prf.addWidget(self._rbtn("Doc Audit", "audit", "open_audit", {}, large=True))
        r_prf.addWidget(self._wrap_col(
            self._rbtn("Word Count", "word_count", "open_word_count", {}, large=False),
            self._rbtn("Translate", "translate", "translate_selection", {}, large=False),
            self._rbtn("Compare", "read_mode", "open_compare_docs", {}, large=False),
        ))
        rv_lay.addWidget(g_prf)

        g_cmt, r_cmt = self._make_group("grp_comments")
        r_cmt.addWidget(self._rbtn("New / Manage", "comment", "open_comments", {}, large=True))
        rv_lay.addWidget(g_cmt)

        g_trk, r_trk = self._make_group("grp_tracking")
        self.btn_track_toggle = self._rbtn("Track Changes", "track_changes", "toggle_track_changes", {}, large=True, checkable=True)
        r_trk.addWidget(self.btn_track_toggle)
        r_trk.addWidget(self._rbtn("Accept / Reject", "accept", "open_comments", {}, large=True))
        rv_lay.addWidget(g_trk)

        g_prt, r_prt = self._make_group("grp_protect")
        self.btn_protect_toggle = self._rbtn("Read-Only Lock", "protect", "toggle_protect", {}, large=True, checkable=True)
        r_prt.addWidget(self.btn_protect_toggle)
        rv_lay.addWidget(g_prt)
        rv_lay.addStretch(1)
        self._add_tab("review", rev_p)

        # 9. VIEW
        vw_p = QWidget()
        vlay = QHBoxLayout(vw_p)
        vlay.setContentsMargins(4, 2, 4, 2)
        g_vw, r_vw = self._make_group("grp_views")
        r_vw.addWidget(self._rbtn("Print Layout", "cover_page", "set_view_print", {}, large=True))
        r_vw.addWidget(self._rbtn("Read Mode", "read_mode", "set_view_read", {}, large=True))
        r_vw.addWidget(self._rbtn("Web Layout", "columns", "set_view_web", {}, large=True))
        r_vw.addWidget(self._rbtn("Focus Mode", "focus_mode", "toggle_focus_mode", {}, large=True))
        r_vw.addWidget(self._rbtn("Dark Page", "theme_palette", "toggle_dark_paper", {}, large=True))
        vlay.addWidget(g_vw)

        g_shw, r_shw = self._make_group("grp_show")
        r_shw.addWidget(self._rbtn("Ruler", "margins", "toggle_ruler", {}, large=True))
        r_shw.addWidget(self._rbtn("Nav Pane", "toc", "toggle_nav", {}, large=True))
        r_shw.addWidget(self._rbtn("Gridlines", "gridlines", "toggle_gridlines", {}, large=True))
        vlay.addWidget(g_shw)

        g_zm, r_zm = self._make_group("grp_zoom")
        r_zm.addWidget(self._rbtn("Zoom +", "zoom_in", "zoom_step", {"delta": 15}, large=True))
        r_zm.addWidget(self._rbtn("Zoom -", "zoom_out", "zoom_step", {"delta": -15}, large=True))
        r_zm.addWidget(self._rbtn("100%", "find", "zoom_reset", {}, large=True))
        vlay.addWidget(g_zm)
        vlay.addStretch(1)
        self._add_tab("view", vw_p)

        # 10. AUTOMATE
        aut_p = QWidget()
        alay = QHBoxLayout(aut_p)
        alay.setContentsMargins(4, 2, 4, 2)
        g_ai, r_ai = self._make_group("grp_ai_tools")
        r_ai.addWidget(self._rbtn("Outline -> Doc", "ai_sparkles", "open_outline_gen", {}, large=True))
        r_ai.addWidget(self._rbtn("Recipes", "recipe", "open_recipes", {}, large=True))
        r_ai.addWidget(self._rbtn("Batch Convert", "export_pdf", "open_batch_convert", {}, large=True))
        r_ai.addWidget(self._rbtn("MCP Hub", "mcp_plug", "open_mcp_hub", {}, large=True))
        alay.addWidget(g_ai)
        alay.addStretch(1)
        self._add_tab("automate", aut_p)

        # 11. HELP
        hlp_p = QWidget()
        hl_lay = QHBoxLayout(hlp_p)
        hl_lay.setContentsMargins(4, 2, 4, 2)
        g_hl, r_hl = self._make_group("grp_help")
        r_hl.addWidget(self._rbtn("Shortcuts", "find", "open_shortcuts", {}, large=True))
        r_hl.addWidget(self._rbtn("Options", "theme_palette", "open_options", {}, large=True))
        r_hl.addWidget(self._rbtn("About", "new_doc", "open_about", {}, large=True))
        hl_lay.addWidget(g_hl)
        hl_lay.addStretch(1)
        self._add_tab("help", hlp_p)

    def command_catalog(self) -> List[Tuple[str, str, Dict[str, Any]]]:
        return [
            ("Save Word Document (.docx)", "save_docx", {}),
            ("Export PDF", "export_pdf", {}),
            ("Find & Replace", "open_find_replace", {}),
            ("Page Setup (Margins, Orientation, Size, Columns)", "open_page_setup", {}),
            ("Header & Footer / Page Numbers", "open_header_footer", {}),
            ("Watermark (Confidential / Draft)", "open_watermark", {}),
            ("Insert Table", "open_insert_table", {}),
            ("Insert Picture", "insert_image", {}),
            ("Insert / Refresh Table of Contents", "insert_toc", {}),
            ("Mail Merge Studio", "open_mail_merge", {}),
            ("Readability Audit", "open_audit", {}),
            ("Word Count Statistics", "open_word_count", {}),
            ("Comments & Track Changes", "open_comments", {}),
            ("Compare Documents", "open_compare_docs", {}),
            ("Clause & Building Block Library", "open_clause_library", {}),
            ("Batch Folder Document Converter", "open_batch_convert", {}),
            ("Equation & Symbols", "open_equation_symbols", {}),
            ("Ink Signature Sketch", "open_signature_sketch", {}),
            ("AI Outline to Document", "open_outline_gen", {}),
            ("Automation Recipes", "open_recipes", {}),
            ("MCP Server Hub", "open_mcp_hub", {}),
            ("Read Mode", "set_view_read", {}),
            ("Focus / Distraction-Free Mode", "toggle_focus_mode", {}),
            ("Show / Hide Formatting Marks (¶)", "toggle_formatting_marks", {}),
            ("Insert Chart (Bar / Line / Pie)", "open_chart_insert", {}),
            ("Insert SmartArt Process Diagram", "insert_smartart", {"kind": "process_3"}),
            ("Spelling & Grammar Checker", "open_spell_check", {}),
            ("Thesaurus & Synonyms", "open_thesaurus", {}),
            ("Check Document Accessibility", "open_accessibility", {}),
            ("Insert References / Bibliography", "insert_bibliography", {"style": "APA"}),
            ("Insert Cross-Reference", "open_cross_ref", {}),
            ("Apply Drop Cap", "apply_drop_cap", {}),
            ("Page Borders", "set_page_border", {"border": "thin"}),
        ]

    def set_language(self, lang: str) -> None:
        self.lang = lang
        self.btn_file.setText(tr(lang, "file"))
        for tid, b in self._tab_buttons.items():
            b.setText(tr(lang, tid))
        for lbl, key in self._group_labels:
            lbl.setText(tr(lang, key))
        self.btn_collapse.setText(tr(lang, "expand_ribbon" if self._collapsed else "collapse_ribbon"))

    def set_theme(self, theme_id: str) -> None:
        apply_combo_theme(self.cmb_font, theme_id)

    def refresh_icons(self) -> None:
        for b, icon_name in self._action_buttons:
            sz = 22 if b.toolButtonStyle() == Qt.ToolButtonStyle.ToolButtonTextUnderIcon else 15
            b.setIcon(get_svg_icon(icon_name, size=sz))
