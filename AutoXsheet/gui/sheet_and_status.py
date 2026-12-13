"""
AutoXsheet Bottom Sheet Tab Bar, Green Status Bar (with live Aggregates + Zoom),
and File Backstage Menu Dialog.
"""

from __future__ import annotations
from typing import Any, Dict, List, Optional
from datetime import datetime
from PySide6.QtCore import Qt, QSize, Signal
from PySide6.QtGui import QFont
from PySide6.QtWidgets import (
    QDialog, QFrame, QGridLayout, QHBoxLayout, QInputDialog, QLabel, QListWidget, QListWidgetItem,
    QMenu, QPushButton, QScrollArea, QSizePolicy, QSlider, QStackedWidget, QToolButton, QVBoxLayout, QWidget
)

from .excel_icons import make_excel_icon
from .excel_styles import get_theme_tokens, is_dark_theme, is_header_dark, resolve_theme_key
from engine.i18n import tr


class ExcelSheetTabBar(QWidget):
    """1:1 Excel 2024 bottom sheet selector with +, < >, rename, and delete."""

    sheetSelected = Signal(str)
    addSheetRequested = Signal()
    renameSheetRequested = Signal(str, str)
    deleteSheetRequested = Signal(str)
    moveSheetRequested = Signal(str, int)

    def __init__(self, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setObjectName("SheetTabBarWidget")
        self.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)
        self.setFixedHeight(28)
        self._sheets: List[str] = []
        self._active: str = ""

        lay = QHBoxLayout(self)
        lay.setContentsMargins(6, 0, 8, 0)
        lay.setSpacing(2)

        btn_prev = QToolButton()
        btn_prev.setText("<")
        btn_prev.clicked.connect(lambda: self._step_sheet(-1))
        btn_next = QToolButton()
        btn_next.setText(">")
        btn_next.clicked.connect(lambda: self._step_sheet(1))
        lay.addWidget(btn_prev)
        lay.addWidget(btn_next)

        self.tabs_scroll = QScrollArea()
        self.tabs_scroll.setWidgetResizable(True)
        self.tabs_scroll.setFrameShape(QFrame.Shape.NoFrame)
        self.tabs_scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.tabs_scroll.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.tabs_scroll.setFixedHeight(26)
        self.tabs_scroll.setMinimumWidth(60)
        self.tabs_scroll.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
        self.tabs_scroll.setStyleSheet("QScrollArea, QScrollArea > QWidget > QWidget { background: transparent; }")

        self.tabs_host = QWidget()
        self.tabs_lay = QHBoxLayout(self.tabs_host)
        self.tabs_lay.setContentsMargins(2, 0, 2, 0)
        self.tabs_lay.setSpacing(1)
        self.tabs_lay.addStretch()
        self.tabs_scroll.setWidget(self.tabs_host)
        lay.addWidget(self.tabs_scroll, 1)

        btn_add = QToolButton()
        btn_add.setObjectName("SheetAddBtn")
        btn_add.setText("+")
        btn_add.setToolTip("New Sheet")
        btn_add.clicked.connect(self.addSheetRequested.emit)
        lay.addWidget(btn_add)

        self.lbl_sheet_hint = QLabel("Klik kanan tab sheet untuk Ganti Nama / Hapus")
        self.lbl_sheet_hint.setObjectName("PaneMutedLabel")
        self.lbl_sheet_hint.setStyleSheet("font-size: 10px;")
        lay.addWidget(self.lbl_sheet_hint)

    def set_language(self, lang: str) -> None:
        self.lbl_sheet_hint.setText(tr(lang, "sheet_hint"))

    def set_sheets(self, sheets: List[str], active: str) -> None:
        self._sheets = list(sheets)
        self._active = active
        while self.tabs_lay.count():
            it = self.tabs_lay.takeAt(0)
            w = it.widget()
            if w:
                w.hide()
                w.setParent(None)
                w.deleteLater()

        active_btn: Optional[QPushButton] = None
        for s in sheets:
            btn = QPushButton(s)
            btn.setFixedHeight(24)
            btn.setProperty("sheetTab", True)
            btn.setProperty("activeSheet", s == active)
            btn.clicked.connect(lambda _=False, name=s: self.sheetSelected.emit(name))
            btn.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
            btn.customContextMenuRequested.connect(lambda pos, b=btn, name=s: self._sheet_menu(b, pos, name))
            self.tabs_lay.addWidget(btn)
            if s == active:
                active_btn = btn
        self.tabs_lay.addStretch()
        if active_btn:
            self.tabs_scroll.ensureWidgetVisible(active_btn, 24, 0)

    def _step_sheet(self, delta: int) -> None:
        if not self._sheets or self._active not in self._sheets:
            return
        idx = self._sheets.index(self._active) + delta
        if 0 <= idx < len(self._sheets):
            self.sheetSelected.emit(self._sheets[idx])

    def _sheet_menu(self, btn: QPushButton, pos, sheet_name: str) -> None:
        menu = QMenu(self)
        idx = self._sheets.index(sheet_name) if sheet_name in self._sheets else -1
        act_ren = menu.addAction("Rename Sheet...")
        act_left = menu.addAction("Move Sheet Left")
        act_left.setEnabled(idx > 0)
        act_right = menu.addAction("Move Sheet Right")
        act_right.setEnabled(0 <= idx < len(self._sheets) - 1)
        menu.addSeparator()
        act_del = menu.addAction("Delete Sheet")
        act_del.setEnabled(len(self._sheets) > 1)
        chosen = menu.exec(btn.mapToGlobal(pos))
        if chosen == act_ren:
            new_name, ok = QInputDialog.getText(self, "Rename Sheet", "Nama sheet baru:", text=sheet_name)
            if ok and new_name.strip() and new_name.strip() != sheet_name:
                self.renameSheetRequested.emit(sheet_name, new_name.strip())
        elif chosen == act_left:
            self.moveSheetRequested.emit(sheet_name, -1)
        elif chosen == act_right:
            self.moveSheetRequested.emit(sheet_name, 1)
        elif chosen == act_del:
            self.deleteSheetRequested.emit(sheet_name)


class ExcelStatusBar(QWidget):
    """1:1 Excel 2024 Green Bottom Status Bar with Live Aggregates, Full Screen, & Zoom Slider."""

    viewModeClicked = Signal(str)  # "normal", "audit", "formulas", "fullscreen"
    zoomChanged = Signal(int)

    def __init__(self, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setObjectName("ExcelStatusBar")
        self.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)
        self.setFixedHeight(25)
        lay = QHBoxLayout(self)
        lay.setContentsMargins(10, 0, 10, 0)
        lay.setSpacing(12)

        self.lbl_mode = QLabel("Ready")
        self.lbl_mode.setFont(QFont("Segoe UI", 9, QFont.Weight.DemiBold))
        lay.addWidget(self.lbl_mode)
        lay.addStretch(1)

        self.lbl_aggregates = QLabel("")
        self.lbl_aggregates.setFont(QFont("Segoe UI", 9, QFont.Weight.DemiBold))
        lay.addWidget(self.lbl_aggregates)

        self.btn_v_norm = QToolButton()
        self.btn_v_norm.setText("Normal")
        self.btn_v_norm.setCheckable(True)
        self.btn_v_norm.setChecked(True)
        self.btn_v_norm.clicked.connect(lambda: self.viewModeClicked.emit("normal"))

        self.btn_v_audit = QToolButton()
        self.btn_v_audit.setText("Audit")
        self.btn_v_audit.setCheckable(True)
        self.btn_v_audit.clicked.connect(lambda: self.viewModeClicked.emit("audit"))

        self.btn_v_form = QToolButton()
        self.btn_v_form.setText("Formulas")
        self.btn_v_form.setCheckable(True)
        self.btn_v_form.clicked.connect(lambda: self.viewModeClicked.emit("formulas"))

        self.btn_v_fs = QToolButton()
        self.btn_v_fs.setIcon(make_excel_icon("fullscreen", 14))
        self.btn_v_fs.setToolTip("Full Screen (F11)")
        self.btn_v_fs.setCheckable(True)
        self.btn_v_fs.clicked.connect(lambda: self.viewModeClicked.emit("fullscreen"))

        for b in (self.btn_v_norm, self.btn_v_audit, self.btn_v_form, self.btn_v_fs):
            lay.addWidget(b)

        # Zoom slider
        btn_zout = QToolButton()
        btn_zout.setText("−")
        btn_zout.clicked.connect(lambda: self.slider_zoom.setValue(max(50, self.slider_zoom.value() - 10)))
        self.slider_zoom = QSlider(Qt.Orientation.Horizontal)
        self.slider_zoom.setRange(50, 200)
        self.slider_zoom.setValue(100)
        self.slider_zoom.setFixedWidth(92)
        self.slider_zoom.setStyleSheet(
            "QSlider::groove:horizontal { height: 2px; background: rgba(255,255,255,0.45); }"
            "QSlider::handle:horizontal { width: 10px; height: 10px; margin: -4px 0; border-radius: 5px; background: #FFFFFF; }"
        )
        self.slider_zoom.valueChanged.connect(self._on_zoom)
        btn_zin = QToolButton()
        btn_zin.setText("+")
        btn_zin.clicked.connect(lambda: self.slider_zoom.setValue(min(200, self.slider_zoom.value() + 10)))
        self.lbl_zoom = QLabel("100%")
        self.lbl_zoom.setFixedWidth(36)
        self.lbl_zoom.setAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)

        lay.addWidget(btn_zout)
        lay.addWidget(self.slider_zoom)
        lay.addWidget(btn_zin)
        lay.addWidget(self.lbl_zoom)
        self.apply_theme("obsidian_pro")

    def apply_theme(self, theme_name: str) -> None:
        key = resolve_theme_key(theme_name)
        t = get_theme_tokens(key)
        on_dark = is_header_dark(key)
        groove_col = "rgba(255,255,255,0.45)" if on_dark else t["ribbon_border"]
        handle_col = t["status_fg"]
        self.btn_v_fs.setIcon(make_excel_icon("fullscreen", 14, on_dark=on_dark))
        self.slider_zoom.setStyleSheet(
            f"QSlider::groove:horizontal {{ height: 2px; background: {groove_col}; }}"
            f"QSlider::handle:horizontal {{ width: 10px; height: 10px; margin: -4px 0; border-radius: 5px; background: {handle_col}; }}"
        )

    def set_language(self, lang: str) -> None:
        self.btn_v_norm.setText(tr(lang, "view_normal"))
        self.btn_v_audit.setText(tr(lang, "view_audit"))
        self.btn_v_form.setText(tr(lang, "view_formulas"))

    def _on_zoom(self, val: int) -> None:
        self.lbl_zoom.setText(f"{val}%")
        self.zoomChanged.emit(val)

    def set_aggregates(
        self,
        total_cells: int,
        num_count: int,
        sum_val: float,
        avg_val: float,
        min_val: Optional[float] = None,
        max_val: Optional[float] = None,
        sd_val: Optional[float] = None,
    ) -> None:
        if total_cells <= 1:
            self.lbl_aggregates.setText("")
            return
        if num_count > 0:
            extra = ""
            if num_count >= 2 and min_val is not None and max_val is not None and sd_val is not None:
                extra = f"    Min: {min_val:,.2f}    Max: {max_val:,.2f}    SD: {sd_val:,.2f}"
            self.lbl_aggregates.setText(
                f"Average: {avg_val:,.2f}    Count: {total_cells}    Sum: {sum_val:,.2f}{extra}"
            )
        else:
            self.lbl_aggregates.setText(f"Count: {total_cells}")

    def sync_toggles(self, audit_mode: bool, show_formulas: bool, fullscreen: bool = False) -> None:
        self.btn_v_norm.setChecked(not audit_mode)
        self.btn_v_audit.setChecked(audit_mode)
        self.btn_v_form.setChecked(show_formulas)
        self.btn_v_fs.setChecked(fullscreen)


class _BackstageTemplateCard(QFrame):
    """Authentic Excel 2024 Backstage template preview card with miniature grid/banner."""

    clicked = Signal()

    def __init__(self, title: str, subtitle: str, icon_kind: str, is_blank: bool = False, on_dark: bool = True, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setFixedSize(134, 118)
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        fg = "#F3F3F3" if on_dark else "#252423"
        self.setStyleSheet(
            f"QFrame {{ background: transparent; border: 1px solid transparent; border-radius: 4px; }}"
            f"QFrame:hover {{ border: 1px solid #21A366; background: {'rgba(255,255,255,0.06)' if on_dark else 'rgba(16,124,65,0.06)'}; }}"
        )
        lay = QVBoxLayout(self)
        lay.setContentsMargins(6, 6, 6, 4)
        lay.setSpacing(5)

        thumb = QFrame()
        thumb.setFixedSize(120, 74)
        thumb.setStyleSheet("background: #FFFFFF; border: 1px solid #D4D4D4; border-radius: 2px;")
        tl = QVBoxLayout(thumb)
        tl.setContentsMargins(0, 0, 0, 0)
        tl.setSpacing(0)
        if is_blank:
            top_lbl = QLabel("   A        B\n1 [   ]\n2")
            top_lbl.setStyleSheet("color: #605E5C; font-size: 9px; padding: 4px; border: none;")
            tl.addWidget(top_lbl, 1)
        else:
            top_lbl = QLabel(subtitle)
            top_lbl.setWordWrap(True)
            top_lbl.setStyleSheet("color: #107C41; font-size: 9px; font-weight: 600; padding: 6px; border: none;")
            tl.addWidget(top_lbl, 1)
            bot = QFrame()
            bot.setFixedHeight(22)
            bot.setStyleSheet("background: #185C37; border: none;")
            bl = QHBoxLayout(bot)
            bl.setContentsMargins(6, 2, 6, 2)
            bl.addStretch()
            ic = QLabel()
            ic.setPixmap(make_excel_icon(icon_kind, 14, on_dark=True).pixmap(14, 14))
            ic.setStyleSheet("border: none; background: transparent;")
            bl.addWidget(ic)
            tl.addWidget(bot)
        lay.addWidget(thumb, 0, Qt.AlignmentFlag.AlignCenter)

        cap = QLabel(title)
        cap.setAlignment(Qt.AlignmentFlag.AlignCenter)
        cap.setStyleSheet(f"color: {fg}; font-size: 11px; font-weight: 500; border: none; background: transparent;")
        lay.addWidget(cap)

    def mousePressEvent(self, event) -> None:
        if event.button() == Qt.MouseButton.LeftButton:
            self.clicked.emit()
        super().mousePressEvent(event)


class FileBackstageDialog(QDialog):
    """1:1 Microsoft Excel 2024 File Backstage (Home, New, Open, Info, Save, Print, Export, Close, Options — no Account menu)."""

    actionChosen = Signal(str)
    recentFileChosen = Signal(str)
    templateChosen = Signal(str)

    def __init__(
        self,
        current_file: str,
        recent_files: Optional[List[str]] = None,
        parent: Optional[QWidget] = None,
        theme_name: str = "obsidian_pro",
        stats: Optional[Dict[str, Any]] = None,
    ):
        super().__init__(parent)
        self.setWindowTitle("File — AutoXsheet")
        self.setMinimumSize(780, 500)
        self.resize(900, 580)
        key = resolve_theme_key(theme_name)
        self._on_dark = is_dark_theme(key)
        t = get_theme_tokens(key)

        rail_bg = t["title_bg"] if is_header_dark(key) else t["accent_hover"]
        content_bg = t["win_bg"]
        card_bg = t["pane_card"]
        border_col = t["pane_border"]
        fg = t["win_fg"]

        root = QHBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)

        # Left Navigation Rail (1:1 Excel 2024 Backstage, zero Account/Sign-in)
        left = QWidget()
        left.setFixedWidth(182)
        left.setStyleSheet(f"background-color: {rail_bg}; border-right: 1px solid {border_col};")
        ll = QVBoxLayout(left)
        ll.setContentsMargins(10, 14, 10, 14)
        ll.setSpacing(2)

        b_back = QPushButton("  Back")
        b_back.setIcon(make_excel_icon("undo", 16, on_dark=True))
        b_back.setIconSize(QSize(16, 16))
        b_back.setStyleSheet(
            "QPushButton { background: transparent; color: #FFFFFF; text-align: left; "
            "padding: 8px 10px; border: none; border-radius: 4px; font-weight: 600; font-size: 12px; }"
            "QPushButton:hover { background: rgba(255,255,255,0.12); }"
        )
        b_back.clicked.connect(self.reject)
        ll.addWidget(b_back)
        ll.addSpacing(6)

        self._nav_buttons: Dict[str, QPushButton] = {}

        def _add_rail_btn(key: str, label: str, icon_kind: str, on_click) -> QPushButton:
            b = QPushButton(f"  {label}")
            b.setIcon(make_excel_icon(icon_kind, 16, on_dark=True))
            b.setIconSize(QSize(16, 16))
            b.setCheckable(key in ("home", "new_page", "open_page", "info_page", "export_page"))
            b.setStyleSheet(
                "QPushButton { background: transparent; color: #E5E7EB; text-align: left; "
                "padding: 8px 10px; border: 1px solid transparent; border-radius: 4px; font-weight: 500; font-size: 12px; }"
                "QPushButton:hover { background: rgba(255,255,255,0.10); color: #FFFFFF; }"
                "QPushButton:checked { background: rgba(33,163,102,0.18); border: 1px solid #21A366; color: #FFFFFF; font-weight: 600; }"
            )
            b.clicked.connect(on_click)
            ll.addWidget(b)
            self._nav_buttons[key] = b
            return b

        def _rail_sep() -> None:
            line = QFrame()
            line.setFixedHeight(1)
            line.setStyleSheet("background: rgba(255,255,255,0.16); margin: 6px 6px;")
            ll.addWidget(line)

        self.stack = QStackedWidget()
        self.stack.setStyleSheet(f"background-color: {content_bg};")

        _add_rail_btn("home", "Home", "home_icon", lambda: self._switch_page("home", 0))
        _add_rail_btn("new_page", "New", "new_doc", lambda: self._switch_page("new_page", 1))
        _add_rail_btn("open_page", "Open", "open", lambda: self._switch_page("open_page", 2))
        _rail_sep()
        _add_rail_btn("info_page", "Info", "info_icon", lambda: self._switch_page("info_page", 3))
        _add_rail_btn("save", "Save", "save", lambda: self._choose("save"))
        _add_rail_btn("save_as", "Save As", "save", lambda: self._choose("save_as"))
        _add_rail_btn("print", "Print / Export PDF", "print_pdf", lambda: self._choose("export_pdf"))
        _add_rail_btn("export_page", "Export", "export", lambda: self._switch_page("export_page", 4))
        _add_rail_btn("close", "Close Workbook", "cancel_x", lambda: self._choose("new"))

        ll.addStretch()
        _rail_sep()
        _add_rail_btn("options", "Options", "settings", lambda: self._choose("excel_options"))
        root.addWidget(left)

        # Page 0: Home (Greeting + New templates strip + Recent Workbooks)
        p_home = QWidget()
        hl = QVBoxLayout(p_home)
        hl.setContentsMargins(32, 26, 32, 22)
        hl.setSpacing(14)

        hr = datetime.now().hour
        greet_txt = "Good morning" if hr < 12 else ("Good afternoon" if hr < 18 else "Good evening")
        lbl_greet = QLabel(greet_txt)
        lbl_greet.setFont(QFont("Segoe UI", 20, QFont.Weight.DemiBold))
        lbl_greet.setStyleSheet(f"color: {fg};")
        hl.addWidget(lbl_greet)

        lbl_new = QLabel("New")
        lbl_new.setFont(QFont("Segoe UI", 12, QFont.Weight.DemiBold))
        lbl_new.setStyleSheet(f"color: {fg};")
        hl.addWidget(lbl_new)

        cards_grid = QGridLayout()
        cards_grid.setSpacing(10)
        templates = [
            ("Blank workbook", "", "new_doc", True, ("cmd", "new")),
            ("Sales & Discounts", "Automated\nSales Model", "table_ins", False, ("cmd", "load_sample")),
            ("Loan Simulation\n(PMT)", "Loan & PMT\nSchedule", "money", False, ("tpl", "loan")),
            ("DCF Valuation\nModel", "5Y FCF + WACC\n& NPV", "calc_now", False, ("tpl", "dcf")),
            ("3-Statement\nModel", "IS / BS / CF\nLinked", "fx", False, ("tpl", "three_statement")),
        ]
        for idx_c, (title, sub, ic, is_b, act) in enumerate(templates):
            card = _BackstageTemplateCard(title.replace("\n", " "), sub, ic, is_blank=is_b, on_dark=self._on_dark)
            if act[0] == "cmd":
                card.clicked.connect(lambda c=act[1]: self._choose(c))
            else:
                card.clicked.connect(lambda k=act[1]: self._choose_template(k))
            cards_grid.addWidget(card, idx_c // 4, idx_c % 4)
        hl.addLayout(cards_grid)

        line_h = QFrame()
        line_h.setFixedHeight(1)
        line_h.setStyleSheet(f"background: {border_col}; margin-top: 4px;")
        hl.addWidget(line_h)

        lbl_rec = QLabel("Recent")
        lbl_rec.setFont(QFont("Segoe UI", 11, QFont.Weight.Bold))
        lbl_rec.setStyleSheet(f"color: {t['accent']}; border-bottom: 2px solid {t['accent']}; padding-bottom: 4px;")
        hl.addWidget(lbl_rec, 0, Qt.AlignmentFlag.AlignLeft)

        self.list_recent = QListWidget()
        self.list_recent.setStyleSheet(
            f"QListWidget {{ background: {card_bg}; color: {fg}; border: 1px solid {border_col}; border-radius: 6px; padding: 4px; }}"
            f"QListWidget::item {{ padding: 8px 10px; border-radius: 4px; }}"
            f"QListWidget::item:hover {{ background: {t['ribbon_hover']}; }}"
        )
        for rp in (recent_files or []):
            it = QListWidgetItem(make_excel_icon("excel_logo", 16, on_dark=self._on_dark), rp)
            it.setData(Qt.ItemDataRole.UserRole, rp)
            self.list_recent.addItem(it)
        if not recent_files:
            it_empty = QListWidgetItem("You haven't opened any recent workbooks yet. Click Open or choose a template above.")
            it_empty.setFlags(Qt.ItemFlag.NoItemFlags)
            self.list_recent.addItem(it_empty)
        self.list_recent.itemDoubleClicked.connect(self._on_recent_clicked)
        hl.addWidget(self.list_recent, 1)
        self.stack.addWidget(p_home)

        # Page 1: Full Templates Gallery (New)
        p_new = QWidget()
        nl = QVBoxLayout(p_new)
        nl.setContentsMargins(32, 26, 32, 22)
        nl.setSpacing(14)
        lbl_n2 = QLabel("New Workbook & Institutional Templates")
        lbl_n2.setFont(QFont("Segoe UI", 16, QFont.Weight.DemiBold))
        lbl_n2.setStyleSheet(f"color: {fg};")
        nl.addWidget(lbl_n2)
        grid_tpl = QGridLayout()
        grid_tpl.setSpacing(14)
        all_tpl = templates + [
            ("Cashbook Ledger", "Running Balance\nLedger", "money", False, ("tpl", "cashbook")),
            ("Inventory Control", "Inventory & FIFO\nReorder Alert", "table_ins", False, ("tpl", "inventory")),
            ("AR Invoice Aging", "AR Invoice Aging\n0-30/60/90+ Days", "calendar", False, ("tpl", "ar_aging")),
            ("Payroll & Overtime", "Payroll & OT\nCalculator", "stats", False, ("tpl", "payroll")),
            ("Trading Comps", "EV/EBITDA &\nP/E Multiples", "bar_chart", False, ("tpl", "comps")),
            ("Enterprise Suite", "Journal + AR + Payroll\n3-in-1 Suite", "money", False, ("tpl", "enterprise")),
        ]
        for idx_t, (title, sub, ic, is_b, act) in enumerate(all_tpl):
            card = _BackstageTemplateCard(title.replace("\n", " "), sub, ic, is_blank=is_b, on_dark=self._on_dark)
            if act[0] == "cmd":
                card.clicked.connect(lambda c=act[1]: self._choose(c))
            else:
                card.clicked.connect(lambda k=act[1]: self._choose_template(k))
            grid_tpl.addWidget(card, idx_t // 4, idx_t % 4)
        nl.addLayout(grid_tpl)
        nl.addStretch()
        self.stack.addWidget(p_new)

        # Page 2: Open
        p_open = QWidget()
        ol = QVBoxLayout(p_open)
        ol.setContentsMargins(32, 26, 32, 22)
        ol.setSpacing(12)
        lbl_o = QLabel("Open Workbook")
        lbl_o.setFont(QFont("Segoe UI", 16, QFont.Weight.DemiBold))
        lbl_o.setStyleSheet(f"color: {fg};")
        ol.addWidget(lbl_o)
        row_ob = QGridLayout()
        row_ob.setSpacing(8)
        b_browse = QPushButton("  Browse .xlsx / .xlsm...")
        b_browse.setIcon(make_excel_icon("open", 16, on_dark=self._on_dark))
        b_browse.setProperty("excelPrimary", True)
        b_browse.clicked.connect(lambda: self._choose("open"))
        b_imp = QPushButton("  Import Text / CSV / TSV...")
        b_imp.clicked.connect(lambda: self._choose("import_csv"))
        b_json = QPushButton("  Import JSON...")
        b_json.clicked.connect(lambda: self._choose("import_json"))
        b_sql = QPushButton("  Import SQLite (.db)...")
        b_sql.clicked.connect(lambda: self._choose("import_sqlite"))
        row_ob.addWidget(b_browse, 0, 0)
        row_ob.addWidget(b_imp, 0, 1)
        row_ob.addWidget(b_json, 1, 0)
        row_ob.addWidget(b_sql, 1, 1)
        ol.addLayout(row_ob)
        lbl_active = QLabel(f"Active File: {current_file}")
        lbl_active.setWordWrap(True)
        lbl_active.setStyleSheet(f"color: {fg};")
        ol.addWidget(lbl_active)
        ol.addStretch()
        self.stack.addWidget(p_open)

        # Page 3: Info
        p_info = QWidget()
        il = QVBoxLayout(p_info)
        il.setContentsMargins(32, 26, 32, 22)
        il.setSpacing(12)
        lbl_i = QLabel(f"Workbook Info — {current_file}")
        lbl_i.setFont(QFont("Segoe UI", 16, QFont.Weight.DemiBold))
        lbl_i.setWordWrap(True)
        lbl_i.setStyleSheet(f"color: {fg};")
        il.addWidget(lbl_i)
        st_d = stats or {}
        info_card = QFrame()
        info_card.setStyleSheet(f"background: {card_bg}; border: 1px solid {border_col}; border-radius: 6px; padding: 12px;")
        icl = QVBoxLayout(info_card)
        for k, v in [
            ("File Location", str(current_file)),
            ("Sheets", str(st_d.get("sheets", "-"))),
            ("Non-empty Cells", str(st_d.get("total_cells", st_d.get("cells", "-")))),
            ("Active Formulas", str(st_d.get("formulas", "-"))),
            ("Formula Errors", str(st_d.get("errors", "0"))),
        ]:
            lbl = QLabel(f"<b>{k}:</b> {v}")
            lbl.setWordWrap(True)
            lbl.setStyleSheet(f"color: {fg}; border: none;")
            icl.addWidget(lbl)
        il.addWidget(info_card)
        row_ia = QGridLayout()
        row_ia.setSpacing(8)
        for idx_i, (label, cmd) in enumerate([
            ("Protect / Unprotect Sheet", "protect_sheet_toggle"),
            ("Run Quality Audit", "quality_audit"),
            ("Workbook Statistics", "workbook_stats"),
            ("About && Open-Source Notices", "about_licenses"),
        ]):
            btn = QPushButton(label)
            btn.clicked.connect(lambda _=False, c=cmd: self._choose(c))
            row_ia.addWidget(btn, idx_i // 2, idx_i % 2)
        il.addLayout(row_ia)
        il.addStretch()
        self.stack.addWidget(p_info)

        # Page 4: Export
        p_exp = QWidget()
        el = QVBoxLayout(p_exp)
        el.setContentsMargins(32, 26, 32, 22)
        el.setSpacing(10)
        lbl_e = QLabel("Export & Code Generation")
        lbl_e.setFont(QFont("Segoe UI", 16, QFont.Weight.DemiBold))
        lbl_e.setStyleSheet(f"color: {fg};")
        el.addWidget(lbl_e)
        for label, cmd in [
            ("Create PDF Document (.pdf)", "export_pdf"),
            ("Export Active Sheet as CSV (.csv)", "export_csv"),
            ("Export Workbook Model as JSON (.json)", "export_json"),
            ("Export Formatted Table as HTML (.html)", "export_html"),
            ("Export All Sheets to SQLite Database (.db)", "export_sqlite"),
            ("Export Formula Blueprint (.md)", "export_md"),
            ("Copy Selection as Markdown Table (Ctrl+Shift+C)", "copy_markdown"),
            ("Transpile Formulas to Python / JS / TS / SQL / C# / VBA", "export_py"),
        ]:
            btn = QPushButton(f"  {label}")
            btn.setStyleSheet(
                f"QPushButton {{ background: {card_bg}; color: {fg}; border: 1px solid {border_col}; "
                f"border-radius: 5px; padding: 10px 14px; text-align: left; font-weight: 500; }}"
                f"QPushButton:hover {{ border-color: {t['accent']}; }}"
            )
            btn.clicked.connect(lambda _=False, c=cmd: self._choose(c))
            el.addWidget(btn)
        el.addStretch()
        self.stack.addWidget(p_exp)

        b_scroll = QScrollArea()
        b_scroll.setWidgetResizable(True)
        b_scroll.setFrameShape(QFrame.Shape.NoFrame)
        b_scroll.setWidget(self.stack)
        root.addWidget(b_scroll, 1)
        self._switch_page("home", 0)

    def _switch_page(self, key: str, idx: int) -> None:
        for k, b in self._nav_buttons.items():
            if b.isCheckable():
                b.setChecked(k == key)
        self.stack.setCurrentIndex(idx)

    def _on_recent_clicked(self, item: QListWidgetItem) -> None:
        path = item.data(Qt.ItemDataRole.UserRole)
        if path:
            self.recentFileChosen.emit(str(path))
            self.accept()

    def _choose_template(self, tpl_key: str) -> None:
        self.templateChosen.emit(tpl_key)
        self.accept()

    def _choose(self, cmd: str) -> None:
        self.actionChosen.emit(cmd)
        self.accept()
