"""
AutoXword Left Navigation Pane (Live H1–H3 Headings Outline + Search + Page Summary)
and Bottom Word Status Bar (Page X of Y, Word Count, Track Changes badge, Read/Print/Web, Zoom).
"""

from __future__ import annotations
from typing import Optional

from PySide6.QtCore import QSize, Qt, Signal
from PySide6.QtWidgets import (
    QHBoxLayout, QLabel, QLineEdit, QListWidget, QListWidgetItem,
    QPushButton, QSizePolicy, QSlider, QTabWidget, QVBoxLayout, QWidget,
)

from engine.doc_model import WordDocumentModel
from engine.i18n import tr


class NavigationPaneWidget(QWidget):
    """Microsoft Word Left Navigation Pane (Headings Outline + Document Summary)."""

    headingClicked = Signal(str)
    quickFindSubmitted = Signal(str)

    def __init__(self, doc: WordDocumentModel, lang: str = "en", parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setObjectName("NavPane")
        self.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)
        self.setMinimumWidth(165)
        self.setMaximumWidth(235)
        self.doc = doc
        self.lang = lang

        lay = QVBoxLayout(self)
        lay.setContentsMargins(8, 8, 8, 8)
        lay.setSpacing(6)

        self.lbl_title = QLabel(tr(lang, "nav_title"))
        self.lbl_title.setStyleSheet("font-weight:700; font-size:10pt;")
        lay.addWidget(self.lbl_title)

        self.ed_find = QLineEdit()
        self.ed_find.setPlaceholderText("Search document...")
        self.ed_find.returnPressed.connect(lambda: self.quickFindSubmitted.emit(self.ed_find.text()))
        lay.addWidget(self.ed_find)

        self.tabs = QTabWidget()
        self.lst_headings = QListWidget()
        self.lst_headings.itemClicked.connect(self._on_heading_item)
        self.tabs.addTab(self.lst_headings, tr(lang, "nav_headings"))

        self.lbl_info = QLabel()
        self.lbl_info.setAlignment(Qt.AlignmentFlag.AlignTop | Qt.AlignmentFlag.AlignLeft)
        self.lbl_info.setWordWrap(True)
        self.lbl_info.setContentsMargins(6, 6, 6, 6)
        self.tabs.addTab(self.lbl_info, tr(lang, "nav_pages"))
        lay.addWidget(self.tabs, 1)

        self.refresh()

    def refresh(self) -> None:
        self.lst_headings.clear()
        headings = self.doc.extract_headings()
        if not headings:
            empty = QListWidgetItem("(No H1–H3 headings yet)")
            empty.setFlags(Qt.ItemFlag.NoItemFlags)
            self.lst_headings.addItem(empty)
        else:
            for lvl, txt in headings:
                indent = "   " * (lvl - 1)
                li = QListWidgetItem(f"{indent}{txt}")
                li.setData(Qt.ItemDataRole.UserRole, txt)
                self.lst_headings.addItem(li)

        st = self.doc.get_statistics()
        sec = self.doc.section
        self.lbl_info.setText(
            f"Size: {sec.page_size} ({sec.orientation.title()})\n"
            f"Margins: {sec.margin_top_mm}/{sec.margin_bottom_mm}/{sec.margin_left_mm}/{sec.margin_right_mm} mm\n"
            f"Columns: {sec.columns}\n\n"
            f"Words: {st['words']}\n"
            f"Paragraphs: {st['paragraphs']}\n"
            f"Est. Pages: {st['pages']}\n"
            f"Comments: {st['comments']}\n"
            f"Track Changes: {'ON' if self.doc.track_changes_enabled else 'OFF'}"
        )

    def _on_heading_item(self, item: QListWidgetItem) -> None:
        txt = item.data(Qt.ItemDataRole.UserRole)
        if txt:
            self.headingClicked.emit(str(txt))

    def set_language(self, lang: str) -> None:
        self.lang = lang
        self.lbl_title.setText(tr(lang, "nav_title"))
        self.tabs.setTabText(0, tr(lang, "nav_headings"))
        self.tabs.setTabText(1, tr(lang, "nav_pages"))


class WordStatusBar(QWidget):
    """Authentic Bottom Word StatusBar: Page X of Y | Words | Track Changes | Views | Zoom."""

    viewModeSelected = Signal(str)  # print | read | web
    wordCountClicked = Signal()
    trackClicked = Signal()
    zoomChanged = Signal(int)
    zoomFitRequested = Signal()

    def __init__(self, lang: str = "en", parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setObjectName("WordStatusBar")
        self.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)
        self.setFixedHeight(26)
        self.lang = lang

        lay = QHBoxLayout(self)
        lay.setContentsMargins(10, 0, 10, 0)
        lay.setSpacing(6)

        self.lbl_pages = QLabel("Page 1 of 1")
        self.btn_words = QPushButton("0 words")
        self.btn_words.clicked.connect(self.wordCountClicked.emit)
        self.btn_track = QPushButton("Track: Off")
        self.btn_track.clicked.connect(self.trackClicked.emit)
        self.lbl_proof = QLabel("English • Ready")
        self.lbl_proof.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Fixed)

        lay.addWidget(self.lbl_pages)
        lay.addWidget(QLabel("|"))
        lay.addWidget(self.btn_words)
        lay.addWidget(QLabel("|"))
        lay.addWidget(self.btn_track)
        lay.addWidget(QLabel("|"))
        lay.addWidget(self.lbl_proof, 1)

        self.btn_read = QPushButton(tr(lang, "read_mode"))
        self.btn_read.setCheckable(True)
        self.btn_print = QPushButton(tr(lang, "print_layout"))
        self.btn_print.setCheckable(True)
        self.btn_print.setChecked(True)
        self.btn_web = QPushButton(tr(lang, "web_layout"))
        self.btn_web.setCheckable(True)

        self.btn_read.clicked.connect(lambda: self._pick_view("read"))
        self.btn_print.clicked.connect(lambda: self._pick_view("print"))
        self.btn_web.clicked.connect(lambda: self._pick_view("web"))

        self.btn_fit = QPushButton(tr(lang, "fit_width"))
        self.btn_fit.clicked.connect(self.zoomFitRequested.emit)
        self.slider_zoom = QSlider(Qt.Orientation.Horizontal)
        self.slider_zoom.setRange(60, 200)
        self.slider_zoom.setValue(100)
        self.slider_zoom.setFixedWidth(88)
        self.slider_zoom.valueChanged.connect(self.zoomChanged.emit)
        self.lbl_zoom = QLabel("100%")
        self.lbl_zoom.setFixedWidth(42)

        lay.addWidget(self.btn_read)
        lay.addWidget(self.btn_print)
        lay.addWidget(self.btn_web)
        lay.addWidget(self.btn_fit)
        lay.addWidget(self.slider_zoom)
        lay.addWidget(self.lbl_zoom)

    def _pick_view(self, mode: str) -> None:
        self.btn_read.setChecked(mode == "read")
        self.btn_print.setChecked(mode == "print")
        self.btn_web.setChecked(mode == "web")
        self.viewModeSelected.emit(mode)

    def update_status(self, words: int, pages: int, track_on: bool, zoom_pct: int, read_only: bool) -> None:
        self.lbl_pages.setText(f"Page 1 of {pages}")
        self.btn_words.setText(f"{words} words")
        self.btn_track.setText("Track Changes: ON" if track_on else "Track: Off")
        self.lbl_proof.setText("Locked (Read-Only)" if read_only else tr(self.lang, "ready"))
        self.slider_zoom.blockSignals(True)
        self.slider_zoom.setValue(max(60, min(200, zoom_pct)))
        self.slider_zoom.blockSignals(False)
        self.lbl_zoom.setText(f"{zoom_pct}%")

    def set_language(self, lang: str) -> None:
        self.lang = lang
        self.btn_read.setText(tr(lang, "read_mode"))
        self.btn_print.setText(tr(lang, "print_layout"))
        self.btn_web.setText(tr(lang, "web_layout"))
        self.btn_fit.setText(tr(lang, "fit_width"))

    def minimumSizeHint(self) -> QSize:
        return QSize(640, 26)
