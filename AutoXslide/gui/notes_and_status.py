"""
AutoXslide Speaker Notes Bar, Bottom Status Bar & File Backstage Dialog.
"""

from __future__ import annotations
import os
from typing import Any, Dict, List, Optional

from PySide6.QtCore import Qt, Signal
from PySide6.QtWidgets import (
    QButtonGroup, QDialog, QFormLayout, QFrame, QGridLayout, QHBoxLayout, QLabel, QLineEdit,
    QListWidget, QListWidgetItem, QPlainTextEdit, QPushButton, QScrollArea, QSizePolicy,
    QSlider, QStackedWidget, QVBoxLayout, QWidget,
)

from engine.i18n import tr


class SpeakerNotesBar(QWidget):
    """Collapsible presenter notes editor beneath the slide canvas."""

    notesEdited = Signal(str)

    def __init__(self, lang: str = "en", parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setObjectName("NotesBar")
        self.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)
        self.lang = lang
        self._syncing = False
        self.setFixedHeight(58)

        lay = QVBoxLayout(self)
        lay.setContentsMargins(10, 4, 10, 4)
        lay.setSpacing(3)

        self.lbl_notes = QLabel("Speaker Notes")
        self.lbl_notes.setStyleSheet("font-size:8pt; font-weight:700;")
        lay.addWidget(self.lbl_notes)

        self.edit_notes = QPlainTextEdit()
        self.edit_notes.setPlaceholderText(tr(lang, "notes_ph"))
        self.edit_notes.textChanged.connect(self._on_changed)
        lay.addWidget(self.edit_notes, 1)

    def set_notes(self, text: str) -> None:
        self._syncing = True
        self.edit_notes.setPlainText(text or "")
        self._syncing = False

    def set_language(self, lang: str) -> None:
        self.lang = lang
        self.edit_notes.setPlaceholderText(tr(lang, "notes_ph"))

    def _on_changed(self) -> None:
        if not self._syncing:
            self.notesEdited.emit(self.edit_notes.toPlainText())


class SlideStatusBar(QWidget):
    """Bottom PowerPoint status bar: slide counter, view modes, and zoom controls."""

    viewModeSelected = Signal(str)
    presentRequested = Signal()
    zoomChanged = Signal(int)
    zoomFitRequested = Signal()

    def __init__(self, lang: str = "en", parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setObjectName("StatusBar")
        self.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)
        self.setFixedHeight(28)
        self.lang = lang

        lay = QHBoxLayout(self)
        lay.setContentsMargins(10, 0, 10, 0)
        lay.setSpacing(8)

        self.lbl_slide_pos = QLabel("Slide 1 of 1")
        self.lbl_meta = QLabel("16:9 • PowerPoint Coral")
        self.lbl_meta.setMinimumWidth(60)
        self.lbl_meta.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Preferred)
        lay.addWidget(self.lbl_slide_pos)
        lay.addWidget(QLabel("|"))
        lay.addWidget(self.lbl_meta, 1)

        self._vgrp = QButtonGroup(self)
        self._vgrp.setExclusive(True)
        self.btn_normal = QPushButton(tr(lang, "view_normal"))
        self.btn_sorter = QPushButton(tr(lang, "view_sorter"))
        self.btn_notes_view = QPushButton("Notes")
        self.btn_present = QPushButton(tr(lang, "view_present"))
        for b in (self.btn_normal, self.btn_sorter, self.btn_notes_view):
            b.setObjectName("StatusBtn")
            b.setCheckable(True)
            self._vgrp.addButton(b)
            lay.addWidget(b)
        self.btn_normal.setChecked(True)
        self.btn_normal.clicked.connect(lambda: self.viewModeSelected.emit("normal"))
        self.btn_sorter.clicked.connect(lambda: self.viewModeSelected.emit("sorter"))
        self.btn_notes_view.clicked.connect(lambda: self.viewModeSelected.emit("notes_page"))

        self.btn_present.setObjectName("StatusBtn")
        self.btn_present.clicked.connect(self.presentRequested.emit)
        lay.addWidget(self.btn_present)

        self.btn_fit = QPushButton("Fit")
        self.btn_fit.setObjectName("StatusBtn")
        self.btn_fit.clicked.connect(self.zoomFitRequested.emit)
        lay.addWidget(self.btn_fit)

        self.slider_zoom = QSlider(Qt.Orientation.Horizontal)
        self.slider_zoom.setRange(35, 200)
        self.slider_zoom.setValue(100)
        self.slider_zoom.setFixedWidth(96)
        self.slider_zoom.valueChanged.connect(self.zoomChanged.emit)
        lay.addWidget(self.slider_zoom)

        self.lbl_zoom = QLabel("100%")
        self.lbl_zoom.setFixedWidth(40)
        lay.addWidget(self.lbl_zoom)

    def update_status(self, cur: int, total: int, aspect: str, theme_name: str, zoom_pct: int) -> None:
        self.lbl_slide_pos.setText(tr(self.lang, "slide_of", cur=cur, total=total))
        self.lbl_meta.setText(f"{aspect} • {theme_name}")
        self.lbl_zoom.setText(f"{zoom_pct}%")
        self.slider_zoom.blockSignals(True)
        self.slider_zoom.setValue(max(35, min(200, zoom_pct)))
        self.slider_zoom.blockSignals(False)

    def set_language(self, lang: str) -> None:
        self.lang = lang
        self.btn_normal.setText(tr(lang, "view_normal"))
        self.btn_sorter.setText(tr(lang, "view_sorter"))
        self.btn_present.setText(tr(lang, "view_present"))


class FileBackstageDialog(QDialog):
    """Windowed-safe File Backstage with New Deck Templates, Open, Recent & Export."""

    actionChosen = Signal(str, dict)

    TEMPLATES = [
        ("Executive Strategy Deck", "Title + KPI Dashboard + Strategy Comparison + 90-Day Roadmap", "sample"),
        ("Blank 16:9 Presentation", "Clean widescreen canvas ready for custom layouts", "blank_16_9"),
        ("Blank 4:3 Classic", "Standard 4:3 projector/print canvas", "blank_4_3"),
        ("KPI Performance Review", "Executive title + 3 KPI cards + comparative chart", "kpi_starter"),
        ("Two-Column Briefing", "Clean agenda, dual comparison and speaker cues", "briefing"),
        ("Dark Tech Keynote", "Obsidian Tech palette with high-contrast charts", "tech_dark"),
        ("Product Pitch Deck", "Problem, Solution, Market Size, Traction & Ask sequence", "pitch_deck"),
        ("Educational / Workshop Deck", "Section headers, process SmartArt & summary table", "workshop"),
    ]

    def __init__(self, recent_files: List[str], parent: Optional[QWidget] = None, deck: Optional[Any] = None):
        super().__init__(parent)
        self.deck = deck
        self.setWindowTitle("AutoXslide — File Backstage")
        self.setMinimumSize(780, 500)
        self.resize(860, 540)

        root = QHBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)

        # Left sidebar nav
        nav = QFrame()
        nav.setFixedWidth(180)
        nav.setObjectName("PaneCard")
        nlay = QVBoxLayout(nav)
        nlay.setContentsMargins(10, 14, 10, 14)
        nlay.setSpacing(6)
        hdr = QLabel("File Menu")
        hdr.setStyleSheet("font-weight:800; font-size:11pt; margin-bottom:6px;")
        nlay.addWidget(hdr)

        self.stack = QStackedWidget()
        nav_btns = [
            ("New Presentation", 0),
            ("Open && Recent", 1),
            ("Save && Export", 2),
            ("Info && Properties", 3),
        ]
        for label, idx in nav_btns:
            b = QPushButton(label)
            b.clicked.connect(lambda _=False, i=idx: self.stack.setCurrentIndex(i))
            nlay.addWidget(b)
        nlay.addStretch(1)
        b_close = QPushButton("Back to Slide")
        b_close.clicked.connect(self.reject)
        nlay.addWidget(b_close)
        root.addWidget(nav)

        # Scrollable right body (prevents windowed overflow)
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QScrollArea.Shape.NoFrame)
        scroll.setWidget(self.stack)
        root.addWidget(scroll, 1)

        # Page 0: Templates
        p_new = QWidget()
        v0 = QVBoxLayout(p_new)
        v0.setContentsMargins(16, 16, 16, 16)
        lbl0 = QLabel("Start from a Curated Presentation Template")
        lbl0.setStyleSheet("font-weight:700; font-size:11pt;")
        lbl0.setWordWrap(True)
        v0.addWidget(lbl0)
        grid = QGridLayout()
        grid.setSpacing(10)
        for i, (tname, tdesc, tid) in enumerate(self.TEMPLATES):
            card = QFrame()
            card.setObjectName("PaneCard")
            cl = QVBoxLayout(card)
            t_lbl = QLabel(tname)
            t_lbl.setStyleSheet("font-weight:700; font-size:9.5pt;")
            t_lbl.setWordWrap(True)
            d_lbl = QLabel(tdesc)
            d_lbl.setWordWrap(True)
            btn_use = QPushButton("Create Deck")
            btn_use.setObjectName("slidePrimary")
            btn_use.clicked.connect(lambda _=False, k=tid: self._emit_and_close("new_template", {"template": k}))
            cl.addWidget(t_lbl)
            cl.addWidget(d_lbl, 1)
            cl.addWidget(btn_use)
            grid.addWidget(card, i // 2, i % 2)
        v0.addLayout(grid)
        v0.addStretch(1)
        self.stack.addWidget(p_new)

        # Page 1: Open & Recent
        p_open = QWidget()
        v1 = QVBoxLayout(p_open)
        v1.setContentsMargins(16, 16, 16, 16)
        btn_open_dlg = QPushButton("Browse File (.pptx / .axslide / .md)...")
        btn_open_dlg.setObjectName("slidePrimary")
        btn_open_dlg.clicked.connect(lambda: self._emit_and_close("open_dialog", {}))
        v1.addWidget(btn_open_dlg)
        v1.addWidget(QLabel("Recent Presentations:"))
        self.lst_recent = QListWidget()
        for fp in recent_files:
            it = QListWidgetItem(f"{os.path.basename(fp)}  —  {fp}")
            it.setData(Qt.ItemDataRole.UserRole, fp)
            self.lst_recent.addItem(it)
        self.lst_recent.itemDoubleClicked.connect(
            lambda it: self._emit_and_close("open_path", {"path": it.data(Qt.ItemDataRole.UserRole)})
        )
        v1.addWidget(self.lst_recent, 1)
        self.stack.addWidget(p_open)

        # Page 2: Save & Export
        p_exp = QWidget()
        v2 = QVBoxLayout(p_exp)
        v2.setContentsMargins(16, 16, 16, 16)
        v2.addWidget(QLabel("Save & Export Formats"))
        export_cmds = [
            ("Save PowerPoint (.pptx)", "save_deck", True),
            ("Save Copy As (.pptx / .axslide)...", "save_as", False),
            ("Export Vector Slide PDF (.pdf)...", "export_pdf", False),
            ("Export Printable Handout PDF (2 Slides/Page)...", "export_handout_pdf", False),
            ("Export Interactive HTML5 Slideshow (.html)...", "export_html", False),
            ("Export High-Res PNG Slide Deck...", "export_pngs", False),
            ("Export Markdown Outline (.md)...", "export_md", False),
            ("Export Speaker Script (.txt)...", "export_script_txt", False),
        ]
        for lbl, cmd, prim in export_cmds:
            b = QPushButton(lbl)
            if prim:
                b.setObjectName("slidePrimary")
            b.clicked.connect(lambda _=False, c=cmd: self._emit_and_close(c, {}))
            v2.addWidget(b)
        v2.addStretch(1)
        self.stack.addWidget(p_exp)

        # Page 3: Info & Properties
        p_info = QWidget()
        v3 = QVBoxLayout(p_info)
        v3.setContentsMargins(16, 16, 16, 16)
        lbl_info = QLabel("Presentation Info & Properties")
        lbl_info.setStyleSheet("font-weight:700; font-size:11pt;")
        v3.addWidget(lbl_info)
        form3 = QFormLayout()
        self.ed_deck_title = QLineEdit(str(getattr(self.deck, "title", "Untitled Presentation")))
        self.ed_deck_author = QLineEdit(str(getattr(self.deck, "author", "AutoXslide Studio")))
        form3.addRow("Title:", self.ed_deck_title)
        form3.addRow("Author:", self.ed_deck_author)
        v3.addLayout(form3)

        b_save_meta = QPushButton("Save Metadata")
        b_save_meta.setObjectName("slidePrimary")
        b_save_meta.clicked.connect(lambda: self._emit_and_close(
            "update_metadata",
            {"title": self.ed_deck_title.text().strip(), "author": self.ed_deck_author.text().strip()},
        ))
        v3.addWidget(b_save_meta)

        stats_txt = ""
        if self.deck is not None and hasattr(self.deck, "get_deck_statistics"):
            st = self.deck.get_deck_statistics()
            stats_txt = (
                f"Slides: {st['slides']} (Hidden: {st['hidden_slides']})\n"
                f"Slide Words: {st['words']} | Notes Words: {st['notes_words']}\n"
                f"Shapes/Text: {st['shapes_and_text']} | Tables: {st['tables']} | Charts: {st['charts']} | Images: {st['images']}\n"
                f"Comments: {st['comments']} | Rehearsed Time: {st['rehearsed_sec']}s"
            )
        lbl_st = QLabel(stats_txt or "Open or edit a deck to view live statistics.")
        lbl_st.setWordWrap(True)
        v3.addWidget(lbl_st)
        v3.addStretch(1)
        self.stack.addWidget(p_info)

    def _emit_and_close(self, action: str, params: Dict[str, Any]) -> None:
        self.actionChosen.emit(action, params)
        self.accept()
