"""
AutoXslide Left Slide Thumbnail Sorter & Full-Canvas Slide Grid Sorter View.
"""

from __future__ import annotations
from typing import Optional

from PySide6.QtCore import QSize, Qt, Signal
from PySide6.QtGui import QIcon
from PySide6.QtWidgets import (
    QHBoxLayout, QLabel, QListView, QListWidget, QListWidgetItem,
    QMenu, QPlainTextEdit, QPushButton, QVBoxLayout, QWidget,
)

from engine.deck_model import DeckModel
from engine.slide_renderer import render_slide_pixmap
from .slide_styles import get_theme_tokens


class SlideThumbnailPane(QWidget):
    """Left vertical slide filmstrip thumbnail navigator."""

    slideSelected = Signal(int)
    slideActionRequested = Signal(str, int)  # action, slide_idx

    def __init__(self, deck: DeckModel, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setObjectName("SorterPane")
        self.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)
        self.deck = deck
        self.theme_id = "obsidian_pro"
        self.setMinimumWidth(168)
        self.setMaximumWidth(230)

        lay = QVBoxLayout(self)
        lay.setContentsMargins(6, 6, 6, 6)
        lay.setSpacing(6)

        hdr = QHBoxLayout()
        self.lbl_hdr = QLabel("Slides")
        self.lbl_hdr.setStyleSheet("font-weight:700; font-size:8.5pt;")
        self.btn_add = QPushButton("+")
        self.btn_add.setFixedSize(26, 24)
        self.btn_add.setStyleSheet("padding: 0px; font-weight: 700;")
        self.btn_add.setToolTip("New Slide (Ctrl+M)")
        self.btn_add.clicked.connect(lambda: self.slideActionRequested.emit("new", self.deck.active_slide_idx))
        hdr.addWidget(self.lbl_hdr)
        hdr.addStretch(1)
        hdr.addWidget(self.btn_add)
        lay.addLayout(hdr)

        self.list_widget = QListWidget()
        self.list_widget.setIconSize(QSize(156, 88))
        self.list_widget.setSpacing(6)
        self.list_widget.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.list_widget.currentRowChanged.connect(self._on_row_changed)
        self.list_widget.customContextMenuRequested.connect(self._on_context_menu)
        lay.addWidget(self.list_widget, 1)
        self._syncing = False

    def apply_theme(self, theme_id: str) -> None:
        self.theme_id = theme_id
        t = get_theme_tokens(theme_id)
        self.list_widget.setStyleSheet(
            f"QListWidget {{ background: {t['sorter_bg']}; border: none; outline: none; }}"
            f"QListWidget::item {{ background: {t['sorter_item_bg']}; color: {t['pane_fg']}; "
            f"border: 1px solid {t['pane_border']}; border-radius: 6px; padding: 4px; }}"
            f"QListWidget::item:selected {{ border: 2px solid {t['sorter_sel_border']}; background: {t['accent_soft']}; }}"
        )

    def refresh(self) -> None:
        self._syncing = True
        self.list_widget.clear()
        ratio = self.deck.slide_h / max(1.0, self.deck.slide_w)
        tw = 152
        th = max(64, int(round(tw * ratio)))
        self.list_widget.setIconSize(QSize(tw, th))

        for i, s in enumerate(self.deck.slides):
            pm = render_slide_pixmap(self.deck, i, width=tw * 2, height=th * 2)
            mark = " [Hidden]" if s.hidden else ""
            sec = f"[{s.section_name}] " if getattr(s, "section_name", "") else ""
            tr_tag = f" • {s.transition}" if s.transition != "none" else ""
            title = s.title[:22] + ("..." if len(s.title) > 22 else "")
            item = QListWidgetItem(QIcon(pm), f"{i + 1}. {sec}{title}{mark}{tr_tag}")
            item.setSizeHint(QSize(tw + 20, th + 28))
            self.list_widget.addItem(item)

        if 0 <= self.deck.active_slide_idx < self.list_widget.count():
            self.list_widget.setCurrentRow(self.deck.active_slide_idx)
        self.lbl_hdr.setText(f"Slides ({len(self.deck.slides)})")
        self._syncing = False

    def _on_row_changed(self, row: int) -> None:
        if not self._syncing and row >= 0:
            self.slideSelected.emit(row)

    def _on_context_menu(self, pos) -> None:
        row = self.list_widget.currentRow()
        if row < 0:
            row = self.deck.active_slide_idx
        menu = QMenu(self)
        a_new = menu.addAction("New Slide")
        a_dup = menu.addAction("Duplicate Slide")
        a_up = menu.addAction("Move Up")
        a_dn = menu.addAction("Move Down")
        a_hide = menu.addAction("Toggle Hide Slide")
        menu.addSeparator()
        a_del = menu.addAction("Delete Slide")
        chosen = menu.exec(self.list_widget.mapToGlobal(pos))
        if chosen == a_new:
            self.slideActionRequested.emit("new", row)
        elif chosen == a_dup:
            self.slideActionRequested.emit("duplicate", row)
        elif chosen == a_up:
            self.slideActionRequested.emit("move_up", row)
        elif chosen == a_dn:
            self.slideActionRequested.emit("move_down", row)
        elif chosen == a_hide:
            self.slideActionRequested.emit("toggle_hide", row)
        elif chosen == a_del:
            self.slideActionRequested.emit("delete", row)


class SlideGridSorterView(QWidget):
    """Full-area multi-column Slide Sorter View (View -> Slide Sorter)."""

    slideSelected = Signal(int)
    slideActivated = Signal(int)
    slideActionRequested = Signal(str, int)

    def __init__(self, deck: DeckModel, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.deck = deck
        self.theme_id = "obsidian_pro"
        lay = QVBoxLayout(self)
        lay.setContentsMargins(14, 12, 14, 12)
        lay.setSpacing(8)

        bar = QHBoxLayout()
        self.lbl_title = QLabel("Slide Sorter Overview — Double-click any slide to edit in Normal View")
        self.lbl_title.setStyleSheet("font-weight:700; font-size:9.5pt;")
        self.lbl_title.setWordWrap(True)
        self.btn_back_normal = QPushButton("Back to Normal View")
        self.btn_back_normal.setObjectName("slidePrimary")
        self.btn_back_normal.clicked.connect(lambda: self.slideActivated.emit(self.deck.active_slide_idx))
        bar.addWidget(self.lbl_title, 1)
        bar.addWidget(self.btn_back_normal)
        lay.addLayout(bar)

        self.grid = QListWidget()
        self.grid.setViewMode(QListView.ViewMode.IconMode)
        self.grid.setResizeMode(QListView.ResizeMode.Adjust)
        self.grid.setMovement(QListView.Movement.Static)
        self.grid.setSpacing(14)
        self.grid.setIconSize(QSize(240, 135))
        self.grid.itemDoubleClicked.connect(self._on_dbl)
        self.grid.currentRowChanged.connect(self._on_sel)
        lay.addWidget(self.grid, 1)
        self._syncing = False

    def apply_theme(self, theme_id: str) -> None:
        self.theme_id = theme_id
        t = get_theme_tokens(theme_id)
        self.setStyleSheet(f"background:{t['stage_bg']}; color:{t['win_fg']};")
        self.grid.setStyleSheet(
            f"QListWidget {{ background:{t['stage_bg']}; border:none; }}"
            f"QListWidget::item {{ background:{t['pane_bg']}; color:{t['pane_fg']}; border:1px solid {t['pane_border']}; border-radius:8px; padding:8px; }}"
            f"QListWidget::item:selected {{ border:2px solid {t['accent']}; background:{t['accent_soft']}; }}"
        )

    def refresh(self) -> None:
        self._syncing = True
        self.grid.clear()
        ratio = self.deck.slide_h / max(1.0, self.deck.slide_w)
        tw = 240
        th = max(96, min(260, int(round(tw * ratio))))
        self.grid.setIconSize(QSize(tw, th))
        for i, s in enumerate(self.deck.slides):
            pm = render_slide_pixmap(self.deck, i, width=tw * 2, height=th * 2)
            mark = " [Hidden]" if s.hidden else ""
            it = QListWidgetItem(QIcon(pm), f"{i + 1}. {s.title}{mark}")
            it.setSizeHint(QSize(tw + 22, th + 42))
            self.grid.addItem(it)
        if 0 <= self.deck.active_slide_idx < self.grid.count():
            self.grid.setCurrentRow(self.deck.active_slide_idx)
        self._syncing = False

    def _on_sel(self, row: int) -> None:
        if not self._syncing and row >= 0:
            self.deck.active_slide_idx = row
            self.slideSelected.emit(row)

    def _on_dbl(self, item: QListWidgetItem) -> None:
        row = self.grid.row(item)
        if row >= 0:
            self.slideActivated.emit(row)


class NotesPageViewWidget(QWidget):
    """PowerPoint Notes Page View: large slide preview paired with full-height speaker notes editor."""

    backToNormal = Signal()
    notesEdited = Signal(str)

    def __init__(self, deck: DeckModel, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.deck = deck
        self.theme_id = "obsidian_pro"
        self._syncing = False

        lay = QVBoxLayout(self)
        lay.setContentsMargins(16, 12, 16, 12)
        lay.setSpacing(10)

        top = QHBoxLayout()
        self.lbl_hdr = QLabel("Notes Page View")
        self.lbl_hdr.setStyleSheet("font-weight:700; font-size:10pt;")
        b_back = QPushButton("Back to Normal View")
        b_back.setObjectName("slidePrimary")
        b_back.clicked.connect(self.backToNormal.emit)
        top.addWidget(self.lbl_hdr)
        top.addStretch(1)
        top.addWidget(b_back)
        lay.addLayout(top)

        self.lbl_preview = QLabel()
        self.lbl_preview.setAlignment(Qt.AlignmentFlag.AlignCenter)
        lay.addWidget(self.lbl_preview)

        self.ed_notes = QPlainTextEdit()
        self.ed_notes.setPlaceholderText("Write detailed speaker notes, cues, and talking points...")
        self.ed_notes.setStyleSheet("font-size:10.5pt; padding:8px;")
        self.ed_notes.textChanged.connect(self._on_changed)
        lay.addWidget(self.ed_notes, 1)

    def apply_theme(self, theme_id: str) -> None:
        self.theme_id = theme_id
        t = get_theme_tokens(theme_id)
        self.setStyleSheet(f"background:{t['stage_bg']}; color:{t['win_fg']};")

    def refresh(self) -> None:
        s = self.deck.active_slide
        if s is None:
            return
        self._syncing = True
        self.lbl_hdr.setText(f"Notes Page — Slide {self.deck.active_slide_idx + 1}: {s.title}")
        ratio = self.deck.slide_h / max(1.0, self.deck.slide_w)
        pw = 480
        ph = max(180, min(380, int(round(pw * ratio))))
        self.lbl_preview.setPixmap(render_slide_pixmap(self.deck, self.deck.active_slide_idx, width=pw, height=ph))
        self.ed_notes.setPlainText(s.notes or "")
        self._syncing = False

    def _on_changed(self) -> None:
        if not self._syncing:
            self.notesEdited.emit(self.ed_notes.toPlainText())


class ReadingViewWidget(QWidget):
    """In-window distraction-free Reading View (Next / Prev / Slide counter)."""

    backToNormal = Signal()

    def __init__(self, deck: DeckModel, parent=None):
        super().__init__(parent)
        self.deck = deck
        self.theme_id = "obsidian_pro"
        self.current_idx = 0

        lay = QVBoxLayout(self)
        lay.setContentsMargins(16, 12, 16, 12)
        lay.setSpacing(10)

        top = QHBoxLayout()
        self.lbl_title = QLabel("Reading View")
        self.lbl_title.setStyleSheet("font-weight:700; font-size:13px;")
        self.lbl_pos = QLabel("Slide 1 / 1")
        self.btn_prev = QPushButton("◀ Previous")
        self.btn_next = QPushButton("Next ▶")
        btn_back = QPushButton("Back to Normal View")
        btn_back.setProperty("accent", "true")
        self.btn_prev.clicked.connect(lambda: self._step(-1))
        self.btn_next.clicked.connect(lambda: self._step(1))
        btn_back.clicked.connect(self.backToNormal.emit)
        top.addWidget(self.lbl_title)
        top.addStretch()
        top.addWidget(self.lbl_pos)
        top.addWidget(self.btn_prev)
        top.addWidget(self.btn_next)
        top.addWidget(btn_back)
        lay.addLayout(top)

        self.lbl_slide = QLabel()
        self.lbl_slide.setAlignment(Qt.AlignmentFlag.AlignCenter)
        lay.addWidget(self.lbl_slide, 1)

        self.lbl_notes = QLabel("")
        self.lbl_notes.setWordWrap(True)
        self.lbl_notes.setStyleSheet("font-size:11px; padding:4px 8px;")
        lay.addWidget(self.lbl_notes)

    def apply_theme(self, theme_id: str) -> None:
        self.theme_id = theme_id
        t = get_theme_tokens(theme_id)
        self.setStyleSheet(f"background:{t['stage_bg']}; color:{t['win_fg']};")

    def refresh(self) -> None:
        if not self.deck.slides:
            return
        self.current_idx = max(0, min(self.deck.active_slide_idx, len(self.deck.slides) - 1))
        self._render_current()

    def _step(self, delta: int) -> None:
        if not self.deck.slides:
            return
        self.current_idx = max(0, min(len(self.deck.slides) - 1, self.current_idx + delta))
        self.deck.active_slide_idx = self.current_idx
        self._render_current()

    def _render_current(self) -> None:
        s = self.deck.slides[self.current_idx]
        self.lbl_title.setText(f"Reading View — {s.title}")
        self.lbl_pos.setText(f"Slide {self.current_idx + 1} / {len(self.deck.slides)}")
        ratio = self.deck.slide_w / max(1.0, self.deck.slide_h)
        max_w, max_h = 820, 480
        if max_w / max(1.0, max_h) > ratio:
            rh = max_h
            rw = max(240, int(round(rh * ratio)))
        else:
            rw = max_w
            rh = max(180, int(round(rw / ratio)))
        pm = render_slide_pixmap(self.deck, self.current_idx, width=rw, height=rh)
        self.lbl_slide.setPixmap(pm)
        self.lbl_notes.setText(f"Notes: {s.notes}" if s.notes else "")
