"""
AutoXword Modular Tool & Word 2024 Studio Dialogs:
File Backstage, Table Insert, Page Setup, Watermark, Header & Footer, Hyperlink,
Equation & Symbols, Ink Signature Sketch Canvas, Mail Merge Studio, Comments & Tracking,
Readability Audit, Document Compare, Find & Replace, Word Count, Outline Generator,
Automation Recipes, MCP Hub, AI Provider Config, Options, Shortcuts, About.
All dialogs fit comfortably within 1024x680 windowed bounds.
"""

from __future__ import annotations
import base64
import html
import json
import os
from typing import Any, Dict, List, Optional

from PySide6.QtCore import QBuffer, QIODevice, QPoint, Qt, Signal
from PySide6.QtGui import QColor, QPainter, QPen, QPixmap
from PySide6.QtWidgets import (
    QCheckBox, QComboBox, QDialog, QDoubleSpinBox, QFileDialog, QFormLayout, QGridLayout,
    QHBoxLayout, QLabel, QLineEdit, QListWidget, QMessageBox,
    QPlainTextEdit, QPushButton, QSpinBox, QTableWidget, QTableWidgetItem,
    QTextBrowser, QVBoxLayout, QWidget,
)

from engine.ai_assistant import PROVIDER_INFO, list_ollama_models
from engine.doc_audit import (
    audit_academic_readiness, audit_accessibility, audit_document, auto_fix_academic_style,
    auto_fix_document_issues, check_spelling_and_grammar, compute_readability_score, lookup_synonyms,
)
from engine.doc_model import (
    PAGE_SIZES_MM, DocComment, WordDocumentModel, extract_body_inner_html,
    format_citation_entry, parse_bibtex_entries,
)
from engine.docx_io import (
    export_document_pdf, export_html5_document, export_markdown,
    export_plain_text, export_rtf, open_any_document_file,
)
from engine.i18n import SUPPORTED_LANGUAGES
from engine.mail_merge import extract_merge_fields, load_recipients_csv, render_merged_html, run_mail_merge_batch
from engine.mcp_client import McpServerEntry, test_mcp_server
from engine.mcp_server import dispatch_tool
from engine.recipe_engine import (
    DocRecipe, compare_documents_diff, delete_user_recipe, find_replace_in_document,
    load_all_recipes, run_recipe, save_user_recipe,
)
from .word_icons import ICON_THEME_ORDER, ICON_THEMES, make_app_window_icon
from .word_styles import THEMES, THEME_ORDER, apply_combo_theme


class FileBackstageDialog(QDialog):
    """Word Backstage Menu: New Templates, Open, Save, Export PDF/HTML/MD/RTF/TXT, Metadata, Recent."""

    actionChosen = Signal(str, dict)

    def __init__(self, recent_files: List[str], doc: WordDocumentModel, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.doc = doc
        self.setWindowTitle("File — AutoXword Document Studio")
        self.resize(740, 480)
        lay = QHBoxLayout(self)

        nav = QVBoxLayout()
        for txt, cmd in (
            ("New Blank Document", "new_blank"),
            ("New: Skripsi / Tugas Akhir (BAB I–V)", "new_skripsi"),
            ("New: Thesis Chapters 1–5 (EN)", "new_thesis_en"),
            ("New: Laporan Magang / KP / KKN", "new_internship"),
            ("New: Academic Paper (APA)", "new_academic"),
            ("New: IEEE 2-Column Paper", "new_ieee"),
            ("New: Executive Business Report", "new_report"),
            ("New: Formal Business Letter", "new_letter"),
            ("New: Executive Resume / CV", "new_resume"),
            ("Open File (.docx / .md / .txt)...", "open_file"),
            ("Save Word (.docx)", "save_docx"),
            ("Save As (.docx)...", "save_docx_as"),
            ("Save AutoXword (.axword)...", "save_axword"),
            ("Export Vector PDF (.pdf)...", "export_pdf"),
            ("Export HTML5 (.html)...", "export_html"),
            ("Export Markdown (.md)...", "export_md"),
            ("Export Rich Text (.rtf)...", "export_rtf"),
            ("Export Plain Text (.txt)...", "export_txt"),
        ):
            b = QPushButton(txt)
            if txt.startswith("Save Word"):
                b.setObjectName("wordPrimary")
            b.clicked.connect(lambda _=False, c=cmd: self._emit(c))
            nav.addWidget(b)
        nav.addStretch(1)
        lay.addLayout(nav, 1)

        right = QVBoxLayout()
        right.addWidget(QLabel("<b>Document Properties</b>"))
        form = QFormLayout()
        self.ed_title = QLineEdit(doc.title)
        self.ed_author = QLineEdit(doc.author)
        b_meta = QPushButton("Update Document Metadata")
        b_meta.clicked.connect(lambda: self._emit("update_metadata", {
            "title": self.ed_title.text().strip(), "author": self.ed_author.text().strip(),
        }))
        form.addRow("Title:", self.ed_title)
        form.addRow("Author:", self.ed_author)
        right.addLayout(form)
        right.addWidget(b_meta)

        right.addWidget(QLabel("<b>Recent Documents</b>"))
        self.lst_recent = QListWidget()
        for fp in recent_files:
            self.lst_recent.addItem(fp)
        self.lst_recent.itemDoubleClicked.connect(
            lambda it: self._emit("open_recent", {"path": it.text()})
        )
        right.addWidget(self.lst_recent, 1)

        b_close = QPushButton("Close")
        b_close.clicked.connect(self.reject)
        right.addWidget(b_close, alignment=Qt.AlignmentFlag.AlignRight)
        lay.addLayout(right, 1)

    def _emit(self, cmd: str, params: Optional[Dict[str, Any]] = None) -> None:
        self.actionChosen.emit(cmd, dict(params or {}))
        self.accept()


class TableInsertDialog(QDialog):
    def __init__(self, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setWindowTitle("Insert Table")
        self.resize(300, 150)
        lay = QFormLayout(self)
        self.spn_rows = QSpinBox()
        self.spn_rows.setRange(1, 30)
        self.spn_rows.setValue(3)
        self.spn_cols = QSpinBox()
        self.spn_cols.setRange(1, 12)
        self.spn_cols.setValue(4)
        lay.addRow("Rows:", self.spn_rows)
        lay.addRow("Columns:", self.spn_cols)
        btns = QHBoxLayout()
        ok = QPushButton("Insert")
        ok.setObjectName("wordPrimary")
        ok.clicked.connect(self.accept)
        can = QPushButton("Cancel")
        can.clicked.connect(self.reject)
        btns.addWidget(can)
        btns.addWidget(ok)
        lay.addRow(btns)


class PageSetupDialog(QDialog):
    def __init__(self, doc: WordDocumentModel, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.doc = doc
        self.applied = False
        self.setWindowTitle("Page Setup — Size, Margins, Orientation & Columns")
        self.resize(430, 320)
        sec = doc.section
        lay = QVBoxLayout(self)
        form = QFormLayout()

        self.cmb_size = QComboBox()
        for sz in PAGE_SIZES_MM:
            self.cmb_size.addItem(sz, sz)
        self.cmb_size.setCurrentText(sec.page_size)

        self.cmb_orient = QComboBox()
        self.cmb_orient.addItem("Portrait", "portrait")
        self.cmb_orient.addItem("Landscape", "landscape")
        self.cmb_orient.setCurrentIndex(1 if sec.orientation == "landscape" else 0)

        self.spn_cols = QSpinBox()
        self.spn_cols.setRange(1, 3)
        self.spn_cols.setValue(sec.columns)

        self.spn_top = QDoubleSpinBox()
        self.spn_bot = QDoubleSpinBox()
        self.spn_left = QDoubleSpinBox()
        self.spn_right = QDoubleSpinBox()
        for sp, val in ((self.spn_top, sec.margin_top_mm), (self.spn_bot, sec.margin_bottom_mm),
                        (self.spn_left, sec.margin_left_mm), (self.spn_right, sec.margin_right_mm)):
            sp.setRange(5.0, 60.0)
            sp.setValue(val)

        form.addRow("Page Size:", self.cmb_size)
        form.addRow("Orientation:", self.cmb_orient)
        form.addRow("Columns:", self.spn_cols)
        form.addRow("Top Margin (mm):", self.spn_top)
        form.addRow("Bottom Margin (mm):", self.spn_bot)
        form.addRow("Left Margin (mm):", self.spn_left)
        form.addRow("Right Margin (mm):", self.spn_right)
        lay.addLayout(form)

        presets = QHBoxLayout()
        b_4433 = QPushButton("Skripsi 4-4-3-3 cm (A4)")
        b_4433.clicked.connect(self._preset_4433)
        b_norm = QPushButton("Standard 25.4 mm")
        b_norm.clicked.connect(self._preset_normal)
        presets.addWidget(b_4433)
        presets.addWidget(b_norm)
        lay.addLayout(presets)

        btns = QHBoxLayout()
        ok = QPushButton("Apply Page Setup")
        ok.setObjectName("wordPrimary")
        ok.clicked.connect(self._apply)
        can = QPushButton("Cancel")
        can.clicked.connect(self.reject)
        btns.addStretch(1)
        btns.addWidget(can)
        btns.addWidget(ok)
        lay.addLayout(btns)

    def _preset_4433(self) -> None:
        self.cmb_size.setCurrentText("A4")
        self.cmb_orient.setCurrentIndex(0)
        self.spn_cols.setValue(1)
        self.spn_top.setValue(40.0)
        self.spn_left.setValue(40.0)
        self.spn_bot.setValue(30.0)
        self.spn_right.setValue(30.0)

    def _preset_normal(self) -> None:
        for sp in (self.spn_top, self.spn_left, self.spn_bot, self.spn_right):
            sp.setValue(25.4)

    def _apply(self) -> None:
        self.doc.push_undo()
        sec = self.doc.section
        sec.page_size = str(self.cmb_size.currentData() or "A4")
        sec.orientation = str(self.cmb_orient.currentData() or "portrait")
        sec.columns = self.spn_cols.value()
        sec.margin_top_mm = self.spn_top.value()
        sec.margin_bottom_mm = self.spn_bot.value()
        sec.margin_left_mm = self.spn_left.value()
        sec.margin_right_mm = self.spn_right.value()
        self.doc.is_dirty = True
        self.applied = True
        self.accept()


class WatermarkDialog(QDialog):
    def __init__(self, doc: WordDocumentModel, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.doc = doc
        self.applied = False
        self.setWindowTitle("Document Watermark")
        self.resize(360, 170)
        lay = QVBoxLayout(self)
        self.ed_wm = QLineEdit(doc.section.watermark)
        self.ed_wm.setPlaceholderText("e.g. CONFIDENTIAL, DRAFT, DO NOT COPY")
        lay.addWidget(QLabel("Watermark Text (blank to clear):"))
        lay.addWidget(self.ed_wm)

        presets = QHBoxLayout()
        for w in ("CONFIDENTIAL", "DRAFT", "SAMPLE"):
            b = QPushButton(w)
            b.clicked.connect(lambda _=False, txt=w: self.ed_wm.setText(txt))
            presets.addWidget(b)
        lay.addLayout(presets)

        btns = QHBoxLayout()
        b_clr = QPushButton("Clear")
        b_clr.clicked.connect(lambda: (self.ed_wm.clear(), self._apply()))
        b_ok = QPushButton("Apply")
        b_ok.setObjectName("wordPrimary")
        b_ok.clicked.connect(self._apply)
        btns.addWidget(b_clr)
        btns.addStretch(1)
        btns.addWidget(b_ok)
        lay.addLayout(btns)

    def _preset_4433(self) -> None:
        self.cmb_size.setCurrentText("A4")
        self.cmb_orient.setCurrentIndex(0)
        self.spn_cols.setValue(1)
        self.spn_top.setValue(40.0)
        self.spn_left.setValue(40.0)
        self.spn_bot.setValue(30.0)
        self.spn_right.setValue(30.0)

    def _preset_normal(self) -> None:
        for sp in (self.spn_top, self.spn_left, self.spn_bot, self.spn_right):
            sp.setValue(25.4)

    def _apply(self) -> None:
        self.doc.push_undo()
        self.doc.section.watermark = self.ed_wm.text().strip()
        self.doc.is_dirty = True
        self.applied = True
        self.accept()


class HeaderFooterDialog(QDialog):
    def __init__(self, doc: WordDocumentModel, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.doc = doc
        self.applied = False
        self.setWindowTitle("Header, Footer & Page Numbers")
        self.resize(440, 230)
        lay = QVBoxLayout(self)
        form = QFormLayout()
        self.ed_hdr = QLineEdit(doc.section.header_text)
        self.ed_ftr = QLineEdit(doc.section.footer_text)
        self.chk_num = QCheckBox("Show Page Numbers (Page X of Y)")
        self.chk_num.setChecked(doc.section.show_page_numbers)
        self.chk_first = QCheckBox("Different First Page (Suppress Header on Page 1)")
        self.chk_first.setChecked(doc.section.different_first_page)
        form.addRow("Header Text:", self.ed_hdr)
        form.addRow("Footer Text:", self.ed_ftr)
        lay.addLayout(form)
        lay.addWidget(self.chk_num)
        lay.addWidget(self.chk_first)

        btns = QHBoxLayout()
        b_ok = QPushButton("Apply")
        b_ok.setObjectName("wordPrimary")
        b_ok.clicked.connect(self._apply)
        b_can = QPushButton("Cancel")
        b_can.clicked.connect(self.reject)
        btns.addStretch(1)
        btns.addWidget(b_can)
        btns.addWidget(b_ok)
        lay.addLayout(btns)

    def _preset_4433(self) -> None:
        self.cmb_size.setCurrentText("A4")
        self.cmb_orient.setCurrentIndex(0)
        self.spn_cols.setValue(1)
        self.spn_top.setValue(40.0)
        self.spn_left.setValue(40.0)
        self.spn_bot.setValue(30.0)
        self.spn_right.setValue(30.0)

    def _preset_normal(self) -> None:
        for sp in (self.spn_top, self.spn_left, self.spn_bot, self.spn_right):
            sp.setValue(25.4)

    def _apply(self) -> None:
        self.doc.push_undo()
        self.doc.section.header_text = self.ed_hdr.text().strip()
        self.doc.section.footer_text = self.ed_ftr.text().strip()
        self.doc.section.show_page_numbers = self.chk_num.isChecked()
        self.doc.section.different_first_page = self.chk_first.isChecked()
        self.doc.is_dirty = True
        self.applied = True
        self.accept()


class HyperlinkDialog(QDialog):
    def __init__(self, default_text: str = "", parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setWindowTitle("Insert Hyperlink")
        self.resize(400, 160)
        lay = QFormLayout(self)
        self.ed_text = QLineEdit(default_text or "Reference Link")
        self.ed_url = QLineEdit("https://")
        lay.addRow("Display Text:", self.ed_text)
        lay.addRow("Target URL:", self.ed_url)
        btns = QHBoxLayout()
        ok = QPushButton("Insert Link")
        ok.setObjectName("wordPrimary")
        ok.clicked.connect(self.accept)
        can = QPushButton("Cancel")
        can.clicked.connect(self.reject)
        btns.addWidget(can)
        btns.addWidget(ok)
        lay.addRow(btns)


class EquationSymbolDialog(QDialog):
    TEMPLATES = [
        ("Quadratic Formula", "x = (-b ± √(b² - 4ac)) / 2a"),
        ("Pythagorean Theorem", "a² + b² = c²"),
        ("Net Present Value", "NPV = Σ [ CFₜ / (1 + r)ᵗ ] - C₀"),
        ("Standard Deviation", "σ = √[ Σ(xᵢ - μ)² / N ]"),
        ("Euler Identity", "e^(iπ) + 1 = 0"),
        ("Math & Greek Symbols", "α β γ Δ θ λ μ π σ Σ Ω ∞ ≈ ≠ ≤ ≥ ± × ÷ → © ® ™"),
    ]

    def __init__(self, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.chosen_text = ""
        self.setWindowTitle("Insert Equation / Symbol")
        self.resize(460, 280)
        lay = QVBoxLayout(self)
        for lbl, expr in self.TEMPLATES:
            b = QPushButton(f"{lbl}:  {expr}")
            b.clicked.connect(lambda _=False, t=expr: self._pick(t))
            lay.addWidget(b)
        b_c = QPushButton("Cancel")
        b_c.clicked.connect(self.reject)
        lay.addWidget(b_c, alignment=Qt.AlignmentFlag.AlignRight)

    def _pick(self, txt: str) -> None:
        self.chosen_text = txt
        self.accept()


class _InkPad(QWidget):
    def __init__(self, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setFixedSize(440, 160)
        self.pen_color = "#0F172A"
        self.pen_width = 2.4
        self.strokes: List[tuple[str, float, List[QPoint]]] = []
        self._cur: List[QPoint] = []

    def mousePressEvent(self, ev) -> None:
        self._cur = [ev.position().toPoint()]
        self.strokes.append((self.pen_color, self.pen_width, self._cur))
        self.update()

    def mouseMoveEvent(self, ev) -> None:
        if ev.buttons() & Qt.MouseButton.LeftButton:
            self._cur.append(ev.position().toPoint())
            self.update()

    def paintEvent(self, _ev) -> None:
        p = QPainter(self)
        p.fillRect(self.rect(), QColor("#FFFFFF"))
        p.setPen(QPen(QColor("#CBD5E1"), 1))
        p.drawRect(0, 0, self.width() - 1, self.height() - 1)
        for col, wid, st in self.strokes:
            p.setPen(QPen(QColor(col), wid, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap))
            for i in range(1, len(st)):
                p.drawLine(st[i - 1], st[i])
        p.end()

    def to_png_b64(self) -> str:
        pm = QPixmap(self.size())
        pm.fill(Qt.GlobalColor.transparent)
        p = QPainter(pm)
        p.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        for col, wid, st in self.strokes:
            p.setPen(QPen(QColor(col), wid, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap))
            for i in range(1, len(st)):
                p.drawLine(st[i - 1], st[i])
        p.end()
        buf = QBuffer()
        buf.open(QIODevice.OpenModeFlag.WriteOnly)
        pm.save(buf, "PNG")
        return base64.b64encode(bytes(buf.data())).decode("ascii")


class SignatureSketchDialog(QDialog):
    def __init__(self, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.png_b64 = ""
        self.setWindowTitle("Draw Ink Signature / Sketch")
        self.resize(480, 290)
        lay = QVBoxLayout(self)

        row_pen = QHBoxLayout()
        row_pen.addWidget(QLabel("Ink Color:"))
        self.cmb_col = QComboBox()
        for nm, hx in (("Ink Black", "#0F172A"), ("Royal Blue", "#185ABD"), ("Crimson", "#DC2626"), ("Emerald", "#059669")):
            self.cmb_col.addItem(nm, hx)
        self.cmb_col.currentIndexChanged.connect(lambda: setattr(self.pad, "pen_color", str(self.cmb_col.currentData())))
        row_pen.addWidget(self.cmb_col)
        row_pen.addWidget(QLabel("Width:"))
        self.cmb_w = QComboBox()
        for nm, wv in (("Fine (1.5px)", 1.5), ("Medium (2.5px)", 2.5), ("Marker (5px)", 5.0)):
            self.cmb_w.addItem(nm, wv)
        self.cmb_w.setCurrentIndex(1)
        self.cmb_w.currentIndexChanged.connect(lambda: setattr(self.pad, "pen_width", float(self.cmb_w.currentData())))
        row_pen.addWidget(self.cmb_w)
        lay.addLayout(row_pen)

        self.pad = _InkPad()
        lay.addWidget(self.pad)
        btns = QHBoxLayout()
        b_undo = QPushButton("Undo Stroke")
        b_undo.clicked.connect(lambda: (self.pad.strokes.pop() if self.pad.strokes else None, self.pad.update()))
        b_clr = QPushButton("Clear")
        b_clr.clicked.connect(lambda: (self.pad.strokes.clear(), self.pad.update()))
        b_ok = QPushButton("Insert into Document")
        b_ok.setObjectName("wordPrimary")
        b_ok.clicked.connect(self._ok)
        btns.addWidget(b_undo)
        btns.addWidget(b_clr)
        btns.addStretch(1)
        btns.addWidget(b_ok)
        lay.addLayout(btns)

    def _ok(self) -> None:
        if self.pad.strokes:
            self.png_b64 = self.pad.to_png_b64()
        self.accept()


class MailMergeDialog(QDialog):
    def __init__(self, doc: WordDocumentModel, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.doc = doc
        self.setWindowTitle("Mail Merge Studio — CSV Recipients & Batch Export")
        self.resize(680, 460)
        lay = QVBoxLayout(self)

        top = QHBoxLayout()
        b_csv = QPushButton("Load CSV Recipients...")
        b_csv.setObjectName("wordPrimary")
        b_csv.clicked.connect(self._load_csv)
        self.cmb_rec = QComboBox()
        self.cmb_rec.currentIndexChanged.connect(self._update_preview)
        top.addWidget(b_csv)
        top.addWidget(QLabel("Preview Recipient:"))
        top.addWidget(self.cmb_rec, 1)
        lay.addLayout(top)

        fields = extract_merge_fields(doc.body_html)
        self.lbl_fields = QLabel(
            f"Merge fields in document: {', '.join(fields) if fields else 'None yet — use {{FirstName}}, {{Company}} inside doc.'}"
        )
        self.lbl_fields.setWordWrap(True)
        lay.addWidget(self.lbl_fields)

        self.preview = QTextBrowser()
        lay.addWidget(self.preview, 1)

        bot = QGridLayout()
        for idx, (lbl, fmt) in enumerate((
            ("Export Merged DOCX Files...", "docx"),
            ("Export Single Combined PDF...", "combined_pdf"),
            ("Export Individual PDFs...", "pdf"),
        )):
            b = QPushButton(lbl)
            b.clicked.connect(lambda _=False, fm=fmt: self._run_export(fm))
            bot.addWidget(b, idx // 2, idx % 2)
        b_close = QPushButton("Close")
        b_close.clicked.connect(self.accept)
        bot.addWidget(b_close, 1, 1)
        lay.addLayout(bot)
        self._sync_combo()

    def _load_csv(self) -> None:
        fp, _ = QFileDialog.getOpenFileName(self, "Open Recipients CSV", "", "CSV Files (*.csv)")
        if not fp:
            return
        try:
            hdrs, rows = load_recipients_csv(fp)
            self.doc.mail_merge_headers = hdrs
            self.doc.mail_merge_rows = rows
            self._sync_combo()
        except Exception as ex:
            QMessageBox.warning(self, "CSV Error", str(ex))

    def _sync_combo(self) -> None:
        self.cmb_rec.clear()
        for i, r in enumerate(self.doc.mail_merge_rows):
            summary = " | ".join(f"{k}={v}" for k, v in list(r.items())[:3])
            self.cmb_rec.addItem(f"#{i + 1}: {summary}", i)
        self._update_preview()

    def _update_preview(self) -> None:
        idx = self.cmb_rec.currentIndex()
        if 0 <= idx < len(self.doc.mail_merge_rows):
            self.preview.setHtml(render_merged_html(self.doc.body_html, self.doc.mail_merge_rows[idx]))
        else:
            self.preview.setHtml(self.doc.body_html)

    def _run_export(self, fmt: str) -> None:
        if not self.doc.mail_merge_rows:
            QMessageBox.information(self, "Mail Merge", "Load a CSV recipient list first.")
            return
        folder = QFileDialog.getExistingDirectory(self, "Select Output Folder")
        if not folder:
            return
        try:
            files = run_mail_merge_batch(self.doc, folder, fmt=fmt)
            QMessageBox.information(self, "Mail Merge Complete", f"Generated {len(files)} file(s) in:\n{folder}")
        except Exception as ex:
            QMessageBox.warning(self, "Mail Merge Error", str(ex))


class CommentsTrackDialog(QDialog):
    def __init__(self, doc: WordDocumentModel, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.doc = doc
        self.mutated = False
        self.setWindowTitle("Review Comments & Tracked Changes")
        self.resize(620, 440)
        lay = QVBoxLayout(self)

        lay.addWidget(QLabel("<b>Comments</b>"))
        self.lst_cmt = QListWidget()
        lay.addWidget(self.lst_cmt, 1)

        row_add = QHBoxLayout()
        self.ed_author = QLineEdit(doc.author or "Reviewer")
        self.ed_author.setMaximumWidth(120)
        self.ed_cmt = QLineEdit()
        self.ed_cmt.setPlaceholderText("Add new review comment...")
        b_add = QPushButton("Add Comment")
        b_add.setObjectName("wordPrimary")
        b_add.clicked.connect(self._add_cmt)
        b_res = QPushButton("Resolve / Reopen")
        b_res.clicked.connect(self._toggle_res)
        row_add.addWidget(self.ed_author)
        row_add.addWidget(self.ed_cmt, 1)
        row_add.addWidget(b_add)
        row_add.addWidget(b_res)
        lay.addLayout(row_add)

        lay.addWidget(QLabel("<b>Tracked Changes Log</b>"))
        self.lst_trk = QListWidget()
        lay.addWidget(self.lst_trk, 1)

        bot = QHBoxLayout()
        b_acc = QPushButton("Accept All Changes")
        b_acc.clicked.connect(lambda: self._mark_changes(True))
        b_rej = QPushButton("Reject / Clear Log")
        b_rej.clicked.connect(lambda: self._mark_changes(False))
        b_cls = QPushButton("Close")
        b_cls.clicked.connect(self.accept)
        bot.addWidget(b_acc)
        bot.addWidget(b_rej)
        bot.addStretch(1)
        bot.addWidget(b_cls)
        lay.addLayout(bot)
        self._refresh()

    def _refresh(self) -> None:
        self.lst_cmt.clear()
        for c in self.doc.comments:
            st = "[Resolved] " if c.resolved else "[Open] "
            self.lst_cmt.addItem(f"{st}{c.author} ({c.created_at}): {c.text}")
        self.lst_trk.clear()
        for t in self.doc.track_changes:
            tag = "Accepted" if t.accepted is True else ("Rejected" if t.accepted is False else "Pending")
            self.lst_trk.addItem(f"[{tag}] {t.timestamp} {t.author}: {t.summary}")

    def _add_cmt(self) -> None:
        txt = self.ed_cmt.text().strip()
        if not txt:
            return
        self.doc.push_undo()
        self.doc.comments.append(DocComment(author=self.ed_author.text().strip() or "Reviewer", text=txt))
        self.ed_cmt.clear()
        self.doc.is_dirty = True
        self.mutated = True
        self._refresh()

    def _toggle_res(self) -> None:
        r = self.lst_cmt.currentRow()
        if 0 <= r < len(self.doc.comments):
            self.doc.comments[r].resolved = not self.doc.comments[r].resolved
            self.doc.is_dirty = True
            self.mutated = True
            self._refresh()

    def _mark_changes(self, accept: bool) -> None:
        self.doc.push_undo()
        if accept:
            for t in self.doc.track_changes:
                t.accepted = True
        else:
            self.doc.track_changes.clear()
        self.doc.is_dirty = True
        self.mutated = True
        self._refresh()


class AuditDialog(QDialog):
    def __init__(self, doc: WordDocumentModel, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.doc = doc
        self.fixed_any = False
        self.setWindowTitle("Document Readability & Structure Audit")
        self.resize(620, 420)
        lay = QVBoxLayout(self)

        score = compute_readability_score(doc.plain_text())
        self.lbl_score = QLabel(f"<b>Flesch Reading Ease:</b> {score} / 100")
        lay.addWidget(self.lbl_score)

        self.tbl = QTableWidget(0, 3)
        self.tbl.setHorizontalHeaderLabels(["Severity", "Category", "Finding"])
        self.tbl.horizontalHeader().setStretchLastSection(True)
        lay.addWidget(self.tbl, 1)

        btns = QHBoxLayout()
        b_fix = QPushButton("Auto-Fix Formatting & Headings")
        b_fix.setObjectName("wordPrimary")
        b_fix.clicked.connect(self._fix)
        b_acad = QPushButton("Fix Informal / Abbreviations")
        b_acad.clicked.connect(self._fix_acad)
        b_cls = QPushButton("Close")
        b_cls.clicked.connect(self.accept)
        btns.addWidget(b_fix)
        btns.addWidget(b_acad)
        btns.addStretch(1)
        btns.addWidget(b_cls)
        lay.addLayout(btns)
        self._populate()

    def _populate(self) -> None:
        issues = audit_document(self.doc) + audit_academic_readiness(self.doc)
        self.tbl.setRowCount(len(issues))
        for i, it in enumerate(issues):
            self.tbl.setItem(i, 0, QTableWidgetItem(it.severity.upper()))
            self.tbl.setItem(i, 1, QTableWidgetItem(it.category))
            self.tbl.setItem(i, 2, QTableWidgetItem(it.message))

    def _fix(self) -> None:
        n = auto_fix_document_issues(self.doc)
        if n > 0:
            self.fixed_any = True
        self._populate()
        QMessageBox.information(self, "Auto-Fix", f"Resolved {n} formatting issue(s).")

    def _fix_acad(self) -> None:
        n = auto_fix_academic_style(self.doc)
        if n > 0:
            self.fixed_any = True
        self._populate()
        QMessageBox.information(self, "Academic Tone Auto-Fix", f"Expanded {n} informal abbreviation(s) / contraction(s).")


class DocumentCompareDialog(QDialog):
    def __init__(self, doc: WordDocumentModel, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.doc = doc
        self.setWindowTitle("Compare Documents (Color-Coded Diff View)")
        self.resize(700, 480)
        lay = QVBoxLayout(self)
        top = QHBoxLayout()
        b_pick = QPushButton("Select Second Document (.docx / .axword / .md / .txt)...")
        b_pick.setObjectName("wordPrimary")
        b_pick.clicked.connect(self._pick)
        self.lbl_summary = QLabel("Pick a document to view line-by-line additions & deletions.")
        self.lbl_summary.setWordWrap(True)
        top.addWidget(b_pick)
        top.addWidget(self.lbl_summary, 1)
        lay.addLayout(top)
        self.out = QTextBrowser()
        lay.addWidget(self.out, 1)
        b_cls = QPushButton("Close")
        b_cls.clicked.connect(self.accept)
        lay.addWidget(b_cls, alignment=Qt.AlignmentFlag.AlignRight)

    def _pick(self) -> None:
        fp, _ = QFileDialog.getOpenFileName(self, "Compare With", "", "Documents (*.docx *.axword *.md *.txt)")
        if not fp:
            return
        try:
            other = open_any_document_file(fp)
            diff = compare_documents_diff(self.doc, other)
            if not diff:
                self.lbl_summary.setText("Identical plain text content (0 changes).")
                self.out.setHtml("<p style='color:#059669; font-weight:600;'>Documents have identical plain text content.</p>")
                return
            adds = sum(1 for ln in diff if ln.startswith("+") and not ln.startswith("+++"))
            dels = sum(1 for ln in diff if ln.startswith("-") and not ln.startswith("---"))
            self.lbl_summary.setText(f"+{adds} added line(s) | -{dels} deleted line(s)")
            html_lines = ["<pre style='font-family:Consolas,monospace; font-size:10pt; line-height:1.45;'>"]
            for ln in diff:
                esc = html.escape(ln)
                if ln.startswith("+++") or ln.startswith("---"):
                    html_lines.append(f"<div style='background:#E2E8F0; color:#0F172A; font-weight:700; padding:2px 6px;'>{esc}</div>")
                elif ln.startswith("@@"):
                    html_lines.append(f"<div style='background:#DBEAFE; color:#1E40AF; padding:2px 6px;'>{esc}</div>")
                elif ln.startswith("+"):
                    html_lines.append(f"<div style='background:#DCFCE7; color:#166534; padding:1px 6px;'>{esc}</div>")
                elif ln.startswith("-"):
                    html_lines.append(f"<div style='background:#FEE2E2; color:#991B1B; padding:1px 6px;'>{esc}</div>")
                else:
                    html_lines.append(f"<div style='padding:1px 6px;'>{esc}</div>")
            html_lines.append("</pre>")
            self.out.setHtml("\n".join(html_lines))
        except Exception as ex:
            QMessageBox.warning(self, "Compare Error", str(ex))


class FindReplaceDialog(QDialog):
    def __init__(self, doc: WordDocumentModel, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.doc = doc
        self.replaced = 0
        self.setWindowTitle("Find & Replace")
        self.resize(420, 190)
        lay = QVBoxLayout(self)
        form = QFormLayout()
        self.ed_find = QLineEdit()
        self.ed_rep = QLineEdit()
        self.chk_case = QCheckBox("Match case")
        form.addRow("Find what:", self.ed_find)
        form.addRow("Replace with:", self.ed_rep)
        lay.addLayout(form)
        lay.addWidget(self.chk_case)

        btns = QHBoxLayout()
        b_all = QPushButton("Replace All")
        b_all.setObjectName("wordPrimary")
        b_all.clicked.connect(self._run)
        b_cls = QPushButton("Close")
        b_cls.clicked.connect(self.accept)
        btns.addWidget(b_all)
        btns.addStretch(1)
        btns.addWidget(b_cls)
        lay.addLayout(btns)

    def _run(self) -> None:
        cnt = find_replace_in_document(
            self.doc, self.ed_find.text(), self.ed_rep.text(), case_sensitive=self.chk_case.isChecked(),
        )
        self.replaced += cnt
        QMessageBox.information(self, "Find & Replace", f"Replaced {cnt} occurrence(s).")


class WordCountDialog(QDialog):
    def __init__(self, doc: WordDocumentModel, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setWindowTitle("Word Count & Readability Statistics")
        self.resize(360, 260)
        st = doc.get_statistics()
        flesch = compute_readability_score(doc.plain_text())
        lay = QVBoxLayout(self)
        form = QFormLayout()
        for lbl, val in (
            ("Estimated Pages:", str(st["pages"])),
            ("Words:", str(st["words"])),
            ("Characters (with spaces):", str(st["characters"])),
            ("Characters (no spaces):", str(st["characters_no_spaces"])),
            ("Paragraphs:", str(st["paragraphs"])),
            ("Sentences:", str(st["sentences"])),
            ("Headings (H1–H3):", str(st["headings"])),
            ("Estimated Reading Time:", f"{st['reading_minutes']} min"),
            ("Flesch Reading Ease:", f"{flesch} / 100"),
        ):
            form.addRow(lbl, QLabel(f"<b>{val}</b>"))
        lay.addLayout(form)
        b_ok = QPushButton("Close")
        b_ok.clicked.connect(self.accept)
        lay.addWidget(b_ok, alignment=Qt.AlignmentFlag.AlignRight)


class OutlineDocGeneratorDialog(QDialog):
    def __init__(self, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.generated_doc: Optional[WordDocumentModel] = None
        self.setWindowTitle("Outline to Document Generator")
        self.resize(520, 380)
        lay = QVBoxLayout(self)
        lay.addWidget(QLabel("Write Markdown outline (# Title, ## Heading, - Bullets):"))
        self.ed = QPlainTextEdit(
            "# FY2027 Product Expansion Proposal\n"
            "## 1. Strategic Objective\n"
            "- Unify desktop spreadsheet, slide, and document workflows.\n"
            "- Deliver zero-dependency OOXML compatibility across teams.\n\n"
            "## 2. Milestones & Delivery\n"
            "- Q1: Core enterprise rollout & security review.\n"
            "- Q2: Mail merge & MCP automation rollout."
        )
        lay.addWidget(self.ed, 1)
        btns = QHBoxLayout()
        b_gen = QPushButton("Generate Formatted Document")
        b_gen.setObjectName("wordPrimary")
        b_gen.clicked.connect(self._gen)
        b_c = QPushButton("Cancel")
        b_c.clicked.connect(self.reject)
        btns.addWidget(b_c)
        btns.addStretch(1)
        btns.addWidget(b_gen)
        lay.addLayout(btns)

    def _gen(self) -> None:
        import html as _h
        lines = self.ed.toPlainText().splitlines()
        doc = WordDocumentModel("Generated_Document")
        html_out: List[str] = []
        in_ul = False
        for raw in lines:
            s = raw.strip()
            if not s:
                if in_ul:
                    html_out.append("</ul>")
                    in_ul = False
                continue
            if s.startswith("# "):
                if in_ul:
                    html_out.append("</ul>")
                    in_ul = False
                doc.title = s[2:].strip()[:48] or doc.title
                html_out.append(f'<h1 style="color:#185ABD;">{_h.escape(s[2:])}</h1>')
            elif s.startswith("## "):
                if in_ul:
                    html_out.append("</ul>")
                    in_ul = False
                html_out.append(f'<h2 style="color:#185ABD;">{_h.escape(s[3:])}</h2>')
            elif s.startswith("- "):
                if not in_ul:
                    html_out.append("<ul>")
                    in_ul = True
                html_out.append(f"<li>{_h.escape(s[2:])}</li>")
            else:
                if in_ul:
                    html_out.append("</ul>")
                    in_ul = False
                html_out.append(f"<p>{_h.escape(s)}</p>")
        if in_ul:
            html_out.append("</ul>")
        doc.body_html = "\n".join(html_out) or "<p></p>"
        self.generated_doc = doc
        self.accept()


class RecipeDialog(QDialog):
    def __init__(self, doc: WordDocumentModel, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.doc = doc
        self.mutated = False
        self.setWindowTitle("Document Automation Recipes")
        self.resize(580, 400)
        lay = QVBoxLayout(self)
        self.lst = QListWidget()
        lay.addWidget(self.lst, 1)

        row_new = QHBoxLayout()
        self.ed_name = QLineEdit()
        self.ed_name.setPlaceholderText("New Replace Recipe name")
        self.ed_find = QLineEdit()
        self.ed_find.setPlaceholderText("Find text")
        self.ed_rep = QLineEdit()
        self.ed_rep.setPlaceholderText("Replace with")
        b_save = QPushButton("Save Custom")
        b_save.clicked.connect(self._save_custom)
        row_new.addWidget(self.ed_name)
        row_new.addWidget(self.ed_find)
        row_new.addWidget(self.ed_rep)
        row_new.addWidget(b_save)
        lay.addLayout(row_new)

        btns = QHBoxLayout()
        b_run = QPushButton("Run Selected Recipe")
        b_run.setObjectName("wordPrimary")
        b_run.clicked.connect(self._run)
        b_del = QPushButton("Delete Custom")
        b_del.clicked.connect(self._del)
        b_cls = QPushButton("Close")
        b_cls.clicked.connect(self.accept)
        btns.addWidget(b_run)
        btns.addWidget(b_del)
        btns.addStretch(1)
        btns.addWidget(b_cls)
        lay.addLayout(btns)
        self._reload()

    def _reload(self) -> None:
        self.recipes = load_all_recipes()
        self.lst.clear()
        for r in self.recipes:
            tag = "[Built-in]" if r.builtin else "[Custom]"
            self.lst.addItem(f"{tag} {r.name} — {r.description}")

    def _save_custom(self) -> None:
        nm = self.ed_name.text().strip()
        fnd = self.ed_find.text().strip()
        if not nm or not fnd:
            return
        save_user_recipe(DocRecipe(
            id=nm.lower().replace(" ", "_"), name=nm,
            description=f"Replace '{fnd}' -> '{self.ed_rep.text()}'",
            steps=[{"op": "replace_text", "find": fnd, "replace": self.ed_rep.text()}],
        ))
        self.ed_name.clear()
        self.ed_find.clear()
        self.ed_rep.clear()
        self._reload()

    def _run(self) -> None:
        idx = self.lst.currentRow()
        if 0 <= idx < len(self.recipes):
            msg = run_recipe(self.doc, self.recipes[idx])
            self.mutated = True
            QMessageBox.information(self, "Recipe Complete", msg)

    def _del(self) -> None:
        idx = self.lst.currentRow()
        if 0 <= idx < len(self.recipes) and not self.recipes[idx].builtin:
            delete_user_recipe(self.recipes[idx].id)
            self._reload()


class McpHubDialog(QDialog):
    def __init__(self, doc: WordDocumentModel, cfg: Dict[str, Any], parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.doc = doc
        self.cfg = cfg
        self.setWindowTitle("MCP Server & Client Hub (JSON-RPC 2.0)")
        self.resize(660, 440)
        lay = QVBoxLayout(self)
        lay.addWidget(QLabel("<b>Built-In AutoXword-MCP Test Console</b> (CLI: AutoXword_Portable.exe --mcp)"))
        row = QHBoxLayout()
        self.cmb_tool = QComboBox()
        self.cmb_tool.addItems([
            "get_doc_stats", "read_document_text", "run_audit",
            "insert_section", "replace_text", "add_comment",
            "apply_style_theme", "set_page_setup", "mail_merge_preview",
            "export_docx", "export_pdf", "export_html",
        ])
        self.ed_args = QLineEdit("{}")
        self.ed_args.setPlaceholderText('Tool JSON args, e.g. {"theme_id": "modern_slate"}')
        b_test = QPushButton("Invoke Local MCP Tool")
        b_test.setObjectName("wordPrimary")
        b_test.clicked.connect(self._run_local)
        row.addWidget(self.cmb_tool)
        row.addWidget(self.ed_args, 1)
        row.addWidget(b_test)
        lay.addLayout(row)

        self.out = QPlainTextEdit()
        self.out.setReadOnly(True)
        lay.addWidget(self.out, 1)

        row_ext = QHBoxLayout()
        self.ed_url = QLineEdit("http://127.0.0.1:8767")
        b_conn = QPushButton("Test External HTTP MCP")
        b_conn.clicked.connect(self._test_ext)
        b_cls = QPushButton("Close")
        b_cls.clicked.connect(self.accept)
        row_ext.addWidget(self.ed_url, 1)
        row_ext.addWidget(b_conn)
        row_ext.addWidget(b_cls)
        lay.addLayout(row_ext)

    def _run_local(self) -> None:
        raw_args = self.ed_args.text().strip() or "{}"
        try:
            args = json.loads(raw_args)
            if not isinstance(args, dict):
                args = {}
        except Exception as ex:
            self.out.setPlainText(f"Invalid JSON arguments: {ex}")
            return
        try:
            res = dispatch_tool(self.doc, self.cmb_tool.currentText(), args)
            self.out.setPlainText(json.dumps(res, indent=2, ensure_ascii=False))
        except Exception as ex:
            self.out.setPlainText(f"Tool error: {ex}")

    def _test_ext(self) -> None:
        try:
            res = test_mcp_server(McpServerEntry("Remote", "http", self.ed_url.text().strip()))
            self.out.setPlainText(json.dumps(res, indent=2, ensure_ascii=False))
        except Exception as ex:
            self.out.setPlainText(f"Connection check error: {ex}")


class AiEngineDialog(QDialog):
    def __init__(self, cfg: Dict[str, Any], parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.cfg = cfg
        self.setWindowTitle("AI Writing Engine & API Configuration")
        self.resize(480, 260)
        lay = QVBoxLayout(self)
        form = QFormLayout()
        self.cmb_prov = QComboBox()
        for k, info in PROVIDER_INFO.items():
            self.cmb_prov.addItem(info["label"], k)
        idx = self.cmb_prov.findData(str(cfg.get("ai_provider") or "local"))
        if idx >= 0:
            self.cmb_prov.setCurrentIndex(idx)
        self.cmb_prov.currentIndexChanged.connect(self._sync_fields)

        self.ed_key = QLineEdit()
        self.ed_key.setEchoMode(QLineEdit.EchoMode.Password)
        self.ed_model = QLineEdit()
        self.b_ollama = QPushButton("Detect Ollama Models (Unlimited Local)")
        self.b_ollama.clicked.connect(self._detect_ollama)
        form.addRow("Active Provider:", self.cmb_prov)
        form.addRow("API Key (optional):", self.ed_key)
        form.addRow("Model ID:", self.ed_model)
        form.addRow("", self.b_ollama)
        lay.addLayout(form)

        btns = QHBoxLayout()
        b_ok = QPushButton("Save Provider")
        b_ok.setObjectName("wordPrimary")
        b_ok.clicked.connect(self._save)
        b_can = QPushButton("Cancel")
        b_can.clicked.connect(self.reject)
        btns.addStretch(1)
        btns.addWidget(b_can)
        btns.addWidget(b_ok)
        lay.addLayout(btns)
        self._sync_fields()

    def _sync_fields(self) -> None:
        p = str(self.cmb_prov.currentData() or "local")
        self.ed_key.setText(str(self.cfg.get(f"{p}_api_key") or ""))
        self.ed_model.setText(str(self.cfg.get(f"{p}_model") or PROVIDER_INFO[p]["default_model"]))
        self.ed_key.setEnabled(p not in ("local", "ollama", "lmstudio", "llamacpp"))
        self.b_ollama.setEnabled(p == "ollama")

    def _detect_ollama(self) -> None:
        try:
            models = list_ollama_models()
            if models:
                self.ed_model.setText(models[0])
                QMessageBox.information(self, "Ollama Models", f"Detected local unlimited models: {', '.join(models[:8])}")
            else:
                QMessageBox.information(self, "Ollama", "No models installed in local Ollama yet.")
        except Exception as ex:
            QMessageBox.warning(self, "Ollama", f"Could not reach Ollama (http://127.0.0.1:11434): {ex}")

    def _save(self) -> None:
        p = str(self.cmb_prov.currentData() or "local")
        self.cfg["ai_provider"] = p
        if p != "local":
            self.cfg[f"{p}_api_key"] = self.ed_key.text().strip()
            self.cfg[f"{p}_model"] = self.ed_model.text().strip()
        self.accept()


class OptionsDialog(QDialog):
    def __init__(self, cfg: Dict[str, Any], parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.cfg = cfg
        self.setWindowTitle("AutoXword Options")
        self.resize(440, 260)
        lay = QVBoxLayout(self)
        form = QFormLayout()
        self.cmb_lang = QComboBox()
        for c, l in SUPPORTED_LANGUAGES:
            self.cmb_lang.addItem(l, c)
        self.cmb_lang.setCurrentIndex(max(0, self.cmb_lang.findData(str(cfg.get("language") or "en"))))

        self.cmb_theme = QComboBox()
        for tid in THEME_ORDER:
            self.cmb_theme.addItem(THEMES[tid]["label"], tid)
        self.cmb_theme.setCurrentIndex(max(0, self.cmb_theme.findData(str(cfg.get("theme") or "obsidian_pro"))))

        self.cmb_ico = QComboBox()
        self.cmb_ico.addItem("Auto (Match UI Theme)", "auto")
        for ip in ICON_THEME_ORDER:
            self.cmb_ico.addItem(ICON_THEMES[ip]["label"], ip)
        self.cmb_ico.setCurrentIndex(max(0, self.cmb_ico.findData(str(cfg.get("icon_pack") or "auto"))))

        self.chk_ruler = QCheckBox("Show Horizontal Ruler")
        self.chk_ruler.setChecked(bool(cfg.get("show_ruler", True)))
        self.chk_nav = QCheckBox("Show Left Navigation Pane")
        self.chk_nav.setChecked(bool(cfg.get("show_nav", True)))

        form.addRow("Language:", self.cmb_lang)
        form.addRow("UI Theme:", self.cmb_theme)
        form.addRow("Icon Pack:", self.cmb_ico)
        lay.addLayout(form)
        lay.addWidget(self.chk_ruler)
        lay.addWidget(self.chk_nav)

        btns = QHBoxLayout()
        b_ok = QPushButton("Save Options")
        b_ok.setObjectName("wordPrimary")
        b_ok.clicked.connect(self._save)
        b_can = QPushButton("Cancel")
        b_can.clicked.connect(self.reject)
        btns.addStretch(1)
        btns.addWidget(b_can)
        btns.addWidget(b_ok)
        lay.addLayout(btns)

    def _save(self) -> None:
        self.cfg["language"] = str(self.cmb_lang.currentData() or "en")
        self.cfg["theme"] = str(self.cmb_theme.currentData() or "obsidian_pro")
        self.cfg["icon_pack"] = str(self.cmb_ico.currentData() or "auto")
        self.cfg["show_ruler"] = self.chk_ruler.isChecked()
        self.cfg["show_nav"] = self.chk_nav.isChecked()
        self.accept()


class ShortcutsDialog(QDialog):
    def __init__(self, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setWindowTitle("Keyboard Shortcuts")
        self.resize(400, 300)
        lay = QVBoxLayout(self)
        txt = QPlainTextEdit(
            "Ctrl+S     Save Word Document (.docx)\n"
            "Ctrl+Z     Undo\n"
            "Ctrl+Y     Redo\n"
            "Ctrl+B/I/U Bold / Italic / Underline\n"
            "Ctrl+F/H   Find & Replace\n"
            "Ctrl+K     Insert Hyperlink\n"
            "Ctrl+Return Insert Page Break\n"
            "F11        Toggle Fullscreen\n"
        )
        txt.setReadOnly(True)
        lay.addWidget(txt)
        b = QPushButton("Close")
        b.clicked.connect(self.accept)
        lay.addWidget(b, alignment=Qt.AlignmentFlag.AlignRight)


class ChartInsertDialog(QDialog):
    """Build and embed a vector-rendered Chart visual cleanly into the document."""

    def __init__(self, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.chart_kind = "bar"
        self.chart_title = "Quarterly Revenue ($M)"
        self.labels: List[str] = ["Q1", "Q2", "Q3", "Q4"]
        self.values: List[float] = [4.2, 5.1, 6.4, 7.8]
        self.setWindowTitle("Insert Data Chart")
        self.resize(440, 230)
        lay = QVBoxLayout(self)
        form = QFormLayout()
        self.cmb_kind = QComboBox()
        self.cmb_kind.addItem("Bar Column Chart", "bar")
        self.cmb_kind.addItem("Trend Line Chart", "line")
        self.cmb_kind.addItem("Share Pie Chart", "pie")
        self.ed_title = QLineEdit(self.chart_title)
        self.ed_labels = QLineEdit("Q1, Q2, Q3, Q4")
        self.ed_vals = QLineEdit("4.2, 5.1, 6.4, 7.8")
        form.addRow("Chart Type:", self.cmb_kind)
        form.addRow("Chart Title:", self.ed_title)
        form.addRow("Categories (CSV):", self.ed_labels)
        form.addRow("Values (CSV):", self.ed_vals)
        lay.addLayout(form)
        btns = QHBoxLayout()
        b_ok = QPushButton("Insert Chart")
        b_ok.setObjectName("wordPrimary")
        b_ok.clicked.connect(self._ok)
        b_can = QPushButton("Cancel")
        b_can.clicked.connect(self.reject)
        btns.addStretch(1)
        btns.addWidget(b_can)
        btns.addWidget(b_ok)
        lay.addLayout(btns)

    def _ok(self) -> None:
        self.chart_kind = str(self.cmb_kind.currentData() or "bar")
        self.chart_title = self.ed_title.text().strip() or "Chart"
        self.labels = [x.strip() for x in self.ed_labels.text().split(",") if x.strip()]
        vals: List[float] = []
        for x in self.ed_vals.text().split(","):
            try:
                vals.append(float(x.strip()))
            except Exception:
                pass
        if vals:
            self.values = vals
        self.accept()


class SpellCheckDialog(QDialog):
    """Interactive Spelling & Repeated-Word Proofing Dialog (Whole-Word Safe)."""

    def __init__(self, doc: WordDocumentModel, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.doc = doc
        self.fixed_count = 0
        self.setWindowTitle("Spelling & Grammar Proofing")
        self.resize(560, 360)
        lay = QVBoxLayout(self)
        self.tbl = QTableWidget(0, 3)
        self.tbl.setHorizontalHeaderLabels(["Issue Found", "Type", "Suggested Fix"])
        self.tbl.horizontalHeader().setStretchLastSection(True)
        self.tbl.setSelectionBehavior(QTableWidget.SelectionBehavior.SelectRows)
        lay.addWidget(self.tbl, 1)
        btns = QHBoxLayout()
        b_sel = QPushButton("Fix Selected")
        b_sel.clicked.connect(self._fix_selected)
        b_fix = QPushButton("Fix All Spelling Issues")
        b_fix.setObjectName("wordPrimary")
        b_fix.clicked.connect(self._fix_all)
        b_cls = QPushButton("Close")
        b_cls.clicked.connect(self.accept)
        btns.addWidget(b_sel)
        btns.addWidget(b_fix)
        btns.addStretch(1)
        btns.addWidget(b_cls)
        lay.addLayout(btns)
        self._load()

    def _load(self) -> None:
        self.findings = check_spelling_and_grammar(self.doc.plain_text())
        self.tbl.setRowCount(len(self.findings))
        for i, (tok, sug, why) in enumerate(self.findings):
            self.tbl.setItem(i, 0, QTableWidgetItem(tok))
            self.tbl.setItem(i, 1, QTableWidgetItem(why))
            self.tbl.setItem(i, 2, QTableWidgetItem(sug))

    def _replace_whole_token(self, tok: str, sug: str) -> int:
        import html as _h
        import re as _re
        from engine.doc_model import extract_body_inner_html
        pat = _re.compile(rf"\b{_re.escape(tok)}\b", _re.I)
        parts = _re.split(r"(<[^>]+>)", extract_body_inner_html(self.doc.body_html))
        cnt = 0
        in_style = False
        for idx, ch in enumerate(parts):
            if idx % 2 == 1:
                low = ch.lower()
                if low.startswith("<style"):
                    in_style = True
                elif low.startswith("</style"):
                    in_style = False
            elif ch and not in_style:
                unesc = _h.unescape(ch)
                new_t, n = pat.subn(lambda _m: sug, unesc)
                if n > 0:
                    cnt += n
                    parts[idx] = _h.escape(new_t)
        if cnt > 0:
            self.doc.push_undo()
            self.doc.body_html = "".join(parts)
            self.doc.is_dirty = True
        return cnt

    def _fix_selected(self) -> None:
        row = self.tbl.currentRow()
        if not (0 <= row < len(self.findings)):
            return
        tok, sug, _why = self.findings[row]
        n = self._replace_whole_token(tok, sug)
        self.fixed_count += n
        self._load()

    def _fix_all(self) -> None:
        if not self.findings:
            QMessageBox.information(self, "Spelling", "No spelling or repeated-word errors detected.")
            return
        for tok, sug, _why in list(self.findings):
            self.fixed_count += self._replace_whole_token(tok, sug)
        self._load()
        QMessageBox.information(self, "Spelling", f"Applied {self.fixed_count} spelling/grammar correction(s).")


class ThesaurusDialog(QDialog):
    """Built-in Word Thesaurus & Executive Synonym Finder."""

    def __init__(self, doc: WordDocumentModel, seed_word: str = "good", parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.doc = doc
        self.chosen_synonym = ""
        self.setWindowTitle("Word Thesaurus & Synonyms")
        self.resize(440, 310)
        lay = QVBoxLayout(self)
        row = QHBoxLayout()
        self.ed_word = QLineEdit(seed_word or "important")
        b_look = QPushButton("Look Up")
        b_look.setObjectName("wordPrimary")
        b_look.clicked.connect(self._lookup)
        row.addWidget(self.ed_word, 1)
        row.addWidget(b_look)
        lay.addLayout(row)
        self.lst = QListWidget()
        self.lst.itemDoubleClicked.connect(lambda it: self._pick(it.text()))
        lay.addWidget(self.lst, 1)
        btns = QHBoxLayout()
        b_rep = QPushButton("Insert / Use Selected Synonym")
        b_rep.setObjectName("wordPrimary")
        b_rep.clicked.connect(lambda: self._pick(self.lst.currentItem().text() if self.lst.currentItem() else ""))
        b_cls = QPushButton("Close")
        b_cls.clicked.connect(self.reject)
        btns.addWidget(b_rep)
        btns.addStretch(1)
        btns.addWidget(b_cls)
        lay.addLayout(btns)
        self._lookup()

    def _lookup(self) -> None:
        self.lst.clear()
        syns = lookup_synonyms(self.ed_word.text())
        if not syns:
            self.lst.addItem("(No built-in synonyms — try: good, fast, important, plan, report, show, clear)")
        else:
            for s in syns:
                self.lst.addItem(s)

    def _pick(self, txt: str) -> None:
        if txt and not txt.startswith("("):
            self.chosen_synonym = txt
            self.accept()


class CrossReferenceDialog(QDialog):
    """Insert dynamic reference to an existing Document Heading, Bookmark, or Figure Caption."""

    def __init__(self, doc: WordDocumentModel, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.ref_text = ""
        self.setWindowTitle("Insert Cross-Reference")
        self.resize(440, 280)
        lay = QVBoxLayout(self)
        lay.addWidget(QLabel("Select target Heading, Bookmark, or Caption to reference:"))
        self.lst = QListWidget()
        for lvl, h in doc.extract_headings():
            self.lst.addItem(f"[Heading H{lvl}] {h}")
        for bm in doc.bookmarks:
            self.lst.addItem(f"[Bookmark] {bm}")
        for cap in doc.captions:
            self.lst.addItem(f"[Caption] {cap}")
        lay.addWidget(self.lst, 1)
        btns = QHBoxLayout()
        b_ins = QPushButton("Insert Cross-Reference")
        b_ins.setObjectName("wordPrimary")
        b_ins.clicked.connect(self._ok)
        b_can = QPushButton("Cancel")
        b_can.clicked.connect(self.reject)
        btns.addWidget(b_can)
        btns.addWidget(b_ins)
        lay.addLayout(btns)

    def _ok(self) -> None:
        cur = self.lst.currentItem()
        if cur is not None:
            raw = cur.text()
            self.ref_text = raw.split("] ", 1)[-1]
            self.accept()


class AccessibilityDialog(QDialog):
    """Word Accessibility Inspector checking Alt-Text, Table Headers, and Heading Order."""

    def __init__(self, doc: WordDocumentModel, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setWindowTitle("Accessibility Checker")
        self.resize(520, 320)
        lay = QVBoxLayout(self)
        issues = audit_accessibility(doc)
        if not issues:
            lay.addWidget(QLabel("<b>All Accessibility Checks Passed!</b><br/>Images, table headers, and headings look compliant."))
        else:
            tbl = QTableWidget(len(issues), 2)
            tbl.setHorizontalHeaderLabels(["Severity", "Accessibility Finding"])
            tbl.horizontalHeader().setStretchLastSection(True)
            for i, it in enumerate(issues):
                tbl.setItem(i, 0, QTableWidgetItem(it.severity.upper()))
                tbl.setItem(i, 1, QTableWidgetItem(it.message))
            lay.addWidget(tbl, 1)
        b_cls = QPushButton("Close")
        b_cls.clicked.connect(self.accept)
        lay.addWidget(b_cls, alignment=Qt.AlignmentFlag.AlignRight)


class AboutDialog(QDialog):
    def __init__(self, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setWindowTitle("About AutoXword")
        self.resize(440, 250)
        lay = QVBoxLayout(self)
        hdr = QHBoxLayout()
        ico = QLabel()
        ico.setPixmap(make_app_window_icon().pixmap(42, 42))
        hdr.addWidget(ico)
        hdr.addWidget(QLabel("<b>AutoXword v1.0.0</b><br/>Word 2024 Desktop & Document Automation Studio"))
        hdr.addStretch(1)
        lay.addLayout(hdr)
        lbl_about = QLabel(
            "Portable pure-Python OOXML (.docx), Vector PDF, Mail Merge, Readability Audit, "
            "Multi-Provider AI Writing Assistant & Built-in MCP JSON-RPC Server.\n\n"
            "Built with PySide6 / Qt (LGPLv3). Zero registry or AppData writes."
        )
        lbl_about.setWordWrap(True)
        lay.addWidget(lbl_about)
        b = QPushButton("Close")
        b.clicked.connect(self.accept)
        lay.addWidget(b, alignment=Qt.AlignmentFlag.AlignRight)


CLAUSE_SNIPPETS: List[tuple] = [
    (
        "Skripsi: Lembar Pengesahan / Persetujuan",
        '<h2 style="text-align:center; font-family:Times New Roman; color:#0F172A;">LEMBAR PENGESAHAN SKRIPSI</h2>'
        '<p style="font-family:Times New Roman;">Skripsi dengan judul tersebut di atas telah diperiksa, disetujui, dan disahkan untuk memenuhi syarat Ujian Sarjana (S1).</p>'
        '<table border="1" cellspacing="0" cellpadding="6" width="100%">'
        '<tr style="background:#185ABD; color:#FFFFFF;"><th>Jabatan</th><th>Nama &amp; NIDN / NIP</th><th>Tanda Tangan &amp; Tanggal</th></tr>'
        '<tr><td>Pembimbing I</td><td>[Nama Dosen Pembimbing I]<br/>NIDN: ....................</td><td>____________________<br/>Tgl: .... / .... / 2026</td></tr>'
        '<tr><td>Pembimbing II</td><td>[Nama Dosen Pembimbing II]<br/>NIDN: ....................</td><td>____________________<br/>Tgl: .... / .... / 2026</td></tr>'
        '<tr><td>Ketua Program Studi</td><td>[Nama Kaprodi]<br/>NIDN: ....................</td><td>____________________<br/>Tgl: .... / .... / 2026</td></tr></table><p></p>',
    ),
    (
        "Skripsi: Pernyataan Keaslian & Bebas Plagiasi",
        '<h2 style="text-align:center; font-family:Times New Roman; color:#0F172A;">SURAT PERNYATAAN KEASLIAN KARYA ILMIAH</h2>'
        '<p style="font-family:Times New Roman;">Saya yang bertanda tangan di bawah ini menyatakan bahwa skripsi/tugas akhir ini merupakan hasil karya ilmiah saya sendiri, bebas dari unsur plagiarisme, dan seluruh sumber kutipan telah dicantumkan dalam Daftar Pustaka.</p>'
        '<p style="font-family:Times New Roman; text-align:right; margin-top:24px;">Kota, Tanggal Bulan 2026<br/>Yang menyatakan,<br/><br/><i>(Materai Rp10.000)</i><br/><b>[Nama Mahasiswa] • NIM: [NIM]</b></p>',
    ),
    (
        "Skripsi: Kata Pengantar",
        '<h2 style="text-align:center; font-family:Times New Roman; color:#185ABD;">KATA PENGANTAR</h2>'
        '<p style="font-family:Times New Roman;">Puji syukur ke hadirat Tuhan Yang Maha Esa atas rahmat-Nya sehingga penulis dapat menyelesaikan penyusunan skripsi ini. Penulis menyampaikan terima kasih sebesar-besarnya kepada:</p>'
        '<ol style="font-family:Times New Roman;"><li>Rektor dan Dekan Fakultas atas fasilitas akademik selama masa studi.</li>'
        '<li>Dosen Pembimbing I dan II atas bimbingan, masukan metodologis, dan arahannya.</li>'
        '<li>Keluarga serta rekan seperjuangan atas dukungan moril dan doa selama penyelesaian tugas akhir.</li></ol>',
    ),
    (
        "Skripsi: Matriks Penelitian Terdahulu (Bab II)",
        '<h3 style="font-family:Times New Roman; color:#185ABD;">Tabel Matriks Penelitian Terdahulu</h3>'
        '<table border="1" cellspacing="0" cellpadding="6" width="100%">'
        '<tr style="background:#185ABD; color:#FFFFFF;"><th>No</th><th>Peneliti &amp; Tahun</th><th>Judul / Variabel</th><th>Metode</th><th>Hasil &amp; Research Gap</th></tr>'
        '<tr><td>1</td><td>Creswell (2018)</td><td>Desain Riset Campuran</td><td>Mixed Methods</td><td>Validasi triangulasi; belum uji dataset lokal.</td></tr>'
        '<tr><td>2</td><td>Sugiyono (2022)</td><td>Instrumen Kuantitatif</td><td>Survei &amp; Regresi</td><td>Acuan uji validitas; perlu otomasi pemodelan.</td></tr></table><p></p>',
    ),
    (
        "Skripsi: Tabel Jadwal Penelitian (6 Bulan)",
        '<h3 style="font-family:Times New Roman; color:#185ABD;">Jadwal Rencana Penelitian</h3>'
        '<table border="1" cellspacing="0" cellpadding="6" width="100%">'
        '<tr style="background:#185ABD; color:#FFFFFF;"><th>Kegiatan</th><th>Bln 1</th><th>Bln 2</th><th>Bln 3</th><th>Bln 4</th><th>Bln 5</th><th>Bln 6</th></tr>'
        '<tr><td>Studi Literatur &amp; Bab I–III</td><td>&#10003;</td><td>&#10003;</td><td></td><td></td><td></td><td></td></tr>'
        '<tr><td>Seminar Proposal</td><td></td><td></td><td>&#10003;</td><td></td><td></td><td></td></tr>'
        '<tr><td>Pengumpulan &amp; Olah Data</td><td></td><td></td><td>&#10003;</td><td>&#10003;</td><td></td><td></td></tr>'
        '<tr><td>Penulisan Bab IV–V &amp; Sidang</td><td></td><td></td><td></td><td></td><td>&#10003;</td><td>&#10003;</td></tr></table><p></p>',
    ),
    (
        "Skripsi: Tabel Ringkasan Uji Hipotesis (Bab IV)",
        '<h3 style="font-family:Times New Roman; color:#185ABD;">Tabel Ringkasan Hasil Uji Hipotesis</h3>'
        '<table border="1" cellspacing="0" cellpadding="6" width="100%">'
        '<tr style="background:#185ABD; color:#FFFFFF;"><th>Hipotesis</th><th>Jalur / Variabel</th><th>t-Statistik / F</th><th>p-Value</th><th>Keputusan (&alpha;=0.05)</th></tr>'
        '<tr><td>H1</td><td>X1 &rarr; Y</td><td>4.12</td><td>0.000</td><td><b>Diterima</b></td></tr>'
        '<tr><td>H2</td><td>X2 &rarr; Y</td><td>2.68</td><td>0.009</td><td><b>Diterima</b></td></tr></table><p></p>',
    ),
    (
        "Academic: Mathematical Model & Variable Legend",
        '<div style="border-left:4px solid #185ABD; background:#F8FAFC; padding:10px 14px; font-family:Times New Roman;">'
        '<p><b>Model Persamaan:</b> Y = &beta;<sub>0</sub> + &beta;<sub>1</sub>X<sub>1</sub> + &beta;<sub>2</sub>X<sub>2</sub> + &epsilon;</p>'
        '<p><i>Keterangan: Y = Variabel Dependen; X<sub>1</sub>, X<sub>2</sub> = Variabel Independen; &beta; = Koefisien Regresi; &epsilon; = Galat.</i></p></div><p></p>',
    ),
    (
        "Confidentiality & NDA Clause",
        '<h3 style="color:#185ABD;">Confidentiality &amp; Non-Disclosure</h3>'
        '<p>Both parties agree to treat all non-public business, financial, technical, and client materials shared under this agreement as strictly confidential for a period of three (3) years from the Effective Date.</p>',
    ),
    (
        "Service Level Agreement (SLA) Matrix",
        '<h3 style="color:#185ABD;">Service Level Commitments</h3>'
        '<table border="1" cellspacing="0" cellpadding="6" width="100%">'
        '<tr style="background:#185ABD; color:#FFFFFF;"><th>Severity</th><th>Target Response</th><th>Resolution SLA</th></tr>'
        '<tr><td>P1 — Critical</td><td>15 minutes</td><td>4 hours</td></tr>'
        '<tr><td>P2 — High</td><td>1 hour</td><td>1 business day</td></tr>'
        '<tr><td>P3 — Standard</td><td>4 business hours</td><td>3 business days</td></tr></table><p></p>',
    ),
    (
        "Executive Risk & Mitigation Notice",
        '<div style="border-left:4px solid #D97706; background:#FFFBEB; padding:10px 14px;">'
        '<b>Executive Risk Notice:</b> Key schedule and vendor dependencies have been reviewed. '
        'Fallback contingency capacity (+15% buffer) remains active through Q4 delivery milestones.</div><p></p>',
    ),
    (
        "Payment Terms & Late Fee Clause",
        '<h3 style="color:#185ABD;">Invoicing &amp; Payment Terms</h3>'
        '<p>Invoices are due within thirty (30) calendar days from issuance (Net 30). Undisputed overdue balances accrue a 1.5% monthly service charge after ten (10) business days written notice.</p>',
    ),
    (
        "Dual Authorized Sign-Off Block",
        '<h3 style="color:#185ABD;">Authorization &amp; Signatures</h3>'
        '<table border="1" cellspacing="0" cellpadding="6" width="100%">'
        '<tr style="background:#185ABD; color:#FFFFFF;"><th>Party</th><th>Authorized Name &amp; Title</th><th>Signature &amp; Date</th></tr>'
        '<tr><td>Client Representative</td><td>____________________________</td><td>____ / ____ / 2026</td></tr>'
        '<tr><td>Service Provider</td><td>____________________________</td><td>____ / ____ / 2026</td></tr></table><p></p>',
    ),
]


class ClauseSnippetDialog(QDialog):
    """Browse & insert reusable legal, SLA, and executive HTML clauses at cursor."""

    snippetSelected = Signal(str)

    def __init__(self, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setWindowTitle("Clause & Building Block Library")
        self.resize(620, 400)
        lay = QVBoxLayout(self)

        mid = QHBoxLayout()
        self.lst = QListWidget()
        for title, _html in CLAUSE_SNIPPETS:
            self.lst.addItem(title)
        self.preview = QTextBrowser()
        mid.addWidget(self.lst, 1)
        mid.addWidget(self.preview, 2)
        lay.addLayout(mid, 1)

        self.lst.currentRowChanged.connect(self._on_select)
        self.lst.setCurrentRow(0)

        btns = QHBoxLayout()
        b_ins = QPushButton("Insert at Cursor")
        b_ins.setObjectName("wordPrimary")
        b_cls = QPushButton("Close")
        b_ins.clicked.connect(self._insert)
        b_cls.clicked.connect(self.reject)
        btns.addStretch(1)
        btns.addWidget(b_cls)
        btns.addWidget(b_ins)
        lay.addLayout(btns)

    def _on_select(self, row: int) -> None:
        if 0 <= row < len(CLAUSE_SNIPPETS):
            self.preview.setHtml(CLAUSE_SNIPPETS[row][1])

    def _insert(self) -> None:
        r = self.lst.currentRow()
        if 0 <= r < len(CLAUSE_SNIPPETS):
            self.snippetSelected.emit(CLAUSE_SNIPPETS[r][1])
            self.accept()


class BatchDocxConverterDialog(QDialog):
    """Convert a folder of .docx/.axword/.md/.txt files to PDF, HTML5, Markdown, RTF, or TXT."""

    def __init__(self, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setWindowTitle("Batch Document Converter")
        self.resize(600, 380)
        lay = QVBoxLayout(self)
        form = QFormLayout()

        row_in = QHBoxLayout()
        self.ed_in = QLineEdit()
        b_in = QPushButton("Browse...")
        b_in.clicked.connect(lambda: self._pick_dir(self.ed_in))
        row_in.addWidget(self.ed_in, 1)
        row_in.addWidget(b_in)

        row_out = QHBoxLayout()
        self.ed_out = QLineEdit()
        b_out = QPushButton("Browse...")
        b_out.clicked.connect(lambda: self._pick_dir(self.ed_out))
        row_out.addWidget(self.ed_out, 1)
        row_out.addWidget(b_out)

        self.cmb_fmt = QComboBox()
        for lbl, key in [
            ("Vector PDF (.pdf)", "pdf"),
            ("Self-Contained HTML5 (.html)", "html"),
            ("Markdown (.md)", "md"),
            ("Rich Text Format (.rtf)", "rtf"),
            ("Plain Text (.txt)", "txt"),
        ]:
            self.cmb_fmt.addItem(lbl, key)

        form.addRow("Source Folder:", row_in)
        form.addRow("Output Folder:", row_out)
        form.addRow("Target Format:", self.cmb_fmt)
        lay.addLayout(form)

        b_run = QPushButton("Convert Matching Files")
        b_run.setObjectName("wordPrimary")
        b_run.clicked.connect(self._run)
        lay.addWidget(b_run)

        self.log = QPlainTextEdit()
        self.log.setReadOnly(True)
        lay.addWidget(self.log, 1)

        b_cls = QPushButton("Close")
        b_cls.clicked.connect(self.accept)
        lay.addWidget(b_cls, alignment=Qt.AlignmentFlag.AlignRight)

    def _pick_dir(self, target: QLineEdit) -> None:
        d = QFileDialog.getExistingDirectory(self, "Select Folder")
        if d:
            target.setText(d)

    def _run(self) -> None:
        src_dir = self.ed_in.text().strip()
        out_dir = self.ed_out.text().strip() or src_dir
        if not src_dir or not os.path.isdir(src_dir):
            QMessageBox.warning(self, "Batch Converter", "Select a valid source folder.")
            return
        os.makedirs(out_dir, exist_ok=True)
        fmt = str(self.cmb_fmt.currentData() or "pdf")
        exporters = {
            "pdf": export_document_pdf,
            "html": export_html5_document,
            "md": export_markdown,
            "rtf": export_rtf,
            "txt": export_plain_text,
        }
        fn = exporters[fmt]
        converted = 0
        self.log.clear()
        for fname in sorted(os.listdir(src_dir)):
            if os.path.splitext(fname)[1].lower() not in (".docx", ".axword", ".md", ".txt"):
                continue
            in_p = os.path.join(src_dir, fname)
            if not os.path.isfile(in_p):
                continue
            out_p = os.path.join(out_dir, f"{os.path.splitext(fname)[0]}.{fmt}")
            try:
                model = open_any_document_file(in_p)
                fn(model, out_p)
                self.log.appendPlainText(f"[OK] {fname} -> {os.path.basename(out_p)}")
                converted += 1
            except Exception as exc:
                self.log.appendPlainText(f"[FAIL] {fname}: {exc}")
        self.log.appendPlainText(f"\nCompleted: {converted} file(s) converted to .{fmt}.")


class CitationManagerDialog(QDialog):
    """Structured Academic Citation & BibTeX Studio (APA, IEEE, MLA, Chicago, Harvard)."""

    def __init__(self, doc: WordDocumentModel, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.doc = doc
        self.in_text_html = ""
        self.inserted_bib = False
        self.mutated = False
        self.setWindowTitle("Citation & Bibliography Studio (APA / IEEE / MLA / Chicago / Harvard)")
        self.resize(700, 500)
        lay = QVBoxLayout(self)

        top = QHBoxLayout()
        top.addWidget(QLabel("<b>Citation Style:</b>"))
        self.cmb_style = QComboBox()
        self.cmb_style.setMinimumWidth(120)
        for st in ("APA", "IEEE", "MLA", "Chicago", "Harvard"):
            self.cmb_style.addItem(st, st)
        self.cmb_style.view().setMinimumWidth(140)
        apply_combo_theme(self.cmb_style, str(getattr(parent, "theme_id", "obsidian_pro")))
        idx_st = self.cmb_style.findText(doc.citation_style or "APA", Qt.MatchFlag.MatchFixedString)
        if idx_st >= 0:
            self.cmb_style.setCurrentIndex(idx_st)
        self.cmb_style.currentTextChanged.connect(self._update_preview)
        top.addWidget(self.cmb_style)

        b_bib_file = QPushButton("Import .bib File...")
        b_bib_file.clicked.connect(self._import_bib_file)
        b_bib_paste = QPushButton("Paste BibTeX...")
        b_bib_paste.clicked.connect(self._paste_bibtex)
        top.addStretch(1)
        top.addWidget(b_bib_file)
        top.addWidget(b_bib_paste)
        lay.addLayout(top)

        form = QFormLayout()
        self.ed_author = QLineEdit()
        self.ed_author.setPlaceholderText("e.g. Santoso, B., & Wijaya, R.")
        self.ed_year = QLineEdit("2025")
        self.ed_title = QLineEdit()
        self.ed_title.setPlaceholderText("Journal article, book, or thesis title")
        self.ed_source = QLineEdit()
        self.ed_source.setPlaceholderText("Journal / Conference / Publisher / University")
        self.ed_vol = QLineEdit()
        self.ed_vol.setPlaceholderText("Vol(Issue), e.g. 14(2)")
        self.ed_pages = QLineEdit()
        self.ed_pages.setPlaceholderText("e.g. 45-58")
        self.ed_doi = QLineEdit()
        self.ed_doi.setPlaceholderText("DOI or https://...")
        for ed in (self.ed_author, self.ed_year, self.ed_title, self.ed_source, self.ed_vol, self.ed_pages, self.ed_doi):
            ed.textChanged.connect(self._update_preview)
        form.addRow("Author(s):", self.ed_author)
        row_yt = QHBoxLayout()
        row_yt.addWidget(self.ed_year, 1)
        row_yt.addWidget(QLabel("Vol:"))
        row_yt.addWidget(self.ed_vol, 1)
        row_yt.addWidget(QLabel("Pages:"))
        row_yt.addWidget(self.ed_pages, 1)
        form.addRow("Year / Vol / Pages:", row_yt)
        form.addRow("Title:", self.ed_title)
        form.addRow("Source / Journal:", self.ed_source)
        form.addRow("DOI / URL:", self.ed_doi)
        lay.addLayout(form)

        self.lbl_preview = QLabel()
        self.lbl_preview.setWordWrap(True)
        lay.addWidget(self.lbl_preview)

        act_row = QHBoxLayout()
        b_ins = QPushButton("Add Source && Insert In-Text Citation")
        b_ins.setObjectName("wordPrimary")
        b_ins.clicked.connect(self._add_and_insert)
        b_add_only = QPushButton("Add to Reference List Only")
        b_add_only.clicked.connect(self._add_only)
        act_row.addWidget(b_ins)
        act_row.addWidget(b_add_only)
        act_row.addStretch(1)
        lay.addLayout(act_row)

        lay.addWidget(QLabel("<b>Registered References (Daftar Pustaka):</b>"))
        self.lst = QListWidget()
        lay.addWidget(self.lst, 1)

        bot = QHBoxLayout()
        b_del = QPushButton("Remove Selected")
        b_del.clicked.connect(self._remove_selected)
        b_bib_ins = QPushButton("Generate / Append Daftar Pustaka to Doc")
        b_bib_ins.setObjectName("wordPrimary")
        b_bib_ins.clicked.connect(self._append_bib)
        b_cls = QPushButton("Close")
        b_cls.clicked.connect(self.accept)
        bot.addWidget(b_del)
        bot.addStretch(1)
        bot.addWidget(b_bib_ins)
        bot.addWidget(b_cls)
        lay.addLayout(bot)

        self._refresh_list()
        self._update_preview()

    def _entry_dict(self) -> Dict[str, str]:
        return {
            "author": self.ed_author.text().strip(),
            "year": self.ed_year.text().strip(),
            "title": self.ed_title.text().strip(),
            "journal": self.ed_source.text().strip(),
            "volume": self.ed_vol.text().strip(),
            "pages": self.ed_pages.text().strip(),
            "doi": self.ed_doi.text().strip(),
        }

    def _update_preview(self) -> None:
        style = self.cmb_style.currentText()
        idx_num = len(self.doc.citations) + 1
        in_t, bib = format_citation_entry(self._entry_dict(), style=style, index_num=idx_num)
        self.lbl_preview.setText(f"<b>Preview ({style}):</b> In-text: <code>{html.escape(in_t)}</code><br/>Bib: {html.escape(bib)}")

    def _refresh_list(self) -> None:
        self.lst.clear()
        for c in self.doc.citations:
            self.lst.addItem(c)

    def _add_only(self) -> None:
        if not (self.ed_author.text().strip() or self.ed_title.text().strip()):
            QMessageBox.warning(self, "Citation Studio", "Enter Author or Title first.")
            return
        style = self.cmb_style.currentText()
        self.doc.push_undo()
        self.doc.citation_style = style
        _, bib = format_citation_entry(self._entry_dict(), style=style, index_num=len(self.doc.citations) + 1)
        if bib not in self.doc.citations:
            self.doc.citations.append(bib)
        self.doc.is_dirty = True
        self.mutated = True
        self._refresh_list()
        self._update_preview()

    def _add_and_insert(self) -> None:
        if not (self.ed_author.text().strip() or self.ed_title.text().strip()):
            QMessageBox.warning(self, "Citation Studio", "Enter Author or Title first.")
            return
        style = self.cmb_style.currentText()
        self.doc.push_undo()
        self.doc.citation_style = style
        idx_num = len(self.doc.citations) + 1
        in_t, bib = format_citation_entry(self._entry_dict(), style=style, index_num=idx_num)
        if bib not in self.doc.citations:
            self.doc.citations.append(bib)
        self.doc.is_dirty = True
        self.mutated = True
        self.in_text_html = html.escape(in_t)
        self.accept()

    def _remove_selected(self) -> None:
        r = self.lst.currentRow()
        if 0 <= r < len(self.doc.citations):
            self.doc.push_undo()
            self.doc.citations.pop(r)
            self.doc.is_dirty = True
            self.mutated = True
            self._refresh_list()

    def _import_bib_file(self) -> None:
        fp, _ = QFileDialog.getOpenFileName(self, "Import BibTeX (.bib)", "", "BibTeX Files (*.bib *.txt)")
        if not fp:
            return
        with open(fp, "r", encoding="utf-8", errors="ignore") as f:
            self._ingest_bibtex(f.read())

    def _paste_bibtex(self) -> None:
        dlg = QDialog(self)
        dlg.setWindowTitle("Paste BibTeX Entries (@article, @book, ...)")
        dlg.resize(480, 260)
        vl = QVBoxLayout(dlg)
        ed = QPlainTextEdit()
        ed.setPlaceholderText('@article{key2025,\n  author={Santoso, B. and Wijaya, R.},\n  title={Automated Thesis Formatting},\n  journal={Journal of Informatics},\n  year={2025}\n}')
        vl.addWidget(ed, 1)
        b_ok = QPushButton("Import Entries")
        b_ok.setObjectName("wordPrimary")
        b_ok.clicked.connect(dlg.accept)
        vl.addWidget(b_ok, alignment=Qt.AlignmentFlag.AlignRight)
        if dlg.exec() == QDialog.DialogCode.Accepted:
            self._ingest_bibtex(ed.toPlainText())

    def _ingest_bibtex(self, raw_bib: str) -> None:
        parsed = parse_bibtex_entries(raw_bib)
        if not parsed:
            QMessageBox.information(self, "BibTeX Import", "No valid @article/@book BibTeX entries detected.")
            return
        style = self.cmb_style.currentText()
        self.doc.push_undo()
        self.doc.citation_style = style
        added = 0
        for ent in parsed:
            _, bib = format_citation_entry(ent, style=style, index_num=len(self.doc.citations) + 1)
            if bib not in self.doc.citations:
                self.doc.citations.append(bib)
                added += 1
        self.doc.is_dirty = True
        self.mutated = True
        self._refresh_list()
        self._update_preview()
        QMessageBox.information(self, "BibTeX Import", f"Imported {added} reference(s) in {style} format.")

    def _append_bib(self) -> None:
        self.doc.push_undo()
        self.doc.citation_style = self.cmb_style.currentText()
        self.doc.body_html = extract_body_inner_html(self.doc.body_html) + "\n" + self.doc.generate_bibliography_html()
        self.doc.is_dirty = True
        self.mutated = True
        self.inserted_bib = True
        self.accept()
