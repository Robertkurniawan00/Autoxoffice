"""
AutoXword Rich Document Canvas, Horizontal Margin Ruler, Page Sheet View & Read Mode.
Provides real rich-text WYSIWYG editing inside an authentic Microsoft Word paper surface
with Header/Footer strips, Diagonal Watermark preview, Format Painter, Zoom, and Styles.
"""

from __future__ import annotations
import html as _html
from typing import Any, Optional

from PySide6.QtCore import QRectF, Qt, Signal
from PySide6.QtGui import (
    QColor, QContextMenuEvent, QFont, QPainter, QPaintEvent, QPen, QTextBlockFormat,
    QTextCharFormat, QTextCursor, QTextListFormat, QTextOption, QTextTableFormat,
)
from PySide6.QtWidgets import (
    QFrame, QHBoxLayout, QInputDialog, QLabel, QPushButton, QScrollArea, QSizePolicy,
    QTextBrowser, QTextEdit, QVBoxLayout, QWidget,
)

from engine.doc_model import WordDocumentModel
from .word_styles import get_theme_tokens


class HorizontalRulerBar(QWidget):
    """Word-style horizontal measurement ruler synchronized to page width & margins."""

    def __init__(self, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setFixedHeight(22)
        self.theme_id = "obsidian_pro"
        self.page_px_w = 720
        self.margin_l_ratio = 0.12
        self.margin_r_ratio = 0.12

    def set_metrics(self, page_px_w: int, ml_mm: float, mr_mm: float, total_mm: float) -> None:
        self.page_px_w = max(200, page_px_w)
        self.margin_l_ratio = max(0.02, min(0.35, ml_mm / max(50.0, total_mm)))
        self.margin_r_ratio = max(0.02, min(0.35, mr_mm / max(50.0, total_mm)))
        self.update()

    def apply_theme(self, theme_id: str) -> None:
        self.theme_id = theme_id
        self.update()

    def paintEvent(self, event: QPaintEvent) -> None:
        super().paintEvent(event)
        t = get_theme_tokens(self.theme_id)
        p = QPainter(self)
        p.fillRect(self.rect(), QColor(t["ruler_bg"]))

        w = self.width()
        pw = min(self.page_px_w, w - 16)
        x0 = max(8, (w - pw) // 2)
        ml_w = int(pw * self.margin_l_ratio)
        mr_w = int(pw * self.margin_r_ratio)

        # Active writable strip vs margin zones
        p.fillRect(x0 + ml_w, 3, max(40, pw - ml_w - mr_w), 16, QColor(t["input_bg"]))
        p.setPen(QPen(QColor(t["ruler_fg"]), 1))
        p.setFont(QFont("Segoe UI", 7))

        # Draw 0.5 cm / inch style ticks
        steps = 20
        for i in range(steps + 1):
            tx = x0 + int((pw * i) / steps)
            tick_h = 8 if i % 2 == 0 else 4
            p.drawLine(tx, 19 - tick_h, tx, 19)
            if i % 2 == 0 and i > 0 and i < steps:
                p.drawText(tx - 8, 2, 18, 10, Qt.AlignmentFlag.AlignCenter, str(i // 2))
        p.end()


class RichPaperTextEdit(QTextEdit):
    """Word paper surface QTextEdit with watermark overlay & Format Painter click application."""

    formatPainterApplied = Signal()

    def __init__(self, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.watermark_text = ""
        self.show_gridlines = False
        self.format_painter_char_fmt: Optional[QTextCharFormat] = None
        self.setFrameShape(QFrame.Shape.NoFrame)
        self.setAcceptRichText(True)
        self.setTabStopDistance(32.0)

    def set_formatting_marks(self, visible: bool) -> None:
        opt = self.document().defaultTextOption()
        flags = opt.flags()
        if visible:
            flags |= QTextOption.Flag.ShowTabsAndSpaces | QTextOption.Flag.ShowLineAndParagraphSeparators
        else:
            flags &= ~(QTextOption.Flag.ShowTabsAndSpaces | QTextOption.Flag.ShowLineAndParagraphSeparators)
        opt.setFlags(flags)
        self.document().setDefaultTextOption(opt)

    def paintEvent(self, event) -> None:
        super().paintEvent(event)
        rect = self.viewport().rect()
        if self.show_gridlines:
            gp = QPainter(self.viewport())
            gp.setPen(QPen(QColor(148, 163, 184, 38), 1))
            for gx in range(0, rect.width(), 24):
                gp.drawLine(gx, 0, gx, rect.height())
            for gy in range(0, rect.height(), 24):
                gp.drawLine(0, gy, rect.width(), gy)
            gp.end()
        if self.watermark_text:
            p = QPainter(self.viewport())
            p.setRenderHint(QPainter.RenderHint.Antialiasing, True)
            p.setPen(QColor(148, 163, 184, 48))
            p.setFont(QFont("Segoe UI", 36, QFont.Weight.Bold))
            p.translate(rect.width() / 2.0, rect.height() / 2.0)
            p.rotate(-32.0)
            p.drawText(QRectF(-260, -50, 520, 100), Qt.AlignmentFlag.AlignCenter, self.watermark_text)
            p.end()

    def mouseReleaseEvent(self, event) -> None:
        super().mouseReleaseEvent(event)
        if self.format_painter_char_fmt is not None:
            cur = self.textCursor()
            if cur.hasSelection():
                cur.mergeCharFormat(self.format_painter_char_fmt)
            else:
                self.setCurrentCharFormat(self.format_painter_char_fmt)
            self.format_painter_char_fmt = None
            self.viewport().setCursor(Qt.CursorShape.IBeamCursor)
            self.formatPainterApplied.emit()

    def contextMenuEvent(self, event: QContextMenuEvent) -> None:
        menu = self.createStandardContextMenu()
        menu.addSeparator()
        act_b = menu.addAction("Bold (Ctrl+B)")
        act_i = menu.addAction("Italic (Ctrl+I)")
        act_u = menu.addAction("Underline (Ctrl+U)")
        act_clr = menu.addAction("Clear Formatting")
        menu.addSeparator()
        act_img_w = menu.addAction("Resize Image / Alt Text...")
        cf = self.textCursor().charFormat()
        is_img = cf.isImageFormat()
        act_img_w.setVisible(is_img)
        chosen = menu.exec(event.globalPos())
        if chosen == act_b:
            f = QTextCharFormat()
            f.setFontWeight(QFont.Weight.Normal if cf.fontWeight() >= QFont.Weight.Bold else QFont.Weight.Bold)
            self.mergeCurrentCharFormat(f)
        elif chosen == act_i:
            f = QTextCharFormat()
            f.setFontItalic(not cf.fontItalic())
            self.mergeCurrentCharFormat(f)
        elif chosen == act_u:
            f = QTextCharFormat()
            f.setFontUnderline(not cf.fontUnderline())
            self.mergeCurrentCharFormat(f)
        elif chosen == act_clr:
            cur = self.textCursor()
            pf = QTextCharFormat()
            pf.setFontPointSize(11.0)
            pf.setFontWeight(QFont.Weight.Normal)
            pf.setFontItalic(False)
            pf.setFontUnderline(False)
            cur.setCharFormat(pf)
            self.setCurrentCharFormat(pf)
        elif chosen == act_img_w and is_img:
            img_fmt = cf.toImageFormat()
            w_val, ok = QInputDialog.getInt(self, "Image Width", "Display width (px):", max(60, int(img_fmt.width() or 380)), 60, 1200)
            if ok:
                img_fmt.setWidth(float(w_val))
                cur = self.textCursor()
                cur.mergeCharFormat(img_fmt)


class WordStageContainer(QScrollArea):
    """Centered Microsoft Word Print Layout / Web Layout stage with Ruler, Header & Footer strips."""

    contentEdited = Signal()
    cursorStateChanged = Signal()

    def __init__(self, doc: WordDocumentModel, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.doc = doc
        self.theme_id = "obsidian_pro"
        self.zoom_pct = 100
        self.web_layout_mode = False
        self.dark_canvas_mode = False
        self._syncing = False

        self.setWidgetResizable(True)
        self.setAlignment(Qt.AlignmentFlag.AlignHCenter)

        outer = QWidget()
        self.setWidget(outer)
        olay = QVBoxLayout(outer)
        olay.setContentsMargins(16, 8, 16, 20)
        olay.setSpacing(6)

        self.ruler = HorizontalRulerBar()
        olay.addWidget(self.ruler)

        self.paper_wrap = QFrame()
        self.paper_wrap.setObjectName("WordPaperFrame")
        play = QVBoxLayout(self.paper_wrap)
        play.setContentsMargins(0, 0, 0, 0)
        play.setSpacing(0)

        self.lbl_header_band = QLabel("")
        self.lbl_header_band.setAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
        self.lbl_header_band.setStyleSheet("color:#64748B; font-size:8.5pt; padding:6px 28px 2px 28px;")
        play.addWidget(self.lbl_header_band)

        self.editor = RichPaperTextEdit()
        self.editor.setMinimumHeight(620)
        self.editor.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Expanding)
        self.editor.textChanged.connect(self._on_text_changed)
        self.editor.cursorPositionChanged.connect(self.cursorStateChanged.emit)
        play.addWidget(self.editor, 1)

        self.lbl_footer_band = QLabel("")
        self.lbl_footer_band.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.lbl_footer_band.setStyleSheet("color:#64748B; font-size:8.5pt; padding:4px 28px 8px 28px;")
        play.addWidget(self.lbl_footer_band)

        olay.addWidget(self.paper_wrap, 1, Qt.AlignmentFlag.AlignHCenter)
        self.apply_theme("obsidian_pro")
        self.load_from_model()

    def apply_theme(self, theme_id: str) -> None:
        self.theme_id = theme_id
        t = get_theme_tokens(theme_id)
        self.ruler.apply_theme(theme_id)
        self.setStyleSheet(f"QScrollArea {{ background: {t['paper_desk']}; border: none; }}")
        self.widget().setStyleSheet(f"background: {t['paper_desk']};")
        self._apply_paper_look()

    def _apply_paper_look(self) -> None:
        sec = self.doc.section
        if self.dark_canvas_mode:
            bg, fg = "#1E293B", "#F1F5F9"
            brd = "#334155"
        else:
            bg = sec.page_color or "#FFFFFF"
            fg = self.doc.doc_theme.text_color or "#1F2937"
            brd = "#CBD5E1"
        b_style = "1px solid " + brd
        if sec.page_border == "thin":
            b_style = "2px solid #475569"
        elif sec.page_border == "double":
            b_style = "4px double #185ABD"
        elif sec.page_border == "accent":
            b_style = f"3px solid {self.doc.doc_theme.accent_color}"
        self.paper_wrap.setStyleSheet(
            f"QFrame#WordPaperFrame {{ background:{bg}; border:{b_style}; border-radius:3px; }}"
        )
        self.editor.setStyleSheet(
            f"QTextEdit {{ background:{bg}; color:{fg}; border:none; selection-background-color:#2563EB; selection-color:#FFFFFF; }}"
        )

    def sync_page_geometry(self) -> None:
        sec = self.doc.section
        pw_mm, _ph_mm = sec.page_dimensions_mm()
        scale = self.zoom_pct / 100.0
        avail_w = max(460, self.viewport().width() - 32)
        if self.web_layout_mode:
            target_w = avail_w
        else:
            raw_w = int(round(pw_mm * 3.15 * scale))
            target_w = min(raw_w, avail_w) if self.zoom_pct <= 105 else raw_w
        self.paper_wrap.setFixedWidth(target_w)
        ml = max(14, int(round(sec.margin_left_mm * 1.4 * scale)))
        mr = max(14, int(round(sec.margin_right_mm * 1.4 * scale)))
        mt = max(10, int(round(sec.margin_top_mm * 0.9 * scale)))
        mb = max(10, int(round(sec.margin_bottom_mm * 0.9 * scale)))
        self.editor.setViewportMargins(ml, mt, mr, mb)
        self.ruler.set_metrics(target_w, sec.margin_left_mm, sec.margin_right_mm, pw_mm)
        self.editor.watermark_text = sec.watermark or ""

        self.lbl_header_band.setVisible(bool(sec.header_text) and not self.web_layout_mode)
        self.lbl_header_band.setText(sec.header_text)
        ftr_parts = [p for p in (sec.footer_text, "Page 1" if sec.show_page_numbers else "") if p]
        self.lbl_footer_band.setVisible(bool(ftr_parts) and not self.web_layout_mode)
        self.lbl_footer_band.setText("  |  ".join(ftr_parts))
        self._apply_paper_look()

    def load_from_model(self) -> None:
        self._syncing = True
        v_pos = self.editor.verticalScrollBar().value()
        cur_pos = self.editor.textCursor().position()
        self.editor.setHtml(self.doc.body_html or "<p></p>")
        self.editor.setReadOnly(self.doc.read_only_protected)
        max_pos = max(0, self.editor.document().characterCount() - 1)
        cur = self.editor.textCursor()
        cur.setPosition(min(cur_pos, max_pos))
        self.editor.setTextCursor(cur)
        self.editor.verticalScrollBar().setValue(v_pos)
        self.sync_page_geometry()
        self._syncing = False

    def fit_width(self) -> int:
        pw_mm, _ = self.doc.section.page_dimensions_mm()
        avail_w = max(460, self.viewport().width() - 40)
        fit_pct = max(60, min(200, int(round((avail_w / max(100.0, pw_mm * 3.15)) * 100.0))))
        self.set_zoom_pct(fit_pct)
        return self.zoom_pct

    def flush_to_model(self) -> None:
        self.doc.body_html = self.editor.toHtml()

    def _on_text_changed(self) -> None:
        if self._syncing:
            return
        self.doc.body_html = self.editor.toHtml()
        self.doc.is_dirty = True
        self.contentEdited.emit()

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        self.sync_page_geometry()

    def set_zoom_pct(self, pct: int) -> None:
        clamped = max(60, min(200, int(pct)))
        if clamped == self.zoom_pct:
            return
        delta_steps = round((clamped - self.zoom_pct) / 10.0)
        self.zoom_pct = clamped
        if delta_steps > 0:
            self.editor.zoomIn(delta_steps)
        elif delta_steps < 0:
            self.editor.zoomOut(-delta_steps)
        self.sync_page_geometry()

    # ---------- Rich Text Formatting Actions ----------
    def apply_char_format(self, **kwargs: Any) -> None:
        fmt = QTextCharFormat()
        cur = self.editor.textCursor()
        existing = cur.charFormat()
        if "toggle_bold" in kwargs:
            fmt.setFontWeight(QFont.Weight.Normal if existing.fontWeight() >= QFont.Weight.Bold else QFont.Weight.Bold)
        if "toggle_italic" in kwargs:
            fmt.setFontItalic(not existing.fontItalic())
        if "toggle_underline" in kwargs:
            fmt.setFontUnderline(not existing.fontUnderline())
        if "toggle_strike" in kwargs:
            fmt.setFontStrikeOut(not existing.fontStrikeOut())
        if "toggle_sub" in kwargs:
            fmt.setVerticalAlignment(
                QTextCharFormat.VerticalAlignment.AlignNormal
                if existing.verticalAlignment() == QTextCharFormat.VerticalAlignment.AlignSubScript
                else QTextCharFormat.VerticalAlignment.AlignSubScript
            )
        if "toggle_super" in kwargs:
            fmt.setVerticalAlignment(
                QTextCharFormat.VerticalAlignment.AlignNormal
                if existing.verticalAlignment() == QTextCharFormat.VerticalAlignment.AlignSuperScript
                else QTextCharFormat.VerticalAlignment.AlignSuperScript
            )
        if "font_family" in kwargs:
            fmt.setFontFamilies([str(kwargs["font_family"])])
        if "font_size" in kwargs:
            fmt.setFontPointSize(float(kwargs["font_size"]))
        if "color" in kwargs:
            fmt.setForeground(QColor(str(kwargs["color"])))
        if "highlight" in kwargs:
            hc = str(kwargs["highlight"])
            fmt.setBackground(QColor(hc) if hc != "transparent" else QColor(0, 0, 0, 0))
        cur.mergeCharFormat(fmt)
        self.editor.mergeCurrentCharFormat(fmt)

    def clear_selection_formatting(self) -> None:
        cur = self.editor.textCursor()
        plain_fmt = QTextCharFormat()
        plain_fmt.setFontFamilies([self.doc.doc_theme.font_body])
        plain_fmt.setFontPointSize(11.0)
        plain_fmt.setFontWeight(QFont.Weight.Normal)
        plain_fmt.setFontItalic(False)
        plain_fmt.setFontUnderline(False)
        plain_fmt.setFontStrikeOut(False)
        plain_fmt.setVerticalAlignment(QTextCharFormat.VerticalAlignment.AlignNormal)
        cur.setCharFormat(plain_fmt)
        self.editor.setCurrentCharFormat(plain_fmt)

    def apply_paragraph_align(self, align: str) -> None:
        amap = {
            "left": Qt.AlignmentFlag.AlignLeft,
            "center": Qt.AlignmentFlag.AlignHCenter,
            "right": Qt.AlignmentFlag.AlignRight,
            "justify": Qt.AlignmentFlag.AlignJustify,
        }
        self.editor.setAlignment(amap.get(align, Qt.AlignmentFlag.AlignLeft))

    def apply_list(self, ordered: bool = False) -> None:
        cur = self.editor.textCursor()
        if cur.currentList() is not None:
            bf = QTextBlockFormat()
            bf.setIndent(0)
            cur.setBlockFormat(bf)
        else:
            lf = QTextListFormat()
            lf.setStyle(QTextListFormat.Style.ListDecimal if ordered else QTextListFormat.Style.ListDisc)
            cur.createList(lf)

    def step_indent(self, delta: int) -> None:
        cur = self.editor.textCursor()
        bf = cur.blockFormat()
        bf.setIndent(max(0, min(6, bf.indent() + delta)))
        cur.setBlockFormat(bf)

    def apply_line_spacing(self, mult: float) -> None:
        self.doc.section.line_spacing = mult
        cur = self.editor.textCursor()
        cur.select(QTextCursor.SelectionType.Document)
        bf = cur.blockFormat()
        bf.setLineHeight(mult * 100.0, QTextBlockFormat.LineHeightTypes.ProportionalHeight.value)
        cur.mergeBlockFormat(bf)

    def apply_named_style(self, style_id: str) -> None:
        cur = self.editor.textCursor()
        th = self.doc.doc_theme
        cf = QTextCharFormat()
        if style_id == "title":
            cf.setFontPointSize(22.0)
            cf.setFontWeight(QFont.Weight.Bold)
            cf.setForeground(QColor(th.heading_color))
        elif style_id == "subtitle":
            cf.setFontPointSize(13.0)
            cf.setFontItalic(True)
            cf.setForeground(QColor("#64748B"))
        elif style_id == "h1":
            cf.setFontPointSize(17.0)
            cf.setFontWeight(QFont.Weight.Bold)
            cf.setForeground(QColor(th.heading_color))
        elif style_id == "h2":
            cf.setFontPointSize(14.0)
            cf.setFontWeight(QFont.Weight.Bold)
            cf.setForeground(QColor(th.accent_color))
        elif style_id == "h3":
            cf.setFontPointSize(12.0)
            cf.setFontWeight(QFont.Weight.Bold)
            cf.setForeground(QColor(th.text_color))
        elif style_id == "quote":
            cf.setFontItalic(True)
            cf.setForeground(QColor(th.accent_color))
        elif style_id == "intense_quote":
            cf.setFontItalic(True)
            cf.setFontWeight(QFont.Weight.Bold)
            cf.setFontPointSize(12.0)
            cf.setForeground(QColor(th.heading_color))
        elif style_id == "code":
            cf.setFontFamilies(["Consolas"])
            cf.setFontPointSize(10.0)
            cf.setBackground(QColor("#F1F5F9"))
            cf.setForeground(QColor("#0F172A"))
        elif style_id == "no_spacing":
            bf = cur.blockFormat()
            bf.setBottomMargin(0.0)
            bf.setTopMargin(0.0)
            cur.setBlockFormat(bf)
            cf.setFontPointSize(11.0)
            cf.setFontWeight(QFont.Weight.Normal)
            cf.setForeground(QColor(th.text_color))
        else:
            cf.setFontPointSize(11.0)
            cf.setFontWeight(QFont.Weight.Normal)
            cf.setFontItalic(False)
            cf.setForeground(QColor(th.text_color))
        cur.mergeCharFormat(cf)
        self.editor.mergeCurrentCharFormat(cf)
        # Also mark HTML heading level when inserting H1/H2/H3 on current block
        if style_id in ("h1", "h2", "h3"):
            lvl = int(style_id[1])
            txt = cur.block().text().strip() or f"Heading {lvl}"
            cur.select(QTextCursor.SelectionType.BlockUnderCursor)
            cur.insertHtml(f'<h{lvl} style="color:{th.heading_color};">{_html.escape(txt)}</h{lvl}>')

    def apply_paragraph_shading(self, color_hex: str) -> None:
        cur = self.editor.textCursor()
        bf = cur.blockFormat()
        bf.setBackground(QColor(color_hex) if color_hex != "transparent" else QColor(0, 0, 0, 0))
        cur.mergeBlockFormat(bf)

    def apply_space_after(self, pts: float) -> None:
        cur = self.editor.textCursor()
        bf = cur.blockFormat()
        bf.setBottomMargin(max(0.0, float(pts)))
        cur.mergeBlockFormat(bf)

    def sort_selected_paragraphs(self, descending: bool = False) -> bool:
        cur = self.editor.textCursor()
        txt = cur.selectedText()
        if not txt or "\u2029" not in txt:
            return False
        lines = [ln for ln in txt.split("\u2029")]
        lines.sort(key=str.lower, reverse=descending)
        cur.insertText("\n".join(lines))
        return True

    def apply_drop_cap_to_current_paragraph(self) -> bool:
        cur = self.editor.textCursor()
        blk_txt = cur.block().text().strip()
        if len(blk_txt) < 2:
            return False
        first_ch = blk_txt[0]
        rest = blk_txt[1:]
        th = self.doc.doc_theme
        cur.select(QTextCursor.SelectionType.BlockUnderCursor)
        cur.insertHtml(
            f'<p><span style="font-size:28pt; font-weight:bold; color:{th.heading_color};">{_html.escape(first_ch)}</span>'
            f'{_html.escape(rest)}</p>'
        )
        return True

    def table_edit_action(self, action: str) -> bool:
        cur = self.editor.textCursor()
        tbl = cur.currentTable()
        if tbl is None:
            return False
        cell = tbl.cellAt(cur)
        r, c = cell.row(), cell.column()
        if action == "add_row":
            tbl.insertRows(r + 1, 1)
            return True
        if action == "add_col":
            tbl.insertColumns(c + 1, 1)
            return True
        if action == "del_row" and tbl.rows() > 1:
            tbl.removeRows(r, 1)
            return True
        if action == "del_col" and tbl.columns() > 1:
            tbl.removeColumns(c, 1)
            return True
        return False

    def insert_table_at_cursor(self, rows: int, cols: int) -> None:
        cur = self.editor.textCursor()
        tf = QTextTableFormat()
        tf.setBorder(1.0)
        tf.setCellPadding(5.0)
        tf.setCellSpacing(0.0)
        cur.insertTable(max(1, rows), max(1, cols), tf)

    def insert_html_at_cursor(self, snippet: str) -> None:
        self.editor.textCursor().insertHtml(snippet)

    def scroll_to_heading_text(self, heading_text: str) -> bool:
        cur = self.editor.document().find(heading_text)
        if not cur.isNull():
            self.editor.setTextCursor(cur)
            self.editor.ensureCursorVisible()
            return True
        return False


class ReadModeWidget(QWidget):
    """Clean distraction-free Read Mode view matching Microsoft Word Read Mode."""

    backToEdit = Signal()

    def __init__(self, doc: WordDocumentModel, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.doc = doc
        lay = QVBoxLayout(self)
        lay.setContentsMargins(20, 12, 20, 12)
        lay.setSpacing(8)

        hdr = QHBoxLayout()
        self.lbl_title = QLabel("Read Mode")
        self.lbl_title.setStyleSheet("font-weight:700; font-size:13px;")
        btn_back = QPushButton("Return to Print Layout")
        btn_back.setObjectName("wordPrimary")
        btn_back.clicked.connect(self.backToEdit.emit)
        hdr.addWidget(self.lbl_title)
        hdr.addStretch(1)
        hdr.addWidget(btn_back)
        lay.addLayout(hdr)

        self.browser = QTextBrowser()
        self.browser.setOpenExternalLinks(True)
        lay.addWidget(self.browser, 1)

    def apply_theme(self, theme_id: str) -> None:
        t = get_theme_tokens(theme_id)
        self.setStyleSheet(f"background:{t['stage_bg']}; color:{t['win_fg']};")
        self.browser.setStyleSheet(
            f"QTextBrowser {{ background:#FFFFFF; color:#0F172A; padding:28px 48px; border:1px solid {t['pane_border']}; border-radius:6px; }}"
        )

    def refresh(self) -> None:
        self.lbl_title.setText(f"Read Mode — {self.doc.title}")
        self.browser.setHtml(self.doc.body_html or "<p></p>")
