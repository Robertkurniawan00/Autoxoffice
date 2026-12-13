"""
AutoXsheet Interactive Worksheet Canvas:
- Custom ExcelHeaderView with green active row/col indicator & 2px inner bar
- Custom ExcelCellDelegate rendering real cell borders (thin & accounting double-bottom),
  error corner triangles, and clean light selection tints
- Custom ExcelGridView with 2px #107C41 selection border, bottom-right Fill Handle,
  Trace Precedents/Dependents blue/purple arrows & dots, Range Picker mode,
  right-click automation menu, and crisp inline cell editor.
"""

from __future__ import annotations
import re
import math
from typing import Any, Callable, Dict, List, Optional, Set, Tuple
from PySide6.QtCore import QEvent, QPoint, QPointF, QRect, QTimer, Qt, Signal
from PySide6.QtGui import QColor, QFont, QKeyEvent, QMouseEvent, QPainter, QPainterPath, QPen
from PySide6.QtWidgets import (
    QAbstractButton, QAbstractItemView, QComboBox, QHeaderView, QLineEdit, QMenu, QStyle,
    QStyleOptionViewItem, QStyledItemDelegate, QTableView, QTableWidget, QTableWidgetItem, QToolTip, QWidget
)
from openpyxl.utils import get_column_letter

from .excel_styles import get_theme_tokens, is_dark_theme, resolve_theme_key


ROLE_NUM_VALUE = Qt.ItemDataRole.UserRole + 1
ROLE_BORDER_SPEC = Qt.ItemDataRole.UserRole + 2  # (thin, top, bottom_mode, left, right)
ROLE_ERROR_TEXT = Qt.ItemDataRole.UserRole + 3
ROLE_DATABAR = Qt.ItemDataRole.UserRole + 4      # (frac: float, hex_color: str)
ROLE_DROPDOWN = Qt.ItemDataRole.UserRole + 5     # List[str]
ROLE_SPARKLINE = Qt.ItemDataRole.UserRole + 6    # (kind: str, values: List[float], hex_color: str)
ROLE_COMMENT = Qt.ItemDataRole.UserRole + 7      # str

INK_TOOL_SPECS = {
    "pen_black": ("#111827", 2.4, 255),
    "pen_red": ("#DC2626", 2.4, 255),
    "pen_pencil": ("#4B5563", 1.8, 210),
    "highlighter": ("#FACC15", 13.0, 95),
    "pen_blue": ("#2563EB", 2.8, 255),
    "pen_green": ("#107C41", 2.8, 255),
}


class ExcelHeaderView(QHeaderView):
    """Column/Row header styled 1:1 like Microsoft Excel 2024 with active green highlight & AutoFilter."""

    filterBadgeClicked = Signal(int)

    def __init__(self, orientation: Qt.Orientation, parent: Optional[QWidget] = None):
        super().__init__(orientation, parent)
        self.active_indices: Set[int] = set()
        self.autofilter_cols: Set[int] = set()
        self.theme_name: str = "obsidian_pro"
        self.setSectionsClickable(True)
        self.setHighlightSections(False)
        self.setDefaultAlignment(Qt.AlignmentFlag.AlignCenter)

    def set_theme(self, theme_name: str) -> None:
        self.theme_name = theme_name
        self.viewport().update()

    def set_active_range(self, start: int, end: int) -> None:
        self.active_indices = set(range(min(start, end), max(start, end) + 1))
        self.viewport().update()

    def mousePressEvent(self, event: QMouseEvent) -> None:
        if (
            self.orientation() == Qt.Orientation.Horizontal
            and self.autofilter_cols
            and event.button() == Qt.MouseButton.LeftButton
        ):
            idx = self.logicalIndexAt(event.position().toPoint())
            if idx >= 0 and (idx + 1) in self.autofilter_cols:
                sec_x = self.sectionViewportPosition(idx)
                sec_w = self.sectionSize(idx)
                if event.position().toPoint().x() >= sec_x + sec_w - 18:
                    self.filterBadgeClicked.emit(idx + 1)
                    return
        super().mousePressEvent(event)

    def paintSection(self, painter: QPainter, rect: QRect, logicalIndex: int) -> None:
        painter.save()
        t = get_theme_tokens(self.theme_name)
        is_active = logicalIndex in self.active_indices
        bg = QColor(t["grid_hdr_active_bg"]) if is_active else QColor(t["grid_hdr_bg"])
        painter.fillRect(rect, bg)

        painter.setPen(QPen(QColor(t["grid_hdr_line"]), 1))
        if self.orientation() == Qt.Orientation.Horizontal:
            painter.drawLine(rect.right(), rect.top(), rect.right(), rect.bottom())
            painter.drawLine(rect.left(), rect.bottom(), rect.right(), rect.bottom())
        else:
            painter.drawLine(rect.left(), rect.bottom(), rect.right(), rect.bottom())
            painter.drawLine(rect.right(), rect.top(), rect.right(), rect.bottom())

        if is_active:
            painter.setPen(QPen(QColor(t["accent"]), 2))
            if self.orientation() == Qt.Orientation.Horizontal:
                painter.drawLine(rect.left(), rect.bottom() - 1, rect.right(), rect.bottom() - 1)
            else:
                painter.drawLine(rect.right() - 1, rect.top(), rect.right() - 1, rect.bottom())

        txt = str(self.model().headerData(logicalIndex, self.orientation(), Qt.ItemDataRole.DisplayRole) or "")
        font = painter.font()
        font.setFamily("Segoe UI")
        font.setPointSize(9)
        font.setBold(is_active)
        painter.setFont(font)
        painter.setPen(QColor(t["grid_hdr_active_fg"]) if is_active else QColor(t["grid_hdr_fg"]))
        painter.drawText(rect, Qt.AlignmentFlag.AlignCenter, txt)

        if self.orientation() == Qt.Orientation.Horizontal and (logicalIndex + 1) in self.autofilter_cols:
            bx = QRect(rect.right() - 15, rect.center().y() - 6, 12, 12)
            painter.fillRect(bx, QColor(t["accent"]))
            painter.setPen(QColor(t["tbl_hdr_fg"]))
            painter.setFont(QFont("Segoe UI", 7, QFont.Weight.Bold))
            painter.drawText(bx, Qt.AlignmentFlag.AlignCenter, "v")
        painter.restore()


class ExcelCellDelegate(QStyledItemDelegate):
    """Paints Excel cells with real borders, error corner triangles, and zero dark-blue Qt artifact."""

    def __init__(self, grid: "ExcelGridView"):
        super().__init__(grid)
        self.grid = grid

    def paint(self, painter: QPainter, option: QStyleOptionViewItem, index) -> None:
        opt = QStyleOptionViewItem(option)
        selected = bool(opt.state & QStyle.StateFlag.State_Selected)
        opt.state = opt.state & (~QStyle.StateFlag.State_Selected) & (~QStyle.StateFlag.State_HasFocus)
        opt.palette.setColor(opt.palette.ColorRole.Highlight, QColor(0, 0, 0, 0))
        opt.palette.setColor(opt.palette.ColorRole.HighlightedText, opt.palette.color(opt.palette.ColorRole.Text))
        if self.grid.zoom_percent != 100:
            item_font = index.data(Qt.ItemDataRole.FontRole)
            base_font = QFont(item_font) if isinstance(item_font, QFont) else QFont(opt.font)
            pts = base_font.pointSizeF()
            if pts > 0:
                base_font.setPointSizeF(max(6.0, pts * (self.grid.zoom_percent / 100.0)))
                opt.font = base_font

        super().paint(painter, opt, index)

        r, c = index.row(), index.column()
        rect = option.rect

        # Conditional Formatting Data Bar (subtle translucent bar matching Excel)
        databar = index.data(ROLE_DATABAR)
        if databar:
            frac, bar_hex = databar
            if frac > 0:
                painter.save()
                bar_col = QColor(bar_hex)
                bar_col.setAlpha(70)
                bar_w = max(2, int((rect.width() - 6) * frac))
                painter.fillRect(rect.left() + 3, rect.top() + 3, bar_w, rect.height() - 6, bar_col)
                painter.restore()

        # In-cell Excel 2024 Sparklines (Line / Column / WinLoss)
        spark = index.data(ROLE_SPARKLINE)
        if spark and isinstance(spark, tuple) and len(spark) == 3:
            s_kind, s_vals, s_col = spark
            if s_vals:
                painter.save()
                painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
                pad_x, pad_y = 4, 4
                w_box = max(8, rect.width() - 2 * pad_x)
                h_box = max(6, rect.height() - 2 * pad_y)
                x0, y0 = rect.left() + pad_x, rect.top() + pad_y
                mn, mx = min(s_vals), max(s_vals)
                span = max(mx - mn, 1e-9)
                n_pts = len(s_vals)
                if s_kind == "line":
                    path = QPainterPath()
                    pts_px = []
                    for i, v in enumerate(s_vals):
                        px = x0 + (w_box * i / max(1, n_pts - 1))
                        py = y0 + h_box - ((v - mn) / span) * h_box
                        pts_px.append(QPointF(px, py))
                        if i == 0:
                            path.moveTo(px, py)
                        else:
                            path.lineTo(px, py)
                    painter.setPen(QPen(QColor(s_col), 1.5))
                    painter.drawPath(path)
                    painter.setBrush(QColor("#C42B1C"))
                    painter.setPen(Qt.PenStyle.NoPen)
                    painter.drawEllipse(pts_px[-1], 2.0, 2.0)
                elif s_kind in ("column", "winloss"):
                    bw = max(2.0, (w_box / max(1, n_pts)) - 1.5)
                    mid_y = y0 + h_box / 2.0
                    for i, v in enumerate(s_vals):
                        bx = x0 + i * (w_box / max(1, n_pts))
                        if s_kind == "winloss":
                            col_b = QColor("#107C41" if v >= 0 else "#C42B1C")
                            by = y0 if v >= 0 else mid_y
                            bh = h_box / 2.0 - 1.0
                        else:
                            col_b = QColor(s_col)
                            frac_h = ((v - min(0.0, mn)) / max(mx - min(0.0, mn), 1e-9)) * h_box
                            bh = max(2.0, frac_h)
                            by = y0 + h_box - bh
                        painter.fillRect(QRect(int(bx), int(by), int(bw), int(bh)), col_b)
                painter.restore()

        t = get_theme_tokens(getattr(self.grid, "theme_name", "obsidian_pro"))
        is_current = (r == self.grid.currentRow() and c == self.grid.currentColumn())
        if selected and not is_current:
            painter.save()
            sel_col = QColor(t["accent"])
            sel_col.setAlpha(34)
            painter.fillRect(rect, sel_col)
            painter.restore()

        # Subtle dropdown indicator if cell has Data Validation list
        dd_opts = index.data(ROLE_DROPDOWN)
        if dd_opts and is_current:
            painter.save()
            painter.fillRect(rect.right() - 14, rect.top() + 2, 12, rect.height() - 4, QColor(t["pill_bg"]))
            painter.setPen(QColor(t["pill_fg"]))
            painter.setFont(QFont("Segoe UI", 8, QFont.Weight.Bold))
            painter.drawText(QRect(rect.right() - 14, rect.top() + 2, 12, rect.height() - 4), Qt.AlignmentFlag.AlignCenter, "v")
            painter.restore()

        # Real cell borders (thin / top / accounting double bottom)
        border_spec = index.data(ROLE_BORDER_SPEC)
        if border_spec:
            b_thin, b_top, b_bottom, b_left, b_right = border_spec
            painter.save()
            thin_pen = QPen(QColor("#8A8886"), 1)
            if b_thin or b_left:
                painter.setPen(thin_pen)
                painter.drawLine(rect.left(), rect.top(), rect.left(), rect.bottom())
            if b_thin or b_right:
                painter.setPen(thin_pen)
                painter.drawLine(rect.right(), rect.top(), rect.right(), rect.bottom())
            if b_thin or b_top:
                painter.setPen(thin_pen)
                painter.drawLine(rect.left(), rect.top(), rect.right(), rect.top())
            if b_bottom == "double":
                painter.setPen(QPen(QColor(t["grid_fg"]), 1))
                painter.drawLine(rect.left(), rect.bottom() - 2, rect.right(), rect.bottom() - 2)
                painter.drawLine(rect.left(), rect.bottom(), rect.right(), rect.bottom())
            elif b_thin or b_bottom == "thin":
                painter.setPen(thin_pen)
                painter.drawLine(rect.left(), rect.bottom(), rect.right(), rect.bottom())
            painter.restore()

        # Excel-style error indicator triangle in top-left corner
        err_txt = index.data(ROLE_ERROR_TEXT)
        if err_txt and self.grid.show_error_indicators:
            painter.save()
            tri = QPainterPath()
            tri.moveTo(rect.left(), rect.top())
            tri.lineTo(rect.left() + 7, rect.top())
            tri.lineTo(rect.left(), rect.top() + 7)
            tri.closeSubpath()
            painter.fillPath(tri, QColor("#C42B1C"))
            painter.restore()

        # Excel-style comment indicator triangle in top-right corner
        cmt_txt = index.data(ROLE_COMMENT)
        if cmt_txt:
            painter.save()
            tri = QPainterPath()
            tri.moveTo(rect.right(), rect.top())
            tri.lineTo(rect.right() - 7, rect.top())
            tri.lineTo(rect.right(), rect.top() + 7)
            tri.closeSubpath()
            painter.fillPath(tri, QColor("#744DA9"))
            painter.restore()

        # Precedent / Dependent trace cell borders
        coord = (r + 1, c + 1)
        if coord in self.grid.trace_precedents:
            painter.save()
            painter.setPen(QPen(QColor("#0078D4"), 2))
            painter.drawRect(rect.adjusted(1, 1, -2, -2))
            painter.restore()
        elif coord in self.grid.trace_dependents:
            painter.save()
            painter.setPen(QPen(QColor("#744DA9"), 2))
            painter.drawRect(rect.adjusted(1, 1, -2, -2))
            painter.restore()

    def createEditor(self, parent: QWidget, option: QStyleOptionViewItem, index) -> QWidget:
        opts = index.data(ROLE_DROPDOWN)
        r1, c1 = index.row() + 1, index.column() + 1
        if isinstance(opts, list) and opts:
            cmb = QComboBox(parent)
            cmb.setEditable(True)
            cmb.addItems([str(x) for x in opts])
            cmb.setProperty("_cell_rc", (index.row(), index.column()))
            cmb.editTextChanged.connect(lambda t, r=r1, c=c1: self.grid.cellLiveEdited.emit(r, c, t))
            cmb.installEventFilter(self)
            return cmb
        ed = super().createEditor(parent, option, index)
        if ed is not None:
            ed.setProperty("_cell_rc", (index.row(), index.column()))
            if isinstance(ed, QLineEdit):
                ed.textEdited.connect(lambda t, r=r1, c=c1: self.grid.cellLiveEdited.emit(r, c, t))
            ed.installEventFilter(self)
        return ed

    def setEditorData(self, editor: QWidget, index) -> None:
        r, c = index.row(), index.column()
        editor.setProperty("_cell_rc", (r, c))
        raw = self.grid._raw_formulas.get((r + 1, c + 1))
        if isinstance(editor, QComboBox):
            val = raw if raw is not None else str(index.data(Qt.ItemDataRole.EditRole) or "")
            editor.setCurrentText(val)
            return
        if isinstance(editor, QLineEdit) and raw is not None:
            editor.setText(raw)
            return
        super().setEditorData(editor, index)

    def setModelData(self, editor: QWidget, model, index) -> None:
        val_txt = editor.currentText() if isinstance(editor, QComboBox) else (
            editor.text() if isinstance(editor, QLineEdit) else None
        )
        validator = getattr(self.grid, "cell_validator", None)
        if validator is not None and val_txt is not None:
            ok, err_msg = validator(index.row() + 1, index.column() + 1, str(val_txt))
            if not ok:
                try:
                    QToolTip.showText(editor.mapToGlobal(QPoint(0, editor.height())), f"Data Validation: {err_msg}", editor)
                except Exception:
                    pass
                return
        if isinstance(editor, QComboBox):
            model.setData(index, editor.currentText(), Qt.ItemDataRole.EditRole)
            return
        super().setModelData(editor, model, index)

    def destroyEditor(self, editor: QWidget, index) -> None:
        if editor is not None:
            editor.removeEventFilter(self)
            editor.hide()
            editor.setParent(None)
            editor.deleteLater()

    def eventFilter(self, obj: QWidget, event: QEvent) -> bool:
        if event.type() == QEvent.Type.KeyPress and isinstance(event, QKeyEvent):
            key = event.key()
            mods = event.modifiers()
            rc = obj.property("_cell_rc")
            dr: Optional[int] = None
            dc: Optional[int] = None
            if key in (Qt.Key.Key_Return, Qt.Key.Key_Enter):
                step = -1 if (mods & Qt.KeyboardModifier.ShiftModifier) else 1
                if getattr(self.grid, "enter_direction", "down") == "right":
                    dr, dc = 0, step
                else:
                    dr, dc = step, 0
            elif key in (Qt.Key.Key_Tab, Qt.Key.Key_Backtab):
                dr = 0
                dc = -1 if (key == Qt.Key.Key_Backtab or (mods & Qt.KeyboardModifier.ShiftModifier)) else 1
            elif key in (Qt.Key.Key_Up, Qt.Key.Key_Down):
                if not (isinstance(obj, QComboBox) and obj.view().isVisible()):
                    dr = -1 if key == Qt.Key.Key_Up else 1
                    dc = 0
            elif key in (Qt.Key.Key_Left, Qt.Key.Key_Right):
                if getattr(self.grid, "_edit_started_by_char", False) and not (
                    isinstance(obj, QComboBox) and obj.view().isVisible()
                ):
                    dr = 0
                    dc = -1 if key == Qt.Key.Key_Left else 1
            elif key == Qt.Key.Key_Escape:
                self.closeEditor.emit(obj, QStyledItemDelegate.EndEditHint.RevertModelCache)
                if isinstance(rc, tuple) and len(rc) == 2:
                    self.grid.cellEditCancelled.emit(rc[0] + 1, rc[1] + 1)
                return True

            if dr is not None and dc is not None:
                self.grid._edit_started_by_char = False
                self.grid._pending_nav = (
                    (rc[0] + dr, rc[1] + dc) if (isinstance(rc, tuple) and len(rc) == 2) else None
                )
                self.commitData.emit(obj)
                self.closeEditor.emit(obj, QStyledItemDelegate.EndEditHint.NoHint)
                return True
        return super().eventFilter(obj, event)


MAX_EXCEL_ROWS = 1_048_576
MAX_EXCEL_COLS = 16_384


class ExcelGridView(QTableWidget):
    """AutoXsheet Interactive Worksheet Grid Widget (Dynamic Auto-Expanding + Live Sync)."""

    cellCommitted = Signal(int, int, str)
    cellLiveEdited = Signal(int, int, str)
    cellEditCancelled = Signal(int, int)
    activeCellChanged = Signal(int, int)
    selectionStatsChanged = Signal(int, int, float, float)
    fillHandleDragged = Signal(int, int, int)
    fillHandleDoubleClicked = Signal(int, int)
    rangePicked = Signal(str)
    contextAction = Signal(str, int, int)
    colWidthChanged = Signal(int, int)  # (1-based col, pixel_width)
    protectedEditBlocked = Signal()

    def __init__(self, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.show_gridlines: bool = True
        self.show_headings: bool = True
        self.show_error_indicators: bool = True
        self.audit_mode: bool = False
        self.show_formulas: bool = False
        self.read_only_mode: bool = False
        self.enter_direction: str = "down"
        self.zoom_percent: int = 100
        self.freeze_row: int = 0
        self.freeze_col: int = 0
        self.print_area_bounds: Optional[Tuple[int, int, int, int]] = None  # r1, c1, r2, c2 (1-based)

        self.draw_tool: str = "select"
        self.current_sheet_name: str = "Sheet1"
        self.ink_strokes: Dict[str, List[Dict[str, Any]]] = {}
        self._active_stroke: Optional[Dict[str, Any]] = None
        self._replay_limit: Optional[int] = None
        self._replay_timer: Optional[QTimer] = None

        self.pick_mode: bool = False
        self._dragging_fill: bool = False
        self._fill_preview_end_row: Optional[int] = None
        self._suppress_commit: bool = False
        self._edit_started_by_char: bool = False
        self._pending_nav: Optional[Tuple[int, int]] = None

        self.trace_origin: Optional[Tuple[int, int]] = None  # (1b row, 1b col)
        self.trace_precedents: Set[Tuple[int, int]] = set()
        self.trace_dependents: Set[Tuple[int, int]] = set()
        self._raw_formulas: Dict[Tuple[int, int], str] = {}
        self.cell_validator: Optional[Callable[[int, int, str], Tuple[bool, str]]] = None

        self.h_header = ExcelHeaderView(Qt.Orientation.Horizontal, self)
        self.v_header = ExcelHeaderView(Qt.Orientation.Vertical, self)
        self.setHorizontalHeader(self.h_header)
        self.setVerticalHeader(self.v_header)
        self.h_header.setDefaultSectionSize(96)
        self.v_header.setDefaultSectionSize(23)
        self.v_header.setFixedWidth(44)
        self.h_header.sectionResized.connect(self._on_col_resized)
        self.v_header.sectionResized.connect(self._on_row_resized)
        self.verticalScrollBar().valueChanged.connect(self._on_vscroll_expand)
        self.horizontalScrollBar().valueChanged.connect(self._on_hscroll_expand)

        self.setItemDelegate(ExcelCellDelegate(self))
        self.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        self.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectItems)
        self.setEditTriggers(
            QAbstractItemView.EditTrigger.DoubleClicked
            | QAbstractItemView.EditTrigger.EditKeyPressed
            | QAbstractItemView.EditTrigger.AnyKeyPressed
        )
        self.setShowGrid(True)
        self.setGridStyle(Qt.PenStyle.SolidLine)

        # True scroll-locked Freeze Panes overlays sharing the live QTableModel
        self._frozen_top = self._create_frozen_view()
        self._frozen_left = self._create_frozen_view()
        self._frozen_corner = self._create_frozen_view()
        self.horizontalScrollBar().valueChanged.connect(self._frozen_top.horizontalScrollBar().setValue)
        self.verticalScrollBar().valueChanged.connect(self._frozen_left.verticalScrollBar().setValue)
        self._frozen_top.setHorizontalScrollMode(QAbstractItemView.ScrollMode.ScrollPerPixel)
        self._frozen_left.setVerticalScrollMode(QAbstractItemView.ScrollMode.ScrollPerPixel)
        self.setHorizontalScrollMode(QAbstractItemView.ScrollMode.ScrollPerPixel)
        self.setVerticalScrollMode(QAbstractItemView.ScrollMode.ScrollPerPixel)

        self.theme_name: str = "obsidian_pro"
        self.apply_theme("obsidian_pro")

        self.setMouseTracking(True)
        self.viewport().setMouseTracking(True)

        self.currentCellChanged.connect(self._on_curr_changed)
        self.itemSelectionChanged.connect(self._on_sel_changed)
        self.itemChanged.connect(self._on_item_edited)
        self.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.customContextMenuRequested.connect(self._show_context_menu)

        self._corner_tri = None
        corner_btn = self.findChild(QAbstractButton)
        if corner_btn is not None:
            class _CornerTriangle(QWidget):
                def __init__(self, parent_btn: QWidget):
                    super().__init__(parent_btn)
                    self.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents)
                    self.setGeometry(parent_btn.rect())

                def eventFilter(self, obj, ev) -> bool:
                    if obj is self.parent() and ev.type() == QEvent.Type.Resize:
                        self.setGeometry(obj.rect())
                    return False

                def paintEvent(self, _ev) -> None:
                    p = QPainter(self)
                    p.setRenderHint(QPainter.RenderHint.Antialiasing)
                    w, h = self.width(), self.height()
                    tri = QPainterPath()
                    tri.moveTo(w - 4, h - 12)
                    tri.lineTo(w - 4, h - 4)
                    tri.lineTo(w - 14, h - 4)
                    tri.closeSubpath()
                    p.fillPath(tri, QColor("#6B7280"))
                    p.end()

            self._corner_tri = _CornerTriangle(corner_btn)
            corner_btn.installEventFilter(self._corner_tri)

    def _create_frozen_view(self) -> QTableView:
        v = QTableView(self)
        v.setModel(self.model())
        v.setSelectionModel(self.selectionModel())
        v.setItemDelegate(self.itemDelegate())
        v.horizontalHeader().hide()
        v.verticalHeader().hide()
        v.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        v.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        v.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        v.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        v.setFrameShape(QTableView.Shape.NoFrame)
        v.setGridStyle(Qt.PenStyle.SolidLine)
        v.hide()
        return v

    def _on_col_resized(self, logical_idx: int, _old_w: int, new_w: int) -> None:
        if hasattr(self, "_frozen_top"):
            self._frozen_top.setColumnWidth(logical_idx, new_w)
            self._frozen_left.setColumnWidth(logical_idx, new_w)
            self._frozen_corner.setColumnWidth(logical_idx, new_w)
            if self.freeze_row > 0 or self.freeze_col > 0:
                self._update_frozen_geometry()
        if not self.signalsBlocked() and new_w > 10:
            self.colWidthChanged.emit(logical_idx + 1, new_w)

    def _on_row_resized(self, logical_idx: int, _old_h: int, new_h: int) -> None:
        if hasattr(self, "_frozen_top"):
            self._frozen_top.setRowHeight(logical_idx, new_h)
            self._frozen_left.setRowHeight(logical_idx, new_h)
            self._frozen_corner.setRowHeight(logical_idx, new_h)
            if self.freeze_row > 0 or self.freeze_col > 0:
                self._update_frozen_geometry()

    def _on_vscroll_expand(self, val: int) -> None:
        sb = self.verticalScrollBar()
        if sb.maximum() > 0 and val >= sb.maximum() - 4:
            self.ensure_capacity(self.rowCount() + 100, self.columnCount())

    def _on_hscroll_expand(self, val: int) -> None:
        sb = self.horizontalScrollBar()
        if sb.maximum() > 0 and val >= sb.maximum() - 2:
            self.ensure_capacity(self.rowCount(), self.columnCount() + 14)

    def ensure_capacity(self, min_rows: int, min_cols: int) -> None:
        """Dynamically expands grid dimensions up to Excel limits (1,048,576 rows x 16,384 cols / XFD)."""
        cur_r, cur_c = self.rowCount(), self.columnCount()
        target_r = min(MAX_EXCEL_ROWS, max(cur_r, int(min_rows)))
        target_c = min(MAX_EXCEL_COLS, max(cur_c, int(min_cols)))
        if target_r == cur_r and target_c == cur_c:
            return
        was_blocked = self.signalsBlocked()
        self.blockSignals(True)
        try:
            if target_r > cur_r:
                # Expand in comfortable chunks when scrolling near edge so scrollbar stays responsive
                grow_r = min(MAX_EXCEL_ROWS, max(target_r, cur_r + 100)) if target_r - cur_r < 100 else target_r
                self.setRowCount(grow_r)
                for r in range(cur_r, grow_r):
                    self.setVerticalHeaderItem(r, QTableWidgetItem(str(r + 1)))
            if target_c > cur_c:
                grow_c = min(MAX_EXCEL_COLS, max(target_c, cur_c + 14)) if target_c - cur_c < 14 else target_c
                self.setColumnCount(grow_c)
                def_w = max(44, int(96 * (self.zoom_percent / 100.0)))
                for c in range(cur_c, grow_c):
                    self.setHorizontalHeaderItem(c, QTableWidgetItem(get_column_letter(c + 1)))
                    self.setColumnWidth(c, def_w)
        finally:
            self.blockSignals(was_blocked)
        self._sync_frozen_panes()

    def set_raw_formula_map(self, mapping: Dict[Tuple[int, int], str]) -> None:
        self._raw_formulas = mapping

    def _on_curr_changed(self, row: int, col: int, _pr: int, _pc: int) -> None:
        if row >= 0 and col >= 0:
            if row >= self.rowCount() - 2 or col >= self.columnCount() - 2:
                self.ensure_capacity(row + 50, col + 14)
            self.h_header.set_active_range(col, col)
            self.v_header.set_active_range(row, row)
            self.viewport().update()
            self.activeCellChanged.emit(row + 1, col + 1)

    def _on_sel_changed(self) -> None:
        ranges = self.selectedRanges()
        if ranges:
            r = ranges[0]
            self.h_header.set_active_range(r.leftColumn(), r.rightColumn())
            self.v_header.set_active_range(r.topRow(), r.bottomRow())
        self.viewport().update()

        items = self.selectedItems()
        if len(items) <= 1:
            self.selectionStatsChanged.emit(len(items), 0, 0.0, 0.0)
            return

        nums: List[float] = []
        non_empty = 0
        for it in items:
            txt = it.text().strip()
            if not txt:
                continue
            non_empty += 1
            raw_num = it.data(ROLE_NUM_VALUE)
            if isinstance(raw_num, (int, float)) and not isinstance(raw_num, bool):
                nums.append(float(raw_num))
        if nums:
            s = sum(nums)
            self.selectionStatsChanged.emit(non_empty, len(nums), s, s / len(nums))
        else:
            self.selectionStatsChanged.emit(non_empty, 0, 0.0, 0.0)

        if self.pick_mode and ranges:
            sel = ranges[0]
            ref = self._range_to_a1(sel.topRow(), sel.leftColumn(), sel.bottomRow(), sel.rightColumn())
            self.rangePicked.emit(ref)

    def _range_to_a1(self, r1: int, c1: int, r2: int, c2: int) -> str:
        a = f"{get_column_letter(c1 + 1)}{r1 + 1}"
        b = f"{get_column_letter(c2 + 1)}{r2 + 1}"
        return a if a == b else f"{a}:{b}"

    def _on_item_edited(self, item: QTableWidgetItem) -> None:
        if self._suppress_commit:
            return
        self.cellCommitted.emit(item.row() + 1, item.column() + 1, item.text())

    def edit(self, index, trigger=None, event=None) -> bool:
        if self.pick_mode:
            return False
        if self.read_only_mode:
            self.protectedEditBlocked.emit()
            return False
        self._edit_started_by_char = (trigger == QAbstractItemView.EditTrigger.AnyKeyPressed)
        if trigger is None:
            return super().edit(index)
        return super().edit(index, trigger, event)

    def keyPressEvent(self, event: QKeyEvent) -> None:
        if self.state() != QAbstractItemView.State.EditingState:
            key = event.key()
            mods = event.modifiers()
            if key in (Qt.Key.Key_Return, Qt.Key.Key_Enter):
                step = -1 if (mods & Qt.KeyboardModifier.ShiftModifier) else 1
                if self.enter_direction == "right":
                    nr = max(0, self.currentRow())
                    nc = max(0, self.currentColumn() + step)
                else:
                    nr = max(0, self.currentRow() + step)
                    nc = max(0, self.currentColumn())
                self.ensure_capacity(nr + 10, nc + 6)
                self.setCurrentCell(nr, nc)
                return
            if key == Qt.Key.Key_Down and self.currentRow() >= self.rowCount() - 2:
                self.ensure_capacity(self.rowCount() + 100, self.columnCount())
            elif key == Qt.Key.Key_Right and self.currentColumn() >= self.columnCount() - 2:
                self.ensure_capacity(self.rowCount(), self.columnCount() + 14)
            elif key == Qt.Key.Key_Tab and self.currentColumn() >= self.columnCount() - 2:
                self.ensure_capacity(self.rowCount(), self.columnCount() + 14)
                self.setCurrentCell(max(0, self.currentRow()), min(self.columnCount() - 1, self.currentColumn() + 1))
                return
            if key == Qt.Key.Key_F2 and self.currentIndex().isValid():
                self.edit(self.currentIndex(), QAbstractItemView.EditTrigger.EditKeyPressed, event)
                return
        super().keyPressEvent(event)

    def closeEditor(self, editor: QWidget, hint) -> None:
        super().closeEditor(editor, hint)
        pending = getattr(self, "_pending_nav", None)
        self._pending_nav = None
        if isinstance(pending, tuple):
            nr = max(0, pending[0])
            nc = max(0, pending[1])
            self.ensure_capacity(nr + 10, nc + 6)
            self.setCurrentCell(min(self.rowCount() - 1, nr), min(self.columnCount() - 1, nc))
            self.setFocus()
        elif hint == QStyledItemDelegate.EndEditHint.SubmitModelCache:
            if self.enter_direction == "right":
                nr = max(0, self.currentRow())
                nc = self.currentColumn() + 1
            else:
                nr = self.currentRow() + 1
                nc = max(0, self.currentColumn())
            self.ensure_capacity(nr + 10, nc + 6)
            self.setCurrentCell(min(self.rowCount() - 1, nr), min(self.columnCount() - 1, nc))
            self.setFocus()

    def apply_theme(self, theme_name: str) -> None:
        self.theme_name = resolve_theme_key(theme_name)
        t = get_theme_tokens(self.theme_name)
        self.h_header.set_theme(self.theme_name)
        self.v_header.set_theme(self.theme_name)
        self.setStyleSheet(f"""
            QTableWidget, QTableView {{
                background-color: {t["grid_bg"]};
                color: {t["grid_fg"]};
                gridline-color: {t["grid_line"]};
                border: none;
                font-family: "Aptos Narrow", "Calibri", "Segoe UI", sans-serif;
                font-size: 11pt;
                selection-background-color: transparent;
                selection-color: {t["grid_fg"]};
            }}
            QTableWidget::item:selected, QTableView::item:selected {{
                background-color: transparent;
                color: {t["grid_fg"]};
            }}
            QTableWidget QLineEdit {{
                background-color: {t["grid_bg"]};
                color: {t["grid_fg"]};
                border: 2px solid {t["accent"]};
                padding: 0px 3px;
                selection-background-color: {t["pill_bg"]};
                selection-color: {t["pill_fg"]};
            }}
            QTableCornerButton::section {{
                background-color: {t["grid_hdr_bg"]};
                border: none;
                border-right: 1px solid {t["grid_hdr_line"]};
                border-bottom: 1px solid {t["grid_hdr_line"]};
            }}
        """)
        self.viewport().update()

    def set_draw_tool(self, tool: str) -> None:
        self.draw_tool = tool or "select"
        if self.draw_tool == "select":
            self.viewport().setCursor(Qt.CursorShape.ArrowCursor)
        else:
            self.viewport().setCursor(Qt.CursorShape.CrossCursor)

    def clear_ink(self, sheet: Optional[str] = None) -> None:
        target = sheet or self.current_sheet_name
        self.ink_strokes.pop(target, None)
        self._replay_limit = None
        self.viewport().update()

    def start_ink_replay(self) -> None:
        strokes = self.ink_strokes.get(self.current_sheet_name, [])
        if not strokes:
            return
        if self._replay_timer:
            self._replay_timer.stop()
            self._replay_timer.deleteLater()
            self._replay_timer = None
        self._replay_limit = 0
        timer = QTimer(self)
        timer.setInterval(260)
        def step():
            total = len(self.ink_strokes.get(self.current_sheet_name, []))
            if self._replay_limit is None or self._replay_limit >= total:
                self._replay_limit = None
                timer.stop()
            else:
                self._replay_limit += 1
            self.viewport().update()
        timer.timeout.connect(step)
        self._replay_timer = timer
        timer.start()

    def _origin_offset(self) -> QPointF:
        vr = self.visualRect(self.model().index(0, 0))
        return QPointF(vr.topLeft()) if vr.isValid() else QPointF(0, 0)

    def _erase_ink_near(self, canvas_pt: QPointF) -> None:
        strokes = self.ink_strokes.get(self.current_sheet_name, [])
        if not strokes:
            return
        kept = []
        for st in strokes:
            hit = any((pt - canvas_pt).manhattanLength() <= 14.0 for pt in st.get("points", []))
            if not hit:
                kept.append(st)
        if len(kept) != len(strokes):
            self.ink_strokes[self.current_sheet_name] = kept
            self.viewport().update()

    def set_gridlines_visible(self, visible: bool) -> None:
        self.show_gridlines = visible
        self.setShowGrid(visible)
        if hasattr(self, "_frozen_top"):
            for fv in (self._frozen_top, self._frozen_left, self._frozen_corner):
                fv.setShowGrid(visible)

    def set_headings_visible(self, visible: bool) -> None:
        self.show_headings = visible
        self.h_header.setVisible(visible)
        self.v_header.setVisible(visible)
        self._update_frozen_geometry()

    def _sync_frozen_panes(self) -> None:
        if not hasattr(self, "_frozen_top"):
            return
        fr, fc = self.freeze_row, self.freeze_col
        if fr <= 0 and fc <= 0:
            self._frozen_top.hide()
            self._frozen_left.hide()
            self._frozen_corner.hide()
            return
        total_r, total_c = self.rowCount(), self.columnCount()
        for r in range(total_r):
            h = self.rowHeight(r)
            is_hid = self.isRowHidden(r)
            self._frozen_top.setRowHeight(r, h)
            self._frozen_top.setRowHidden(r, is_hid or (r >= fr))
            self._frozen_left.setRowHeight(r, h)
            self._frozen_left.setRowHidden(r, is_hid)
            self._frozen_corner.setRowHeight(r, h)
            self._frozen_corner.setRowHidden(r, is_hid or (r >= fr))
        for c in range(total_c):
            w = self.columnWidth(c)
            is_chid = self.isColumnHidden(c)
            self._frozen_top.setColumnWidth(c, w)
            self._frozen_top.setColumnHidden(c, is_chid)
            self._frozen_left.setColumnWidth(c, w)
            self._frozen_left.setColumnHidden(c, is_chid or (c >= fc))
            self._frozen_corner.setColumnWidth(c, w)
            self._frozen_corner.setColumnHidden(c, is_chid or (c >= fc))
        self._update_frozen_geometry()

    def _update_frozen_geometry(self) -> None:
        if not hasattr(self, "_frozen_top"):
            return
        fr, fc = self.freeze_row, self.freeze_col
        x0 = self.frameWidth() + (self.v_header.width() if self.v_header.isVisible() else 0)
        y0 = self.frameWidth() + (self.h_header.height() if self.h_header.isVisible() else 0)
        vp_w = self.viewport().width()
        vp_h = self.viewport().height()
        fh = sum(self.rowHeight(r) for r in range(min(fr, self.rowCount())) if not self.isRowHidden(r)) if fr > 0 else 0
        fw = sum(self.columnWidth(c) for c in range(min(fc, self.columnCount())) if not self.isColumnHidden(c)) if fc > 0 else 0

        if fr > 0 and fh > 0:
            self._frozen_top.setGeometry(x0, y0, max(0, vp_w), min(fh, vp_h))
            self._frozen_top.horizontalScrollBar().setValue(self.horizontalScrollBar().value())
            self._frozen_top.show()
            self._frozen_top.raise_()
        else:
            self._frozen_top.hide()

        if fc > 0 and fw > 0:
            self._frozen_left.setGeometry(x0, y0, min(fw, vp_w), max(0, vp_h))
            self._frozen_left.verticalScrollBar().setValue(self.verticalScrollBar().value())
            self._frozen_left.show()
            self._frozen_left.raise_()
        else:
            self._frozen_left.hide()

        if fr > 0 and fc > 0 and fh > 0 and fw > 0:
            self._frozen_corner.setGeometry(x0, y0, min(fw, vp_w), min(fh, vp_h))
            self._frozen_corner.show()
            self._frozen_corner.raise_()
        else:
            self._frozen_corner.hide()

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        self._update_frozen_geometry()

    def set_freeze_panes(self, coord: Optional[str]) -> None:
        """Sets freeze_row and freeze_col from an Excel top-left unfrozen coord like 'A2' or 'C3'."""
        if not coord:
            self.freeze_row = 0
            self.freeze_col = 0
        else:
            m = re.match(r"^\$?([A-Za-z]+)\$?(\d+)$", str(coord).strip())
            if m:
                col_str, row_str = m.group(1).upper(), m.group(2)
                c_idx = 0
                for ch in col_str:
                    c_idx = c_idx * 26 + (ord(ch) - ord("A") + 1)
                self.freeze_col = max(0, c_idx - 1)
                self.freeze_row = max(0, int(row_str) - 1)
            else:
                self.freeze_row = 0
                self.freeze_col = 0
        self._sync_frozen_panes()
        self.viewport().update()

    def set_zoom(self, percent: int) -> None:
        self.zoom_percent = max(50, min(200, percent))
        scale = self.zoom_percent / 100.0
        self.v_header.setDefaultSectionSize(max(16, int(23 * scale)))
        self.h_header.setDefaultSectionSize(max(44, int(96 * scale)))
        font = self.font()
        font.setPointSizeF(max(7.0, 11.0 * scale))
        self.setFont(font)
        if hasattr(self, "_frozen_top"):
            for fv in (self._frozen_top, self._frozen_left, self._frozen_corner):
                fv.setFont(font)
            self._sync_frozen_panes()
        self.viewport().update()

    def _selection_bounding_rect(self) -> Optional[QRect]:
        ranges = self.selectedRanges()
        if not ranges:
            r, c = self.currentRow(), self.currentColumn()
            if r < 0 or c < 0:
                return None
            return self.visualRect(self.model().index(r, c))
        sel = ranges[0]
        tl = self.visualRect(self.model().index(sel.topRow(), sel.leftColumn()))
        br = self.visualRect(self.model().index(sel.bottomRow(), sel.rightColumn()))
        if not tl.isValid() or not br.isValid():
            return None
        return tl.united(br)

    def _fill_handle_rect(self) -> Optional[QRect]:
        box = self._selection_bounding_rect()
        if not box:
            return None
        return QRect(box.right() - 4, box.bottom() - 4, 8, 8)

    def mousePressEvent(self, event: QMouseEvent) -> None:
        if event.button() == Qt.MouseButton.LeftButton and self.draw_tool != "select":
            canvas_pt = QPointF(event.position().toPoint()) - self._origin_offset()
            if self.draw_tool == "eraser":
                self._active_stroke = {"eraser": True}
                self._erase_ink_near(canvas_pt)
            elif self.draw_tool in INK_TOOL_SPECS:
                col_hex, width, alpha = INK_TOOL_SPECS[self.draw_tool]
                stroke = {"points": [canvas_pt], "color": col_hex, "width": width, "alpha": alpha}
                self.ink_strokes.setdefault(self.current_sheet_name, []).append(stroke)
                self._active_stroke = stroke
                self.viewport().update()
            return
        if event.button() == Qt.MouseButton.LeftButton and not self.pick_mode:
            fh = self._fill_handle_rect()
            if fh and fh.adjusted(-3, -3, 3, 3).contains(event.position().toPoint()):
                self._dragging_fill = True
                self._fill_preview_end_row = self.currentRow()
                return
        super().mousePressEvent(event)

    def mouseMoveEvent(self, event: QMouseEvent) -> None:
        if self._active_stroke is not None and self.draw_tool != "select":
            canvas_pt = QPointF(event.position().toPoint()) - self._origin_offset()
            if self._active_stroke.get("eraser"):
                self._erase_ink_near(canvas_pt)
            else:
                self._active_stroke["points"].append(canvas_pt)
                self.viewport().update()
            return
        if self._dragging_fill:
            idx = self.indexAt(event.position().toPoint())
            if idx.isValid():
                self._fill_preview_end_row = max(self.currentRow(), idx.row())
                self.viewport().update()
            return
        fh = self._fill_handle_rect()
        if self.draw_tool != "select":
            self.viewport().setCursor(Qt.CursorShape.CrossCursor)
        elif fh and fh.adjusted(-3, -3, 3, 3).contains(event.position().toPoint()) and not self.pick_mode:
            self.viewport().setCursor(Qt.CursorShape.CrossCursor)
        else:
            self.viewport().setCursor(Qt.CursorShape.ArrowCursor)
        super().mouseMoveEvent(event)

    def mouseReleaseEvent(self, event: QMouseEvent) -> None:
        if self._active_stroke is not None and self.draw_tool != "select":
            self._active_stroke = None
            return
        if self._dragging_fill:
            self._dragging_fill = False
            ranges = self.selectedRanges()
            start_r = ranges[0].topRow() if ranges else self.currentRow()
            left_c = ranges[0].leftColumn() if ranges else self.currentColumn()
            right_c = ranges[0].rightColumn() if ranges else left_c
            end_r = self._fill_preview_end_row if self._fill_preview_end_row is not None else start_r
            self._fill_preview_end_row = None
            self.viewport().update()
            if end_r > start_r and left_c >= 0:
                for col_idx in range(left_c, right_c + 1):
                    self.fillHandleDragged.emit(start_r + 1, end_r + 1, col_idx + 1)
            return
        super().mouseReleaseEvent(event)

    def mouseDoubleClickEvent(self, event: QMouseEvent) -> None:
        if event.button() == Qt.MouseButton.LeftButton:
            fh = self._fill_handle_rect()
            if fh and fh.adjusted(-3, -3, 3, 3).contains(event.position().toPoint()):
                r, c = self.currentRow(), self.currentColumn()
                if r >= 0 and c >= 0:
                    self.fillHandleDoubleClicked.emit(r + 1, c + 1)
                    return
        super().mouseDoubleClickEvent(event)

    def _draw_arrow(self, painter: QPainter, start: QPointF, end: QPointF, color: QColor) -> None:
        painter.setPen(QPen(color, 1.8))
        painter.setBrush(color)
        painter.drawEllipse(start, 3.0, 3.0)
        painter.drawLine(start, end)
        dx = end.x() - start.x()
        dy = end.y() - start.y()
        ang = math.atan2(dy, dx)
        ah = 7.5
        p1 = QPointF(end.x() - ah * math.cos(ang - math.pi / 6), end.y() - ah * math.sin(ang - math.pi / 6))
        p2 = QPointF(end.x() - ah * math.cos(ang + math.pi / 6), end.y() - ah * math.sin(ang + math.pi / 6))
        tri = QPainterPath()
        tri.moveTo(end)
        tri.lineTo(p1)
        tri.lineTo(p2)
        tri.closeSubpath()
        painter.fillPath(tri, color)

    def paintEvent(self, event) -> None:
        super().paintEvent(event)
        painter = QPainter(self.viewport())
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)

        # Draw Excel-style Trace Precedents & Dependents arrows
        if self.trace_origin and (self.trace_precedents or self.trace_dependents):
            or_r, or_c = self.trace_origin
            orig_rect = self.visualRect(self.model().index(or_r - 1, or_c - 1))
            if orig_rect.isValid():
                orig_pt = QPointF(orig_rect.center())
                for pr, pc in self.trace_precedents:
                    pr_rect = self.visualRect(self.model().index(pr - 1, pc - 1))
                    if pr_rect.isValid():
                        self._draw_arrow(painter, QPointF(pr_rect.center()), orig_pt, QColor("#0078D4"))
                for dr, dc in self.trace_dependents:
                    dr_rect = self.visualRect(self.model().index(dr - 1, dc - 1))
                    if dr_rect.isValid():
                        self._draw_arrow(painter, orig_pt, QPointF(dr_rect.center()), QColor("#744DA9"))

        painter.setRenderHint(QPainter.RenderHint.Antialiasing, False)

        # Draw Theme-aware crisp 2px selection border + bottom-right fill handle
        t = get_theme_tokens(self.theme_name)
        box = self._selection_bounding_rect()
        if box and box.isValid():
            sel_col = QColor("#0078D4") if self.pick_mode else QColor(t["selection_border"])
            pen = QPen(sel_col, 2)
            if self.pick_mode:
                pen.setStyle(Qt.PenStyle.DashLine)
            painter.setPen(pen)
            painter.setBrush(Qt.BrushStyle.NoBrush)
            painter.drawRect(box.adjusted(0, 0, -1, -1))

            if not self.pick_mode:
                painter.fillRect(box.right() - 4, box.bottom() - 4, 6, 6, QColor(t["grid_bg"]))
                painter.fillRect(box.right() - 3, box.bottom() - 3, 5, 5, QColor(t["selection_border"]))

        # Draw Fill Handle drag preview rectangle
        t = get_theme_tokens(self.theme_name)
        line_col = QColor(t["pane_muted"])
        if self._dragging_fill and self._fill_preview_end_row is not None and box:
            col = self.currentColumn()
            end_rect = self.visualRect(self.model().index(self._fill_preview_end_row, col))
            if end_rect.isValid():
                preview = box.united(end_rect)
                painter.setPen(QPen(line_col, 2, Qt.PenStyle.DashLine))
                painter.drawRect(preview.adjusted(0, 0, -1, -1))

        # Print Area dashed boundary
        if self.print_area_bounds:
            r1, c1, r2, c2 = self.print_area_bounds
            tl = self.visualRect(self.model().index(r1 - 1, c1 - 1))
            br = self.visualRect(self.model().index(r2 - 1, c2 - 1))
            if tl.isValid() and br.isValid():
                pa_rect = tl.united(br)
                painter.setPen(QPen(QColor("#0078D4"), 1.5, Qt.PenStyle.DashLine))
                painter.setBrush(Qt.BrushStyle.NoBrush)
                painter.drawRect(pa_rect.adjusted(0, 0, -1, -1))

        # Freeze Panes divider line
        if self.freeze_row > 0:
            fr_rect = self.visualRect(self.model().index(self.freeze_row - 1, 0))
            if fr_rect.isValid():
                y_line = fr_rect.bottom()
                painter.setPen(QPen(line_col, 2))
                painter.drawLine(0, y_line, self.viewport().width(), y_line)
        if self.freeze_col > 0:
            fc_rect = self.visualRect(self.model().index(0, self.freeze_col - 1))
            if fc_rect.isValid():
                x_line = fc_rect.right()
                painter.setPen(QPen(line_col, 2))
                painter.drawLine(x_line, 0, x_line, self.viewport().height())

        # Freehand Draw / Ink Overlay strokes
        strokes = self.ink_strokes.get(self.current_sheet_name, [])
        if strokes:
            painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
            origin = self._origin_offset()
            limit = len(strokes) if self._replay_limit is None else min(self._replay_limit, len(strokes))
            dark_grid = is_dark_theme(self.theme_name)
            for st in strokes[:limit]:
                pts = st.get("points", [])
                if not pts:
                    continue
                stroke_hex = str(st["color"])
                if dark_grid and stroke_hex.upper() == "#111827":
                    stroke_hex = "#E2E8F0"
                elif dark_grid and stroke_hex.upper() == "#4B5563":
                    stroke_hex = "#94A3B8"
                col = QColor(stroke_hex)
                col.setAlpha(int(st.get("alpha", 255)))
                pen = QPen(col, float(st["width"]), Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap, Qt.PenJoinStyle.RoundJoin)
                painter.setPen(pen)
                if len(pts) == 1:
                    painter.drawPoint(pts[0] + origin)
                else:
                    path = QPainterPath()
                    path.moveTo(pts[0] + origin)
                    for pt in pts[1:]:
                        path.lineTo(pt + origin)
                    painter.drawPath(path)

        painter.end()

    def _show_context_menu(self, pos: QPoint) -> None:
        idx = self.indexAt(pos)
        if idx.isValid():
            in_existing = any(
                rng.topRow() <= idx.row() <= rng.bottomRow() and rng.leftColumn() <= idx.column() <= rng.rightColumn()
                for rng in self.selectedRanges()
            )
            if not in_existing:
                self.setCurrentCell(idx.row(), idx.column())
        r = max(1, (idx.row() if idx.isValid() else self.currentRow()) + 1)
        c = max(1, (idx.column() if idx.isValid() else self.currentColumn()) + 1)

        menu = QMenu(self)
        act_auto = menu.addAction("Buat Rumus Otomatis di Sel Ini...")
        act_fill = menu.addAction("Terapkan Rumus ke Semua Baris Tabel")
        act_iferr = menu.addAction("Lindungi dari Error (Bungkus IFERROR)")
        act_dissect = menu.addAction("Bedah && Terjemahkan Rumus Sel Ini")
        menu.addSeparator()
        act_cmt = menu.addAction("New / Edit Comment...")
        act_del_cmt = menu.addAction("Delete Comment")
        menu.addSeparator()
        act_cut = menu.addAction("Cut\tCtrl+X")
        act_copy = menu.addAction("Copy\tCtrl+C")
        act_paste = menu.addAction("Paste\tCtrl+V")
        act_clear = menu.addAction("Clear Contents\tDel")
        menu.addSeparator()
        act_ins_r = menu.addAction("Insert Row Above")
        act_del_r = menu.addAction("Delete Row")
        act_ins_c = menu.addAction("Insert Column Left")
        act_del_c = menu.addAction("Delete Column")

        chosen = menu.exec(self.viewport().mapToGlobal(pos))
        mapping = {
            act_auto: "open_auto_wizard",
            act_fill: "smart_fill_down",
            act_iferr: "wrap_iferror",
            act_dissect: "dissect_cell",
            act_cmt: "add_comment",
            act_del_cmt: "del_comment",
            act_cut: "cut",
            act_copy: "copy",
            act_paste: "paste",
            act_clear: "clear",
            act_ins_r: "insert_row",
            act_del_r: "delete_row",
            act_ins_c: "insert_col",
            act_del_c: "delete_col",
        }
        if chosen in mapping:
            self.contextAction.emit(mapping[chosen], r, c)
