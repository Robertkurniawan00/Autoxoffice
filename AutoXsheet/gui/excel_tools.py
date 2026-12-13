"""
AutoXsheet Productivity, Analytics, Econometrics & MCP Tools:
- Find & Replace Dialog (Ctrl+F / Ctrl+H)
- What-If Analysis: Goal Seek Dialog & 1D Sensitivity Data Table
- Auto Pivot Summary Dialog & Interactive QPainter Chart Viewer
- SPSS / SmartPLS / AMOS / EViews Research Studio, Monte Carlo, SQL/REST & MCP Hub
"""

from __future__ import annotations
import json
from typing import Any, Dict, List, Optional, Tuple
from PySide6.QtCore import Qt, QRectF, QPointF, Signal
from PySide6.QtGui import QColor, QFont, QPainter, QPen
from PySide6.QtWidgets import (
    QApplication, QCheckBox, QComboBox, QDialog, QDoubleSpinBox, QFileDialog, QFormLayout, QFrame, QGroupBox,
    QHBoxLayout, QInputDialog, QLabel, QLineEdit, QListWidget, QListWidgetItem, QMessageBox,
    QPushButton, QRadioButton, QScrollArea, QSizePolicy, QSpinBox, QStackedWidget, QTabWidget, QTableWidget, QTableWidgetItem,
    QTextEdit, QVBoxLayout, QWidget
)
from openpyxl.utils import get_column_letter

from engine.data_engine import auto_create_pivot_sheet, find_cells, replace_in_cells
from engine.formula_kb import FUNCTION_KB
from engine.whatif_engine import (
    goal_seek, run_scenario_comparison, sensitivity_table_1d, sensitivity_table_2d, solve_constrained_model
)


class FindReplaceDialog(QDialog):
    """1:1 Excel Find & Replace across active sheet or entire workbook."""

    jumpRequested = Signal(str, str)
    replacedApplied = Signal()

    def __init__(self, model: Any, current_sheet: str, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setWindowTitle("Find and Replace (Cari & Ganti)")
        self.resize(460, 340)
        self.model = model
        self.current_sheet = current_sheet

        lay = QVBoxLayout(self)
        form = QFormLayout()
        self.txt_find = QLineEdit()
        self.txt_find.setPlaceholderText("Teks, angka, atau bagian rumus...")
        self.txt_replace = QLineEdit()
        self.cmb_scope = QComboBox()
        self.cmb_scope.addItems(["Sheet Aktif", "Seluruh Workbook"])
        self.chk_case = QCheckBox("Match Case (Peka huruf besar/kecil)")
        form.addRow("Find what:", self.txt_find)
        form.addRow("Replace with:", self.txt_replace)
        form.addRow("Within:", self.cmb_scope)
        form.addRow("", self.chk_case)
        lay.addLayout(form)

        brow = QHBoxLayout()
        b_find = QPushButton("Find All")
        b_find.setProperty("excelPrimary", True)
        b_find.clicked.connect(self._do_find)
        b_rep = QPushButton("Replace All")
        b_rep.setProperty("excelSecondary", True)
        b_rep.clicked.connect(self._do_replace)
        brow.addWidget(b_find)
        brow.addWidget(b_rep)
        brow.addStretch()
        lay.addLayout(brow)

        self.list_hits = QListWidget()
        self.list_hits.itemClicked.connect(self._on_hit_clicked)
        lay.addWidget(self.list_hits, 1)

        self.lbl_status = QLabel("Masukkan kata kunci lalu klik Find All.")
        self.lbl_status.setObjectName("PaneMutedLabel")
        lay.addWidget(self.lbl_status)

    def _do_find(self) -> None:
        self.list_hits.clear()
        sh = self.current_sheet if self.cmb_scope.currentIndex() == 0 else None
        hits = find_cells(self.model, self.txt_find.text(), sh, self.chk_case.isChecked())
        for s, coord in hits:
            ci = self.model.cells.get((s, coord))
            val = ci.cached_value if (ci and ci.is_formula) else (ci.raw if ci else "")
            it = QListWidgetItem(f"{s}!{coord}   →   {val}   ({ci.raw if ci else ''})")
            it.setData(Qt.ItemDataRole.UserRole, (s, coord))
            self.list_hits.addItem(it)
        self.lbl_status.setText(f"{len(hits)} sel ditemukan.")

    def _do_replace(self) -> None:
        sh = self.current_sheet if self.cmb_scope.currentIndex() == 0 else None
        cnt = replace_in_cells(self.model, self.txt_find.text(), self.txt_replace.text(), sh, self.chk_case.isChecked())
        self.lbl_status.setText(f"{cnt} sel berhasil diganti.")
        self._do_find()
        if cnt:
            self.replacedApplied.emit()

    def _on_hit_clicked(self, item: QListWidgetItem) -> None:
        data = item.data(Qt.ItemDataRole.UserRole)
        if data:
            self.jumpRequested.emit(data[0], data[1])


class GoalSeekDialog(QDialog):
    """1:1 Excel Data -> What-If Analysis -> Goal Seek Dialog."""

    solutionApplied = Signal(str, str, float)

    def __init__(self, model: Any, sheet: str, active_coord: str, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setWindowTitle("Goal Seek (What-If Analysis)")
        self.resize(410, 240)
        self.model = model
        self._last_result: Optional[Tuple[str, str, float]] = None

        lay = QVBoxLayout(self)
        form = QFormLayout()

        self.cmb_target_sh = QComboBox()
        self.cmb_target_sh.addItems(model.sheets)
        self.cmb_target_sh.setCurrentText(sheet)
        self.txt_target_cell = QLineEdit(active_coord)

        self.txt_desired = QLineEdit("100000000")

        self.cmb_change_sh = QComboBox()
        self.cmb_change_sh.addItems(model.sheets)
        self.cmb_change_sh.setCurrentText(sheet)
        self.txt_change_cell = QLineEdit("C2")

        t_row = QHBoxLayout()
        t_row.addWidget(self.cmb_target_sh)
        t_row.addWidget(self.txt_target_cell)

        c_row = QHBoxLayout()
        c_row.addWidget(self.cmb_change_sh)
        c_row.addWidget(self.txt_change_cell)

        form.addRow("Set cell (Rumus Target):", t_row)
        form.addRow("To value (Nilai Target):", self.txt_desired)
        form.addRow("By changing cell (Input):", c_row)
        lay.addLayout(form)

        self.lbl_res = QLabel("Klik 'Solve' untuk mencari nilai input yang memenuhi target.")
        self.lbl_res.setObjectName("PaneExplainPill")
        self.lbl_res.setWordWrap(True)
        lay.addWidget(self.lbl_res)

        brow = QHBoxLayout()
        b_solve = QPushButton("Solve")
        b_solve.setProperty("excelPrimary", True)
        b_solve.clicked.connect(self._solve)
        self.b_apply = QPushButton("Apply to Sheet")
        self.b_apply.setProperty("excelSecondary", True)
        self.b_apply.setEnabled(False)
        self.b_apply.clicked.connect(self._apply)
        brow.addWidget(b_solve)
        brow.addWidget(self.b_apply)
        brow.addStretch()
        lay.addLayout(brow)

    def _solve(self) -> None:
        try:
            desired = float(self.txt_desired.text().replace(",", ""))
        except ValueError:
            QMessageBox.warning(self, "Input Tidak Valid", "Nilai target harus berupa angka.")
            return
        t_sh = self.cmb_target_sh.currentText()
        t_coord = self.txt_target_cell.text().strip().upper()
        c_sh = self.cmb_change_sh.currentText()
        c_coord = self.txt_change_cell.text().strip().upper()
        res = goal_seek(self.model, t_sh, t_coord, desired, c_sh, c_coord)
        self.lbl_res.setText(
            f"{res.message}\nInput ({c_sh}!{c_coord}) = {res.found_input:,.4f}\n"
            f"Hasil Target ({t_sh}!{t_coord}) = {res.achieved_output:,.2f} ({res.iterations} iterasi)"
        )
        if res.converged:
            self._last_result = (c_sh, c_coord, res.found_input)
            self.b_apply.setEnabled(True)
        else:
            self._last_result = None
            self.b_apply.setEnabled(False)

    def _apply(self) -> None:
        if self._last_result:
            self.solutionApplied.emit(*self._last_result)
            self.accept()


class SensitivityDialog(QDialog):
    """1D & 2D What-If Sensitivity Data Table Simulator."""

    sheetCreated = Signal(str)

    def __init__(self, model: Any, sheet: str, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setWindowTitle("What-If Sensitivity Table (1D & 2D Data Table)")
        self.resize(580, 460)
        self.model = model
        self._last_2d: Optional[Tuple[List[float], List[float], List[List[Any]]]] = None

        root = QVBoxLayout(self)
        tabs = QTabWidget()

        # Tab 1: 1D Data Table (existing fields preserved)
        t1 = QWidget()
        lay = QVBoxLayout(t1)
        form = QFormLayout()
        self.cmb_in_sh = QComboBox()
        self.cmb_in_sh.addItems(model.sheets)
        self.cmb_in_sh.setCurrentText(sheet)
        self.txt_in_cell = QLineEdit("C2")
        self.txt_values = QLineEdit("1, 3, 5, 10, 20, 30")
        self.cmb_out_sh = QComboBox()
        self.cmb_out_sh.addItems(model.sheets)
        self.cmb_out_sh.setCurrentText(sheet)
        self.txt_out_cell = QLineEdit("H7" if sheet == "Penjualan" else "B4")

        r1 = QHBoxLayout()
        r1.addWidget(self.cmb_in_sh)
        r1.addWidget(self.txt_in_cell)
        r2 = QHBoxLayout()
        r2.addWidget(self.cmb_out_sh)
        r2.addWidget(self.txt_out_cell)

        form.addRow("Input Cell:", r1)
        form.addRow("Test Values (koma):", self.txt_values)
        form.addRow("Output Cell:", r2)
        lay.addLayout(form)

        b_run = QPushButton("Run 1D Simulation")
        b_run.setProperty("excelPrimary", True)
        b_run.clicked.connect(self._run)
        lay.addWidget(b_run)

        self.tbl = QTableWidget(0, 2)
        self.tbl.setHorizontalHeaderLabels(["Input Value", "Output Result"])
        lay.addWidget(self.tbl, 1)
        tabs.addTab(t1, "1D Table")

        # Tab 2: 2D Matrix Table
        t2 = QWidget()
        l2 = QVBoxLayout(t2)
        f2 = QFormLayout()
        self.cmb_r_sh = QComboBox()
        self.cmb_r_sh.addItems(model.sheets)
        self.cmb_r_sh.setCurrentText(sheet)
        self.txt_r_cell = QLineEdit("C2")
        self.txt_r_vals = QLineEdit("1, 2, 5, 10")

        self.cmb_c_sh = QComboBox()
        self.cmb_c_sh.addItems(model.sheets)
        self.cmb_c_sh.setCurrentText(sheet)
        self.txt_c_cell = QLineEdit("D2")
        self.txt_c_vals = QLineEdit("10000, 20000, 30000")

        self.cmb_o2_sh = QComboBox()
        self.cmb_o2_sh.addItems(model.sheets)
        self.cmb_o2_sh.setCurrentText(sheet)
        self.txt_o2_cell = QLineEdit("H7" if sheet == "Penjualan" else "B4")

        rr_box = QHBoxLayout(); rr_box.addWidget(self.cmb_r_sh); rr_box.addWidget(self.txt_r_cell)
        rc_box = QHBoxLayout(); rc_box.addWidget(self.cmb_c_sh); rc_box.addWidget(self.txt_c_cell)
        ro_box = QHBoxLayout(); ro_box.addWidget(self.cmb_o2_sh); ro_box.addWidget(self.txt_o2_cell)
        f2.addRow("Row Input Cell:", rr_box)
        f2.addRow("Row Values (koma):", self.txt_r_vals)
        f2.addRow("Col Input Cell:", rc_box)
        f2.addRow("Col Values (koma):", self.txt_c_vals)
        f2.addRow("Target Output Cell:", ro_box)
        l2.addLayout(f2)

        b_row2 = QHBoxLayout()
        b_run2 = QPushButton("Run 2D Matrix")
        b_run2.setProperty("excelPrimary", True)
        b_run2.clicked.connect(self._run_2d)
        self.b_ins_2d = QPushButton("Insert Matrix to New Sheet")
        self.b_ins_2d.setProperty("excelSecondary", True)
        self.b_ins_2d.setEnabled(False)
        self.b_ins_2d.clicked.connect(self._insert_2d_sheet)
        b_row2.addWidget(b_run2)
        b_row2.addWidget(self.b_ins_2d)
        l2.addLayout(b_row2)

        self.tbl2 = QTableWidget(0, 0)
        l2.addWidget(self.tbl2, 1)
        tabs.addTab(t2, "2D Matrix")

        root.addWidget(tabs, 1)

    def _run(self) -> None:
        try:
            vals = [float(x.strip()) for x in self.txt_values.text().split(",") if x.strip()]
        except ValueError:
            QMessageBox.warning(self, "Error", "Masukkan daftar angka dipisahkan koma.")
            return
        rows = sensitivity_table_1d(
            self.model,
            self.cmb_in_sh.currentText(),
            self.txt_in_cell.text(),
            vals,
            [(self.cmb_out_sh.currentText(), self.txt_out_cell.text())],
        )
        self.tbl.setRowCount(len(rows))
        for i, (iv, outs) in enumerate(rows):
            self.tbl.setItem(i, 0, QTableWidgetItem(f"{iv:,.2f}"))
            ov = outs[0]
            txt = f"{ov:,.2f}" if isinstance(ov, (int, float)) else str(ov)
            self.tbl.setItem(i, 1, QTableWidgetItem(txt))
        self.tbl.resizeColumnsToContents()

    def _run_2d(self) -> None:
        try:
            r_vals = [float(x.strip()) for x in self.txt_r_vals.text().split(",") if x.strip()]
            c_vals = [float(x.strip()) for x in self.txt_c_vals.text().split(",") if x.strip()]
        except ValueError:
            QMessageBox.warning(self, "Error", "Row/Col values harus berupa angka dipisahkan koma.")
            return
        if not r_vals or not c_vals:
            return
        mat = sensitivity_table_2d(
            self.model,
            self.cmb_r_sh.currentText(),
            self.txt_r_cell.text(),
            r_vals,
            self.cmb_c_sh.currentText(),
            self.txt_c_cell.text(),
            c_vals,
            self.cmb_o2_sh.currentText(),
            self.txt_o2_cell.text(),
        )
        self._last_2d = (r_vals, c_vals, mat)
        self.b_ins_2d.setEnabled(True)
        self.tbl2.setRowCount(len(r_vals))
        self.tbl2.setColumnCount(len(c_vals))
        self.tbl2.setHorizontalHeaderLabels([f"{cv:g}" for cv in c_vals])
        self.tbl2.setVerticalHeaderLabels([f"{rv:g}" for rv in r_vals])
        for ri, row in enumerate(mat):
            for ci_idx, ov in enumerate(row):
                txt = f"{ov:,.2f}" if isinstance(ov, (int, float)) else str(ov)
                self.tbl2.setItem(ri, ci_idx, QTableWidgetItem(txt))
        self.tbl2.resizeColumnsToContents()

    def _insert_2d_sheet(self) -> None:
        if not self._last_2d:
            return
        from engine.data_engine import _safe_sheet_title
        r_vals, c_vals, mat = self._last_2d
        sh = _safe_sheet_title(self.model, "Sensitivity_2D", "Sensitivity_2D")
        self.model.add_sheet(sh)
        self.model.set_cell(sh, "A1", f"{self.txt_r_cell.text().upper()} \\ {self.txt_c_cell.text().upper()}", recalc=False)
        for ci_idx, cv in enumerate(c_vals, 2):
            self.model.set_cell(sh, f"{get_column_letter(ci_idx)}1", cv, recalc=False)
        for ri, (rv, row) in enumerate(zip(r_vals, mat), 2):
            self.model.set_cell(sh, f"A{ri}", rv, recalc=False)
            for ci_idx, ov in enumerate(row, 2):
                self.model.set_cell(sh, f"{get_column_letter(ci_idx)}{ri}", ov, recalc=False)
        self.model._rebuild_analysis(recalc_all=True)
        self.model.auto_format_table(sh)
        self.sheetCreated.emit(sh)
        self.accept()


class AutoPivotDialog(QDialog):
    """Creates a live formula-driven 1D or 2D Matrix Pivot Summary sheet without manual formulas."""

    pivotCreated = Signal(str)

    def __init__(self, model: Any, sheet: str, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setWindowTitle("Auto Pivot & 2D Cross-Tab Matrix")
        self.resize(410, 250)
        self.model = model
        self.sheet = sheet

        lay = QVBoxLayout(self)
        form = QFormLayout()
        _, max_c = model.sheet_dims.get(sheet, (1, 1))
        cols = [(c, model.col_headers.get((sheet, c)) or f"Kolom {get_column_letter(c)}") for c in range(1, max_c + 1)]

        self.cmb_group = QComboBox()
        self.cmb_col = QComboBox()
        self.cmb_col.addItem("(None — 1D Summary Table)", None)
        self.cmb_val = QComboBox()
        for c, hdr in cols:
            self.cmb_group.addItem(f"{get_column_letter(c)} — {hdr}", c)
            self.cmb_col.addItem(f"{get_column_letter(c)} — {hdr}", c)
            self.cmb_val.addItem(f"{get_column_letter(c)} — {hdr}", c)
        if len(cols) >= 5:
            self.cmb_group.setCurrentIndex(4)
            self.cmb_val.setCurrentIndex(len(cols) - 1)

        self.cmb_agg = QComboBox()
        self.cmb_agg.addItems(["SUM", "AVERAGE", "COUNT", "MIN", "MAX"])

        form.addRow("Baris (Row Field):", self.cmb_group)
        form.addRow("Kolom Matriks (Opsional 2D):", self.cmb_col)
        form.addRow("Nilai (Values Field):", self.cmb_val)
        form.addRow("Metode Rekap:", self.cmb_agg)
        lay.addLayout(form)

        b_go = QPushButton("Create Pivot Sheet")
        b_go.setProperty("excelPrimary", True)
        b_go.clicked.connect(self._create)
        lay.addWidget(b_go)

    def _create(self) -> None:
        g_col = self.cmb_group.currentData()
        c_col = self.cmb_col.currentData()
        v_col = self.cmb_val.currentData()
        agg = self.cmb_agg.currentText()
        if not g_col or not v_col:
            return
        name = auto_create_pivot_sheet(
            self.model, self.sheet, int(g_col), int(v_col), agg,
            col_field=int(c_col) if c_col is not None else None,
        )
        self.pivotCreated.emit(name)
        self.accept()


class _ChartCanvas(QWidget):
    """Crisp Fluent QPainter Chart renderer (Column, Line, Pie)."""

    def __init__(self, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.chart_type = "bar"
        self.labels: List[str] = []
        self.values: List[float] = []
        self.title: str = ""
        self.setMinimumSize(480, 300)

    def set_data(self, chart_type: str, title: str, labels: List[str], values: List[float]) -> None:
        self.chart_type = chart_type
        self.title = title
        self.labels = labels
        self.values = values
        self.update()

    def paintEvent(self, event) -> None:
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        p.fillRect(self.rect(), QColor("#FFFFFF"))

        w, h = self.width(), self.height()
        p.setPen(QColor("#252423"))
        p.setFont(QFont("Segoe UI", 11, QFont.Weight.Bold))
        p.drawText(QRectF(10, 8, w - 20, 26), Qt.AlignmentFlag.AlignCenter, self.title or "Excel Chart")

        if not self.values:
            p.setPen(QColor("#605E5C"))
            p.setFont(QFont("Segoe UI", 10))
            p.drawText(self.rect(), Qt.AlignmentFlag.AlignCenter, "Tidak ada data angka pada kolom terpilih.")
            p.end()
            return

        palette = [QColor("#107C41"), QColor("#0078D4"), QColor("#D97706"), QColor("#744DA9"), QColor("#C42B1C"), QColor("#038387")]
        margin_l, margin_r, margin_t, margin_b = 70, 25, 44, 52
        plot = QRectF(margin_l, margin_t, max(50, w - margin_l - margin_r), max(50, h - margin_t - margin_b))

        if self.chart_type == "pie":
            tot = sum(max(0.0, v) for v in self.values) or 1.0
            side = min(plot.width() * 0.52, plot.height())
            pie_rect = QRectF(plot.left() + 10, plot.top() + (plot.height() - side) / 2, side, side)
            start_ang = 0.0
            max_leg = max(1, int(plot.height() // 20))
            lx = pie_rect.right() + 24
            for idx, (lbl, val) in enumerate(zip(self.labels, self.values)):
                span = (max(0.0, val) / tot) * 360.0
                col = palette[idx % len(palette)]
                p.setBrush(col)
                p.setPen(QPen(QColor("#FFFFFF"), 1.5))
                p.drawPie(pie_rect, int(start_ang * 16), int(span * 16))
                # Legend (avoid clipping past plot bottom)
                if idx < max_leg - (1 if len(self.values) > max_leg else 0):
                    ly = plot.top() + idx * 20
                    p.fillRect(QRectF(lx, ly + 4, 12, 12), col)
                    p.setPen(QColor("#252423"))
                    p.setFont(QFont("Segoe UI", 9))
                    p.drawText(QRectF(lx + 18, ly, max(20.0, w - lx - 24), 18), Qt.AlignmentFlag.AlignVCenter, f"{lbl} ({max(0.0, val)/tot*100:.1f}%)")
                start_ang += span
            if len(self.values) > max_leg:
                ly = plot.top() + (max_leg - 1) * 20
                p.setPen(QColor("#605E5C"))
                p.setFont(QFont("Segoe UI", 8))
                p.drawText(QRectF(lx, ly, max(20.0, w - lx - 24), 18), Qt.AlignmentFlag.AlignVCenter, f"... (+{len(self.values) - (max_leg - 1)} lainnya)")
            p.end()
            return

        min_v = min(min(self.values), 0.0)
        max_v = max(max(self.values), 0.0)
        if abs(max_v - min_v) < 1e-12:
            max_v = min_v + 1.0
        span_v = max_v - min_v
        p.setPen(QPen(QColor("#E1DFDD"), 1))
        for step in range(5):
            y = plot.bottom() - (plot.height() * step / 4.0)
            p.drawLine(QPointF(plot.left(), y), QPointF(plot.right(), y))
            tick_v = min_v + span_v * step / 4.0
            p.setPen(QColor("#605E5C"))
            p.setFont(QFont("Segoe UI", 8))
            p.drawText(QRectF(4, y - 8, margin_l - 10, 16), Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter, f"{tick_v:,.0f}")
            p.setPen(QPen(QColor("#E1DFDD"), 1))

        zero_y = plot.bottom() - ((0.0 - min_v) / span_v) * plot.height()
        if min_v < 0 < max_v:
            p.setPen(QPen(QColor("#8A8886"), 1.2))
            p.drawLine(QPointF(plot.left(), zero_y), QPointF(plot.right(), zero_y))

        n = len(self.values)
        slot_w = plot.width() / max(n, 1)
        pts: List[QPointF] = []
        for idx, (lbl, val) in enumerate(zip(self.labels, self.values)):
            vy = plot.bottom() - ((val - min_v) / span_v) * plot.height()
            cx = plot.left() + idx * slot_w + slot_w / 2
            pts.append(QPointF(cx, vy))
            if self.chart_type == "bar":
                bw = min(46.0, slot_w * 0.58)
                top_y = min(vy, zero_y)
                bar_h = max(1.0, abs(vy - zero_y)) if val != 0 else 0.0
                bar_r = QRectF(cx - bw / 2, top_y, bw, bar_h)
                p.fillRect(bar_r, palette[idx % len(palette)])
            p.setPen(QColor("#252423"))
            p.setFont(QFont("Segoe UI", 8))
            p.drawText(QRectF(plot.left() + idx * slot_w, plot.bottom() + 4, slot_w, 34), Qt.AlignmentFlag.AlignHCenter | Qt.TextFlag.TextWordWrap, lbl[:16])

        if self.chart_type == "line" and len(pts) >= 1:
            p.setPen(QPen(QColor("#107C41"), 2.5))
            for i in range(len(pts) - 1):
                p.drawLine(pts[i], pts[i + 1])
            for pt in pts:
                p.setBrush(QColor("#107C41"))
                p.drawEllipse(pt, 4.5, 4.5)
        p.end()


class QuickChartDialog(QDialog):
    """Interactive Excel Chart Previewer & PNG Exporter."""

    def __init__(self, model: Any, sheet: str, parent: Optional[QWidget] = None, initial_type: str = "Column"):
        super().__init__(parent)
        self.setWindowTitle(f"Excel Charts — {sheet}")
        self.resize(660, 440)
        self.model = model
        self.sheet = sheet

        lay = QVBoxLayout(self)
        top = QHBoxLayout()
        _, max_c = model.sheet_dims.get(sheet, (1, 1))
        cols = [(c, model.col_headers.get((sheet, c)) or f"Kolom {get_column_letter(c)}") for c in range(1, max_c + 1)]

        self.cmb_lbl = QComboBox()
        self.cmb_val = QComboBox()
        for cmb_q in (self.cmb_lbl, self.cmb_val):
            cmb_q.setSizeAdjustPolicy(QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon)
            cmb_q.setMinimumContentsLength(14)
        for c, h in cols:
            self.cmb_lbl.addItem(f"{get_column_letter(c)} — {h}", c)
            self.cmb_val.addItem(f"{get_column_letter(c)} — {h}", c)
        if len(cols) >= 2:
            self.cmb_lbl.setCurrentIndex(1 if len(cols) > 2 else 0)
            self.cmb_val.setCurrentIndex(len(cols) - 1)

        self.cmb_type = QComboBox()
        self.cmb_type.addItems(["Column / Bar", "Line Chart", "Pie Chart"])
        if initial_type.lower().startswith("line"):
            self.cmb_type.setCurrentIndex(1)
        elif initial_type.lower().startswith("pie"):
            self.cmb_type.setCurrentIndex(2)

        b_save = QPushButton("Save PNG")
        b_save.setProperty("excelSecondary", True)
        b_save.clicked.connect(self._save_png)

        top.addWidget(QLabel("Label:"))
        top.addWidget(self.cmb_lbl)
        top.addWidget(QLabel("Nilai:"))
        top.addWidget(self.cmb_val)
        top.addWidget(self.cmb_type)
        top.addWidget(b_save)
        lay.addLayout(top)

        self.canvas = _ChartCanvas(self)
        lay.addWidget(self.canvas, 1)

        self.cmb_lbl.currentIndexChanged.connect(self._refresh)
        self.cmb_val.currentIndexChanged.connect(self._refresh)
        self.cmb_type.currentIndexChanged.connect(self._refresh)
        self._refresh()

    def _refresh(self) -> None:
        lc = self.cmb_lbl.currentData()
        vc = self.cmb_val.currentData()
        if not lc or not vc:
            return
        max_r, _ = self.model.sheet_dims.get(self.sheet, (1, 1))
        labels: List[str] = []
        values: List[float] = []
        for r in range(2, max_r + 1):
            a_ci = self.model.cells.get((self.sheet, f"A{r}"))
            if a_ci and isinstance(a_ci.raw, str) and a_ci.raw.strip().lower() in ("total", "grand total", "jumlah"):
                break
            l_ci = self.model.cells.get((self.sheet, f"{get_column_letter(int(lc))}{r}"))
            v_ci = self.model.cells.get((self.sheet, f"{get_column_letter(int(vc))}{r}"))
            if v_ci and v_ci.raw is not None:
                val = v_ci.cached_value if v_ci.is_formula else v_ci.raw
                if isinstance(val, (int, float)) and not isinstance(val, bool):
                    lbl_v = (l_ci.cached_value if l_ci.is_formula else l_ci.raw) if l_ci else f"Row {r}"
                    labels.append(str(lbl_v))
                    values.append(float(val))
        t_map = {0: "bar", 1: "line", 2: "pie"}
        v_hdr = self.model.col_headers.get((self.sheet, int(vc))) or get_column_letter(int(vc))
        self.canvas.set_data(t_map.get(self.cmb_type.currentIndex(), "bar"), f"{v_hdr} ({self.sheet})", labels, values)

    def _save_png(self) -> None:
        path, _ = QFileDialog.getSaveFileName(self, "Simpan Grafik", f"{self.sheet}_chart.png", "PNG Image (*.png)")
        if path:
            pm = self.canvas.grab()
            pm.save(path)


class WatchWindowDialog(QDialog):
    """Live non-modal Excel Watch Window tracking pinned cells across sheets."""

    jumpRequested = Signal(str, str)

    def __init__(self, model: Any, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setWindowTitle("Watch Window — Live Formula Monitor")
        self.resize(560, 280)
        self.model = model
        self.watched: List[Tuple[str, str]] = []
        self._active_getter = None

        lay = QVBoxLayout(self)
        top = QHBoxLayout()
        self.btn_add = QPushButton("+ Add Active Cell")
        self.btn_add.setProperty("excelPrimary", True)
        self.btn_del = QPushButton("Delete Watch")
        self.btn_del.setProperty("excelSecondary", True)
        top.addWidget(self.btn_add)
        top.addWidget(self.btn_del)
        top.addStretch()
        lay.addLayout(top)

        self.tbl = QTableWidget(0, 5)
        self.tbl.setHorizontalHeaderLabels(["Sheet", "Cell", "Name/Label", "Value", "Formula"])
        self.tbl.itemDoubleClicked.connect(self._on_dbl)
        lay.addWidget(self.tbl, 1)

        self.btn_add.clicked.connect(self._on_add_clicked)
        self.btn_del.clicked.connect(self._on_del_clicked)

    def bind_active_cell_getter(self, fn) -> None:
        self._active_getter = fn

    def add_watch(self, sheet: str, coord: str) -> None:
        key = (sheet, coord.upper())
        if key not in self.watched:
            self.watched.append(key)
        self.refresh_watches()

    def _on_add_clicked(self) -> None:
        if self._active_getter:
            sh, coord = self._active_getter()
            self.add_watch(sh, coord)

    def _on_del_clicked(self) -> None:
        r = self.tbl.currentRow()
        if 0 <= r < len(self.watched):
            self.watched.pop(r)
            self.refresh_watches()

    def _on_dbl(self, item: QTableWidgetItem) -> None:
        r = item.row()
        if 0 <= r < len(self.watched):
            self.jumpRequested.emit(*self.watched[r])

    def refresh_watches(self) -> None:
        self.tbl.setRowCount(len(self.watched))
        for idx, (sh, coord) in enumerate(self.watched):
            ci = self.model.cells.get((sh, coord))
            lbl = ci.label if ci else ""
            val = (ci.cached_value if ci and (ci.is_formula or ci.spill_parent is not None) else (ci.raw if ci else ""))
            form = str(ci.raw) if (ci and ci.is_formula) else ""
            for col_i, txt in enumerate([sh, coord, lbl, str(val if val is not None else ""), form]):
                self.tbl.setItem(idx, col_i, QTableWidgetItem(txt))


class NameManagerDialog(QDialog):
    """Defined Names Manager (e.g., TaxRate = 0.11 or Prices = Penjualan!D2:D5)."""

    namesChanged = Signal()

    def __init__(self, model: Any, current_sheet: str, active_range: str, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setWindowTitle("Name Manager (Defined Names)")
        self.resize(520, 340)
        self.model = model
        self.current_sheet = current_sheet

        lay = QVBoxLayout(self)
        form = QFormLayout()
        self.txt_name = QLineEdit()
        self.txt_name.setPlaceholderText("e.g. TaxRate or PriceRange")
        self.txt_ref = QLineEdit(f"{current_sheet}!{active_range}")
        form.addRow("Name:", self.txt_name)
        form.addRow("Refers to (=):", self.txt_ref)
        lay.addLayout(form)

        brow = QHBoxLayout()
        b_add = QPushButton("Save / Update Name")
        b_add.setProperty("excelPrimary", True)
        b_add.clicked.connect(self._save_name)
        b_del = QPushButton("Delete Selected")
        b_del.setProperty("excelSecondary", True)
        b_del.clicked.connect(self._del_name)
        brow.addWidget(b_add)
        brow.addWidget(b_del)
        lay.addLayout(brow)

        self.tbl = QTableWidget(0, 2)
        self.tbl.setHorizontalHeaderLabels(["Defined Name", "Refers To"])
        self.tbl.setColumnWidth(0, 180)
        self.tbl.setColumnWidth(1, 300)
        lay.addWidget(self.tbl, 1)
        self._refresh()

    def _refresh(self) -> None:
        items = sorted(self.model.defined_names.items())
        self.tbl.setRowCount(len(items))
        for r, (k, v) in enumerate(items):
            self.tbl.setItem(r, 0, QTableWidgetItem(k))
            self.tbl.setItem(r, 1, QTableWidgetItem(v))

    def _save_name(self) -> None:
        n = self.txt_name.text().strip()
        ref = self.txt_ref.text().strip()
        if not n or not ref:
            return
        self.model.set_defined_name(n, ref)
        self._refresh()
        self.namesChanged.emit()

    def _del_name(self) -> None:
        r = self.tbl.currentRow()
        if r >= 0:
            it = self.tbl.item(r, 0)
            if it:
                self.model.delete_defined_name(it.text())
                self._refresh()
                self.namesChanged.emit()


class TextToColumnsDialog(QDialog):
    """Splits text in active column into adjacent columns using a chosen delimiter."""

    splitApplied = Signal(int)

    def __init__(self, model: Any, sheet: str, col_idx: int, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setWindowTitle(f"Text to Columns — Kolom {get_column_letter(col_idx)}")
        self.resize(400, 210)
        self.model = model
        self.sheet = sheet
        self.col_idx = col_idx

        lay = QVBoxLayout(self)
        form = QFormLayout()
        self.cmb_delim = QComboBox()
        self.cmb_delim.addItem("Comma (,)", ",")
        self.cmb_delim.addItem("Semicolon (;)", ";")
        self.cmb_delim.addItem("Space ( )", " ")
        self.cmb_delim.addItem("Hyphen (-)", "-")
        self.cmb_delim.addItem("Pipe (|)", "|")
        self.cmb_delim.addItem("Custom", "__CUSTOM__")
        self.txt_custom = QLineEdit()
        self.txt_custom.setPlaceholderText("Custom delimiter e.g. /")
        form.addRow("Delimiter:", self.cmb_delim)
        form.addRow("Custom:", self.txt_custom)
        lay.addLayout(form)

        b_go = QPushButton("Split Text Across Columns")
        b_go.setProperty("excelPrimary", True)
        b_go.clicked.connect(self._run)
        lay.addWidget(b_go)

    def _run(self) -> None:
        d = self.cmb_delim.currentData()
        if d == "__CUSTOM__":
            d = self.txt_custom.text()
        if not d:
            return
        cnt = self.model.split_text_to_columns(self.sheet, self.col_idx, str(d))
        self.splitApplied.emit(cnt)
        self.accept()


class AutoFilterDialog(QDialog):
    """Filter sheet rows by unique values in a column (1:1 Excel AutoFilter popup)."""

    filterApplied = Signal()

    def __init__(self, model: Any, sheet: str, col_idx: int, parent: Optional[QWidget] = None):
        super().__init__(parent)
        hdr = model.col_headers.get((sheet, col_idx)) or get_column_letter(col_idx)
        self.setWindowTitle(f"AutoFilter — {hdr}")
        self.resize(320, 360)
        self.model = model
        self.sheet = sheet
        self.col_idx = col_idx

        lay = QVBoxLayout(self)
        lay.addWidget(QLabel(f"Filter rows where '{hdr}' matches:"))
        self.lst = QListWidget()
        max_r, _ = model.sheet_dims.get(sheet, (1, 1))
        vals: List[str] = []
        seen = set()
        hidden = model.hidden_rows.get(sheet, set())
        visible_vals = set()
        for r in range(2, max_r + 1):
            ci = model.cells.get((sheet, f"{get_column_letter(col_idx)}{r}"))
            v = (ci.cached_value if ci and (ci.is_formula or ci.spill_parent is not None) else (ci.raw if ci else ""))
            s = "" if v is None else str(v)
            if r not in hidden:
                visible_vals.add(s)
            if s not in seen:
                seen.add(s)
                vals.append(s)
        for s in sorted(vals):
            it = QListWidgetItem(s if s else "(Blanks)")
            it.setData(Qt.ItemDataRole.UserRole, s)
            checked = (s in visible_vals) if hidden else True
            it.setCheckState(Qt.CheckState.Checked if checked else Qt.CheckState.Unchecked)
            self.lst.addItem(it)
        lay.addWidget(self.lst, 1)

        brow = QHBoxLayout()
        b_all = QPushButton("Select All")
        b_all.setProperty("excelSecondary", True)
        b_all.clicked.connect(lambda: self._set_all(True))
        b_none = QPushButton("Clear All")
        b_none.setProperty("excelSecondary", True)
        b_none.clicked.connect(lambda: self._set_all(False))
        b_ok = QPushButton("Apply Filter")
        b_ok.setProperty("excelPrimary", True)
        b_ok.clicked.connect(self._apply)
        brow.addWidget(b_all)
        brow.addWidget(b_none)
        brow.addWidget(b_ok)
        lay.addLayout(brow)

    def _set_all(self, chk: bool) -> None:
        st = Qt.CheckState.Checked if chk else Qt.CheckState.Unchecked
        for i in range(self.lst.count()):
            self.lst.item(i).setCheckState(st)

    def _apply(self) -> None:
        allowed = set()
        for i in range(self.lst.count()):
            it = self.lst.item(i)
            if it.checkState() == Qt.CheckState.Checked:
                allowed.add(str(it.data(Qt.ItemDataRole.UserRole)))
        self.model.apply_column_filter(self.sheet, self.col_idx, allowed)
        self.filterApplied.emit()
        self.accept()


class WorkbookStatsDialog(QDialog):
    """1:1 Review -> Workbook Statistics modal."""

    def __init__(self, stats: dict, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setWindowTitle("Workbook Statistics")
        self.resize(400, 360)
        lay = QVBoxLayout(self)
        hdr = QLabel("Workbook Statistics (Live Analysis)")
        hdr.setFont(QFont("Segoe UI", 12, QFont.Weight.Bold))
        lay.addWidget(hdr)
        tbl = QTableWidget(0, 2)
        tbl.setHorizontalHeaderLabels(["Metric", "Count"])
        tbl.setColumnWidth(0, 240)
        tbl.setColumnWidth(1, 110)
        rows = [
            ("Sheets", stats["sheets"]),
            ("Populated Cells", stats["total_cells"]),
            ("Input / Constant Cells", stats["inputs"]),
            ("Formula Cells", stats["formulas"]),
            ("Dynamic Array Spill Cells", stats["spilled_cells"]),
            ("Formula Errors", stats["errors"]),
            ("Detected Rule Patterns", stats["tables_rules"]),
            ("Comments / Notes", stats["comments"]),
            ("In-Cell Sparklines", stats["sparklines"]),
            ("Conditional Formatting Rules", stats["conditional_rules"]),
            ("Dropdown Validations", stats["data_validations"]),
            ("Defined Names", stats["defined_names"]),
            ("Protected Sheets", stats["protected_sheets"]),
        ]
        tbl.setRowCount(len(rows))
        for i, (k, v) in enumerate(rows):
            tbl.setItem(i, 0, QTableWidgetItem(k))
            tbl.setItem(i, 1, QTableWidgetItem(str(v)))
        lay.addWidget(tbl, 1)
        b_ok = QPushButton("Close")
        b_ok.setProperty("excelPrimary", True)
        b_ok.clicked.connect(self.accept)
        lay.addWidget(b_ok)

class ExcelOptionsDialog(QDialog):
    """AutoXsheet Options Dialog (General, Formulas, Data, Proofing, Save, Language, Accessibility, Advanced, Add-ins)."""

    optionsApplied = Signal(dict)

    def __init__(self, current_opts: dict, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setWindowTitle("AutoXsheet Options")
        self.setMinimumSize(780, 520)
        self.resize(840, 560)
        self._opts = dict(current_opts or {})

        root = QVBoxLayout(self)
        root.setContentsMargins(12, 12, 12, 12)
        root.setSpacing(10)

        body = QHBoxLayout()
        body.setSpacing(12)

        self.cat_list = QListWidget()
        self.cat_list.setFixedWidth(180)
        cats = [
            "General", "Formulas", "Data", "Proofing", "Save",
            "Language", "Accessibility", "Advanced", "Add-ins",
        ]
        for c in cats:
            it = QListWidgetItem(c)
            it.setSizeHint(it.sizeHint().__class__(160, 30))
            self.cat_list.addItem(it)
        body.addWidget(self.cat_list)

        self.stack = QStackedWidget()
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.Shape.NoFrame)
        scroll.setWidget(self.stack)
        body.addWidget(scroll, 1)
        root.addLayout(body, 1)

        def _make_page(title: str, desc: str) -> Tuple[QWidget, QVBoxLayout]:
            pw = QWidget()
            pl = QVBoxLayout(pw)
            pl.setContentsMargins(8, 4, 8, 8)
            pl.setSpacing(10)
            hdr = QLabel(title)
            hdr.setFont(QFont("Segoe UI", 13, QFont.Weight.DemiBold))
            hdr.setProperty("accentLabel", True)
            sub = QLabel(desc)
            sub.setWordWrap(True)
            sub.setStyleSheet("font-size: 11px;")
            sep = QFrame()
            sep.setFrameShape(QFrame.Shape.HLine)
            pl.addWidget(hdr)
            pl.addWidget(sub)
            pl.addWidget(sep)
            return pw, pl

        # 0. General
        p0, l0 = _make_page("General", "General options for working with AutoXsheet.")
        f0 = QFormLayout()
        from gui.excel_styles import list_theme_packs, resolve_theme_key
        from gui.excel_icons import list_icon_packs
        self.cmb_theme = QComboBox()
        for tid, tlabel, tmode, _sw in list_theme_packs():
            self.cmb_theme.addItem(f"{tlabel} ({tmode})", tid)
        idx_t = self.cmb_theme.findData(resolve_theme_key(str(self._opts.get("theme", "obsidian_pro"))))
        self.cmb_theme.setCurrentIndex(max(0, idx_t))

        self.cmb_icon_pack = QComboBox()
        self.cmb_icon_pack.addItem("Auto (Ikut UI ThemePack)", "auto")
        for pid, pname, _pacc in list_icon_packs():
            self.cmb_icon_pack.addItem(pname, pid)
        idx_ip = self.cmb_icon_pack.findData(str(self._opts.get("icon_pack", "auto")))
        self.cmb_icon_pack.setCurrentIndex(max(0, idx_ip))

        self.cmb_def_font = QComboBox()
        self.cmb_def_font.addItems(["Aptos Narrow", "Aptos", "Calibri", "Segoe UI", "Arial", "Consolas", "Times New Roman"])
        self.cmb_def_font.setCurrentText(str(self._opts.get("default_font", "Aptos Narrow")))

        self.spn_def_size = QSpinBox()
        self.spn_def_size.setRange(8, 36)
        self.spn_def_size.setValue(int(self._opts.get("default_font_size", 11)))

        self.txt_user_name = QLineEdit(str(self._opts.get("user_name", "Local User")))
        self.chk_live_explain = QCheckBox("Show live plain-language formula explanations in Formula Bar")
        self.chk_live_explain.setChecked(bool(self._opts.get("live_explain", True)))

        f0.addRow("Theme:", self.cmb_theme)
        f0.addRow("Icon Pack:", self.cmb_icon_pack)
        f0.addRow("Default Font:", self.cmb_def_font)
        f0.addRow("Default Font Size:", self.spn_def_size)
        f0.addRow("User Name:", self.txt_user_name)
        l0.addLayout(f0)
        l0.addWidget(self.chk_live_explain)
        l0.addStretch()
        self.stack.addWidget(p0)

        # 1. Formulas
        p1, l1 = _make_page("Formulas", "Change options related to formula calculation, performance, and error handling.")
        gb_calc = QGroupBox("Calculation options")
        cl = QVBoxLayout(gb_calc)
        self.rb_calc_auto = QRadioButton("Automatic calculation (Recalculate immediately on cell edit)")
        self.rb_calc_man = QRadioButton("Manual calculation (Recalculate with Calculate Now / F9)")
        is_auto = bool(self._opts.get("auto_recalc", True))
        self.rb_calc_auto.setChecked(is_auto)
        self.rb_calc_man.setChecked(not is_auto)
        cl.addWidget(self.rb_calc_auto)
        cl.addWidget(self.rb_calc_man)
        l1.addWidget(gb_calc)

        gb_err = QGroupBox("Working with formulas & Error Checking")
        el = QVBoxLayout(gb_err)
        self.chk_err_check = QCheckBox("Enable background error checking indicator (top-left red corner triangle)")
        self.chk_err_check.setChecked(bool(self._opts.get("error_checking", True)))
        self.chk_show_formulas = QCheckBox("Show formulas in cells instead of their calculated results (Ctrl+`)")
        self.chk_show_formulas.setChecked(bool(self._opts.get("show_formulas", False)))
        el.addWidget(self.chk_err_check)
        el.addWidget(self.chk_show_formulas)
        l1.addWidget(gb_err)
        l1.addStretch()
        self.stack.addWidget(p1)

        # 2. Data
        p2, l2 = _make_page("Data", "Change options related to data import, type coercion, and analysis.")
        self.chk_auto_num = QCheckBox("Automatically convert numeric text inputs (including leading zeros cleanup) to numbers")
        self.chk_auto_num.setChecked(bool(self._opts.get("auto_coerce_numbers", True)))
        l2.addWidget(self.chk_auto_num)
        l2.addStretch()
        self.stack.addWidget(p2)

        # 3. Proofing
        p3, l3 = _make_page("Proofing", "Change how AutoXsheet validates text and formulas.")
        self.chk_trim_paste = QCheckBox("Automatically trim extra spaces during data cleaning")
        self.chk_trim_paste.setChecked(bool(self._opts.get("auto_trim", True)))
        l3.addWidget(self.chk_trim_paste)
        l3.addStretch()
        self.stack.addWidget(p3)

        # 4. Save
        p4, l4 = _make_page("Save", "Customize how workbooks are saved locally.")
        self.chk_autosave = QCheckBox("AutoSave active workbook immediately after edits (when saved to disk)")
        self.chk_autosave.setChecked(bool(self._opts.get("autosave", False)))
        l4.addWidget(self.chk_autosave)
        l4.addWidget(QLabel("Default local format: Excel Workbook (*.xlsx)\nConfig store: portable_config.json (Zero registry writes)"))
        l4.addStretch()
        self.stack.addWidget(p4)

        # 5. Language
        p5, l5 = _make_page("Language", "Choose display and formula explanation language.")
        f5 = QFormLayout()
        self.cmb_lang = QComboBox()
        for code, lbl in [("id", "Bahasa Indonesia"), ("en", "English"), ("zh", "Chinese (中文)"), ("fr", "French (Français)")]:
            self.cmb_lang.addItem(lbl, code)
        idx_l = self.cmb_lang.findData(self._opts.get("language", "id"))
        self.cmb_lang.setCurrentIndex(max(0, idx_l))
        f5.addRow("Display & Formula Language:", self.cmb_lang)
        l5.addLayout(f5)
        l5.addStretch()
        self.stack.addWidget(p5)

        # 6. Accessibility
        p6, l6 = _make_page("Accessibility", "Configure status indicators and workbook accessibility auditing.")
        self.chk_audit_colors = QCheckBox("Highlight Input / Formula / Output / Error roles using Audit Color Coding")
        self.chk_audit_colors.setChecked(bool(self._opts.get("audit_mode", False)))
        l6.addWidget(self.chk_audit_colors)
        l6.addStretch()
        self.stack.addWidget(p6)

        # 7. Advanced
        p7, l7 = _make_page("Advanced", "Display and editing behavior options for worksheets.")
        f7 = QFormLayout()
        self.cmb_enter_dir = QComboBox()
        self.cmb_enter_dir.addItem("Down", "down")
        self.cmb_enter_dir.addItem("Right", "right")
        idx_d = self.cmb_enter_dir.findData(self._opts.get("enter_direction", "down"))
        self.cmb_enter_dir.setCurrentIndex(max(0, idx_d))
        f7.addRow("After pressing Enter, move selection:", self.cmb_enter_dir)
        l7.addLayout(f7)
        self.chk_gridlines = QCheckBox("Show gridlines on active worksheet")
        self.chk_gridlines.setChecked(bool(self._opts.get("gridlines", True)))
        self.chk_headings = QCheckBox("Show row and column headers")
        self.chk_headings.setChecked(bool(self._opts.get("headings", True)))
        self.chk_fbar = QCheckBox("Show formula bar")
        self.chk_fbar.setChecked(bool(self._opts.get("formula_bar_vis", True)))
        l7.addWidget(self.chk_gridlines)
        l7.addWidget(self.chk_headings)
        l7.addWidget(self.chk_fbar)
        l7.addStretch()
        self.stack.addWidget(p7)

        # 8. Add-ins
        p8, l8 = _make_page("Add-ins", "Manage AutoXsheet automation, analytics, AI && MCP engines.")
        lbl_p8 = QLabel(
            "Active AutoXsheet Built-in & Optional Modules:\n"
            "• Core Table Automation Engine (Formula Builder, Rule Builder, Hygiene, Diff, Pivot, Recipes, Export)\n"
            "• Multi-Provider AI Assistant (Local Offline, Ollama, Gemini, Kimi, Zhipu GLM, Groq, OpenRouter, DeepSeek, Copilot)\n"
            "• Accounting & Global Tax Studio (IFRS / GAAP + 43 Countries, Toggleable in Add-in Manager)\n"
            "• Statistics Studio: SPSS, SmartPLS (PLS-SEM), AMOS (CFA), EViews & Monte Carlo\n"
            "• SQL Query Workbench, REST/JSON Fetcher & MCP Server / Client Hub"
        )
        lbl_p8.setWordWrap(True)
        l8.addWidget(lbl_p8)
        l8.addStretch()
        self.stack.addWidget(p8)

        self.cat_list.currentRowChanged.connect(self.stack.setCurrentIndex)
        self.cat_list.setCurrentRow(0)

        btns = QHBoxLayout()
        btns.addStretch()
        b_ok = QPushButton("OK")
        b_ok.setProperty("excelPrimary", True)
        b_ok.setMinimumWidth(86)
        b_ok.clicked.connect(self._on_ok)
        b_cancel = QPushButton("Cancel")
        b_cancel.setMinimumWidth(86)
        b_cancel.clicked.connect(self.reject)
        btns.addWidget(b_ok)
        btns.addWidget(b_cancel)
        root.addLayout(btns)

    def _on_ok(self) -> None:
        res = {
            "theme": self.cmb_theme.currentData(),
            "icon_pack": self.cmb_icon_pack.currentData(),
            "default_font": self.cmb_def_font.currentText(),
            "default_font_size": int(self.spn_def_size.value()),
            "user_name": self.txt_user_name.text().strip() or "Local User",
            "live_explain": self.chk_live_explain.isChecked(),
            "auto_recalc": self.rb_calc_auto.isChecked(),
            "error_checking": self.chk_err_check.isChecked(),
            "show_formulas": self.chk_show_formulas.isChecked(),
            "auto_coerce_numbers": self.chk_auto_num.isChecked(),
            "auto_trim": self.chk_trim_paste.isChecked(),
            "autosave": self.chk_autosave.isChecked(),
            "language": self.cmb_lang.currentData(),
            "audit_mode": self.chk_audit_colors.isChecked(),
            "enter_direction": self.cmb_enter_dir.currentData(),
            "gridlines": self.chk_gridlines.isChecked(),
            "headings": self.chk_headings.isChecked(),
            "formula_bar_vis": self.chk_fbar.isChecked(),
        }
        self.optionsApplied.emit(res)
        self.accept()


class LookupMergeDialog(QDialog):
    """1-Click XLOOKUP Merge across sheets without memorizing formulas."""

    mergeApplied = Signal(int)

    def __init__(self, model: Any, target_sheet: str, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.model = model
        self.target_sheet = target_sheet
        self.setWindowTitle("Merge / Lookup Sheets (Auto XLOOKUP)")
        self.resize(480, 380)

        lay = QVBoxLayout(self)
        lbl_lm = QLabel(f"Auto-append lookup columns into '{target_sheet}' using =XLOOKUP:")
        lbl_lm.setWordWrap(True)
        lay.addWidget(lbl_lm)
        form = QFormLayout()

        _, max_c_t = self.model.sheet_dims.get(target_sheet, (1, 1))
        self.cmb_t_key = QComboBox()
        self.cmb_t_key.setSizeAdjustPolicy(QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon)
        self.cmb_t_key.setMinimumContentsLength(18)
        for c in range(1, max_c_t + 1):
            h = self.model.col_headers.get((target_sheet, c)) or get_column_letter(c)
            self.cmb_t_key.addItem(f"{get_column_letter(c)} — {h}", c)
        form.addRow("Target Key Column:", self.cmb_t_key)

        self.cmb_l_sheet = QComboBox()
        for sh in self.model.sheets:
            if sh != target_sheet:
                self.cmb_l_sheet.addItem(sh)
        if self.cmb_l_sheet.count() == 0:
            self.cmb_l_sheet.addItem(target_sheet)
        form.addRow("Source Lookup Sheet:", self.cmb_l_sheet)

        self.cmb_l_key = QComboBox()
        self.cmb_l_key.setSizeAdjustPolicy(QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon)
        self.cmb_l_key.setMinimumContentsLength(18)
        form.addRow("Source Key Column:", self.cmb_l_key)
        lay.addLayout(form)

        lay.addWidget(QLabel("Pilih kolom yang ingin ditarik ke Target Sheet:"))
        self.list_pull = QListWidget()
        self.list_pull.setSelectionMode(QListWidget.SelectionMode.MultiSelection)
        lay.addWidget(self.list_pull, 1)

        f_row = QHBoxLayout()
        self.chk_fuzzy = QCheckBox("Fuzzy Match (Toleransi Typo / Singkatan)")
        self.spn_fuzzy = QDoubleSpinBox()
        self.spn_fuzzy.setRange(0.40, 0.99)
        self.spn_fuzzy.setSingleStep(0.05)
        self.spn_fuzzy.setValue(0.75)
        self.spn_fuzzy.setEnabled(False)
        self.chk_fuzzy.toggled.connect(self.spn_fuzzy.setEnabled)
        f_row.addWidget(self.chk_fuzzy, 1)
        f_row.addWidget(QLabel("Min Score:"))
        f_row.addWidget(self.spn_fuzzy)
        lay.addLayout(f_row)

        self.cmb_l_sheet.currentTextChanged.connect(self._populate_source_cols)
        self._populate_source_cols(self.cmb_l_sheet.currentText())

        b_run = QPushButton("Gabungkan Otomatis")
        b_run.setProperty("excelPrimary", True)
        b_run.clicked.connect(self._run_merge)
        lay.addWidget(b_run)

    def _populate_source_cols(self, sh: str) -> None:
        self.cmb_l_key.clear()
        self.list_pull.clear()
        _, mc = self.model.sheet_dims.get(sh, (1, 1))
        for c in range(1, mc + 1):
            h = self.model.col_headers.get((sh, c)) or get_column_letter(c)
            lbl = f"{get_column_letter(c)} — {h}"
            self.cmb_l_key.addItem(lbl, c)
            it = QListWidgetItem(lbl)
            it.setData(Qt.ItemDataRole.UserRole, c)
            self.list_pull.addItem(it)

    def _run_merge(self) -> None:
        from engine.data_engine import lookup_merge_sheets
        pull_cols = [it.data(Qt.ItemDataRole.UserRole) for it in self.list_pull.selectedItems()]
        if not pull_cols:
            QMessageBox.warning(self, "Lookup Merge", "Pilih minimal 1 kolom sumber yang ingin ditarik.")
            return
        thresh = float(self.spn_fuzzy.value()) if self.chk_fuzzy.isChecked() else 1.0
        cnt = lookup_merge_sheets(
            self.model,
            self.target_sheet,
            int(self.cmb_t_key.currentData()),
            self.cmb_l_sheet.currentText(),
            int(self.cmb_l_key.currentData()),
            pull_cols,
            fuzzy_threshold=thresh,
        )
        self.mergeApplied.emit(cnt)
        self.accept()


class ReconcileSheetsDialog(QDialog):
    """Compare & Reconcile two sheets by ID Key & Amount (Invoice vs Bank, Stock vs Opname)."""

    reconcileCreated = Signal(str)

    def __init__(self, model: Any, active_sheet: str, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.model = model
        self.setWindowTitle("Reconcile / Bandingkan 2 Sheet")
        self.resize(460, 310)

        lay = QVBoxLayout(self)
        lbl_rec = QLabel("Compare two sheets by Key & Value columns (generates Reconcile_Diff sheet):")
        lbl_rec.setWordWrap(True)
        lay.addWidget(lbl_rec)
        form = QFormLayout()

        self.cmb_sh_a = QComboBox()
        self.cmb_sh_b = QComboBox()
        for sh in self.model.sheets:
            self.cmb_sh_a.addItem(sh)
            self.cmb_sh_b.addItem(sh)
        self.cmb_sh_a.setCurrentText(active_sheet)
        if self.cmb_sh_b.count() > 1:
            self.cmb_sh_b.setCurrentIndex(1 if self.cmb_sh_a.currentIndex() == 0 else 0)

        self.cmb_key_a = QComboBox()
        self.cmb_val_a = QComboBox()
        self.cmb_key_b = QComboBox()
        self.cmb_val_b = QComboBox()

        form.addRow("Sheet A (Acuan):", self.cmb_sh_a)
        form.addRow("Key Column A:", self.cmb_key_a)
        form.addRow("Amount/Value Column A:", self.cmb_val_a)
        form.addRow("Sheet B (Pembanding):", self.cmb_sh_b)
        form.addRow("Key Column B:", self.cmb_key_b)
        form.addRow("Amount/Value Column B:", self.cmb_val_b)
        lay.addLayout(form)

        self.cmb_sh_a.currentTextChanged.connect(lambda sh: self._fill_cols(sh, self.cmb_key_a, self.cmb_val_a))
        self.cmb_sh_b.currentTextChanged.connect(lambda sh: self._fill_cols(sh, self.cmb_key_b, self.cmb_val_b))
        self._fill_cols(self.cmb_sh_a.currentText(), self.cmb_key_a, self.cmb_val_a)
        self._fill_cols(self.cmb_sh_b.currentText(), self.cmb_key_b, self.cmb_val_b)

        b_go = QPushButton("Buat Sheet Rekonsiliasi Otomatis")
        b_go.setProperty("excelPrimary", True)
        b_go.clicked.connect(self._run_reconcile)
        lay.addWidget(b_go)

    def _fill_cols(self, sh: str, k_cmb: QComboBox, v_cmb: QComboBox) -> None:
        k_cmb.clear()
        v_cmb.clear()
        _, mc = self.model.sheet_dims.get(sh, (1, 1))
        for c in range(1, mc + 1):
            h = self.model.col_headers.get((sh, c)) or get_column_letter(c)
            lbl = f"{get_column_letter(c)} — {h}"
            k_cmb.addItem(lbl, c)
            v_cmb.addItem(lbl, c)
        if v_cmb.count() > 1:
            v_cmb.setCurrentIndex(v_cmb.count() - 1)

    def _run_reconcile(self) -> None:
        from engine.data_engine import reconcile_two_sheets
        out_sh = reconcile_two_sheets(
            self.model,
            self.cmb_sh_a.currentText(),
            int(self.cmb_key_a.currentData()),
            int(self.cmb_val_a.currentData()),
            self.cmb_sh_b.currentText(),
            int(self.cmb_key_b.currentData()),
            int(self.cmb_val_b.currentData()),
        )
        self.reconcileCreated.emit(out_sh)
        self.accept()


class CleanStandardizeDialog(QDialog):
    """Office Data Standardization: Case, Currency Text->Number, Dates, Fill-Down Blanks, PII Mask."""

    cleanedApplied = Signal(int)

    def __init__(self, model: Any, sheet: str, active_col: int, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.model = model
        self.sheet = sheet
        self.setWindowTitle(f"Clean & Standardize Data — {sheet}")
        self.resize(440, 260)

        lay = QVBoxLayout(self)
        form = QFormLayout()
        _, mc = self.model.sheet_dims.get(sheet, (1, 1))
        self.cmb_col = QComboBox()
        for c in range(1, max(mc, active_col) + 1):
            h = self.model.col_headers.get((sheet, c)) or get_column_letter(c)
            self.cmb_col.addItem(f"{get_column_letter(c)} — {h}", c)
        idx = self.cmb_col.findData(active_col)
        if idx >= 0:
            self.cmb_col.setCurrentIndex(idx)

        self.cmb_mode = QComboBox()
        self.cmb_mode.setSizeAdjustPolicy(QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon)
        self.cmb_mode.setMinimumContentsLength(24)
        modes = [
            ("Convert Currency Text -> Number ('$1,500.50' / 'Rp 1.500' -> number)", "currency_to_num"),
            ("Standardize Mixed Dates -> YYYY-MM-DD ('6 Des 2026' -> '2026-12-06')", "normalize_date"),
            ("Fill Down Merged/Blank Group Cells (SAP/ERP Export)", "fill_down_blanks"),
            ("Title Case / Proper Name ('budi santoso' -> 'Budi Santoso')", "proper"),
            ("UPPERCASE ALL", "upper"),
            ("lowercase all", "lower"),
            ("Mask Sensitive ID / Phone (3271****004)", "mask_pii"),
            ("Remove Completely Blank Rows on Sheet", "remove_blank_rows"),
        ]
        for lbl, m in modes:
            self.cmb_mode.addItem(lbl, m)

        form.addRow("Target Column:", self.cmb_col)
        form.addRow("Operation:", self.cmb_mode)
        lay.addLayout(form)

        b_apply = QPushButton("Jalankan Standarisasi Sekarang")
        b_apply.setProperty("excelPrimary", True)
        b_apply.clicked.connect(self._run_clean)
        lay.addWidget(b_apply)

    def _run_clean(self) -> None:
        from engine.data_engine import standardize_office_column
        cnt = standardize_office_column(
            self.model, self.sheet, int(self.cmb_col.currentData()), str(self.cmb_mode.currentData())
        )
        self.cleanedApplied.emit(cnt)
        self.accept()


class FunctionHelpDialog(QDialog):
    """Searchable AutoXsheet Function Reference built directly from engine.formula_kb.FUNCTION_KB."""

    wizardRequested = Signal(str)

    def __init__(self, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setWindowTitle("AutoXsheet Function Dictionary")
        self.resize(680, 440)
        lay = QVBoxLayout(self)
        self.txt_q = QLineEdit()
        self.txt_q.setPlaceholderText("Filter functions (e.g. UNIQUE, XLOOKUP, REGEX, LET, SUMIFS)...")
        self.txt_q.textChanged.connect(self._populate)
        lay.addWidget(self.txt_q)

        self.tbl = QTableWidget(0, 4)
        self.tbl.setHorizontalHeaderLabels(["Function", "Category", "Syntax", "Description"])
        self.tbl.setColumnWidth(0, 110)
        self.tbl.setColumnWidth(1, 110)
        self.tbl.setColumnWidth(2, 180)
        self.tbl.setColumnWidth(3, 240)
        lay.addWidget(self.tbl, 1)

        b_wiz = QPushButton("Open Selected Function in Guided Wizard")
        b_wiz.setProperty("excelPrimary", True)
        b_wiz.clicked.connect(self._launch)
        lay.addWidget(b_wiz)
        self._populate("")

    def _populate(self, q: str) -> None:
        ql = q.strip().lower()
        rows = []
        for fn, info in sorted(FUNCTION_KB.items()):
            if ql and ql not in fn.lower() and ql not in info.summary_id.lower() and ql not in info.category.lower():
                continue
            syntax = f"={fn}({', '.join(a.name for a in info.args)})"
            rows.append((fn, info.category, syntax, info.summary_id))
        self.tbl.setRowCount(len(rows))
        for r, tup in enumerate(rows):
            for c, val in enumerate(tup):
                self.tbl.setItem(r, c, QTableWidgetItem(val))

    def _launch(self) -> None:
        r = self.tbl.currentRow()
        if r >= 0:
            fn = self.tbl.item(r, 0).text()
            self.wizardRequested.emit(fn)
            self.accept()


class WorkbookAuditDialog(QDialog):
    """Workbook Quality Inspector with 1-Click Auto-Fix & Wall Street Color Coding."""

    jumpRequested = Signal(str, str)
    modelFixed = Signal()

    def __init__(self, model: Any, sheet: str, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setWindowTitle(f"Workbook Quality Audit — {sheet}")
        self.resize(680, 440)
        self.model = model
        self.sheet = sheet

        lay = QVBoxLayout(self)
        top = QHBoxLayout()
        self.lbl_score = QLabel("")
        self.lbl_score.setFont(QFont("Segoe UI", 12, QFont.Weight.Bold))
        self.lbl_score.setObjectName("PaneTitleLabel")
        self.lbl_score.setWordWrap(True)
        b_fix = QPushButton("Auto-Fix Safe Issues")
        b_fix.setProperty("excelPrimary", True)
        b_fix.clicked.connect(self._auto_fix)
        b_ws = QPushButton("Wall Street Colors")
        b_ws.setProperty("excelSecondary", True)
        b_ws.clicked.connect(self._wall_street)
        top.addWidget(self.lbl_score, 1)
        top.addWidget(b_ws)
        top.addWidget(b_fix)
        lay.addLayout(top)

        self.tbl = QTableWidget(0, 4)
        self.tbl.setHorizontalHeaderLabels(["Cell", "Severity", "Category", "Finding (Double-click to jump)"])
        self.tbl.setColumnWidth(0, 70)
        self.tbl.setColumnWidth(1, 80)
        self.tbl.setColumnWidth(2, 150)
        self.tbl.setColumnWidth(3, 340)
        self.tbl.itemDoubleClicked.connect(self._on_dbl)
        lay.addWidget(self.tbl, 1)

        self._refresh()

    def _refresh(self) -> None:
        from engine.pro_skills import audit_workbook_pro
        rep = audit_workbook_pro(self.model, self.sheet)
        self.lbl_score.setText(
            f"Quality Score: {rep['quality_score']}/100  |  Issues: {rep['issue_count']}"
        )
        issues = rep["issues"]
        self.tbl.setRowCount(len(issues))
        for r, it in enumerate(issues):
            self.tbl.setItem(r, 0, QTableWidgetItem(it["coord"]))
            self.tbl.setItem(r, 1, QTableWidgetItem(it["severity"]))
            self.tbl.setItem(r, 2, QTableWidgetItem(it["category"]))
            self.tbl.setItem(r, 3, QTableWidgetItem(it["message"]))

    def _auto_fix(self) -> None:
        from engine.pro_skills import auto_fix_workbook_issues
        res = auto_fix_workbook_issues(self.model, self.sheet)
        self._refresh()
        self.modelFixed.emit()
        QMessageBox.information(
            self, "Auto-Fix Applied",
            f"Formatted numbers: {res['formatted']}\n"
            f"Protected divisions (IFERROR): {res['wrapped_iferror']}\n"
            f"Froze top header: {res['frozen']}"
        )

    def _wall_street(self) -> None:
        from engine.pro_skills import apply_wall_street_color_coding
        cnt = apply_wall_street_color_coding(self.model, self.sheet)
        self.modelFixed.emit()
        QMessageBox.information(
            self, "Wall Street Color Coding",
            f"Applied institutional colors to {cnt} cell(s):\n"
            "- Blue (#0000FF): Input / Assumptions\n"
            "- Black (#000000): Same-Sheet Formulas\n"
            "- Green (#008000): Cross-Sheet Links"
        )

    def _on_dbl(self, item: QTableWidgetItem) -> None:
        coord_it = self.tbl.item(item.row(), 0)
        if coord_it and coord_it.text():
            self.jumpRequested.emit(self.sheet, coord_it.text())


class DataProfileDialog(QDialog):
    """Tabular Data Profiler showing types, nulls, uniques, min/max/avg/stdev for every column."""

    def __init__(self, model: Any, sheet: str, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setWindowTitle(f"Data Profiler — {sheet}")
        self.resize(820, 420)
        from engine.pro_skills import profile_sheet_data
        prof = profile_sheet_data(model, sheet)

        lay = QVBoxLayout(self)
        hdr = QLabel(f"Sheet '{sheet}' — {prof['row_count']} Data Row(s), {prof['col_count']} Column(s)")
        hdr.setFont(QFont("Segoe UI", 11, QFont.Weight.Bold))
        lay.addWidget(hdr)

        tbl = QTableWidget(0, 10)
        tbl.setHorizontalHeaderLabels(["Col", "Header", "Type", "Non-Null", "Blanks", "Unique", "Min", "Max", "Average", "Top Values"])
        cols = prof["columns"]
        tbl.setRowCount(len(cols))
        for r, c in enumerate(cols):
            vals = [
                c["col"],
                c["header"],
                c["type"],
                str(c["non_null"]),
                str(c["blanks"]),
                str(c["unique"]),
                f"{c['min']:,.2f}" if c["min"] is not None else "-",
                f"{c['max']:,.2f}" if c["max"] is not None else "-",
                f"{c['avg']:,.2f}" if c["avg"] is not None else "-",
                c["top"] or "-",
            ]
            for ci, v in enumerate(vals):
                tbl.setItem(r, ci, QTableWidgetItem(v))
        tbl.resizeColumnsToContents()
        lay.addWidget(tbl, 1)

        b_ok = QPushButton("Close")
        b_ok.setProperty("excelPrimary", True)
        b_ok.clicked.connect(self.accept)
        lay.addWidget(b_ok)


class UnpivotDialog(QDialog):
    """Power Query-style Unpivot Columns -> Rows Dialog."""

    unpivotCreated = Signal(str)

    def __init__(self, model: Any, sheet: str, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.model = model
        self.sheet = sheet
        self.setWindowTitle(f"Unpivot Columns to Rows — {sheet}")
        self.resize(440, 360)

        lay = QVBoxLayout(self)
        lbl_unp = QLabel("Select ID columns to keep fixed (all other columns will be unpivoted into rows):")
        lbl_unp.setWordWrap(True)
        lay.addWidget(lbl_unp)
        self.lst_id = QListWidget()
        self.lst_id.setSelectionMode(QListWidget.SelectionMode.MultiSelection)
        _, max_c = model.sheet_dims.get(sheet, (1, 1))
        for c in range(1, max_c + 1):
            h = model.col_headers.get((sheet, c)) or get_column_letter(c)
            it = QListWidgetItem(f"{get_column_letter(c)} — {h}")
            it.setData(Qt.ItemDataRole.UserRole, c)
            if c == 1:
                it.setSelected(True)
            self.lst_id.addItem(it)
        lay.addWidget(self.lst_id, 1)

        form = QFormLayout()
        self.txt_var = QLineEdit("Attribute")
        self.txt_val = QLineEdit("Value")
        self.chk_skip = QCheckBox("Lewati sel nilai kosong")
        self.chk_skip.setChecked(True)
        form.addRow("Nama Kolom Atribut:", self.txt_var)
        form.addRow("Nama Kolom Nilai:", self.txt_val)
        form.addRow("", self.chk_skip)
        lay.addLayout(form)

        b_go = QPushButton("Unpivot ke Sheet Baru")
        b_go.setProperty("excelPrimary", True)
        b_go.clicked.connect(self._run)
        lay.addWidget(b_go)

    def _run(self) -> None:
        from engine.data_engine import unpivot_sheet
        id_cols = [int(it.data(Qt.ItemDataRole.UserRole)) for it in self.lst_id.selectedItems()]
        try:
            out_sh = unpivot_sheet(
                self.model,
                self.sheet,
                id_cols,
                var_name=self.txt_var.text().strip() or "Attribute",
                val_name=self.txt_val.text().strip() or "Value",
                skip_blanks=self.chk_skip.isChecked(),
            )
            self.unpivotCreated.emit(out_sh)
            self.accept()
        except Exception as e:
            QMessageBox.warning(self, "Unpivot", str(e))


class SheetDiffDialog(QDialog):
    """Cell-by-Cell Worksheet Comparison (Spreadsheet Inquire / Compare Sheets)."""

    diffCreated = Signal(str)

    def __init__(self, model: Any, active_sheet: str, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.model = model
        self.setWindowTitle("Compare Two Sheets (Cell-by-Cell Diff)")
        self.resize(420, 210)

        lay = QVBoxLayout(self)
        form = QFormLayout()
        self.cmb_a = QComboBox()
        self.cmb_b = QComboBox()
        self.cmb_a.addItems(model.sheets)
        self.cmb_b.addItems(model.sheets)
        self.cmb_a.setCurrentText(active_sheet)
        if len(model.sheets) > 1:
            self.cmb_b.setCurrentIndex(1 if self.cmb_a.currentIndex() == 0 else 0)
        form.addRow("Sheet Acuan (A):", self.cmb_a)
        form.addRow("Sheet Pembanding (B):", self.cmb_b)
        lay.addLayout(form)

        b_go = QPushButton("Bandingkan Sel-per-Sel Sekarang")
        b_go.setProperty("excelPrimary", True)
        b_go.clicked.connect(self._run)
        lay.addWidget(b_go)

    def _run(self) -> None:
        from engine.data_engine import compare_sheets_diff
        sh_a = self.cmb_a.currentText()
        sh_b = self.cmb_b.currentText()
        if sh_a == sh_b:
            QMessageBox.warning(self, "Compare Sheets", "Pilih 2 sheet yang berbeda.")
            return
        out_sh, stats = compare_sheets_diff(self.model, sh_a, sh_b)
        QMessageBox.information(
            self, "Sheet Diff Summary",
            f"Perbedaan ditulis ke sheet '{out_sh}':\n"
            f"- Modified: {stats['modified']}\n"
            f"- Only in {sh_a}: {stats['only_in_a']}\n"
            f"- Only in {sh_b}: {stats['only_in_b']}\n"
            f"- Identical cells: {stats['same']}",
        )
        self.diffCreated.emit(out_sh)
        self.accept()


class AutomationRecipeDialog(QDialog):
    """Replayable Macro / Power-Query-Style Pipeline Runner & Editor."""

    recipeApplied = Signal(str)

    def __init__(self, model: Any, active_sheet: str, active_col: int, parent: Optional[QWidget] = None):
        super().__init__(parent)
        from engine.recipe_engine import RecipeStep, load_recipes
        self.model = model
        self.sheet = active_sheet
        self.active_col = active_col
        self._recipes = load_recipes()
        self.setWindowTitle(f"Automation Recipes / Macro Pipelines — {active_sheet}")
        self.resize(620, 440)

        lay = QVBoxLayout(self)
        top = QHBoxLayout()
        self.cmb_recipe = QComboBox()
        self.cmb_recipe.addItems(list(self._recipes.keys()))
        self.cmb_recipe.currentTextChanged.connect(self._load_steps)
        b_new = QPushButton("Save As...")
        b_new.setProperty("excelSecondary", True)
        b_new.clicked.connect(self._save_as_recipe)
        top.addWidget(QLabel("Recipe:"))
        top.addWidget(self.cmb_recipe, 1)
        top.addWidget(b_new)
        lay.addLayout(top)

        self.lst_steps = QListWidget()
        lay.addWidget(self.lst_steps, 1)

        add_row = QHBoxLayout()
        self.cmb_op = QComboBox()
        for lbl, op in [
            ("Trim & Clean Whitespace", "trim_clean"),
            ("Remove Duplicate Rows (Active Col)", "remove_duplicates"),
            ("Standardize: Currency Rp -> Number (Active Col)", "std_currency"),
            ("Standardize: Normalize Dates (Active Col)", "std_date"),
            ("Standardize: Fill-Down Blanks (Active Col)", "std_fill"),
            ("Standardize: Proper Case (Active Col)", "std_proper"),
            ("Remove Blank Rows", "std_blank_rows"),
            ("Auto-Format Table", "auto_format_table"),
            ("Add Auto TOTAL Row", "auto_total_row"),
            ("Protect All Formulas (IFERROR)", "protect_all_iferror"),
            ("Apply Wall Street Color Coding", "wall_street_colors"),
            ("Apply IB Pro Table Theme", "apply_table_theme"),
        ]:
            self.cmb_op.addItem(lbl, op)
        b_add = QPushButton("+ Add Step")
        b_add.setProperty("excelSecondary", True)
        b_add.clicked.connect(self._add_step)
        b_del = QPushButton("Remove Step")
        b_del.setProperty("excelSecondary", True)
        b_del.clicked.connect(self._remove_step)
        add_row.addWidget(self.cmb_op, 1)
        add_row.addWidget(b_add)
        add_row.addWidget(b_del)
        lay.addLayout(add_row)

        b_run = QPushButton(f"Run Pipeline on '{active_sheet}'")
        b_run.setProperty("excelPrimary", True)
        b_run.clicked.connect(self._run_pipeline)
        lay.addWidget(b_run)
        self._load_steps(self.cmb_recipe.currentText())

    def _load_steps(self, name: str) -> None:
        from engine.recipe_engine import RecipeStep
        self.lst_steps.clear()
        for st in self._recipes.get(name, []):
            rs = RecipeStep(st.get("op", ""), st.get("params") or {})
            it = QListWidgetItem(rs.label())
            it.setData(Qt.ItemDataRole.UserRole, st)
            self.lst_steps.addItem(it)

    def _cur_steps(self) -> List[dict]:
        return [self.lst_steps.item(i).data(Qt.ItemDataRole.UserRole) for i in range(self.lst_steps.count())]

    def _add_step(self) -> None:
        op_code = str(self.cmb_op.currentData())
        c = max(1, self.active_col)
        mapping = {
            "std_currency": {"op": "standardize_column", "params": {"col": c, "mode": "currency_to_num"}},
            "std_date": {"op": "standardize_column", "params": {"col": c, "mode": "normalize_date"}},
            "std_fill": {"op": "standardize_column", "params": {"col": c, "mode": "fill_down_blanks"}},
            "std_proper": {"op": "standardize_column", "params": {"col": c, "mode": "proper"}},
            "std_blank_rows": {"op": "standardize_column", "params": {"col": c, "mode": "remove_blank_rows"}},
            "remove_duplicates": {"op": "remove_duplicates", "params": {"col": c}},
            "apply_table_theme": {"op": "apply_table_theme", "params": {"theme": "ib"}},
        }
        st = mapping.get(op_code, {"op": op_code, "params": {}})
        name = self.cmb_recipe.currentText()
        self._recipes.setdefault(name, []).append(st)
        self._load_steps(name)

    def _remove_step(self) -> None:
        row = self.lst_steps.currentRow()
        name = self.cmb_recipe.currentText()
        if row >= 0 and name in self._recipes:
            self._recipes[name].pop(row)
            self._load_steps(name)

    def _save_as_recipe(self) -> None:
        from engine.recipe_engine import save_recipes
        nm, ok = QInputDialog.getText(self, "Save Recipe", "Nama Pipeline Recipe:")
        if ok and nm.strip():
            self._recipes[nm.strip()] = self._cur_steps()
            save_recipes(self._recipes)
            if self.cmb_recipe.findText(nm.strip()) < 0:
                self.cmb_recipe.addItem(nm.strip())
            self.cmb_recipe.setCurrentText(nm.strip())

    def _run_pipeline(self) -> None:
        from engine.recipe_engine import run_recipe, save_recipes
        name = self.cmb_recipe.currentText()
        steps = self._cur_steps()
        self._recipes[name] = steps
        save_recipes(self._recipes)
        logs = run_recipe(self.model, self.sheet, steps)
        self.recipeApplied.emit(f"{name}: {len(logs)} step(s) executed.")
        self.accept()


# ======================================================================
# SPSS / SMARTPLS / AMOS / EVIEWS STATISTICAL STUDIO
# ======================================================================

class StatsStudioDialog(QDialog):
    """Unified Quantitative Research & Econometrics Studio: SPSS, EViews, SmartPLS, AMOS."""

    reportExported = Signal(str)

    def __init__(self, model: Any, active_sheet: str, active_col: int = 1, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.model = model
        self.sheet = active_sheet
        self.active_col = active_col
        self._last_report_title = "Stats_Report"
        self._last_report_rows: List[List[Any]] = []
        self.setWindowTitle(f"AutoXsheet Statistics Studio (SPSS / SmartPLS / AMOS / EViews) — {active_sheet}")
        self.resize(820, 560)

        from engine.stats_engine import extract_sheet_numeric_table
        self._headers, self._rows = extract_sheet_numeric_table(model, active_sheet)

        lay = QVBoxLayout(self)
        top_info = QLabel(
            f"Sheet: '{active_sheet}' | Complete Numeric Rows (N): {len(self._rows)} | "
            f"Numeric Columns ({len(self._headers)}): {', '.join(self._headers[:10]) or 'None'}"
        )
        top_info.setWordWrap(True)
        lay.addWidget(top_info)

        self.tabs = QTabWidget()
        self._build_spss_tab()
        self._build_eviews_tab()
        self._build_pls_amos_tab(is_amos=False)
        self._build_pls_amos_tab(is_amos=True)
        lay.addWidget(self.tabs)

        self.txt_out = QTextEdit()
        self.txt_out.setReadOnly(True)
        self.txt_out.setFont(QFont("Consolas", 9))
        lay.addWidget(self.txt_out, 1)

        bot = QHBoxLayout()
        self.b_export_sh = QPushButton("Write Report to New Sheet")
        self.b_export_sh.setProperty("excelSecondary", True)
        self.b_export_sh.clicked.connect(self._write_to_sheet)
        bot.addWidget(self.b_export_sh)
        bot.addStretch()
        b_cls = QPushButton("Close")
        b_cls.clicked.connect(self.accept)
        bot.addWidget(b_cls)
        lay.addLayout(bot)

    def _build_spss_tab(self) -> None:
        w = QWidget()
        f = QFormLayout(w)
        self.cmb_spss_test = QComboBox()
        self.cmb_spss_test.setSizeAdjustPolicy(QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon)
        self.cmb_spss_test.setMinimumContentsLength(24)
        for lbl, key in [
            ("Descriptive Statistics (Mean, SD, Median, IQR, Skew, Kurtosis)", "desc"),
            ("Cronbach's Alpha Reliability (+ Alpha if Item Deleted)", "cronbach"),
            ("Correlation Matrix — Pearson r & p-value", "pearson"),
            ("Correlation Matrix — Spearman rho & p-value", "spearman"),
            ("Independent Samples t-Test (Col A vs Col B)", "ttest_ind"),
            ("Paired Samples t-Test (Col A vs Col B)", "ttest_pair"),
            ("One-Way ANOVA (All Selected Numeric Columns)", "anova"),
            ("Chi-Square Independence Test (Contingency Table)", "chi_square"),
        ]:
            self.cmb_spss_test.addItem(lbl, key)
        self.cmb_spss_c1 = QComboBox()
        self.cmb_spss_c2 = QComboBox()
        self.cmb_spss_c1.addItems(self._headers)
        self.cmb_spss_c2.addItems(self._headers)
        if len(self._headers) >= 2:
            self.cmb_spss_c2.setCurrentIndex(1)
        b_run = QPushButton("Run SPSS Analysis")
        b_run.setProperty("excelPrimary", True)
        b_run.clicked.connect(self._run_spss)
        f.addRow("Procedure:", self.cmb_spss_test)
        f.addRow("Var 1 (for t-Test):", self.cmb_spss_c1)
        f.addRow("Var 2 (for t-Test):", self.cmb_spss_c2)
        f.addRow("", b_run)
        self.tabs.addTab(w, "SPSS Suite")

    def _build_eviews_tab(self) -> None:
        w = QWidget()
        f = QFormLayout(w)
        self.cmb_ev_mode = QComboBox()
        self.cmb_ev_mode.setSizeAdjustPolicy(QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon)
        self.cmb_ev_mode.setMinimumContentsLength(24)
        self.cmb_ev_mode.addItem("OLS Regression (+ DW, Jarque-Bera, Breusch-Pagan, VIF, AIC/BIC)", "ols")
        self.cmb_ev_mode.addItem("ADF Unit Root Stationarity Test (Dependent/Series Col)", "adf")
        self.cmb_ev_mode.addItem("Exponential Smoothing Time-Series Forecast", "exp_smooth")
        self.cmb_ev_y = QComboBox()
        self.cmb_ev_y.addItems(self._headers)
        if self._headers:
            self.cmb_ev_y.setCurrentIndex(len(self._headers) - 1)
        self.txt_ev_x = QLineEdit(", ".join(self._headers[:-1]) if len(self._headers) > 1 else "")
        self.spn_ev_lags = QSpinBox()
        self.spn_ev_lags.setRange(0, 12)
        self.spn_ev_lags.setValue(1)
        b_run = QPushButton("Run EViews Estimation")
        b_run.setProperty("excelPrimary", True)
        b_run.clicked.connect(self._run_eviews)
        f.addRow("Model / Test:", self.cmb_ev_mode)
        f.addRow("Dependent (Y) / Series:", self.cmb_ev_y)
        f.addRow("Regressors (X, comma-sep):", self.txt_ev_x)
        f.addRow("ADF Lags:", self.spn_ev_lags)
        f.addRow("", b_run)
        self.tabs.addTab(w, "EViews Econometrics")

    def _default_construct_spec(self) -> Tuple[str, str]:
        # Group indicators automatically if possible (e.g., X1_1, X1_2 -> X1), else split into two halves
        groups: Dict[str, List[str]] = {}
        for h in self._headers:
            prefix = h.split("_")[0].split("-")[0] if ("_" in h or "-" in h) else ""
            if prefix:
                groups.setdefault(prefix, []).append(h)
        valid_g = {k: v for k, v in groups.items() if len(v) >= 2}
        if len(valid_g) < 2 and len(self._headers) >= 4:
            mid = len(self._headers) // 2
            valid_g = {"Construct_A": self._headers[:mid], "Construct_B": self._headers[mid:]}
        lines = [f"{k}: {', '.join(v)}" for k, v in valid_g.items()]
        keys = list(valid_g.keys())
        paths = f"{keys[0]} -> {keys[1]}" if len(keys) >= 2 else ""
        return "\n".join(lines), paths

    def _build_pls_amos_tab(self, is_amos: bool) -> None:
        w = QWidget()
        f = QFormLayout(w)
        def_m, def_p = self._default_construct_spec()
        txt_m = QTextEdit()
        txt_m.setMaximumHeight(68)
        txt_m.setPlainText(def_m)
        txt_p = QLineEdit(def_p)
        spn_boot = QSpinBox()
        spn_boot.setRange(0, 1000)
        spn_boot.setValue(200)
        if is_amos:
            self._amos_m, self._amos_p = txt_m, txt_p
            b_run = QPushButton("Run AMOS CB-SEM / CFA Fit Indices")
            b_run.clicked.connect(self._run_amos)
        else:
            self._pls_m, self._pls_p, self._pls_boot = txt_m, txt_p, spn_boot
            b_run = QPushButton("Run SmartPLS (PLS-SEM + HTMT + Bootstrap)")
            b_run.clicked.connect(self._run_pls)
        b_run.setProperty("excelPrimary", True)
        f.addRow("Constructs (LV: col1, col2):", txt_m)
        f.addRow("Structural Paths (A -> B, ...):", txt_p)
        if not is_amos:
            f.addRow("Bootstrap Samples:", spn_boot)
        f.addRow("", b_run)
        self.tabs.addTab(w, "AMOS (CB-SEM / CFA)" if is_amos else "SmartPLS (PLS-SEM)")

    def _parse_sem_specs(self, m_txt: str, p_txt: str) -> Tuple[Dict[str, List[str]], List[Tuple[str, str]]]:
        mm: Dict[str, List[str]] = {}
        for ln in m_txt.splitlines():
            if ":" in ln:
                lv, rhs = ln.split(":", 1)
                inds = [x.strip() for x in rhs.split(",") if x.strip()]
                if lv.strip() and inds:
                    mm[lv.strip()] = inds
        paths: List[Tuple[str, str]] = []
        for seg in p_txt.split(","):
            if "->" in seg:
                a, b = seg.split("->", 1)
                if a.strip() and b.strip():
                    paths.append((a.strip(), b.strip()))
        return mm, paths

    def _set_output(self, title: str, text: str, table_rows: List[List[Any]]) -> None:
        self._last_report_title = title
        self._last_report_rows = table_rows
        self.txt_out.setPlainText(text)

    def _run_spss(self) -> None:
        from engine.stats_engine import (
            spss_chi_square, spss_correlation_matrix, spss_descriptives, spss_oneway_anova,
            spss_reliability_cronbach, spss_ttest_independent, spss_ttest_paired,
        )
        if not self._rows or not self._headers:
            self.txt_out.setPlainText("No numeric table rows available on active sheet.")
            return
        mode = str(self.cmb_spss_test.currentData())
        cols_d = {h: [self._rows[r][j] for r in range(len(self._rows))] for j, h in enumerate(self._headers)}
        try:
            if mode == "desc":
                res = spss_descriptives(cols_d)
                rows_tbl = [["Variable", "N", "Mean", "SD", "Min", "Median", "IQR", "Max", "Skewness", "Kurtosis"]]
                lines = [f"=== SPSS Descriptives (N={len(self._rows)}) ==="]
                for d in res:
                    rows_tbl.append([d["variable"], d["n"], round(d["mean"], 4), round(d["sd"], 4), round(d["min"], 4), round(d["median"], 4), round(d["iqr"], 4), round(d["max"], 4), round(d["skewness"], 4), round(d["kurtosis"], 4)])
                    lines.append(f"{d['variable']:<16} N={d['n']:<4} Mean={d['mean']:.4f} SD={d['sd']:.4f} Med={d['median']:.4f} Skew={d['skewness']:.3f} Kurt={d['kurtosis']:.3f}")
                self._set_output("SPSS_Descriptives", "\n".join(lines), rows_tbl)
            elif mode == "cronbach":
                res = spss_reliability_cronbach(self._rows, self._headers)
                rows_tbl = [["Item", "Mean", "SD", "Corrected Item-Total r", "Alpha if Deleted"]]
                lines = [f"=== SPSS Reliability ===\nCronbach's Alpha = {res['cronbach_alpha']:.4f} | Standardized = {res['standardized_alpha']:.4f} | k = {res['n_items']} | N = {res['n']}"]
                for it in res["items"]:
                    rows_tbl.append([it["item"], round(it["mean"], 4), round(it["sd"], 4), round(it["corrected_item_total_r"], 4), round(it["alpha_if_deleted"], 4)])
                    lines.append(f"- {it['item']:<16} r_it={it['corrected_item_total_r']:.4f} | Alpha if deleted={it['alpha_if_deleted']:.4f}")
                self._set_output("SPSS_Cronbach", "\n".join(lines), rows_tbl)
            elif mode in ("pearson", "spearman"):
                res = spss_correlation_matrix(self._rows, self._headers, method=mode)
                vars_l = res["variables"]
                rows_tbl = [["Variable"] + vars_l]
                lines = [f"=== SPSS {mode.title()} Correlation Matrix (N={res['n']}) ==="]
                for i, v in enumerate(vars_l):
                    rows_tbl.append([v] + [round(res["r"][i][j], 4) for j in range(len(vars_l))])
                    row_s = "  ".join(f"{vars_l[j]}:{res['r'][i][j]:.3f}(p={res['p'][i][j]:.3f})" for j in range(len(vars_l)) if i != j)
                    lines.append(f"{v}: {row_s}")
                self._set_output(f"SPSS_{mode}", "\n".join(lines), rows_tbl)
            elif mode in ("ttest_ind", "ttest_pair"):
                v1, v2 = self.cmb_spss_c1.currentText(), self.cmb_spss_c2.currentText()
                if mode == "ttest_ind":
                    r = spss_ttest_independent(cols_d[v1], cols_d[v2])
                    txt = f"=== Independent Samples t-Test ({v1} vs {v2}) ===\nMean1={r['mean1']:.4f}, Mean2={r['mean2']:.4f}, Diff={r['mean_diff']:.4f}\nStudent t({r['df_student']:.0f})={r['t_student']:.4f}, p={r['p_student']:.5g}\nWelch t({r['df_welch']:.2f})={r['t_welch']:.4f}, p={r['p_welch']:.5g}\nCohen's d={r['cohens_d']:.4f}"
                    rows_tbl = [["Metric", "Value"], ["Mean Diff", r["mean_diff"]], ["Student t", r["t_student"]], ["Student p", r["p_student"]], ["Welch t", r["t_welch"]], ["Welch p", r["p_welch"]], ["Cohen d", r["cohens_d"]]]
                    self._set_output("SPSS_tTest", txt, rows_tbl)
                else:
                    r = spss_ttest_paired(cols_d[v1], cols_d[v2])
                    txt = f"=== Paired Samples t-Test ({v1} - {v2}) ===\nN={r['n']}, Mean Diff={r['mean_diff']:.4f}, SD Diff={r['sd_diff']:.4f}\nt({r['df']:.0f})={r['t_stat']:.4f}, p={r['p_value']:.5g}, Cohen's dz={r['cohens_dz']:.4f}"
                    rows_tbl = [["Metric", "Value"], ["N", r["n"]], ["Mean Diff", r["mean_diff"]], ["t-stat", r["t_stat"]], ["df", r["df"]], ["p-value", r["p_value"]]]
                    self._set_output("SPSS_Paired_tTest", txt, rows_tbl)
            elif mode == "anova":
                r = spss_oneway_anova([cols_d[h] for h in self._headers])
                txt = f"=== One-Way ANOVA ===\nSS Between={r['ss_between']:.4f} (df={r['df_between']}, MS={r['ms_between']:.4f})\nSS Within={r['ss_within']:.4f} (df={r['df_within']}, MS={r['ms_within']:.4f})\nF={r['f_stat']:.4f}, p={r['p_value']:.5g}, Eta-Squared={r['eta_squared']:.4f}"
                rows_tbl = [["Source", "SS", "df", "MS", "F", "p-value", "Eta2"], ["Between", r["ss_between"], r["df_between"], r["ms_between"], r["f_stat"], r["p_value"], r["eta_squared"]], ["Within", r["ss_within"], r["df_within"], r["ms_within"], "", "", ""]]
                self._set_output("SPSS_ANOVA", txt, rows_tbl)
            elif mode == "chi_square":
                r = spss_chi_square(self._rows)
                txt = (
                    f"=== Chi-Square Test of Independence ===\n"
                    f"Table Shape: {r['rows']} x {r['cols']} (df={r['df']}), N={r['total_n']:.0f}\n"
                    f"Pearson Chi2 = {r['chi2']:.4f}, p = {r['p_value']:.5g}\n"
                    f"Cramer's V = {r['cramers_v']:.4f} | Min Expected Count = {r['min_expected']:.2f}"
                )
                rows_tbl = [
                    ["Metric", "Value"],
                    ["Chi-Square", r["chi2"]],
                    ["df", r["df"]],
                    ["p-value", r["p_value"]],
                    ["Cramer's V", r["cramers_v"]],
                    ["Total N", r["total_n"]],
                    ["Min Expected", r["min_expected"]],
                ]
                self._set_output("SPSS_ChiSquare", txt, rows_tbl)
        except Exception as exc:
            self.txt_out.setPlainText(f"SPSS Error: {exc}")

    def _run_eviews(self) -> None:
        from engine.stats_engine import eviews_adf_unit_root, eviews_exp_smoothing, eviews_ols
        if not self._headers:
            self.txt_out.setPlainText("No numeric columns available.")
            return
        mode = str(self.cmb_ev_mode.currentData())
        y_name = self.cmb_ev_y.currentText()
        y_idx = self._headers.index(y_name)
        try:
            if mode == "ols":
                x_names = [x.strip() for x in self.txt_ev_x.text().split(",") if x.strip() in self._headers and x.strip() != y_name]
                x_idxs = [self._headers.index(x) for x in x_names]
                r = eviews_ols(self._rows, y_idx, x_idxs, self._headers)
                lines = [
                    f"=== EViews OLS Estimation (Dependent: {r['dependent']}, N={r['n']}) ===",
                    f"R2 = {r['r_squared']:.5f} | Adj R2 = {r['adj_r_squared']:.5f} | SE Reg = {r['se_regression']:.4f}",
                    f"F-stat = {r['f_stat']:.4f} (p={r['f_pvalue']:.5g}) | AIC = {r['aic']:.4f} | BIC = {r['bic']:.4f}",
                    f"Durbin-Watson = {r['durbin_watson']:.4f} | Jarque-Bera = {r['jarque_bera']:.4f} (p={r['jarque_bera_p']:.4g}) | Breusch-Pagan = {r['breusch_pagan']:.4f} (p={r['breusch_pagan_p']:.4g})",
                    "",
                    "Variable           Coef        Std.Err      t-Stat      p-Value     VIF",
                ]
                rows_tbl = [["Variable", "Coef", "StdErr", "t_stat", "p_value", "StdBeta", "VIF"]]
                for c in r["coefficients"]:
                    vif_s = f"{c['vif']:.3f}" if c["vif"] is not None else "-"
                    lines.append(f"{c['variable']:<16} {c['coef']:>10.4f}  {c['se']:>10.4f}  {c['t_stat']:>9.3f}  {c['p_value']:>9.4g}  {vif_s}")
                    rows_tbl.append([c["variable"], c["coef"], c["se"], c["t_stat"], c["p_value"], c["std_beta"] or "", c["vif"] or ""])
                self._set_output("EViews_OLS", "\n".join(lines), rows_tbl)
            elif mode == "adf":
                series = [row[y_idx] for row in self._rows]
                r = eviews_adf_unit_root(series, lags=self.spn_ev_lags.value())
                verdict = "STATIONARY (Reject Unit Root at 5%)" if r["stationary_at_5pct"] else "NON-STATIONARY (Unit Root Exists at 5%)"
                txt = (
                    f"=== EViews Augmented Dickey-Fuller Unit Root ({y_name}) ===\n"
                    f"N={r['n_obs']}, Lags={r['lags']}, ADF t-stat={r['adf_stat']:.4f}\n"
                    f"MacKinnon Critical Values: 1%={r['crit_1pct']:.4f} | 5%={r['crit_5pct']:.4f} | 10%={r['crit_10pct']:.4f}\n"
                    f"Verdict: {verdict}\nR2={r['r_squared']:.4f} | DW={r['durbin_watson']:.4f}"
                )
                rows_tbl = [["Metric", "Value"], ["ADF Stat", r["adf_stat"]], ["1% Crit", r["crit_1pct"]], ["5% Crit", r["crit_5pct"]], ["10% Crit", r["crit_10pct"]], ["Verdict", verdict]]
                self._set_output("EViews_ADF", txt, rows_tbl)
            else:
                series = [row[y_idx] for row in self._rows]
                r = eviews_exp_smoothing(series, alpha=0.35, steps=5)
                txt = f"=== EViews Exponential Smoothing ({y_name}, alpha={r['alpha']}) ===\nRMSE={r['rmse']:.4f}, MAE={r['mae']:.4f}, MAPE={r['mape_pct']:.2f}%\nNext 5 Forecasts: {[round(v, 3) for v in r['forecasts']]}"
                rows_tbl = [["Step", "Forecast"]] + [[i + 1, v] for i, v in enumerate(r["forecasts"])]
                self._set_output("EViews_Forecast", txt, rows_tbl)
        except Exception as exc:
            self.txt_out.setPlainText(f"EViews Error: {exc}")

    def _run_pls(self) -> None:
        from engine.stats_engine import smartpls_sem
        try:
            mm, paths = self._parse_sem_specs(self._pls_m.toPlainText(), self._pls_p.text())
            r = smartpls_sem(self._rows, self._headers, mm, paths, bootstrap_runs=self._pls_boot.value())
            lines = [f"=== SmartPLS PLS-SEM Results (N={r['n']}, Bootstrap={r['bootstrap_runs']}) ===", "", "Construct Reliability & Validity:"]
            rows_tbl = [["Construct", "Alpha", "rho_A", "CR", "AVE"]]
            for cq in r["construct_quality"]:
                lines.append(f"- {cq['construct']:<14} Alpha={cq['cronbach_alpha']:.4f} | rho_A={cq['rho_a']:.4f} | CR={cq['composite_reliability']:.4f} | AVE={cq['ave']:.4f}")
                rows_tbl.append([cq["construct"], cq["cronbach_alpha"], cq["rho_a"], cq["composite_reliability"], cq["ave"]])
            lines.append("\nStructural Path Coefficients (Bootstrapped):")
            rows_tbl.append(["Path", "Beta", "Boot SE", "t-Stat", "p-Value", "f2", "VIF"])
            for pt in r["paths"]:
                lines.append(f"- {pt['path']:<20} Beta={pt['beta']:.4f} | SE={pt['boot_se']:.4f} | t={pt['t_stat']:.3f} | p={pt['p_value']:.4g} | f2={pt['f_squared']:.3f} | VIF={pt['inner_vif']:.2f}")
                rows_tbl.append([pt["path"], pt["beta"], pt["boot_se"], pt["t_stat"], pt["p_value"], pt["f_squared"], pt["inner_vif"]])
            lines.append("\nR-Squared (Endogenous): " + ", ".join(f"{k}={v:.4f}" for k, v in r["r_squared"].items()))
            self._set_output("SmartPLS_SEM", "\n".join(lines), rows_tbl)
        except Exception as exc:
            self.txt_out.setPlainText(f"SmartPLS Error: {exc}")

    def _run_amos(self) -> None:
        from engine.stats_engine import amos_cfa_fit
        try:
            mm, paths = self._parse_sem_specs(self._amos_m.toPlainText(), self._amos_p.text())
            r = amos_cfa_fit(self._rows, self._headers, mm, paths or None)
            lines = [
                f"=== AMOS CB-SEM / CFA Goodness-of-Fit (N={r['n']}, p={r['p_indicators']}) ===",
                f"CMIN (Chi2) = {r['cmin']:.4f} | df = {r['df']} | CMIN/DF = {r['cmin_df']:.4f} (p={r['p_value']:.4g})",
                f"GFI = {r['gfi']:.4f} | AGFI = {r['agfi']:.4f} | CFI = {r['cfi']:.4f} | TLI = {r['tli']:.4f} | NFI = {r['nfi']:.4f}",
                f"RMSEA = {r['rmsea']:.4f} | SRMR = {r['srmr']:.4f}",
                "",
                "CFA Indicator Loadings & SMC (R2):",
            ]
            rows_tbl = [["Fit Index", "Value"], ["CMIN", r["cmin"]], ["df", r["df"]], ["CMIN/DF", r["cmin_df"]], ["CFI", r["cfi"]], ["TLI", r["tli"]], ["GFI", r["gfi"]], ["RMSEA", r["rmsea"]], ["SRMR", r["srmr"]]]
            for ind in r["indicators"]:
                lines.append(f"- {ind['construct']}.{ind['indicator']}: Loading={ind['loading']:.4f}, SMC={ind['smc_r2']:.4f}")
            for pt in r["structural_paths"]:
                lines.append(f"- Path {pt['path']}: Std Est={pt['std_estimate']:.4f}, R2={pt['target_r2']:.4f}")
            self._set_output("AMOS_CFA", "\n".join(lines), rows_tbl)
        except Exception as exc:
            self.txt_out.setPlainText(f"AMOS Error: {exc}")

    def _write_to_sheet(self) -> None:
        if not self._last_report_rows:
            return
        from engine.data_engine import _safe_sheet_title
        sh = _safe_sheet_title(self.model, self._last_report_title, "Stats_Report")
        self.model.add_sheet(sh)
        for r_i, row_vals in enumerate(self._last_report_rows, 1):
            for c_i, val in enumerate(row_vals, 1):
                self.model.set_cell(sh, f"{get_column_letter(c_i)}{r_i}", val, recalc=False)
        self.model._rebuild_analysis(recalc_all=True)
        self.model.auto_format_table(sh)
        self.reportExported.emit(sh)
        self.accept()


# ======================================================================
# SQL QUERY WORKBENCH & LIVE REST API / JSON CONNECTOR
# ======================================================================

class SqlRestConnectorDialog(QDialog):
    """Run SQL SELECT queries over workbook sheets/SQLite DB, or fetch live REST JSON APIs."""

    sheetCreated = Signal(str)

    def __init__(self, model: Any, active_sheet: str, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.model = model
        self.setWindowTitle("SQL Query Workbench & REST API / JSON Connector")
        self.resize(720, 480)
        lay = QVBoxLayout(self)

        tabs = QTabWidget()

        # Tab 1: SQL Workbench
        w_sql = QWidget()
        ls = QVBoxLayout(w_sql)
        tbl_info = []
        for sh in model.sheets:
            _, mc = model.sheet_dims.get(sh, (1, 1))
            cols = [model.col_headers.get((sh, c)) or f"Col_{get_column_letter(c)}" for c in range(1, min(mc + 1, 12))]
            tbl_info.append(f'"{sh}" ({", ".join(cols)})')
        lbl_schema = QLabel("Workbook SQL Tables: " + " | ".join(tbl_info))
        lbl_schema.setWordWrap(True)
        ls.addWidget(lbl_schema)

        db_row = QHBoxLayout()
        self.txt_db_path = QLineEdit()
        self.txt_db_path.setPlaceholderText("(Optional) External SQLite .db path — leave empty to query live workbook sheets")
        b_br = QPushButton("Browse .db...")
        b_br.setProperty("excelSecondary", True)
        b_br.clicked.connect(self._browse_db)
        db_row.addWidget(self.txt_db_path, 1)
        db_row.addWidget(b_br)
        ls.addLayout(db_row)

        self.txt_sql = QTextEdit()
        self.txt_sql.setFont(QFont("Consolas", 10))
        q_tbl = f'"{active_sheet}"'
        self.txt_sql.setPlainText(f"SELECT * FROM {q_tbl} LIMIT 50;")
        ls.addWidget(self.txt_sql, 1)

        b_exec = QPushButton("Run SQL Query -> New Sheet")
        b_exec.setProperty("excelPrimary", True)
        b_exec.clicked.connect(self._run_sql)
        ls.addWidget(b_exec)
        tabs.addTab(w_sql, "SQL Query Workbench")

        # Tab 2: Live REST / JSON Fetcher
        w_rest = QWidget()
        fr = QFormLayout(w_rest)
        self.txt_rest_url = QLineEdit()
        self.txt_rest_url.setPlaceholderText("https://api.example.com/v1/records")
        self.txt_rest_sheet = QLineEdit("Web_Data")
        self.txt_rest_json = QTextEdit()
        self.txt_rest_json.setPlaceholderText("(Optional) Paste raw JSON array/object here if testing offline without URL fetch")
        b_fetch = QPushButton("Fetch / Import JSON -> New Sheet")
        b_fetch.setProperty("excelPrimary", True)
        b_fetch.clicked.connect(self._run_rest)
        fr.addRow("REST Endpoint URL:", self.txt_rest_url)
        fr.addRow("Target Sheet Name:", self.txt_rest_sheet)
        fr.addRow("Or Raw JSON Payload:", self.txt_rest_json)
        fr.addRow("", b_fetch)
        tabs.addTab(w_rest, "REST API / Web JSON")

        lay.addWidget(tabs)

    def _browse_db(self) -> None:
        p, _ = QFileDialog.getOpenFileName(self, "Select SQLite Database", "", "SQLite (*.db *.sqlite *.sqlite3)")
        if p:
            self.txt_db_path.setText(p)

    def _run_sql(self) -> None:
        from engine.data_engine import run_sql_on_workbook
        try:
            sh, cols, cnt = run_sql_on_workbook(self.model, self.txt_sql.toPlainText(), self.txt_db_path.text().strip())
            QMessageBox.information(self, "SQL Query Complete", f"Created sheet '{sh}' ({cnt} rows, {len(cols)} columns).")
            self.sheetCreated.emit(sh)
            self.accept()
        except Exception as exc:
            QMessageBox.warning(self, "SQL Error", str(exc))

    def _run_rest(self) -> None:
        from engine.data_engine import import_rest_api_to_sheet
        try:
            sh = import_rest_api_to_sheet(
                self.model,
                url=self.txt_rest_url.text().strip(),
                json_text=self.txt_rest_json.toPlainText(),
                sheet_name=self.txt_rest_sheet.text().strip() or "Web_Data",
            )
            self.sheetCreated.emit(sh)
            self.accept()
        except Exception as exc:
            QMessageBox.warning(self, "REST / JSON Import Error", str(exc))


# ======================================================================
# MONTE CARLO PROBABILISTIC RISK SIMULATOR
# ======================================================================

class MonteCarloDialog(QDialog):
    """Monte Carlo uncertainty & risk simulator over any Excel formula cell."""

    sheetCreated = Signal(str)

    def __init__(self, model: Any, active_sheet: str, active_coord: str, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.model = model
        self.sheet = active_sheet
        self._last_res: Optional[Dict[str, Any]] = None
        self.setWindowTitle(f"Monte Carlo Risk Simulator — {active_sheet}")
        self.resize(620, 480)
        lay = QVBoxLayout(self)

        f = QFormLayout()
        self.txt_target = QLineEdit(active_coord)
        precs = [p.split("!")[-1] for p in model.get_precedents(active_sheet, active_coord)] if hasattr(model, "get_precedents") else []
        default_specs = []
        for pr in precs[:3]:
            ci = model.cells.get((active_sheet, pr))
            if ci and isinstance(ci.raw, (int, float)) and not ci.is_formula:
                v = float(ci.raw)
                default_specs.append(f"{pr}: normal({v:g}, {max(1.0, abs(v)*0.15):g})")
        self.txt_specs = QTextEdit()
        self.txt_specs.setMaximumHeight(85)
        self.txt_specs.setPlainText("\n".join(default_specs) or "A1: normal(100, 15)")
        self.spn_runs = QSpinBox()
        self.spn_runs.setRange(50, 5000)
        self.spn_runs.setValue(500)
        f.addRow("Target Formula Cell:", self.txt_target)
        f.addRow("Uncertain Inputs (one per line,\nnormal/uniform/triangular):", self.txt_specs)
        f.addRow("Simulation Trials:", self.spn_runs)
        lay.addLayout(f)

        b_run = QPushButton("Run Monte Carlo Simulation")
        b_run.setProperty("excelPrimary", True)
        b_run.clicked.connect(self._run_sim)
        lay.addWidget(b_run)

        self.txt_res = QTextEdit()
        self.txt_res.setReadOnly(True)
        self.txt_res.setFont(QFont("Consolas", 9))
        lay.addWidget(self.txt_res, 1)

        b_exp = QPushButton("Export Simulation Summary to Sheet")
        b_exp.setProperty("excelSecondary", True)
        b_exp.clicked.connect(self._export_sheet)
        lay.addWidget(b_exp)

    def _run_sim(self) -> None:
        import re as _re
        from engine.stats_engine import run_monte_carlo_simulation
        specs = []
        try:
            for ln in self.txt_specs.toPlainText().splitlines():
                m = _re.match(r"^\s*([A-Za-z]{1,3}\d+)\s*:\s*(\w+)\(([^)]+)\)", ln)
                if m:
                    nums = [float(x.strip()) for x in m.group(3).split(",")]
                    specs.append({
                        "coord": m.group(1).upper(),
                        "dist": m.group(2).lower(),
                        "p1": nums[0] if len(nums) > 0 else 0.0,
                        "p2": nums[1] if len(nums) > 1 else 1.0,
                        "p3": nums[2] if len(nums) > 2 else None,
                    })
            res = run_monte_carlo_simulation(self.model, self.sheet, self.txt_target.text().strip(), specs, n_runs=self.spn_runs.value())
            self._last_res = res
            lines = [
                f"Monte Carlo Summary for {res['target']} ({res['n_trials']} trials):",
                f"Mean = {res['mean']:,.4f} | Median = {res['median']:,.4f} | SD = {res['sd']:,.4f}",
                f"P5 = {res['p5']:,.4f} | P10 = {res['p10']:,.4f} | P90 = {res['p90']:,.4f} | P95 = {res['p95']:,.4f}",
                f"Min = {res['min']:,.4f} | Max = {res['max']:,.4f} | Prob(< 0) = {res['prob_negative']*100:.2f}%",
                "",
                "Distribution Histogram:",
            ]
            max_cnt = max((h["count"] for h in res["histogram"]), default=1)
            for h in res["histogram"]:
                bar = "#" * max(1, int(24 * h["count"] / max(1, max_cnt)))
                lines.append(f"[{h['from']:>9,.1f} .. {h['to']:>9,.1f}] {h['count']:>4} {bar}")
            self.txt_res.setPlainText("\n".join(lines))
        except Exception as exc:
            self.txt_res.setPlainText(f"Simulation Error: {exc}")

    def _export_sheet(self) -> None:
        if not self._last_res:
            return
        from engine.data_engine import _safe_sheet_title
        r = self._last_res
        sh = _safe_sheet_title(self.model, "MonteCarlo_Report", "MonteCarlo")
        self.model.add_sheet(sh)
        rows = [
            ["Metric", "Value"],
            ["Target Cell", r["target"]],
            ["Trials", r["n_trials"]],
            ["Mean", r["mean"]],
            ["Median", r["median"]],
            ["Std Dev", r["sd"]],
            ["P5", r["p5"]],
            ["P95", r["p95"]],
            ["Prob(< 0)", r["prob_negative"]],
        ]
        for r_i, rv in enumerate(rows, 1):
            for c_i, v in enumerate(rv, 1):
                self.model.set_cell(sh, f"{get_column_letter(c_i)}{r_i}", v, recalc=False)
        self.model._rebuild_analysis(recalc_all=True)
        self.model.auto_format_table(sh)
        self.sheetCreated.emit(sh)
        self.accept()


# ======================================================================
# MCP HUB (ENHANCED SERVER + EXTERNAL CLIENT CONNECTOR)
# ======================================================================

class McpHubDialog(QDialog):
    """AutoXsheet MCP Server & Client Tool Tester + Config Generator."""

    modelMutated = Signal()

    def __init__(self, model: Any, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.model = model
        self.setWindowTitle("AutoXsheet MCP")
        self.resize(760, 540)
        lay = QVBoxLayout(self)

        from engine.mcp_server import TOOL_DEFINITIONS, build_mcp_client_config
        tabs = QTabWidget()

        # Tab 1: Interactive Enhanced MCP Tools Tester
        w_tools = QWidget()
        lt = QVBoxLayout(w_tools)
        row_t = QHBoxLayout()
        self.cmb_tool = QComboBox()
        self.cmb_tool.setSizeAdjustPolicy(QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon)
        self.cmb_tool.setMinimumContentsLength(22)
        for td in TOOL_DEFINITIONS:
            self.cmb_tool.addItem(f"{td['name']} — {td['description'][:54]}", td["name"])
        b_run = QPushButton("Call MCP Tool")
        b_run.setProperty("excelPrimary", True)
        b_run.clicked.connect(self._call_builtin)
        row_t.addWidget(self.cmb_tool, 1)
        row_t.addWidget(b_run)
        lt.addLayout(row_t)

        self.txt_args = QLineEdit("{}")
        lt.addWidget(QLabel("Arguments (JSON):"))
        lt.addWidget(self.txt_args)
        self.txt_mcp_out = QTextEdit()
        self.txt_mcp_out.setReadOnly(True)
        self.txt_mcp_out.setFont(QFont("Consolas", 9))
        lt.addWidget(self.txt_mcp_out, 1)
        tabs.addTab(w_tools, "Built-in MCP Server Tools")

        # Tab 2: External MCP Servers + Client Config Snippet
        w_cfg = QWidget()
        lc = QVBoxLayout(w_cfg)
        lbl_mcp_cfg = QLabel("Paste into Claude Desktop / Cursor / Antigravity MCP config (`mcp.json`):")
        lbl_mcp_cfg.setWordWrap(True)
        lc.addWidget(lbl_mcp_cfg)
        self.txt_cfg = QTextEdit()
        self.txt_cfg.setReadOnly(True)
        self.txt_cfg.setFont(QFont("Consolas", 9))
        self.txt_cfg.setPlainText(json.dumps(build_mcp_client_config(model.file_path or ""), indent=2))
        lc.addWidget(self.txt_cfg, 1)

        b_copy = QPushButton("Copy mcp.json Config to Clipboard")
        b_copy.setProperty("excelSecondary", True)
        b_copy.clicked.connect(lambda: QApplication.clipboard().setText(self.txt_cfg.toPlainText()))
        lc.addWidget(b_copy)

        ext_row = QHBoxLayout()
        self.txt_ext_url = QLineEdit()
        self.txt_ext_url.setPlaceholderText("External HTTP MCP URL (e.g. http://127.0.0.1:8765)")
        b_probe = QPushButton("Probe External MCP Tools")
        b_probe.clicked.connect(self._probe_external)
        ext_row.addWidget(self.txt_ext_url, 1)
        ext_row.addWidget(b_probe)
        lc.addLayout(ext_row)
        tabs.addTab(w_cfg, "MCP Client && mcp.json Config")

        lay.addWidget(tabs)
        self.cmb_tool.currentIndexChanged.connect(self._fill_sample_args)
        self._fill_sample_args()

    def _fill_sample_args(self) -> None:
        tname = str(self.cmb_tool.currentData())
        samples = {
            "workbook_summary": "{}",
            "read_range": json.dumps({"sheet": self.model.sheets[0], "range_a1": "A1:F10"}),
            "write_cells": json.dumps({"sheet": self.model.sheets[0], "updates": [{"coord": "A1", "value": "Updated"}]}),
            "evaluate_formula": json.dumps({"formula": "=SUM(10, 20, 30)"}),
            "run_sql_query": json.dumps({"sql": f'SELECT * FROM "{self.model.sheets[0]}" LIMIT 10'}),
            "run_spss_eviews": json.dumps({"analysis": "descriptives", "sheet": self.model.sheets[0]}),
            "audit_and_fix": json.dumps({"sheet": self.model.sheets[0], "apply_fix": False}),
            "transpile_workbook": json.dumps({"language": "python"}),
            "run_monte_carlo": json.dumps({"sheet": self.model.sheets[0], "target_coord": "A1", "inputs": [{"coord": "A1", "dist": "normal", "p1": 100, "p2": 10}], "n_runs": 200}),
        }
        self.txt_args.setText(samples.get(tname, "{}"))

    def _call_builtin(self) -> None:
        from engine.mcp_client import mcp_call_tool
        tname = str(self.cmb_tool.currentData())
        try:
            args = json.loads(self.txt_args.text().strip() or "{}")
            res = mcp_call_tool({"transport": "builtin"}, tname, args, builtin_model=self.model)
            txt = "\n".join(c.get("text", "") for c in res.get("content", [])) or json.dumps(res, indent=2)
            self.txt_mcp_out.setPlainText(txt)
            if tname == "write_cells" or (tname == "audit_and_fix" and args.get("apply_fix")) or (tname == "run_sql_query" and args.get("materialize_sheet")):
                self.modelMutated.emit()
        except Exception as exc:
            self.txt_mcp_out.setPlainText(f"MCP Call Error: {exc}")

    def _probe_external(self) -> None:
        from engine.mcp_client import mcp_list_tools
        url = self.txt_ext_url.text().strip()
        try:
            tools = mcp_list_tools({"transport": "http", "url": url})
            QMessageBox.information(self, "External MCP Connected", f"Discovered {len(tools)} tool(s): {', '.join(t.get('name', '?') for t in tools[:10])}")
        except Exception as exc:
            QMessageBox.warning(self, "MCP Probe Failed", str(exc))


class AboutLicensesDialog(QDialog):
    """Concise About dialog & LGPLv3 / MIT open-source notices."""

    def __init__(self, parent: Optional[QWidget] = None):
        super().__init__(parent)
        import sys
        import PySide6
        import openpyxl
        from gui.excel_icons import make_excel_icon
        self.setWindowTitle("About AutoXsheet")
        self.resize(470, 320)
        lay = QVBoxLayout(self)
        lay.setSpacing(10)

        hdr = QHBoxLayout()
        hdr.setSpacing(12)
        ico_lbl = QLabel()
        ico_lbl.setPixmap(make_excel_icon("excel_logo", 44).pixmap(44, 44))
        hdr.addWidget(ico_lbl)
        t_col = QVBoxLayout()
        title = QLabel("AutoXsheet v1.0.0")
        title.setFont(QFont("Segoe UI", 14, QFont.Weight.Bold))
        sub = QLabel("Desktop Spreadsheet & Data Workspace (Portable Edition)")
        sub.setObjectName("PaneMutedLabel")
        t_col.addWidget(title)
        t_col.addWidget(sub)
        hdr.addLayout(t_col, 1)
        lay.addLayout(hdr)

        txt = QTextEdit()
        txt.setReadOnly(True)
        py_ver = f"{sys.version_info.major}.{sys.version_info.minor}.{sys.version_info.micro}"
        txt.setPlainText(
            f"Version: 1.0.0 (Portable Windows x64)\n"
            f"Runtime: Python {py_ver}  •  PySide6 {PySide6.__version__}  •  openpyxl {openpyxl.__version__}\n"
            f"Settings: Stored locally in portable_config.json\n\n"
            "Open-Source Notices:\n"
            "• PySide6 / Qt for Python — GNU Lesser General Public License v3.0 (LGPLv3)\n"
            "  Qt runtime libraries are dynamically linked inside _internal/PySide6/.\n"
            "  See THIRD_PARTY_NOTICES.txt in the application folder.\n"
            "• openpyxl — MIT License\n"
            "• Python Standard Library — Python Software Foundation (PSF) License\n"
        )
        lay.addWidget(txt, 1)

        btn_row = QHBoxLayout()
        btn_row.addStretch()
        b_ok = QPushButton("Close")
        b_ok.setProperty("excelPrimary", True)
        b_ok.clicked.connect(self.accept)
        btn_row.addWidget(b_ok)
        lay.addLayout(btn_row)


class RuleBuilderDialog(QDialog):
    """Visual IF / ELSE IF / ELSE Column Rule Builder (zero manual parentheses)."""

    rulesApplied = Signal(str)

    def __init__(self, model: Any, current_sheet: str, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setWindowTitle("Visual Rule Builder (IF / ELSE IF)")
        self.resize(620, 420)
        self.model = model
        self.sheet = current_sheet
        self._rule_rows: List[Tuple[QWidget, QComboBox, QComboBox, QLineEdit, QLineEdit]] = []

        _max_r, max_c = model.sheet_dims.get(current_sheet, (1, 1))
        self._headers: List[Tuple[int, str]] = []
        for c in range(1, max(2, max_c + 2)):
            let = get_column_letter(c)
            hdr = model.col_headers.get((current_sheet, c), "")
            if not hdr:
                ci = model.cells.get((current_sheet, f"{let}1"))
                hdr = str(ci.raw) if (ci and ci.raw is not None) else ""
            self._headers.append((c, f"{let} — {hdr or 'Kolom ' + let}"))

        lay = QVBoxLayout(self)
        lay.addWidget(QLabel("Susun aturan logika IF / ELSE IF tanpa menulis rumus manual:"))

        top = QFormLayout()
        self.cmb_target = QComboBox()
        for c, lbl in self._headers:
            self.cmb_target.addItem(lbl, c)
        self.cmb_target.setCurrentIndex(min(max(0, max_c - 1), self.cmb_target.count() - 1))

        self.cmb_out_mode = QComboBox()
        self.cmb_out_mode.addItem("Rumus Excel (=IF(...) Live Formula)", "formula")
        self.cmb_out_mode.addItem("Nilai Statis (Evaluasi Langsung)", "value")
        top.addRow("Kolom Target Hasil:", self.cmb_target)
        top.addRow("Mode Output:", self.cmb_out_mode)
        lay.addLayout(top)

        self.rules_box = QVBoxLayout()
        lay.addLayout(self.rules_box)

        b_add = QPushButton("+ Tambah Kondisi ELSE IF")
        b_add.setProperty("excelSecondary", True)
        b_add.clicked.connect(lambda: self._add_rule_row())
        lay.addWidget(b_add, 0, Qt.AlignmentFlag.AlignLeft)

        else_form = QFormLayout()
        self.txt_else = QLineEdit("0")
        else_form.addRow("Jika Tidak Cocok (ELSE):", self.txt_else)
        lay.addLayout(else_form)
        lay.addStretch()

        btns = QHBoxLayout()
        btns.addStretch()
        b_apply = QPushButton("Terapkan ke Kolom")
        b_apply.setProperty("excelPrimary", True)
        b_apply.clicked.connect(self._on_apply)
        b_cancel = QPushButton("Batal")
        b_cancel.clicked.connect(self.reject)
        btns.addWidget(b_apply)
        btns.addWidget(b_cancel)
        lay.addLayout(btns)

        self._add_rule_row()

    def _add_rule_row(self) -> None:
        row_w = QWidget()
        rl = QHBoxLayout(row_w)
        rl.setContentsMargins(0, 2, 0, 2)
        rl.addWidget(QLabel("JIKA" if not self._rule_rows else "ATAU"))
        cmb_c = QComboBox()
        for c, lbl in self._headers:
            cmb_c.addItem(lbl, c)
        cmb_op = QComboBox()
        for op in ("=", "<>", ">", ">=", "<", "<="):
            cmb_op.addItem(op, op)
        txt_val = QLineEdit()
        txt_val.setPlaceholderText("Nilai pembanding (mis. VIP atau 100)")
        txt_res = QLineEdit()
        txt_res.setPlaceholderText("Hasil (mis. 0.15 atau Diskon)")
        for wg, st in ((cmb_c, 2), (cmb_op, 1), (txt_val, 2), (txt_res, 2)):
            rl.addWidget(wg, st)
        self.rules_box.addWidget(row_w)
        self._rule_rows.append((row_w, cmb_c, cmb_op, txt_val, txt_res))

    @staticmethod
    def _lit(s: str) -> str:
        t = (s or "").strip()
        if not t:
            return '""'
        if t.startswith("="):
            return t[1:]
        try:
            float(t.replace(",", ""))
            return t.replace(",", "")
        except ValueError:
            esc = t.replace('"', '""')
            return f'"{esc}"'

    def _on_apply(self) -> None:
        rules = [
            (int(c.currentData()), str(op.currentData()), val.text().strip(), res.text().strip())
            for _, c, op, val, res in self._rule_rows
            if val.text().strip() or res.text().strip()
        ]
        if not rules:
            QMessageBox.information(self, "Rule Builder", "Isi minimal satu kondisi dan hasil terlebih dahulu.")
            return
        t_col = int(self.cmb_target.currentData())
        t_let = get_column_letter(t_col)
        else_lit = self._lit(self.txt_else.text())
        out_mode = str(self.cmb_out_mode.currentData() or "formula")
        max_r, _ = self.model.sheet_dims.get(self.sheet, (1, 1))
        applied = 0
        for r in range(2, max_r + 1):
            a_ci = self.model.cells.get((self.sheet, f"A{r}"))
            if a_ci and str(a_ci.raw or "").strip().lower() in ("total", "grand total", "jumlah"):
                continue
            has_row = any(
                (self.model.cells.get((self.sheet, f"{get_column_letter(c)}{r}")) and self.model.cells[(self.sheet, f"{get_column_letter(c)}{r}")].raw is not None)
                for c, _, _, _ in rules
            )
            if not has_row:
                continue
            expr = else_lit
            for c_idx, op_s, v_s, r_s in reversed(rules):
                c_let = get_column_letter(c_idx)
                expr = f"IF({c_let}{r}{op_s}{self._lit(v_s)}, {self._lit(r_s)}, {expr})"
            formula = f"={expr}"
            coord = f"{t_let}{r}"
            self.model.set_cell(self.sheet, coord, formula)
            applied += 1
        self.model.recalculate()
        if out_mode == "value":
            for r in range(2, max_r + 1):
                coord = f"{t_let}{r}"
                ci = self.model.cells.get((self.sheet, coord))
                if ci and ci.is_formula and not ci.error_text:
                    self.model.set_cell(self.sheet, coord, ci.cached_value)
            self.model.recalculate()
        self.rulesApplied.emit(f"Rule Builder: {applied} baris diisi di kolom {t_let}.")
        self.accept()


class AccountingBizDialog(QDialog):
    """International Accounting Studio (IFRS / GAAP + 43 Countries), Ledger Audit, AR Aging, Tax, Payroll & BEP."""

    workbookMutated = Signal(str)
    enterpriseTemplateRequested = Signal()
    countryStandardChanged = Signal(str)

    def __init__(
        self,
        model: Any,
        current_sheet: str,
        parent: Optional[QWidget] = None,
        initial_tab: int = 0,
        country_code: str = "INTL",
    ):
        super().__init__(parent)
        self.setWindowTitle("AutoXsheet Enterprise — Accounting, Global Tax & Payroll (IFRS / 43 Countries)")
        self.resize(880, 580)
        self.model = model
        self.sheet = current_sheet

        from engine.accounting_engine import (
            auto_balance_journal_voucher, compute_ar_aging, compute_bep,
            compute_financial_statements, compute_standard_payroll, compute_standard_tax,
            export_journal_csv, format_money, get_country_standard, list_accounting_standards,
            validate_journal_sheet,
        )
        self._fn_validate = validate_journal_sheet
        self._fn_balance = auto_balance_journal_voucher
        self._fn_fin = compute_financial_statements
        self._fn_aging = compute_ar_aging
        self._fn_tax = compute_standard_tax
        self._fn_exp_csv = export_journal_csv
        self._fn_payroll = compute_standard_payroll
        self._fn_bep = compute_bep
        self._fn_fmt = format_money
        self._fn_std = get_country_standard

        lay = QVBoxLayout(self)

        top = QHBoxLayout()
        top.setSpacing(6)
        top.addWidget(QLabel("Sheet:"))
        self.cmb_sheet = QComboBox()
        self.cmb_sheet.setSizeAdjustPolicy(QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon)
        self.cmb_sheet.setMinimumContentsLength(10)
        for sh in self.model.sheets:
            self.cmb_sheet.addItem(sh, sh)
        idx_s = self.cmb_sheet.findData(current_sheet)
        self.cmb_sheet.setCurrentIndex(max(0, idx_s))
        self.cmb_sheet.currentIndexChanged.connect(self._refresh_all)
        top.addWidget(self.cmb_sheet, 1)

        top.addWidget(QLabel("Standard:"))
        self.cmb_country = QComboBox()
        self.cmb_country.setSizeAdjustPolicy(QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon)
        self.cmb_country.setMinimumContentsLength(14)
        stds = list_accounting_standards(include_intl=True)
        intl = [s for s in stds if s["code"] == "INTL"]
        countries = sorted((s for s in stds if s["code"] != "INTL"), key=lambda x: x["name"])
        for st in intl + countries:
            lbl = (
                f"{st['name']} · {st['currency']}"
                if st["code"] == "INTL"
                else f"{st['code']} — {st['name']} ({st['accounting_std']} · {st['currency']})"
            )
            self.cmb_country.addItem(lbl, st["code"])
        idx_c = self.cmb_country.findData(str(country_code or "INTL").upper())
        self.cmb_country.setCurrentIndex(idx_c if idx_c >= 0 else 0)
        self.cmb_country.currentIndexChanged.connect(self._on_country_changed)
        top.addWidget(self.cmb_country, 1)

        b_ent = QPushButton("Load Sample")
        b_ent.setToolTip("Load Enterprise Accounting Sample Dataset (Ledger, AR Aging, Payroll)")
        b_ent.setProperty("excelSecondary", True)
        b_ent.clicked.connect(lambda: (self.enterpriseTemplateRequested.emit(), self.accept()))
        top.addWidget(b_ent)
        lay.addLayout(top)

        self.lbl_std_banner = QLabel("")
        self.lbl_std_banner.setProperty("secondaryLabel", True)
        self.lbl_std_banner.setWordWrap(True)
        self.lbl_std_banner.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Minimum)
        lay.addWidget(self.lbl_std_banner)

        self.tabs = QTabWidget()
        lay.addWidget(self.tabs, 1)

        # Tab 1: Journal Validator & Auto-Balance
        t1 = QWidget()
        l1 = QVBoxLayout(t1)
        self.lbl_j_status = QLabel("")
        self.lbl_j_status.setWordWrap(True)
        l1.addWidget(self.lbl_j_status)
        self.tbl_j_err = QTableWidget(0, 5)
        self.tbl_j_err.setHorizontalHeaderLabels(["Voucher No.", "Debit", "Credit", "Variance", "Action"])
        self.tbl_j_err.horizontalHeader().setStretchLastSection(True)
        l1.addWidget(self.tbl_j_err, 1)
        self.tabs.addTab(t1, "Journal Audit")

        # Tab 2: 3-in-1 Financial Statements
        t2 = QWidget()
        l2 = QVBoxLayout(t2)
        self.lbl_fin_kpi = QLabel("")
        self.lbl_fin_kpi.setWordWrap(True)
        l2.addWidget(self.lbl_fin_kpi)
        self.tbl_tb = QTableWidget(0, 5)
        self.tbl_tb.setHorizontalHeaderLabels(["Code", "Account Name", "Type", "Debit", "Credit"])
        self.tbl_tb.horizontalHeader().setStretchLastSection(True)
        l2.addWidget(self.tbl_tb, 1)
        self.tabs.addTab(t2, "Financials (3-in-1)")

        # Tab 3: AR Aging Schedule
        t3 = QWidget()
        l3 = QVBoxLayout(t3)
        ar_top = QHBoxLayout()
        ar_top.addWidget(QLabel("Cutoff Date (YYYY-MM-DD):"))
        from datetime import date as _date
        self.txt_ar_cutoff = QLineEdit(_date.today().isoformat())
        self.txt_ar_cutoff.setMaximumWidth(130)
        b_ar_ref = QPushButton("Compute Aging")
        b_ar_ref.setProperty("excelPrimary", True)
        b_ar_ref.clicked.connect(self._refresh_ar)
        ar_top.addWidget(self.txt_ar_cutoff)
        ar_top.addWidget(b_ar_ref)
        ar_top.addStretch()
        l3.addLayout(ar_top)
        self.lbl_ar_sum = QLabel("")
        self.lbl_ar_sum.setWordWrap(True)
        l3.addWidget(self.lbl_ar_sum)
        self.tbl_ar = QTableWidget(0, 5)
        self.tbl_ar.setHorizontalHeaderLabels(["Invoice No.", "Customer", "Age (Days)", "Bucket", "Amount"])
        self.tbl_ar.horizontalHeader().setStretchLastSection(True)
        l3.addWidget(self.tbl_ar, 1)
        self.tabs.addTab(t3, "AR Aging")

        # Tab 4: Global Tax & Ledger CSV Export (IFRS + 43 Countries)
        t4 = QWidget()
        l4 = QVBoxLayout(t4)
        tf = QFormLayout()
        self.spn_tax_base = QDoubleSpinBox()
        self.spn_tax_base.setRange(0, 1e13)
        self.spn_tax_base.setDecimals(2)
        self.spn_tax_base.setValue(10_000.0)
        self.cmb_tax_scheme = QComboBox()
        self.chk_wht = QCheckBox("Apply Withholding Tax (WHT)")
        self.chk_wht.setChecked(True)
        self.lbl_tax_base = QLabel("Tax Base / Net:")
        tf.addRow(self.lbl_tax_base, self.spn_tax_base)
        tf.addRow("Tax Scheme:", self.cmb_tax_scheme)
        tf.addRow("", self.chk_wht)
        l4.addLayout(tf)
        self.lbl_tax_out = QLabel("")
        self.lbl_tax_out.setFont(QFont("Consolas", 10))
        l4.addWidget(self.lbl_tax_out)
        self.spn_tax_base.valueChanged.connect(self._refresh_tax)
        self.cmb_tax_scheme.currentIndexChanged.connect(self._refresh_tax)
        self.chk_wht.toggled.connect(self._refresh_tax)
        self.b_exp_csv = QPushButton("Export Ledger CSV...")
        self.b_exp_csv.setProperty("excelPrimary", True)
        self.b_exp_csv.clicked.connect(self._export_ledger_csv)
        l4.addWidget(self.b_exp_csv, 0, Qt.AlignmentFlag.AlignLeft)
        l4.addStretch()
        self.tabs.addTab(t4, "Global Tax && CSV")

        # Tab 5: Multi-Jurisdiction Payroll & BEP Simulation
        t5 = QWidget()
        l5 = QVBoxLayout(t5)
        self.tbl_pay = QTableWidget(0, 6)
        self.tbl_pay.setHorizontalHeaderLabels(["ID", "Employee", "Tax Status", "Gross Pay", "Social Contrib.", "Income Tax / Net Pay"])
        self.tbl_pay.horizontalHeader().setStretchLastSection(True)
        l5.addWidget(self.tbl_pay, 1)

        bep_grp = QGroupBox("Break-Even Point (BEP) Simulation")
        bf = QFormLayout(bep_grp)
        bep_row = QHBoxLayout()
        self.spn_fc = QDoubleSpinBox()
        self.spn_fc.setRange(0, 1e12)
        self.spn_fc.setDecimals(2)
        self.spn_fc.setValue(10_000.0)
        self.spn_vc = QDoubleSpinBox()
        self.spn_vc.setRange(0, 1e11)
        self.spn_vc.setDecimals(2)
        self.spn_vc.setValue(25.0)
        self.spn_pr = QDoubleSpinBox()
        self.spn_pr.setRange(0.01, 1e11)
        self.spn_pr.setDecimals(2)
        self.spn_pr.setValue(65.0)
        for sp in (self.spn_fc, self.spn_vc, self.spn_pr):
            sp.setMinimumWidth(68)
            sp.setMaximumWidth(145)
            sp.valueChanged.connect(self._refresh_bep)
        bep_row.addWidget(QLabel("Fixed Cost:"))
        bep_row.addWidget(self.spn_fc, 1)
        bep_row.addWidget(QLabel("Var Cost/Unit:"))
        bep_row.addWidget(self.spn_vc, 1)
        bep_row.addWidget(QLabel("Price/Unit:"))
        bep_row.addWidget(self.spn_pr, 1)
        bf.addRow(bep_row)
        self.lbl_bep_out = QLabel("")
        self.lbl_bep_out.setWordWrap(True)
        self.lbl_bep_out.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Minimum)
        bf.addRow(self.lbl_bep_out)
        l5.addWidget(bep_grp)
        self.tabs.addTab(t5, "Payroll && BEP")

        bot = QHBoxLayout()
        bot.addStretch()
        b_close = QPushButton("Close")
        b_close.clicked.connect(self.accept)
        bot.addWidget(b_close)
        lay.addLayout(bot)

        self._sync_country_controls(reset_sample=True)
        if 0 <= int(initial_tab) < self.tabs.count():
            self.tabs.setCurrentIndex(int(initial_tab))

    def _country_code(self) -> str:
        return str(self.cmb_country.currentData() or "INTL")

    def _fmt(self, val: float) -> str:
        return self._fn_fmt(val, self._country_code())

    def _active_sheet(self) -> str:
        return str(self.cmb_sheet.currentData() or self.sheet)

    def _on_country_changed(self) -> None:
        self._sync_country_controls(reset_sample=True)
        self.countryStandardChanged.emit(self._country_code())

    def _sync_country_controls(self, reset_sample: bool = False) -> None:
        cfg = self._fn_std(self._country_code())
        dec = int(cfg["decimals"])
        self.lbl_std_banner.setText(
            f"Active Standard: {cfg['accounting_std']}  •  Jurisdiction: {cfg['name']}  •  "
            f"Currency: {cfg['currency']} ({cfg['symbol'].strip()})  •  Ledger Preset: {cfg['export_preset']}"
        )
        self.lbl_tax_base.setText(f"Tax Base / Net ({cfg['currency']}):")
        self.spn_tax_base.blockSignals(True)
        self.spn_tax_base.setDecimals(dec)
        if reset_sample:
            self.spn_tax_base.setValue(float(cfg["sample_base"]))
        self.spn_tax_base.blockSignals(False)

        self.cmb_tax_scheme.blockSignals(True)
        self.cmb_tax_scheme.clear()
        for lbl, key, _rate in cfg["tax_schemes"]:
            self.cmb_tax_scheme.addItem(lbl, key)
        self.cmb_tax_scheme.blockSignals(False)

        wht_pct = f"{cfg['wht_rate'] * 100:g}%"
        self.chk_wht.blockSignals(True)
        self.chk_wht.setText(f"Apply {cfg['wht_name']} ({wht_pct})")
        self.chk_wht.setEnabled(cfg["wht_rate"] > 0)
        self.chk_wht.setChecked(cfg["wht_rate"] > 0)
        self.chk_wht.blockSignals(False)

        self.b_exp_csv.setText(f"Export Journal CSV ({cfg['export_preset']})...")
        soc_pct = f"{cfg['social_rate'] * 100:g}%"
        self.tbl_pay.setHorizontalHeaderLabels([
            "ID", "Employee", "Tax Status", "Gross Pay",
            f"{cfg['social_name']} ({soc_pct})", f"{cfg['payroll_tax_name']} / Net Pay",
        ])
        for sp in (self.spn_fc, self.spn_vc, self.spn_pr):
            sp.blockSignals(True)
            sp.setDecimals(dec)
            sp.blockSignals(False)

        self._refresh_all()
        self._refresh_tax()
        self._refresh_bep()

    def _refresh_all(self) -> None:
        sh = self._active_sheet()
        self._refresh_journal(sh)
        self._refresh_financials(sh)
        self._refresh_ar()
        self._refresh_payroll(sh)

    def _refresh_journal(self, sh: str) -> None:
        issues = self._fn_validate(self.model, sh)
        self.tbl_j_err.setRowCount(0)
        if not issues:
            self.lbl_j_status.setText(f"All vouchers in '{sh}' are balanced (Debit == Credit) or no Voucher column present.")
            return
        self.lbl_j_status.setText(f"Found {len(issues)} unbalanced journal voucher(s) in '{sh}':")
        for r_i, ent in enumerate(issues):
            self.tbl_j_err.insertRow(r_i)
            self.tbl_j_err.setItem(r_i, 0, QTableWidgetItem(ent["no_bukti"]))
            self.tbl_j_err.setItem(r_i, 1, QTableWidgetItem(self._fmt(ent["debit"])))
            self.tbl_j_err.setItem(r_i, 2, QTableWidgetItem(self._fmt(ent["kredit"])))
            self.tbl_j_err.setItem(r_i, 3, QTableWidgetItem(self._fmt(ent["diff"])))
            b_fix = QPushButton("Auto-Balance")
            b_fix.setProperty("excelPrimary", True)
            b_fix.clicked.connect(lambda _=False, nb=ent["no_bukti"], s=sh: self._do_balance(s, nb))
            self.tbl_j_err.setCellWidget(r_i, 4, b_fix)

    def _do_balance(self, sh: str, no_bukti: str) -> None:
        if self._fn_balance(self.model, sh, no_bukti):
            self.workbookMutated.emit(f"Auto-Balanced voucher {no_bukti}.")
            self._refresh_all()

    def _refresh_financials(self, sh: str) -> None:
        fin = self._fn_fin(self.model, sh)
        st = "BALANCED" if fin["balanced"] else "OUT OF BALANCE"
        self.lbl_fin_kpi.setText(
            f"Revenue: {self._fmt(fin['pendapatan'])}  |  Expenses: {self._fmt(fin['beban'])}  |  "
            f"Net Income: {self._fmt(fin['laba_bersih'])}\n"
            f"Assets: {self._fmt(fin['aset'])}  |  Liabilities + Equity + Net Income: {self._fmt(fin['total_pasiva'])} ({st})"
        )
        tb = fin["trial_balance"]
        self.tbl_tb.setRowCount(len(tb))
        for r_i, a in enumerate(tb):
            self.tbl_tb.setItem(r_i, 0, QTableWidgetItem(a["kode"]))
            self.tbl_tb.setItem(r_i, 1, QTableWidgetItem(a["nama"]))
            self.tbl_tb.setItem(r_i, 2, QTableWidgetItem(a["tipe"]))
            self.tbl_tb.setItem(r_i, 3, QTableWidgetItem(self._fmt(a["debit"])))
            self.tbl_tb.setItem(r_i, 4, QTableWidgetItem(self._fmt(a["kredit"])))

    def _refresh_ar(self) -> None:
        from datetime import datetime
        cutoff = None
        try:
            cutoff = datetime.strptime(self.txt_ar_cutoff.text().strip(), "%Y-%m-%d").date()
        except ValueError:
            pass
        ar_sh = "Piutang_AR" if "Piutang_AR" in self.model.sheets and self._active_sheet() == "Jurnal_Umum" else self._active_sheet()
        res = self._fn_aging(self.model, ar_sh, cutoff)
        b_txt = "  |  ".join(f"{k}: {self._fmt(v)}" for k, v in res["buckets"].items())
        self.lbl_ar_sum.setText(f"Sheet: {ar_sh}  •  Total Open Receivables: {self._fmt(res['total_ar'])}\n{b_txt}")
        rows = res["rows"]
        self.tbl_ar.setRowCount(len(rows))
        for r_i, rw in enumerate(rows):
            self.tbl_ar.setItem(r_i, 0, QTableWidgetItem(rw["invoice"]))
            self.tbl_ar.setItem(r_i, 1, QTableWidgetItem(rw["pelanggan"]))
            self.tbl_ar.setItem(r_i, 2, QTableWidgetItem(str(rw["days"])))
            self.tbl_ar.setItem(r_i, 3, QTableWidgetItem(rw["bucket"]))
            self.tbl_ar.setItem(r_i, 4, QTableWidgetItem(self._fmt(rw["nominal"])))

    def _refresh_tax(self) -> None:
        code = self._country_code()
        scheme = str(self.cmb_tax_scheme.currentData() or "std")
        t = self._fn_tax(float(self.spn_tax_base.value()), code, scheme, self.chk_wht.isChecked())
        self.lbl_tax_out.setText(
            f"Country / Currency : {t['country']} ({t['currency']})\n"
            f"Tax Base (Net)     : {self._fmt(t['base'])}\n"
            f"{t['tax_name']:<18} : {self._fmt(t['tax'])} ({t['tax_rate']*100:g}%)\n"
            f"{t['wht_name']:<18} : ({self._fmt(t['wht'])})\n"
            f"Net Payable        : {self._fmt(t['total_net'])}"
        )

    def _export_ledger_csv(self) -> None:
        code = self._country_code()
        cfg = self._fn_std(code)
        default_name = f"ledger_export_{code.lower()}.csv"
        out_p, _ = QFileDialog.getSaveFileName(self, f"Export {cfg['export_preset']}", default_name, "CSV (*.csv)")
        if not out_p:
            return
        try:
            n = self._fn_exp_csv(self.model, self._active_sheet(), out_p, country_code=code)
            QMessageBox.information(self, cfg["export_preset"], f"Exported {n} journal rows ({cfg['accounting_std']}) to:\n{out_p}")
        except Exception as exc:
            QMessageBox.warning(self, "Export Failed", str(exc))

    def _refresh_payroll(self, sh: str) -> None:
        pay_sh = "Payroll_Karyawan" if "Payroll_Karyawan" in self.model.sheets and sh == "Jurnal_Umum" else sh
        rows = self._fn_payroll(self.model, pay_sh, country_code=self._country_code())
        self.tbl_pay.setRowCount(len(rows))
        for r_i, rw in enumerate(rows):
            self.tbl_pay.setItem(r_i, 0, QTableWidgetItem(rw["nik"]))
            self.tbl_pay.setItem(r_i, 1, QTableWidgetItem(rw["nama"]))
            self.tbl_pay.setItem(r_i, 2, QTableWidgetItem(rw["ptkp"]))
            self.tbl_pay.setItem(r_i, 3, QTableWidgetItem(self._fmt(rw["bruto"])))
            self.tbl_pay.setItem(r_i, 4, QTableWidgetItem(self._fmt(rw["bpjs"])))
            self.tbl_pay.setItem(r_i, 5, QTableWidgetItem(f"{self._fmt(rw['pph21'])} / {self._fmt(rw['thp'])}"))

    def _refresh_bep(self) -> None:
        b = self._fn_bep(float(self.spn_fc.value()), float(self.spn_vc.value()), float(self.spn_pr.value()))
        self.lbl_bep_out.setText(
            f"Contribution Margin: {self._fmt(b['cm'])} ({b['margin_pct']:.1f}%)  |  "
            f"BEP Units: {int(b['bep_units']):,} units  |  BEP Revenue: {self._fmt(b['bep_revenue'])}"
        )


class AddInManagerDialog(QDialog):
    """Manage Core vs Optional domain Add-ins so workspace stays clean & focused."""

    addinsUpdated = Signal(list)

    ADDIN_CATALOG: List[Tuple[str, str, str]] = [
        (
            "accounting",
            "Accounting && Global Tax (IFRS / GAAP + 43 Countries)",
            "Journal Balance Check, 3-in-1 Statements, AR Aging, VAT/GST/Sales Tax & Ledger CSV across IFRS + 43 country presets (incl. optional ID/RI).",
        ),
        (
            "statistics",
            "Statistics (SPSS / EViews / SmartPLS / AMOS)",
            "Descriptive Stats, t-Test / ANOVA, OLS Regression + Diagnostics, SmartPLS Path/AVE/CR & Monte Carlo.",
        ),
        (
            "hr_payroll",
            "HR, Global Payroll && BEP (43 Countries)",
            "Multi-country Social Security, Income Tax Withholding, Net Pay, and Break-Even Point (BEP) simulation.",
        ),
        (
            "connectors",
            "SQLite / REST API && MCP Server Hub",
            "Query SQL / fetch REST JSON into active sheet and connect external MCP & Claude/Cursor clients.",
        ),
    ]

    def __init__(self, enabled_addins: Optional[List[str]] = None, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setWindowTitle("Add-in Manager — Core vs Optional Plugins")
        self.resize(580, 420)
        enabled_set = set(enabled_addins if enabled_addins is not None else [k for k, _, _ in self.ADDIN_CATALOG])
        lay = QVBoxLayout(self)
        lay.setSpacing(10)

        hdr = QLabel(
            "<b>Arsitektur Modular AutoXsheet:</b><br>"
            "• <b>Core Table Tools</b> (Visual Lookup/IF, Rule Builder, Data Hygiene, Compare Sheets, Pivot/Chart, Macro Recipes, Export) selalu aktif.<br>"
            "• Centang <b>Plugin / Add-in Opsional</b> di bawah sesuai kebutuhan profesi Anda agar Ribbon tetap ringkas & ringan."
        )
        hdr.setWordWrap(True)
        lay.addWidget(hdr)

        grp = QGroupBox("Optional Domain Plugins (Tab Automate)")
        gl = QVBoxLayout(grp)
        gl.setSpacing(8)
        self._checks: Dict[str, QCheckBox] = {}
        for key, title, desc in self.ADDIN_CATALOG:
            chk = QCheckBox(title)
            chk.setChecked(key in enabled_set)
            f = chk.font()
            f.setBold(True)
            chk.setFont(f)
            gl.addWidget(chk)
            lbl_desc = QLabel(desc)
            lbl_desc.setWordWrap(True)
            lbl_desc.setContentsMargins(22, 0, 0, 4)
            lbl_desc.setProperty("secondaryLabel", True)
            gl.addWidget(lbl_desc)
            self._checks[key] = chk
        lay.addWidget(grp)

        row_preset = QHBoxLayout()
        b_all = QPushButton("Enable All")
        b_core = QPushButton("Core Only (Minimalist)")
        b_all.clicked.connect(lambda: [c.setChecked(True) for c in self._checks.values()])
        b_core.clicked.connect(lambda: [c.setChecked(False) for c in self._checks.values()])
        row_preset.addWidget(b_all)
        row_preset.addWidget(b_core)
        row_preset.addStretch(1)

        b_cancel = QPushButton("Cancel")
        b_save = QPushButton("Save && Apply")
        b_save.setProperty("excelPrimary", True)
        b_cancel.clicked.connect(self.reject)
        b_save.clicked.connect(self._apply)
        row_preset.addWidget(b_cancel)
        row_preset.addWidget(b_save)
        lay.addLayout(row_preset)

    def _apply(self) -> None:
        enabled = [k for k, chk in self._checks.items() if chk.isChecked()]
        self.addinsUpdated.emit(enabled)
        self.accept()


class DataValidationDialog(QDialog):
    """Full Excel Data Validation rule editor (List, Whole, Decimal, Date, Text Length, Custom Formula)."""

    validationApplied = Signal(str, dict)

    def __init__(self, model: Any, sheet: str, coords: List[str], parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setWindowTitle(f"Data Validation — {', '.join(coords[:3])}{'...' if len(coords) > 3 else ''}")
        self.resize(470, 320)
        self.model = model
        self.sheet = sheet
        self.coords = coords
        first_c = coords[0].upper() if coords else "A1"

        existing_f = model.data_validation_formulas.get((sheet, first_c), "")
        existing_list = model.data_validations.get((sheet, first_c), [])
        existing_rule = model.validation_rules.get((sheet, first_c), {})

        lay = QVBoxLayout(self)
        form = QFormLayout()

        self.cmb_type = QComboBox()
        for label, key in [
            ("List / Dropdown (Static comma-list or Dynamic =Formula)", "list"),
            ("Whole Number (Integer)", "whole"),
            ("Decimal Number", "decimal"),
            ("Date (YYYY-MM-DD)", "date"),
            ("Text Length (Character count)", "text_length"),
            ("Custom Formula (Must evaluate TRUE)", "custom"),
        ]:
            self.cmb_type.addItem(label, key)

        self.cmb_op = QComboBox()
        for op in ("between", "notBetween", "equal", "notEqual", "greaterThan", "lessThan", "greaterThanOrEqual", "lessThanOrEqual"):
            self.cmb_op.addItem(op, op)

        self.txt_f1 = QLineEdit()
        self.txt_f2 = QLineEdit()
        self.txt_err = QLineEdit()
        self.chk_blank = QCheckBox("Allow blank cells")
        self.chk_blank.setChecked(True)

        if existing_rule:
            idx_t = self.cmb_type.findData(existing_rule.get("type", "whole"))
            if idx_t >= 0:
                self.cmb_type.setCurrentIndex(idx_t)
            idx_o = self.cmb_op.findData(existing_rule.get("operator", "between"))
            if idx_o >= 0:
                self.cmb_op.setCurrentIndex(idx_o)
            self.txt_f1.setText(str(existing_rule.get("formula1", "")))
            self.txt_f2.setText(str(existing_rule.get("formula2", "")))
            self.txt_err.setText(str(existing_rule.get("error_message", "")))
            self.chk_blank.setChecked(bool(existing_rule.get("allow_blank", True)))
        else:
            self.txt_f1.setText(existing_f or (", ".join(existing_list) if existing_list else "VIP, Regular, Reseller"))

        form.addRow("Validation Type:", self.cmb_type)
        form.addRow("Operator:", self.cmb_op)
        form.addRow("Source / Min / Value:", self.txt_f1)
        form.addRow("Maximum (for between):", self.txt_f2)
        form.addRow("Custom Error Alert:", self.txt_err)
        form.addRow("", self.chk_blank)
        lay.addLayout(form)

        self.cmb_type.currentIndexChanged.connect(self._toggle_fields)
        self.cmb_op.currentIndexChanged.connect(self._toggle_fields)
        self._toggle_fields()

        btns = QHBoxLayout()
        b_clr = QPushButton("Clear Validation")
        b_cancel = QPushButton("Cancel")
        b_ok = QPushButton("Apply Rule")
        b_ok.setProperty("excelPrimary", True)
        b_clr.clicked.connect(self._clear_all)
        b_cancel.clicked.connect(self.reject)
        b_ok.clicked.connect(self._apply)
        btns.addWidget(b_clr)
        btns.addStretch()
        btns.addWidget(b_cancel)
        btns.addWidget(b_ok)
        lay.addLayout(btns)

    def _toggle_fields(self) -> None:
        t = str(self.cmb_type.currentData())
        op = str(self.cmb_op.currentData())
        is_range_op = t in ("whole", "decimal", "date", "text_length")
        self.cmb_op.setEnabled(is_range_op)
        self.txt_f2.setEnabled(is_range_op and op in ("between", "notBetween"))

    def _clear_all(self) -> None:
        self.validationApplied.emit("clear", {})
        self.accept()

    def _apply(self) -> None:
        t = str(self.cmb_type.currentData())
        payload = {
            "type": t,
            "operator": str(self.cmb_op.currentData()),
            "formula1": self.txt_f1.text().strip(),
            "formula2": self.txt_f2.text().strip(),
            "allow_blank": self.chk_blank.isChecked(),
            "error_message": self.txt_err.text().strip(),
        }
        self.validationApplied.emit(t, payload)
        self.accept()


class EvaluateFormulaDialog(QDialog):
    """Step-by-step AST Formula Debugger (Excel Evaluate Formula)."""

    def __init__(self, model: Any, sheet: str, coord: str, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setWindowTitle(f"Evaluate Formula Debugger — {sheet}!{coord}")
        self.resize(620, 400)
        self.model = model
        self.sheet = sheet
        self.coord = coord
        ci = model.cells.get((sheet, coord.upper()))
        raw = str(ci.raw) if (ci and ci.raw is not None) else ""

        lay = QVBoxLayout(self)
        top = QHBoxLayout()
        self.txt_expr = QLineEdit(raw)
        b_eval = QPushButton("Step Evaluate")
        b_eval.setProperty("excelPrimary", True)
        b_eval.clicked.connect(self._run_steps)
        top.addWidget(QLabel("Formula:"))
        top.addWidget(self.txt_expr, 1)
        top.addWidget(b_eval)
        lay.addLayout(top)

        self.tbl = QTableWidget(0, 3)
        self.tbl.setHorizontalHeaderLabels(["Step #", "Sub-Expression", "Evaluated Value"])
        self.tbl.horizontalHeader().setStretchLastSection(True)
        lay.addWidget(self.tbl, 1)

        row_b = QHBoxLayout()
        self.b_next = QPushButton("Highlight Next Step")
        self.lbl_res = QLabel("")
        b_cls = QPushButton("Close")
        self.b_next.clicked.connect(self._step_next)
        b_cls.clicked.connect(self.accept)
        row_b.addWidget(self.b_next)
        row_b.addWidget(self.lbl_res, 1)
        row_b.addWidget(b_cls)
        lay.addLayout(row_b)
        self._step_idx = -1
        self._run_steps()

    def _run_steps(self) -> None:
        expr = self.txt_expr.text().strip()
        self.tbl.setRowCount(0)
        self._step_idx = -1
        if not expr.startswith("="):
            self.lbl_res.setText("Select or type a formula starting with '='.")
            return
        ev = self.model._make_evaluator()
        steps = ev.explain_eval_steps(expr, self.sheet)
        final_v = ev.evaluate(expr, self.sheet)
        self.tbl.setRowCount(len(steps))
        for i, (sub_e, val_s) in enumerate(steps):
            self.tbl.setItem(i, 0, QTableWidgetItem(str(i + 1)))
            self.tbl.setItem(i, 1, QTableWidgetItem(sub_e))
            self.tbl.setItem(i, 2, QTableWidgetItem(val_s))
        self.tbl.resizeColumnsToContents()
        self.lbl_res.setText(f"Final Result: {final_v}")
        if steps:
            self._step_idx = 0
            self.tbl.selectRow(0)

    def _step_next(self) -> None:
        cnt = self.tbl.rowCount()
        if cnt == 0:
            return
        self._step_idx = (self._step_idx + 1) % cnt
        self.tbl.selectRow(self._step_idx)


class SolverAndScenarioDialog(QDialog):
    """Constrained Optimization Solver & Executive What-If Scenario Manager."""

    workbookUpdated = Signal(str)

    def __init__(self, model: Any, active_sheet: str, active_coord: str, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setWindowTitle("Solver & What-If Scenario Manager")
        self.resize(680, 480)
        self.model = model
        self.active_sheet = active_sheet
        self._last_solution: Optional[Dict[Tuple[str, str], float]] = None

        lay = QVBoxLayout(self)
        tabs = QTabWidget()

        # Tab 1: Constrained Solver
        t_sol = QWidget()
        ls = QVBoxLayout(t_sol)
        fs = QFormLayout()
        self.txt_obj = QLineEdit(active_coord)
        self.cmb_sense = QComboBox()
        for lbl, key in [("Maximize Objective", "max"), ("Minimize Objective", "min"), ("Match Exact Value", "target")]:
            self.cmb_sense.addItem(lbl, key)
        self.spn_target = QDoubleSpinBox()
        self.spn_target.setRange(-1e12, 1e12)
        self.txt_vars = QLineEdit(f"A2: 0..1000")
        self.txt_vars.setPlaceholderText("Comma-sep e.g. B2: 0..500, C2: 10..200")
        self.txt_cons = QLineEdit("")
        self.txt_cons.setPlaceholderText("Optional comma-sep e.g. D2 <= 5000, E2 >= 100")
        fs.addRow(f"Objective Cell ({active_sheet}!):", self.txt_obj)
        fs.addRow("Goal Sense:", self.cmb_sense)
        fs.addRow("Target Value (if Match):", self.spn_target)
        fs.addRow("Decision Variables (Cell: min..max):", self.txt_vars)
        fs.addRow("Constraints (Cell <=/>=/= RHS):", self.txt_cons)
        ls.addLayout(fs)

        row_sb = QHBoxLayout()
        b_solve = QPushButton("Solve Optimization")
        b_solve.setProperty("excelPrimary", True)
        self.b_apply_sol = QPushButton("Apply Optimal Values")
        self.b_apply_sol.setEnabled(False)
        b_solve.clicked.connect(self._run_solver)
        self.b_apply_sol.clicked.connect(self._apply_solver)
        row_sb.addWidget(b_solve)
        row_sb.addWidget(self.b_apply_sol)
        row_sb.addStretch()
        ls.addLayout(row_sb)

        self.txt_sol_out = QTextEdit()
        self.txt_sol_out.setReadOnly(True)
        ls.addWidget(self.txt_sol_out, 1)
        tabs.addTab(t_sol, "Optimization Solver")

        # Tab 2: Scenario Manager
        t_scen = QWidget()
        lsc = QVBoxLayout(t_scen)
        lsc.addWidget(QLabel("Define named What-If scenarios (1 per line: ScenarioName | Cell=Val, Cell2=Val2):"))
        self.txt_scenarios = QTextEdit(
            "Conservative | C2=1\n"
            "Base Case | C2=3\n"
            "Aggressive Growth | C2=10"
        )
        lsc.addWidget(self.txt_scenarios, 1)
        fsc = QFormLayout()
        self.txt_scen_outs = QLineEdit(active_coord)
        fsc.addRow("Output Result Cells (comma-sep):", self.txt_scen_outs)
        lsc.addLayout(fsc)
        b_scen = QPushButton("Generate Scenario Summary Sheet")
        b_scen.setProperty("excelPrimary", True)
        b_scen.clicked.connect(self._run_scenarios)
        lsc.addWidget(b_scen)
        tabs.addTab(t_scen, "Scenario Manager")

        lay.addWidget(tabs, 1)

    def _run_solver(self) -> None:
        vars_spec: List[Dict[str, Any]] = []
        for seg in self.txt_vars.text().split(","):
            seg = seg.strip()
            if not seg:
                continue
            if ":" in seg:
                c_part, b_part = seg.split(":", 1)
                lo_s, hi_s = (b_part.split("..", 1) + ["1e9"])[:2]
                vars_spec.append({"sheet": self.active_sheet, "coord": c_part.strip().upper(), "low": float(lo_s), "high": float(hi_s)})
            else:
                vars_spec.append({"sheet": self.active_sheet, "coord": seg.upper(), "low": -1e9, "high": 1e9})

        cons_spec: List[Dict[str, Any]] = []
        for seg in self.txt_cons.text().split(","):
            seg = seg.strip()
            if not seg:
                continue
            for op in ("<=", ">=", "="):
                if op in seg:
                    lhs, rhs = seg.split(op, 1)
                    cons_spec.append({"sheet": self.active_sheet, "coord": lhs.strip().upper(), "op": op, "rhs": float(rhs)})
                    break

        res = solve_constrained_model(
            self.model,
            self.active_sheet,
            self.txt_obj.text().strip().upper(),
            str(self.cmb_sense.currentData()),
            vars_spec,
            cons_spec,
            target_value=float(self.spn_target.value()),
        )
        lines = [
            f"Status: {res.message} (Iterations: {res.iterations})",
            f"Objective ({self.txt_obj.text().strip().upper()}): {res.objective_value:,.4f}",
            "",
            "Optimal Variables:",
        ]
        for (sh, c), val in res.variable_values.items():
            lines.append(f"  • {sh}!{c} = {val:,.4f}")
        if res.constraint_margins:
            lines.append("")
            lines.append("Constraints Check:")
            for m in res.constraint_margins:
                lines.append(f"  • {m}")
        self.txt_sol_out.setPlainText("\n".join(lines))
        if res.variable_values:
            self._last_solution = res.variable_values
            self.b_apply_sol.setEnabled(True)

    def _apply_solver(self) -> None:
        if not self._last_solution:
            return
        for (sh, c), v in self._last_solution.items():
            self.model.set_cell(sh, c, v, recalc=False)
        self.model._rebuild_analysis(recalc_all=True)
        self.model.is_dirty = True
        self.workbookUpdated.emit(self.active_sheet)
        self.accept()

    def _run_scenarios(self) -> None:
        scens: List[Dict[str, Any]] = []
        for ln in self.txt_scenarios.toPlainText().splitlines():
            ln = ln.strip()
            if not ln or "|" not in ln:
                continue
            nm, rhs = ln.split("|", 1)
            inp_map: Dict[Tuple[str, str], Any] = {}
            for pair in rhs.split(","):
                if "=" in pair:
                    c, v = pair.split("=", 1)
                    raw_v: Any = v.strip()
                    try:
                        raw_v = float(raw_v)
                    except ValueError:
                        pass
                    inp_map[(self.active_sheet, c.strip().upper())] = raw_v
            if inp_map:
                scens.append({"name": nm.strip(), "inputs": inp_map})
        outs = [(self.active_sheet, c.strip().upper()) for c in self.txt_scen_outs.text().split(",") if c.strip()]
        if not scens or not outs:
            QMessageBox.warning(self, "Invalid Input", "Provide at least 1 valid scenario and 1 output cell.")
            return
        sh_name, _tbl = run_scenario_comparison(self.model, scens, outs)
        self.workbookUpdated.emit(sh_name)
        self.accept()




