"""
AutoXsheet Main Window.
Combines Fluent Ribbon, Formula Bar, Name Box, Interactive Grid,
Sheet Tabs, Status Bar, Analytics Studio, MCP Hub, and Docked AI Task Pane.
"""

from __future__ import annotations
import copy
import ctypes
from datetime import datetime
import html
import math
import os
import re
import statistics
import sys
from typing import Any, Dict, List, Optional, Tuple
from PySide6.QtCore import Qt, QMarginsF, QRect, QTimer
from PySide6.QtGui import QBrush, QColor, QFont, QGuiApplication, QKeySequence, QPageLayout, QPageSize, QPdfWriter, QShortcut, QTextDocument
from PySide6.QtWidgets import (
    QApplication, QFileDialog, QInputDialog, QMainWindow, QMenu, QMessageBox, QSplitter,
    QTableWidgetItem, QTableWidgetSelectionRange, QTabWidget, QVBoxLayout, QWidget
)
from openpyxl.utils import get_column_letter

from engine.auto_formula import (
    auto_agg_formula, detect_table_fill_range, shift_formula_references,
    wrap_with_iferror
)
from engine.data_engine import (
    combine_columns_to_target, combine_folder_files, consolidate_sheets,
    export_sheet_csv, export_sheet_html, export_workbook_json, export_workbook_sqlite,
    find_fuzzy_duplicates, flash_fill_column, import_csv_to_sheet, import_json_to_sheet,
    import_sqlite_to_workbook, regex_extract_column, remove_duplicate_rows,
    sort_workbook_sheets, split_sheet_by_column, trim_clean_sheet
)
from engine.formula_parser import col_to_idx, parse_formula
from engine.i18n import explain_ast_lang, tr
from engine.portable_config import get_portable_base_dir, load_portable_config, push_recent_file, save_portable_config
from engine.pro_skills import apply_pro_table_theme, apply_wall_street_color_coding
from engine.workbook_analyzer import (
    CellInfo, CellStyle, ConditionalRule, WorkbookModel, create_sample_workbook,
    create_template_workbook, format_cell_value
)
from .automation_pane import AutomationTaskPane
from .excel_grid import (
    ExcelGridView, ROLE_BORDER_SPEC, ROLE_COMMENT, ROLE_DATABAR, ROLE_DROPDOWN,
    ROLE_ERROR_TEXT, ROLE_NUM_VALUE, ROLE_SPARKLINE
)
from .excel_icons import make_app_window_icon, set_active_icon_theme
from .excel_ribbon import ExcelFormulaBar, ExcelTitleAndRibbon
from .excel_styles import (
    AUDIT_ROLE_COLORS, build_excel_palette, build_excel_qss,
    get_theme_tokens, is_dark_theme, resolve_theme_key
)
from .excel_tools import (
    AboutLicensesDialog, AccountingBizDialog, AddInManagerDialog, AutoFilterDialog, AutoPivotDialog, AutomationRecipeDialog, CleanStandardizeDialog,
    DataProfileDialog, DataValidationDialog, EvaluateFormulaDialog, ExcelOptionsDialog, FindReplaceDialog, FunctionHelpDialog,
    GoalSeekDialog, LookupMergeDialog, McpHubDialog, MonteCarloDialog, NameManagerDialog,
    QuickChartDialog, ReconcileSheetsDialog, RuleBuilderDialog, SensitivityDialog, SheetDiffDialog,
    SolverAndScenarioDialog, SqlRestConnectorDialog, StatsStudioDialog, TextToColumnsDialog, UnpivotDialog,
    WatchWindowDialog, WorkbookAuditDialog, WorkbookStatsDialog
)
from .sheet_and_status import ExcelSheetTabBar, ExcelStatusBar, FileBackstageDialog


class MainWindow(QMainWindow):
    def __init__(self) -> None:
        super().__init__()
        self.setWindowTitle("AutoXsheet")
        self.setWindowIcon(make_app_window_icon())
        self.setMinimumSize(820, 560)
        screen = QGuiApplication.primaryScreen()
        avail = screen.availableGeometry() if screen else QRect(0, 0, 1280, 720)
        init_w = min(1380, max(840, avail.width() - 28))
        init_h = min(820, max(560, avail.height() - 48))
        self.resize(init_w, init_h)
        self.move(
            avail.left() + max(0, (avail.width() - init_w) // 2),
            avail.top() + max(0, (avail.height() - init_h) // 2 - 4),
        )
        self.setAcceptDrops(True)

        self.model: WorkbookModel = WorkbookModel.create_blank()
        self.current_sheet: str = "Sheet1"
        self._active_row: int = 1
        self._active_col: int = 1
        self._has_disk_path: bool = False
        self._painter_style: Optional[CellStyle] = None
        self._formula_bar_dirty: bool = False
        self._config: Dict[str, Any] = load_portable_config()
        self._lang: str = str(self._config.get("language", "id"))
        self._theme: str = resolve_theme_key(str(self._config.get("theme", "obsidian_pro")))
        self._watch_dlg: Optional[WatchWindowDialog] = None

        self._undo_stack: List[Dict[str, Any]] = []
        self._redo_stack: List[Dict[str, Any]] = []
        self._clipboard_matrix: Optional[Tuple[str, int, int, List[List[Tuple[Any, CellStyle, Any]]]]] = None
        self._clipboard_tsv: str = ""
        self._clipboard_is_cut: bool = False

        self._setup_ui()
        self._setup_shortcuts()
        self.ribbon.sync_addins(list(self._config.get("enabled_addins", ["accounting", "statistics", "hr_payroll", "connectors"])))
        self._apply_theme(self._theme)
        self._apply_language(self._lang)
        self._apply_model_preferences()

        # Load sample_model.xlsx if present so user sees live Excel + automation immediately
        base_dir = get_portable_base_dir()
        default_sample = os.path.join(base_dir, "sample_model.xlsx")
        if not os.path.exists(default_sample):
            default_sample = os.path.join(os.path.dirname(os.path.dirname(__file__)), "sample_model.xlsx")
        if os.path.exists(default_sample):
            self._load_workbook(default_sample)
        else:
            self._sync_entire_ui()

    def _setup_ui(self) -> None:
        central = QWidget()
        self.setCentralWidget(central)
        root = QVBoxLayout(central)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)

        # 1. Title Bar + Ribbon
        self.ribbon = ExcelTitleAndRibbon(self)
        self.ribbon.commandTriggered.connect(self._on_ribbon_command)
        self.ribbon.fileTabClicked.connect(self._open_file_backstage)
        root.addWidget(self.ribbon)

        # 2. Formula Bar
        self.formula_bar = ExcelFormulaBar(self)
        self.formula_bar.nameBoxSubmitted.connect(self._on_name_box_jump)
        self.formula_bar.nameBoxDropClicked.connect(self._open_name_box_menu)
        self.formula_bar.formulaLiveEdited.connect(self._on_formula_bar_live_edit)
        self.formula_bar.formulaSubmitted.connect(self._on_formula_bar_commit)
        self.formula_bar.fxClicked.connect(lambda: self._open_wizard(""))
        self.formula_bar.cancelClicked.connect(self._on_formula_bar_cancel)
        root.addWidget(self.formula_bar)

        # 3. Main Split: Worksheet Grid + Right Automation Task Pane
        self.main_split = QSplitter(Qt.Orientation.Horizontal)
        self.main_split.setHandleWidth(3)

        sheet_area = QWidget()
        sal = QVBoxLayout(sheet_area)
        sal.setContentsMargins(0, 0, 0, 0)
        sal.setSpacing(0)

        self.grid = ExcelGridView(self)
        self.grid.activeCellChanged.connect(self._on_active_cell_changed)
        self.grid.cellLiveEdited.connect(self._on_grid_cell_live_edit)
        self.grid.cellCommitted.connect(self._on_grid_cell_edited)
        self.grid.cellEditCancelled.connect(self._restore_cell_display)
        self.grid.selectionStatsChanged.connect(self._on_selection_stats)
        self.grid.fillHandleDragged.connect(self._on_fill_dragged)
        self.grid.fillHandleDoubleClicked.connect(self._on_fill_double_clicked)
        self.grid.rangePicked.connect(self._on_grid_range_picked)
        self.grid.contextAction.connect(self._on_grid_context_action)
        self.grid.colWidthChanged.connect(self._on_col_width_changed)
        self.grid.h_header.filterBadgeClicked.connect(self._open_autofilter_col)
        self.grid.protectedEditBlocked.connect(
            lambda: self.status_bar.lbl_mode.setText("Protected Sheet: Unprotect on Review tab before editing.")
        )
        self.grid.cell_validator = lambda r, c, txt: self.model.validate_cell_value(
            self.current_sheet, f"{get_column_letter(c)}{r}", txt
        )
        sal.addWidget(self.grid, 1)

        self.sheet_bar = ExcelSheetTabBar(self)
        self.sheet_bar.sheetSelected.connect(self._switch_sheet)
        self.sheet_bar.addSheetRequested.connect(self._add_sheet)
        self.sheet_bar.renameSheetRequested.connect(self._rename_sheet)
        self.sheet_bar.deleteSheetRequested.connect(self._delete_sheet)
        self.sheet_bar.moveSheetRequested.connect(self._move_sheet)
        sal.addWidget(self.sheet_bar)

        self.main_split.addWidget(sheet_area)

        self.task_pane = AutomationTaskPane(self)
        self.task_pane.insertFormulaRequested.connect(self._insert_automated_formula)
        self.task_pane.smartFillRequested.connect(self._smart_fill_current_column)
        self.task_pane.batchActionRequested.connect(lambda act: self._on_ribbon_command(act, None))
        self.task_pane.jumpToCellRequested.connect(self._jump_to_sheet_coord)
        self.task_pane.pickModeChanged.connect(self._on_pick_mode_changed)
        self.task_pane.closedRequested.connect(lambda: self._set_task_pane_visible(False))
        self.main_split.addWidget(self.task_pane)
        cur_w = max(840, self.width())
        pane_w = min(440, max(360, int(cur_w * 0.34)))
        self.main_split.setSizes([cur_w - pane_w, pane_w])

        root.addWidget(self.main_split, 1)

        # 4. Green Excel 2024 Status Bar
        self.status_bar = ExcelStatusBar(self)
        self.status_bar.viewModeClicked.connect(self._on_status_view_clicked)
        self.status_bar.zoomChanged.connect(self.grid.set_zoom)
        root.addWidget(self.status_bar)

    def _setup_shortcuts(self) -> None:
        bindings = [
            ("Ctrl+S", lambda: self._on_ribbon_command("save", None)),
            ("Ctrl+O", lambda: self._on_ribbon_command("open", None)),
            ("Ctrl+N", lambda: self._on_ribbon_command("new", None)),
            ("Ctrl+Z", lambda: self._on_ribbon_command("undo", None)),
            ("Ctrl+Y", lambda: self._on_ribbon_command("redo", None)),
            ("Ctrl+C", lambda: self._on_ribbon_command("copy", None)),
            ("Ctrl+Shift+C", lambda: self._on_ribbon_command("copy_markdown", None)),
            ("Ctrl+X", lambda: self._on_ribbon_command("cut", None)),
            ("Ctrl+V", lambda: self._on_ribbon_command("paste", None)),
            ("Ctrl+B", lambda: self._toggle_style_shortcut("bold")),
            ("Ctrl+I", lambda: self._toggle_style_shortcut("italic")),
            ("Ctrl+U", lambda: self._toggle_style_shortcut("underline")),
            ("Ctrl+F", lambda: self._on_ribbon_command("find_replace", None)),
            ("Ctrl+G", lambda: self._on_ribbon_command("goto_dialog", None)),
            ("Ctrl+H", lambda: self._on_ribbon_command("find_replace", None)),
            ("Ctrl+`", lambda: self._on_ribbon_command("show_formulas", not self.grid.show_formulas)),
            ("Ctrl+K", lambda: self._on_ribbon_command("open_stats_studio", None)),
            ("Ctrl+Shift+M", lambda: self._on_ribbon_command("open_mcp_hub", None)),
            ("Ctrl+;", self._insert_today_date),
            ("Ctrl+Shift+;", self._insert_current_time),
            ("Alt+=", lambda: self._on_ribbon_command("autosum", "SUM")),
            ("F9", lambda: self._on_ribbon_command("recalc", None)),
            ("F11", lambda: self._toggle_fullscreen(not self.isFullScreen())),
            ("Delete", lambda: self._on_ribbon_command("clear", None)),
            ("Escape", self._on_escape),
        ]
        for seq, fn in bindings:
            sc = QShortcut(QKeySequence(seq), self)
            sc.activated.connect(fn)

    def _insert_today_date(self) -> None:
        if not self._is_sheet_protected():
            self._push_undo()
            coord = f"{get_column_letter(self._active_col)}{self._active_row}"
            self.model.set_cell(self.current_sheet, coord, datetime.now().strftime("%Y-%m-%d"))
            self._sync_entire_ui(preserve_cursor=True)

    def _insert_current_time(self) -> None:
        if not self._is_sheet_protected():
            self._push_undo()
            coord = f"{get_column_letter(self._active_col)}{self._active_row}"
            self.model.set_cell(self.current_sheet, coord, datetime.now().strftime("%H:%M:%S"))
            self._sync_entire_ui(preserve_cursor=True)

    def _toggle_style_shortcut(self, attr: str) -> None:
        ci = self._current_cell_info()
        curr = getattr(ci.style, attr) if ci else False
        self._on_ribbon_command(attr, not curr)

    def _on_escape(self) -> None:
        if self.grid.pick_mode:
            self.task_pane.cancel_pick_mode()
        elif self.isFullScreen():
            self._toggle_fullscreen(False)
        self.grid.trace_origin = None
        self.grid.trace_precedents.clear()
        self.grid.trace_dependents.clear()
        self.grid.viewport().update()

    def _toggle_fullscreen(self, enable: bool) -> None:
        if enable:
            self.showFullScreen()
            self.status_bar.lbl_mode.setText(tr(self._lang, "fullscreen") + " — ESC / F11")
        else:
            self.showNormal()
            self.status_bar.lbl_mode.setText(tr(self._lang, "ready"))
        self.ribbon.sync_fullscreen(enable)
        self.status_bar.sync_toggles(self.grid.audit_mode, self.grid.show_formulas, enable)

    def _apply_language(self, lang: str) -> None:
        self._lang = lang
        self._config["language"] = lang
        save_portable_config(self._config)
        self.ribbon.set_language(lang)
        self.formula_bar.set_language(lang)
        self.task_pane.set_language(lang)
        self.sheet_bar.set_language(lang)
        self.status_bar.set_language(lang)
        self.status_bar.lbl_mode.setText(tr(lang, "ready"))
        self._refresh_formula_bar()

    # ------------------------------------------------------------------
    # WORKBOOK LOAD / NEW / SAVE / BACKSTAGE
    # ------------------------------------------------------------------
    def _open_file_backstage(self) -> None:
        stats = self.model.get_workbook_statistics()
        dlg = FileBackstageDialog(
            self.model.file_path,
            self._config.get("recent_files", []),
            self,
            theme_name=self._theme,
            stats=stats,
        )
        dlg.actionChosen.connect(lambda cmd: self._on_ribbon_command(cmd, None))
        dlg.recentFileChosen.connect(self._load_workbook)
        dlg.templateChosen.connect(lambda k: self._on_ribbon_command("load_template", k))
        dlg.exec()

    def _open_excel_options(self) -> None:
        cur = {
            "theme": self._theme,
            "icon_pack": self._config.get("icon_pack", "auto"),
            "default_font": self._config.get("default_font", "Aptos Narrow"),
            "default_font_size": int(self._config.get("default_font_size", 11)),
            "user_name": self._config.get("user_name", "Local User"),
            "live_explain": self._config.get("live_explain", True),
            "auto_recalc": self.model.auto_recalc,
            "error_checking": self._config.get("error_checking", True),
            "show_formulas": self.grid.show_formulas,
            "auto_coerce_numbers": self._config.get("auto_coerce_numbers", True),
            "auto_trim": self._config.get("auto_trim", True),
            "autosave": self.ribbon.btn_autosave.isChecked(),
            "language": self._lang,
            "audit_mode": self.grid.audit_mode,
            "enter_direction": self.grid.enter_direction,
            "gridlines": self.grid.show_gridlines,
            "headings": self.grid.show_headings,
            "formula_bar_vis": self.formula_bar.isVisible(),
        }
        dlg = ExcelOptionsDialog(cur, self)
        dlg.optionsApplied.connect(self._apply_excel_options)
        dlg.exec()

    def _apply_model_preferences(self) -> None:
        def_font = str(self._config.get("default_font", "Aptos Narrow") or "Aptos Narrow")
        def_size = int(self._config.get("default_font_size", 11) or 11)
        self.model.default_font = def_font
        self.model.default_font_size = def_size
        self.model.author_name = str(self._config.get("user_name", "Local User") or "Local User")
        self.model.auto_coerce_numbers = bool(self._config.get("auto_coerce_numbers", True))
        self.model.auto_recalc = bool(self._config.get("auto_recalc", True))
        self.grid.show_error_indicators = bool(self._config.get("error_checking", True))
        self.grid.enter_direction = str(self._config.get("enter_direction", "down"))
        self.grid.show_formulas = bool(self._config.get("show_formulas", False))
        self.grid.audit_mode = bool(self._config.get("audit_mode", False))
        self.grid.set_gridlines_visible(bool(self._config.get("gridlines", True)))
        self.grid.set_headings_visible(bool(self._config.get("headings", True)))
        self.formula_bar.setVisible(bool(self._config.get("formula_bar_vis", True)))
        self.grid.setFont(QFont(def_font, def_size))
        self.ribbon.btn_autosave.blockSignals(True)
        self.ribbon.btn_autosave.setChecked(bool(self._config.get("autosave", False)))
        self.ribbon.btn_autosave.setText(tr(self._lang, "auto_on" if self.ribbon.btn_autosave.isChecked() else "auto_off"))
        self.ribbon.btn_autosave.blockSignals(False)
        self.ribbon.sync_view_toggles(self.grid.audit_mode, self.grid.show_formulas)
        self.status_bar.sync_toggles(self.grid.audit_mode, self.grid.show_formulas, self.isFullScreen())
        self.ribbon.sync_sheet_toggles(
            self.grid.show_gridlines,
            self.grid.show_headings,
            self.current_sheet in self.model.autofilter_ranges,
        )

    def _reset_transient_ui_state(self) -> None:
        self._clipboard_matrix = None
        self._clipboard_tsv = ""
        self._clipboard_is_cut = False
        self._painter_style = None
        self.ribbon.btn_fmt_painter.setChecked(False)
        self.grid.trace_origin = None
        self.grid.trace_precedents.clear()
        self.grid.trace_dependents.clear()
        self.grid.ink_strokes.clear()
        if self._watch_dlg is not None:
            self._watch_dlg.model = self.model
            self._watch_dlg.watched.clear()
            self._watch_dlg.refresh_watches()

    def _is_sheet_protected(self) -> bool:
        if self.current_sheet in self.model.protected_sheets:
            self.status_bar.lbl_mode.setText("Protected Sheet: Unprotect on Review tab before editing.")
            return True
        return False

    def _apply_excel_options(self, opts: Dict[str, Any]) -> None:
        for k, v in opts.items():
            self._config[k] = v
        save_portable_config(self._config)
        if opts.get("theme") and opts["theme"] != self._theme:
            self._apply_theme(str(opts["theme"]))
        elif opts.get("icon_pack") is not None:
            self._apply_theme(self._theme)
        if opts.get("language") and opts["language"] != self._lang:
            self._apply_language(str(opts["language"]))
        self.model.auto_recalc = bool(opts.get("auto_recalc", True))
        self.grid.show_formulas = bool(opts.get("show_formulas", False))
        self.grid.audit_mode = bool(opts.get("audit_mode", False))
        self.grid.set_gridlines_visible(bool(opts.get("gridlines", True)))
        self.grid.set_headings_visible(bool(opts.get("headings", True)))
        self.formula_bar.setVisible(bool(opts.get("formula_bar_vis", True)))
        self._apply_model_preferences()
        self.ribbon.sync_view_toggles(self.grid.audit_mode, self.grid.show_formulas)
        self.status_bar.sync_toggles(self.grid.audit_mode, self.grid.show_formulas, self.isFullScreen())
        self._sync_entire_ui(preserve_cursor=True)
        self.status_bar.lbl_mode.setText("Excel Options saved and applied.")

    def open_any_data_file(self, path: str) -> None:
        ext = os.path.splitext(path)[1].lower()
        try:
            if ext in (".xlsx", ".xlsm"):
                self._load_workbook(path)
            elif ext in (".csv", ".tsv", ".txt"):
                snap_before = self.model.snapshot()
                new_sh = import_csv_to_sheet(self.model, path)
                self._undo_stack.append(snap_before)
                self._redo_stack.clear()
                self.current_sheet = new_sh
                self._sync_entire_ui()
                self.status_bar.lbl_mode.setText(f"Imported CSV/TSV into '{new_sh}'")
            elif ext == ".json":
                snap_before = self.model.snapshot()
                new_sh = import_json_to_sheet(self.model, path)
                self._undo_stack.append(snap_before)
                self._redo_stack.clear()
                self.current_sheet = new_sh
                self._sync_entire_ui()
                self.status_bar.lbl_mode.setText(f"Imported JSON into '{new_sh}'")
            elif ext in (".db", ".sqlite", ".sqlite3"):
                snap_before = self.model.snapshot()
                sheets = import_sqlite_to_workbook(self.model, path)
                self._undo_stack.append(snap_before)
                self._redo_stack.clear()
                if sheets:
                    self.current_sheet = sheets[0]
                self._sync_entire_ui()
                self.status_bar.lbl_mode.setText(f"Imported {len(sheets)} SQLite table(s)")
            else:
                self._load_workbook(path)
        except Exception as exc:
            QMessageBox.warning(self, "Open / Import Failed", f"Could not load '{os.path.basename(path)}':\n{exc}")

    def dragEnterEvent(self, event) -> None:
        if event.mimeData().hasUrls():
            for url in event.mimeData().urls():
                if url.isLocalFile():
                    ext = os.path.splitext(url.toLocalFile())[1].lower()
                    if ext in (".xlsx", ".xlsm", ".csv", ".tsv", ".txt", ".json", ".db", ".sqlite", ".sqlite3"):
                        event.acceptProposedAction()
                        return
        super().dragEnterEvent(event)

    def dropEvent(self, event) -> None:
        for url in event.mimeData().urls():
            if url.isLocalFile():
                self.open_any_data_file(url.toLocalFile())
                event.acceptProposedAction()
                return
        super().dropEvent(event)

    def _load_workbook(self, path: str) -> None:
        try:
            self.model = WorkbookModel(path)
        except Exception as e:
            QMessageBox.critical(self, "Gagal Membuka Excel", f"Error saat membaca workbook:\n{e}")
            return
        self._has_disk_path = True
        push_recent_file(self._config, path)
        self._undo_stack.clear()
        self._redo_stack.clear()
        self._reset_transient_ui_state()
        self._apply_model_preferences()
        self.current_sheet = self.model.sheets[0] if self.model.sheets else "Sheet1"
        self._active_row, self._active_col = 1, 1
        self._sync_entire_ui(preserve_cursor=True)
        self.grid.scrollToTop()
        self.grid.horizontalScrollBar().setValue(0)
        self.status_bar.lbl_mode.setText(tr(self._lang, "ready"))

    def _new_blank_workbook(self) -> None:
        self.model = WorkbookModel.create_blank()
        self._has_disk_path = False
        self._undo_stack.clear()
        self._redo_stack.clear()
        self._reset_transient_ui_state()
        self._apply_model_preferences()
        self.current_sheet = "Sheet1"
        self._active_row, self._active_col = 1, 1
        self._sync_entire_ui(preserve_cursor=True)
        self.grid.scrollToTop()
        self.grid.horizontalScrollBar().setValue(0)

    def _save_workbook(self, force_as: bool = False) -> None:
        path = self.model.file_path
        if force_as or not self._has_disk_path:
            path, _ = QFileDialog.getSaveFileName(
                self, "Simpan Workbook Excel", path or "Book1.xlsx", "Excel Workbook (*.xlsx)"
            )
            if not path:
                return
        try:
            self.model.save_workbook(path)
            self._has_disk_path = True
            self._update_title()
            self.status_bar.lbl_mode.setText(f"Saved: {os.path.basename(path)}")
        except Exception as e:
            QMessageBox.critical(self, "Gagal Menyimpan", f"Tidak bisa menyimpan file:\n{e}")

    def _load_sample(self) -> None:
        sample_path = os.path.join(get_portable_base_dir(), "sample_model.xlsx")
        create_sample_workbook(sample_path)
        self._load_workbook(sample_path)

    # ------------------------------------------------------------------
    # UNDO / REDO
    # ------------------------------------------------------------------
    def _push_undo(self) -> None:
        self._undo_stack.append(self.model.snapshot())
        if len(self._undo_stack) > 40:
            self._undo_stack.pop(0)
        self._redo_stack.clear()

    def _undo(self) -> None:
        if not self._undo_stack:
            return
        self._redo_stack.append(self.model.snapshot())
        snap = self._undo_stack.pop()
        self.model.restore_snapshot(snap)
        if self.current_sheet not in self.model.sheets:
            self.current_sheet = self.model.sheets[0]
        self._sync_entire_ui(preserve_cursor=True)

    def _redo(self) -> None:
        if not self._redo_stack:
            return
        self._undo_stack.append(self.model.snapshot())
        snap = self._redo_stack.pop()
        self.model.restore_snapshot(snap)
        if self.current_sheet not in self.model.sheets:
            self.current_sheet = self.model.sheets[0]
        self._sync_entire_ui(preserve_cursor=True)

    def _auto_save_if_enabled(self) -> None:
        if self.ribbon.btn_autosave.isChecked() and self._has_disk_path:
            try:
                self.model.save_workbook(self.model.file_path)
            except Exception:
                pass

    # ------------------------------------------------------------------
    # UI SYNC & GRID POPULATION
    # ------------------------------------------------------------------
    def _update_title(self) -> None:
        name = os.path.basename(self.model.file_path) if self.model.file_path else "Book1.xlsx"
        dirty = " *" if self.model.is_dirty else ""
        self.ribbon.lbl_doc_title.setText(f"{name}{dirty} - AutoXsheet")
        self.setWindowTitle(f"{name}{dirty} — AutoXsheet")

    def _sync_entire_ui(self, preserve_cursor: bool = False) -> None:
        self._update_title()
        self.sheet_bar.set_sheets(self.model.sheets, self.current_sheet)
        self._populate_grid(preserve_cursor=preserve_cursor)
        self.ribbon.sync_sheet_toggles(
            self.grid.show_gridlines,
            self.grid.show_headings,
            self.current_sheet in self.model.autofilter_ranges,
        )
        self.task_pane.refresh_workbook_rules(self.model)
        self.task_pane.set_context(self.model, self.current_sheet, self._active_row, self._active_col)
        self._refresh_formula_bar()
        if self._watch_dlg:
            self._watch_dlg.model = self.model
            if self._watch_dlg.isVisible():
                self._watch_dlg.refresh_watches()

    def _schedule_theme_apply(self, theme_name: str) -> None:
        self._theme = resolve_theme_key(theme_name)
        self._config["theme"] = self._theme
        save_portable_config(self._config)
        if QApplication.activePopupWidget() is not None:
            QTimer.singleShot(0, lambda th=self._theme: self._apply_theme(th))
        else:
            self._apply_theme(self._theme)

    def _apply_theme(self, theme_name: str) -> None:
        if getattr(self, "_applying_theme", False):
            return
        self._applying_theme = True
        try:
            theme_name = resolve_theme_key(theme_name)
            self._theme = theme_name
            self._config["theme"] = theme_name
            icon_pack = str(self._config.get("icon_pack") or "auto")
            set_active_icon_theme(theme_name, icon_pack)
            save_portable_config(self._config)
            qss = build_excel_qss(theme_name)
            app = QApplication.instance()
            if app:
                app.setPalette(build_excel_palette(theme_name))
                app.setStyleSheet(qss)
            else:
                self.setStyleSheet(qss)
            self.ribbon.apply_theme(theme_name, icon_pack=icon_pack)
            self.formula_bar.apply_theme(theme_name)
            self.grid.apply_theme(theme_name)
            self.task_pane.apply_theme(theme_name)
            self.status_bar.apply_theme(theme_name)
            self._apply_native_win_titlebar(theme_name)
            self._populate_grid(preserve_cursor=True)
        finally:
            self._applying_theme = False

    def _apply_native_win_titlebar(self, theme_name: str) -> None:
        if sys.platform != "win32":
            return
        try:
            hwnd = int(self.winId())
            val = ctypes.c_int(1 if is_dark_theme(theme_name) else 0)
            ctypes.windll.dwmapi.DwmSetWindowAttribute(hwnd, 20, ctypes.byref(val), ctypes.sizeof(val))
        except Exception:
            pass

    def _populate_grid(self, preserve_cursor: bool = True) -> None:
        sh = self.current_sheet
        self.grid.current_sheet_name = sh
        self.grid.read_only_mode = (sh in self.model.protected_sheets)
        self.ribbon.btn_protect_sheet.setChecked(self.grid.read_only_mode)

        self.grid.set_freeze_panes(self.model.freeze_panes.get(sh))

        self.grid.print_area_bounds = self.model.page_setup.get(sh, {}).get("print_area")
        max_r, max_c = self.model.sheet_dims.get(sh, (1, 1))
        af_cols: Set[int] = set()
        af_rng = self.model.autofilter_ranges.get(sh)
        if af_rng:
            rng_clean = af_rng.split("!")[-1].replace("$", "").strip()
            parts = rng_clean.split(":")
            m_start = re.match(r"^([A-Za-z]+)", parts[0])
            m_end = re.match(r"^([A-Za-z]+)", parts[-1])
            if m_start and m_end:
                c1 = col_to_idx(m_start.group(1))
                c2 = col_to_idx(m_end.group(1))
                af_cols = set(range(max(1, min(c1, c2)), min(max_c, max(c1, c2)) + 1))
            else:
                af_cols = set(range(1, max_c + 1))
        self.grid.h_header.autofilter_cols = af_cols
        base_rows = self.grid.rowCount() if preserve_cursor else 200
        base_cols = self.grid.columnCount() if preserve_cursor else 52
        rows = min(1_048_576, max(max_r + 50, base_rows, 200))
        cols = min(16_384, max(max_c + 14, base_cols, 52))

        prev_ranges = (
            [
                (s.topRow(), s.leftColumn(), s.bottomRow(), s.rightColumn())
                for s in self.grid.selectedRanges()
            ]
            if preserve_cursor
            else []
        )

        self.grid.setUpdatesEnabled(False)
        try:
            self.grid.blockSignals(True)
            self.grid._suppress_commit = True
            self.grid.clearSpans()
            self.grid.clearContents()
            self.grid.setRowCount(rows)
            self.grid.setColumnCount(cols)
            self.grid.setHorizontalHeaderLabels([get_column_letter(c) for c in range(1, cols + 1)])
            self.grid.setVerticalHeaderLabels([str(r) for r in range(1, rows + 1)])
            self._populate_grid_body(sh, max_c, rows, cols)
        finally:
            self.grid._suppress_commit = False
            self.grid.blockSignals(False)
            self.grid.setUpdatesEnabled(True)
            self.grid._sync_frozen_panes()
            self.grid.h_header.viewport().update()

        if preserve_cursor:
            r = min(max(0, self._active_row - 1), rows - 1)
            c = min(max(0, self._active_col - 1), cols - 1)
            self.grid.blockSignals(True)
            self.grid.setCurrentCell(r, c)
            if prev_ranges:
                self.grid.clearSelection()
                for tr_idx, lc_idx, br_idx, rc_idx in prev_ranges:
                    tr_c, br_c = max(0, min(tr_idx, rows - 1)), max(0, min(br_idx, rows - 1))
                    lc_c, rc_c = max(0, min(lc_idx, cols - 1)), max(0, min(rc_idx, cols - 1))
                    if tr_c <= br_c and lc_c <= rc_c:
                        self.grid.setRangeSelected(
                            QTableWidgetSelectionRange(tr_c, lc_c, br_c, rc_c), True
                        )
            self.grid.blockSignals(False)
            self.grid.h_header.set_active_range(c, c)
            self.grid.v_header.set_active_range(r, r)

    def _apply_cell_info_to_item(self, sh: str, ci: CellInfo, item: QTableWidgetItem) -> None:
        if self.grid.show_formulas and ci.is_formula:
            disp = str(ci.raw)
        else:
            val = ci.cached_value if (ci.is_formula or ci.spill_parent is not None) else ci.raw
            disp = format_cell_value(val, ci.style.number_format)
        if ci.style.indent > 0 and disp:
            disp = ("  " * ci.style.indent) + disp

        item.setText(disp)
        raw_num = ci.cached_value if (ci.is_formula or ci.spill_parent is not None) else ci.raw
        item.setData(ROLE_NUM_VALUE, raw_num)
        st = ci.style
        if st.border_thin or st.border_top or st.border_bottom or st.border_left or st.border_right:
            item.setData(ROLE_BORDER_SPEC, (st.border_thin, st.border_top, st.border_bottom, st.border_left, st.border_right))
        else:
            item.setData(ROLE_BORDER_SPEC, None)
        item.setData(ROLE_ERROR_TEXT, ci.error_text if ci.error_text else None)

        eff_family = self.model.default_font if (not st.font_family or st.font_family == "Aptos Narrow") else st.font_family
        eff_size = self.model.default_font_size if (not st.font_size or st.font_size == 11) else st.font_size
        font = QFont(eff_family or "Aptos Narrow", eff_size or 11)
        font.setBold(st.bold)
        font.setItalic(st.italic)
        font.setUnderline(st.underline)
        font.setStrikeOut(st.strike)
        item.setFont(font)

        c_bg, c_fg, c_bar = self.model.eval_conditional_style(sh, ci.coord)
        t_tok = get_theme_tokens(self._theme)
        bg_qcol: Optional[QColor] = None
        if self.grid.audit_mode and ci.raw is not None:
            bg_qcol = QColor(AUDIT_ROLE_COLORS.get(ci.role, QColor("#FFFFFF")))
        elif c_bg:
            bg_qcol = QColor(c_bg)
        elif st.bg_color:
            bg_qcol = QColor(st.bg_color)

        if bg_qcol is not None and bg_qcol.isValid():
            item.setBackground(QBrush(bg_qcol))
        else:
            bg_qcol = None
            item.setBackground(QBrush(Qt.BrushStyle.NoBrush))

        if c_fg:
            item.setForeground(QBrush(QColor(c_fg)))
        elif st.fg_color and not (self.grid.audit_mode and ci.raw is not None):
            item.setForeground(QBrush(QColor(st.fg_color)))
        elif ci.error_text:
            err_col = "#F87171" if (bg_qcol is None and is_dark_theme(self._theme)) else "#C42B1C"
            item.setForeground(QBrush(QColor(err_col)))
        elif bg_qcol is not None:
            lum = 0.299 * bg_qcol.red() + 0.587 * bg_qcol.green() + 0.114 * bg_qcol.blue()
            item.setForeground(QBrush(QColor("#0F172A" if lum >= 140 else "#F8FAFC")))
        else:
            item.setForeground(QBrush(QColor(t_tok["grid_fg"])))

        item.setData(ROLE_DATABAR, c_bar if c_bar else None)

        h = st.h_align
        if h == "center":
            h_flag = Qt.AlignmentFlag.AlignHCenter
        elif h == "left":
            h_flag = Qt.AlignmentFlag.AlignLeft
        elif h == "right" or (h == "auto" and isinstance(raw_num, (int, float)) and not isinstance(raw_num, bool)):
            h_flag = Qt.AlignmentFlag.AlignRight
        else:
            h_flag = Qt.AlignmentFlag.AlignLeft

        v = st.v_align
        if v == "top":
            v_flag = Qt.AlignmentFlag.AlignTop
        elif v == "bottom":
            v_flag = Qt.AlignmentFlag.AlignBottom
        else:
            v_flag = Qt.AlignmentFlag.AlignVCenter
        item.setTextAlignment(h_flag | v_flag)

        tip = ""
        if ci.error_text:
            tip = (
                f"Error {ci.error_text} di {ci.coord}: {ci.raw}\n"
                f"Klik kanan -> 'Lindungi dari Error (IFERROR)' untuk memperbaiki otomatis."
            )
        elif ci.spill_parent:
            sp_ref = ci.spill_parent[1] if isinstance(ci.spill_parent, tuple) else ci.spill_parent
            tip = f"{ci.coord}: Dynamic Array Spill from {sp_ref}"
        elif ci.is_formula:
            tip = f"{ci.coord}: {ci.raw}\nArti: {self.model.explain_cell(sh, ci.coord)}"

        if (sh, ci.coord) in self.model.comments:
            cmt = self.model.comments[(sh, ci.coord)]
            item.setData(ROLE_COMMENT, cmt)
            tip = (tip + "\n\nComment: " + cmt) if tip else f"Comment: {cmt}"
        else:
            item.setData(ROLE_COMMENT, None)
        item.setToolTip(tip)

    def _populate_grid_body(self, sh: str, max_c: int, rows: int, cols: int) -> None:
        raw_map: Dict[Tuple[int, int], str] = {}
        for (cell_sh, _coord), ci in self.model.cells.items():
            if cell_sh != sh:
                continue
            if ci.row > rows or ci.col > cols:
                continue

            if ci.raw is not None:
                raw_map[(ci.row, ci.col)] = str(ci.raw)

            item = QTableWidgetItem("")
            self._apply_cell_info_to_item(sh, ci, item)
            self.grid.setItem(ci.row - 1, ci.col - 1, item)

        # In-cell Sparklines
        for (ssh, scoord), sp in self.model.sparklines.items():
            if ssh != sh:
                continue
            sm = re.match(r"^([A-Za-z]+)(\d+)$", scoord)
            if not sm:
                continue
            sc_c, sc_r = col_to_idx(sm.group(1)), int(sm.group(2))
            if sc_r <= rows and sc_c <= cols:
                s_item = self.grid.item(sc_r - 1, sc_c - 1)
                if s_item is None:
                    s_item = QTableWidgetItem("")
                    self.grid.setItem(sc_r - 1, sc_c - 1, s_item)
                s_item.setData(ROLE_SPARKLINE, (sp.kind, self.model.eval_sparkline_series(sp), sp.color))

        # Comments on empty cells
        for (csh, ccoord), cmt in self.model.comments.items():
            if csh != sh or (csh, ccoord) in self.model.cells:
                continue
            cm = re.match(r"^([A-Za-z]+)(\d+)$", ccoord)
            if not cm:
                continue
            cc, cr = col_to_idx(cm.group(1)), int(cm.group(2))
            if cr <= rows and cc <= cols:
                c_item = self.grid.item(cr - 1, cc - 1) or QTableWidgetItem("")
                c_item.setData(ROLE_COMMENT, cmt)
                c_item.setToolTip(f"Comment: {cmt}")
                self.grid.setItem(cr - 1, cc - 1, c_item)

        # Data Validation dropdowns (attach even to currently empty cells)
        for (dsh, dcoord), opts in self.model.data_validations.items():
            if dsh != sh or not opts:
                continue
            dm = re.match(r"^([A-Za-z]+)(\d+)$", dcoord)
            if not dm:
                continue
            dc = col_to_idx(dm.group(1))
            dr = int(dm.group(2))
            if dr <= rows and dc <= cols:
                d_item = self.grid.item(dr - 1, dc - 1)
                if d_item is None:
                    d_item = QTableWidgetItem("")
                    self.grid.setItem(dr - 1, dc - 1, d_item)
                d_item.setData(ROLE_DROPDOWN, list(opts))

        hidden = self.model.hidden_rows.get(sh, set())
        for r_idx in range(rows):
            self.grid.setRowHidden(r_idx, (r_idx + 1) in hidden)

        for (r1, c1, r2, c2) in self.model.merged_ranges.get(sh, []):
            if r2 <= rows and c2 <= cols:
                self.grid.setSpan(r1 - 1, c1 - 1, r2 - r1 + 1, c2 - c1 + 1)

        self.grid.set_raw_formula_map(raw_map)

        # Column widths
        for c in range(1, cols + 1):
            w_chars = self.model.col_widths.get((sh, c))
            if w_chars:
                self.grid.setColumnWidth(c - 1, int(max(45, w_chars * 8.2)))
            elif c <= max_c:
                # Auto-size columns that have content up to sensible max
                self.grid.resizeColumnToContents(c - 1)
                curr_w = self.grid.columnWidth(c - 1)
                self.grid.setColumnWidth(c - 1, max(90, min(curr_w + 18, 240)))
            else:
                self.grid.setColumnWidth(c - 1, 96)

        # Restore explicit row heights
        for (rh_sh, r_1b), h_pt in self.model.row_heights.items():
            if rh_sh == sh and 1 <= r_1b <= rows and h_pt > 0:
                self.grid.setRowHeight(r_1b - 1, int(max(18, round(h_pt / 0.75))))

    # ------------------------------------------------------------------
    # CELL INTERACTION & EDITING
    # ------------------------------------------------------------------
    def _current_cell_info(self) -> Optional[CellInfo]:
        coord = f"{get_column_letter(self._active_col)}{self._active_row}"
        return self.model.cells.get((self.current_sheet, coord))

    def _on_col_width_changed(self, col_1b: int, px_width: int) -> None:
        self.model.col_widths[(self.current_sheet, col_1b)] = round(px_width / 8.2, 2)

    def _refresh_cells_in_place(self, sh: str) -> None:
        max_r, max_c = self.model.sheet_dims.get(sh, (1, 1))
        need_r = max(self.grid.rowCount(), max_r + 10)
        need_c = max(self.grid.columnCount(), max_c + 6)
        if need_r > self.grid.rowCount():
            self.grid.setRowCount(need_r)
        if need_c > self.grid.columnCount():
            self.grid.setColumnCount(need_c)
            self.grid.setHorizontalHeaderLabels([get_column_letter(c) for c in range(1, need_c + 1)])

        raw_map: Dict[Tuple[int, int], str] = {}
        populated_rc = set()
        self.grid._suppress_commit = True
        self.grid.blockSignals(True)
        try:
            for (cell_sh, _coord), ci in self.model.cells.items():
                if cell_sh != sh:
                    continue
                if ci.row > self.grid.rowCount() or ci.col > self.grid.columnCount():
                    continue
                populated_rc.add((ci.row - 1, ci.col - 1))
                if ci.raw is not None:
                    raw_map[(ci.row, ci.col)] = str(ci.raw)
                item = self.grid.item(ci.row - 1, ci.col - 1)
                if item is None:
                    item = QTableWidgetItem("")
                    self.grid.setItem(ci.row - 1, ci.col - 1, item)
                self._apply_cell_info_to_item(sh, ci, item)
            for rr in range(self.grid.rowCount()):
                for cc in range(self.grid.columnCount()):
                    if (rr, cc) not in populated_rc:
                        it = self.grid.item(rr, cc)
                        if it is not None:
                            it.setText("")
                            it.setData(ROLE_NUM_VALUE, None)
                            it.setData(ROLE_ERROR_TEXT, None)
                            it.setData(ROLE_COMMENT, None)
                            it.setData(ROLE_DATABAR, None)
                            it.setData(ROLE_SPARKLINE, None)
                            it.setToolTip("")
            self.grid.set_raw_formula_map(raw_map)
        finally:
            self.grid.blockSignals(False)
            self.grid._suppress_commit = False
        self.grid.viewport().update()

    def _restore_cell_display(self, row: int, col: int) -> None:
        coord = f"{get_column_letter(col)}{row}"
        ci = self.model.cells.get((self.current_sheet, coord))
        item = self.grid.item(row - 1, col - 1)
        if not item:
            return
        self.grid._suppress_commit = True
        self.grid.blockSignals(True)
        try:
            if ci:
                self._apply_cell_info_to_item(self.current_sheet, ci, item)
            else:
                item.setText("")
                item.setData(ROLE_NUM_VALUE, None)
                item.setToolTip("")
        finally:
            self.grid.blockSignals(False)
            self.grid._suppress_commit = False

    def _on_active_cell_changed(self, row: int, col: int) -> None:
        if self.grid.pick_mode:
            return
        if self._formula_bar_dirty and (row != self._active_row or col != self._active_col):
            self._commit_formula_bar_value(self._active_row, self._active_col, self.formula_bar.txt_formula.text(), refocus_grid=False)
        self._active_row = row
        self._active_col = col
        # Guarantee displayed values stay synchronized with evaluated cache whenever cursor moves
        if not self.grid.show_formulas:
            for (sh_name, _coord), cell_obj in self.model.cells.items():
                if sh_name != self.current_sheet or not (cell_obj.is_formula or cell_obj.spill_parent is not None):
                    continue
                it = self.grid.item(cell_obj.row - 1, cell_obj.col - 1)
                if it and str(cell_obj.raw or "") == it.text():
                    expected = format_cell_value(cell_obj.cached_value, cell_obj.style.number_format)
                    if expected != it.text():
                        self.grid._suppress_commit = True
                        it.setText(expected)
                        self.grid._suppress_commit = False
        if self._painter_style is not None:
            self._push_undo()
            for _r, _c, coord in self._selected_coords():
                self.model.set_cell_style(self.current_sheet, coord, **vars(copy.deepcopy(self._painter_style)))
            self._painter_style = None
            self.ribbon.btn_fmt_painter.setChecked(False)
            self._refresh_cells_in_place(self.current_sheet)
        self._refresh_formula_bar()
        self.task_pane.set_context(self.model, self.current_sheet, row, col)
        ci = self._current_cell_info()
        st = ci.style if ci else CellStyle()
        self.ribbon.sync_style_buttons(
            st.bold, st.italic, st.underline, st.wrap_text, st.font_family, st.font_size, st.number_format, st.strike
        )

    def _refresh_formula_bar(self) -> None:
        coord = f"{get_column_letter(self._active_col)}{self._active_row}"
        self.formula_bar.txt_name_box.setText(coord)
        live_explain = bool(self._config.get("live_explain", True))
        self.formula_bar.lbl_human_pill.setVisible(live_explain)
        ci = self._current_cell_info()
        if not ci or ci.raw is None:
            self.formula_bar.txt_formula.setText("")
            if live_explain:
                self.formula_bar.lbl_human_pill.setText(tr(self._lang, "formula_empty"))
            return
        self.formula_bar.txt_formula.setText(str(ci.raw))
        if not live_explain:
            return
        if ci.is_formula:
            try:
                ast = parse_formula(str(ci.raw))
                expl = explain_ast_lang(ast, self._lang, lambda sh, r: self.model.resolve_ref_label(sh, r, self.current_sheet))
            except Exception:
                expl = self.model.explain_cell(self.current_sheet, coord)
            short = expl if len(expl) <= 78 else expl[:75] + "..."
            self.formula_bar.lbl_human_pill.setText(f"{tr(self._lang, 'meaning_prefix')}: {short}")
        else:
            lbl = f" ({ci.label})" if ci.label else ""
            self.formula_bar.lbl_human_pill.setText(f"{tr(self._lang, 'input_label')}{lbl}")

    def _on_grid_cell_edited(self, row: int, col: int, text: str) -> None:
        if self._is_sheet_protected():
            self._restore_cell_display(row, col)
            return
        if self._config.get("auto_trim", True) and isinstance(text, str) and not text.startswith("'"):
            text = text.strip()
        coord = f"{get_column_letter(col)}{row}"
        ci = self.model.cells.get((self.current_sheet, coord))
        old_raw = "" if (not ci or ci.raw is None) else str(ci.raw)
        if text == old_raw:
            self._restore_cell_display(row, col)
            return
        v_ok, v_err = self.model.validate_cell_value(self.current_sheet, coord, text)
        if not v_ok:
            self._restore_cell_display(row, col)
            self.status_bar.lbl_mode.setText(f"Data Validation Blocked ({coord}): {v_err}")
            if self.isVisible():
                QMessageBox.warning(self, "Data Validation Error", v_err)
            return
        self._push_undo()
        new_ci = self.model.set_cell(self.current_sheet, coord, text)
        if new_ci.raw is None:
            it = self.grid.item(row - 1, col - 1)
            if it:
                self.grid._suppress_commit = True
                it.setText("")
                it.setData(ROLE_NUM_VALUE, None)
                it.setToolTip("")
                self.grid._suppress_commit = False
        self._refresh_cells_in_place(self.current_sheet)
        self._auto_save_if_enabled()
        QTimer.singleShot(0, self._sync_after_grid_edit)

    def _sync_after_grid_edit(self) -> None:
        if self.grid.currentRow() >= 0 and self.grid.currentColumn() >= 0:
            self._active_row = self.grid.currentRow() + 1
            self._active_col = self.grid.currentColumn() + 1
        self._update_title()
        self.task_pane.refresh_workbook_rules(self.model)
        self.task_pane.set_context(self.model, self.current_sheet, self._active_row, self._active_col)
        self._refresh_formula_bar()
        if self._watch_dlg and self._watch_dlg.isVisible():
            self._watch_dlg.refresh_watches()

    def _on_formula_bar_live_edit(self, text: str) -> None:
        if self._is_sheet_protected():
            return
        self._formula_bar_dirty = True
        r_idx, c_idx = max(0, self._active_row - 1), max(0, self._active_col - 1)
        self.grid.ensure_capacity(self._active_row, self._active_col)
        self.grid.blockSignals(True)
        self.grid._suppress_commit = True
        try:
            it = self.grid.item(r_idx, c_idx)
            if it is None:
                it = QTableWidgetItem()
                self.grid.setItem(r_idx, c_idx, it)
            it.setText(text)
        finally:
            self.grid._suppress_commit = False
            self.grid.blockSignals(False)
        if self._config.get("live_explain", True) and text.startswith("="):
            try:
                ast = parse_formula(text)
                expl = explain_ast_lang(ast, self._lang, lambda sh, r: self.model.resolve_ref_label(sh, r, self.current_sheet))
                self.formula_bar.lbl_human_pill.setText(f"{tr(self._lang, 'meaning_prefix')}: {expl[:75]}")
            except Exception:
                self.formula_bar.lbl_human_pill.setText("Mengetik rumus... tekan Enter untuk jalankan")

    def _on_formula_bar_cancel(self) -> None:
        self._formula_bar_dirty = False
        self._restore_cell_display(self._active_row, self._active_col)
        self._refresh_formula_bar()
        self.grid.setFocus()

    def _on_grid_cell_live_edit(self, _row: int, _col: int, text: str) -> None:
        if not self.formula_bar.txt_formula.hasFocus():
            self.formula_bar.txt_formula.blockSignals(True)
            self.formula_bar.txt_formula.setText(text)
            self.formula_bar.txt_formula.blockSignals(False)

    def _commit_formula_bar_value(self, target_row: int, target_col: int, text: str, refocus_grid: bool = True) -> None:
        self._formula_bar_dirty = False
        if self._is_sheet_protected():
            self._refresh_formula_bar()
            return
        if self._config.get("auto_trim", True) and isinstance(text, str) and not text.startswith("'"):
            text = text.strip()
        coord = f"{get_column_letter(target_col)}{target_row}"
        v_ok, v_err = self.model.validate_cell_value(self.current_sheet, coord, text)
        if not v_ok:
            self._restore_cell_display(target_row, target_col)
            self._refresh_formula_bar()
            self.status_bar.lbl_mode.setText(f"Data Validation Blocked ({coord}): {v_err}")
            if self.isVisible():
                QMessageBox.warning(self, "Data Validation Error", v_err)
            return
        self._push_undo()
        new_ci = self.model.set_cell(self.current_sheet, coord, text)
        if new_ci.raw is None:
            it = self.grid.item(target_row - 1, target_col - 1)
            if it:
                self.grid._suppress_commit = True
                it.setText("")
                it.setData(ROLE_NUM_VALUE, None)
                it.setToolTip("")
                self.grid._suppress_commit = False
        self._refresh_cells_in_place(self.current_sheet)
        self._auto_save_if_enabled()
        if refocus_grid:
            self._sync_after_grid_edit()
            self.grid.setFocus()

    def _on_formula_bar_commit(self, text: str) -> None:
        self._commit_formula_bar_value(self._active_row, self._active_col, text, refocus_grid=True)

    def _open_name_box_menu(self) -> None:
        menu = QMenu(self)
        if self.model.defined_names:
            for nm, ref in sorted(self.model.defined_names.items()):
                act = menu.addAction(f"{nm}  ->  {ref}")
                act.triggered.connect(lambda _=False, n=nm: self._on_name_box_jump(n))
            menu.addSeparator()
        else:
            act_empty = menu.addAction("(No Defined Names yet — open Name Manager)")
            act_empty.triggered.connect(lambda: self._on_ribbon_command("name_manager", None))
            menu.addSeparator()
        act_go = menu.addAction("Go To Cell... (Ctrl+G)")
        act_go.triggered.connect(lambda: self._on_ribbon_command("goto_dialog", None))
        btn = getattr(self.formula_bar, "btn_nb_drop", self.formula_bar.txt_name_box)
        menu.exec(btn.mapToGlobal(btn.rect().bottomLeft()))

    def _on_name_box_jump(self, ref: str) -> None:
        s = ref.strip()
        if not s:
            return
        if s in self.model.defined_names:
            s = self.model.defined_names[s].lstrip("=").strip()
        sheet = self.current_sheet
        coord = s
        if "!" in s:
            sh_part, coord = s.split("!", 1)
            sh_part = sh_part.strip().strip("'")
            if sh_part in self.model.sheets:
                sheet = sh_part
        coord = coord.replace("$", "").strip()
        if ":" in coord:
            p1, p2 = coord.split(":", 1)
            m1 = re.match(r"^([A-Za-z]{1,3})(\d+)$", p1.strip())
            m2 = re.match(r"^([A-Za-z]{1,3})(\d+)$", p2.strip())
            if m1 and m2:
                self._jump_to_sheet_coord(sheet, f"{m1.group(1).upper()}{m1.group(2)}")
                r1, c1 = int(m1.group(2)) - 1, col_to_idx(m1.group(1)) - 1
                r2, c2 = int(m2.group(2)) - 1, col_to_idx(m2.group(1)) - 1
                self.grid.clearSelection()
                self.grid.setRangeSelected(
                    QTableWidgetSelectionRange(min(r1, r2), min(c1, c2), max(r1, r2), max(c1, c2)),
                    True,
                )
                return
        m = re.match(r"^([A-Za-z]{1,3})(\d+)$", coord)
        if m:
            self._jump_to_sheet_coord(sheet, f"{m.group(1).upper()}{m.group(2)}")

    def _jump_to_sheet_coord(self, sheet: str, coord: str) -> None:
        if sheet in self.model.sheets and sheet != self.current_sheet:
            self.current_sheet = sheet
            self.sheet_bar.set_sheets(self.model.sheets, self.current_sheet)
            self._populate_grid(preserve_cursor=False)
        m = re.match(r"^\$?([A-Za-z]{1,3})\$?(\d+)$", coord.strip())
        if not m:
            return
        c = col_to_idx(m.group(1))
        r = int(m.group(2))
        self.grid.ensure_capacity(r + 25, c + 8)
        self._active_row, self._active_col = r, c
        if r - 1 < self.grid.rowCount() and c - 1 < self.grid.columnCount():
            self.grid.setCurrentCell(r - 1, c - 1)
        self._refresh_formula_bar()
        self.task_pane.set_context(self.model, self.current_sheet, r, c)

    def _on_selection_stats(self, total: int, num_cnt: int, s: float, avg: float) -> None:
        mn = mx = sd = None
        if num_cnt >= 2:
            nums = []
            for it in self.grid.selectedItems():
                rv = it.data(ROLE_NUM_VALUE)
                if isinstance(rv, (int, float)) and not isinstance(rv, bool) and math.isfinite(rv):
                    nums.append(float(rv))
            if len(nums) >= 2:
                try:
                    mn, mx, sd = min(nums), max(nums), statistics.stdev(nums)
                except statistics.StatisticsError:
                    mn, mx, sd = min(nums), max(nums), 0.0
        self.status_bar.set_aggregates(total, num_cnt, s, avg, min_val=mn, max_val=mx, sd_val=sd)

    # ------------------------------------------------------------------
    # AUTOMATION HANDLERS (ZERO MANUAL FORMULAS)
    # ------------------------------------------------------------------
    def _insert_automated_formula(self, formula: str, fill_all: bool) -> None:
        if self._is_sheet_protected():
            return
        coord = f"{get_column_letter(self._active_col)}{self._active_row}"
        self._push_undo()
        self.model.set_cell(self.current_sheet, coord, formula)
        filled = 0
        if fill_all:
            start_r, end_r = detect_table_fill_range(
                self.model, self.current_sheet, self._active_row, self._active_col
            )
            if end_r > start_r:
                filled = self.model.fill_formula_down(
                    self.current_sheet, start_r, end_r, self._active_col
                )
        self._auto_save_if_enabled()
        self._sync_entire_ui(preserve_cursor=True)
        msg = f"Rumus otomatis disisipkan ke {coord}" + (f" + {filled} baris di bawah!" if filled else "!")
        self.status_bar.lbl_mode.setText(msg)

    def _smart_fill_current_column(self) -> None:
        if self._is_sheet_protected():
            return
        start_r, end_r = detect_table_fill_range(
            self.model, self.current_sheet, self._active_row, self._active_col
        )
        if end_r <= start_r:
            QMessageBox.information(
                self, "Smart Fill",
                "Tidak ditemukan baris data tabel di bawah sel aktif pada kolom sebelah kiri."
            )
            return
        self._push_undo()
        cnt = self.model.fill_formula_down(self.current_sheet, start_r, end_r, self._active_col)
        if cnt:
            self._auto_save_if_enabled()
            self._sync_entire_ui(preserve_cursor=True)
            self.status_bar.lbl_mode.setText(f"Smart Fill: {cnt} baris terisi otomatis!")

    def _on_fill_dragged(self, start_r: int, end_r: int, col: int) -> None:
        if self._is_sheet_protected():
            return
        col_let = get_column_letter(col)
        src = self.model.cells.get((self.current_sheet, f"{col_let}{start_r}"))
        if not src:
            return
        self._push_undo()
        if src.is_formula:
            self.model.fill_formula_down(self.current_sheet, start_r, end_r, col)
        else:
            for r in range(start_r + 1, end_r + 1):
                self.model.set_cell(self.current_sheet, f"{col_let}{r}", src.raw)
        self._auto_save_if_enabled()
        self._sync_entire_ui(preserve_cursor=True)

    def _on_fill_double_clicked(self, row: int, col: int) -> None:
        self._active_row, self._active_col = row, col
        self._smart_fill_current_column()

    def _on_pick_mode_changed(self, active: bool) -> None:
        self.grid.pick_mode = active
        self.grid.viewport().update()
        if active:
            self.status_bar.lbl_mode.setText("Pilih sel / drag rentang di sheet untuk mengisi parameter...")
        else:
            self.status_bar.lbl_mode.setText("Ready")

    def _on_grid_range_picked(self, ref_str: str) -> None:
        self.task_pane.receive_picked_range(self.current_sheet, ref_str)

    def _open_wizard(self, func_name: str) -> None:
        self._set_task_pane_visible(True)
        self.task_pane.open_wizard_for_function(func_name)

    def _set_task_pane_visible(self, visible: bool) -> None:
        self.task_pane.setVisible(visible)
        self.ribbon.btn_toggle_pane.setChecked(visible)

    # ------------------------------------------------------------------
    # RIBBON & CONTEXT MENU COMMAND ROUTER
    # ------------------------------------------------------------------
    def _selected_coords(self) -> List[Tuple[int, int, str]]:
        ranges = self.grid.selectedRanges()
        coords: List[Tuple[int, int, str]] = []
        if not ranges:
            coords.append((self._active_row, self._active_col, f"{get_column_letter(self._active_col)}{self._active_row}"))
            return coords
        for sel in ranges:
            for r in range(sel.topRow() + 1, sel.bottomRow() + 2):
                for c in range(sel.leftColumn() + 1, sel.rightColumn() + 2):
                    coords.append((r, c, f"{get_column_letter(c)}{r}"))
        return coords

    def _selected_range_a1(self) -> str:
        ranges = self.grid.selectedRanges()
        if not ranges:
            coord = f"{get_column_letter(self._active_col)}{self._active_row}"
            return f"{coord}:{coord}"
        sel = ranges[0]
        tl = f"{get_column_letter(sel.leftColumn() + 1)}{sel.topRow() + 1}"
        br = f"{get_column_letter(sel.rightColumn() + 1)}{sel.bottomRow() + 1}"
        return f"{tl}:{br}" if tl != br else f"{tl}:{tl}"

    _PROTECTED_MUTATION_CMDS = {
        "cut", "paste", "paste_values", "paste_formulas", "paste_transpose",
        "clear", "clear_formats", "clear_comments", "clear_all",
        "convert_to_values", "fill_blanks_sel", "transform_sel",
        "bold", "italic", "underline", "strike", "wrap_text",
        "font_family", "font_size", "font_inc", "font_dec",
        "fill_color", "font_color", "border_mode", "merge_center", "unmerge_cells",
        "decimal_delta", "auto_format_table", "auto_total_row",
        "protect_all_iferror", "wrap_iferror_sheet", "align_h", "align_v",
        "cond_format", "data_validation", "num_fmt", "preset_style",
        "indent_delta", "sort", "remove_duplicates", "trim_clean",
        "clean_office_data", "lookup_merge", "text_to_columns",
        "unpivot_sheet", "combine_folder", "automation_recipes",
        "combine_columns_wizard", "regex_extract_wizard", "fuzzy_duplicates", "sort_sheets_az",
        "insert_row", "delete_row", "insert_col", "delete_col",
        "set_row_height", "set_col_width", "autofit", "fit_row_height",
        "insert_sparkline", "clear_sparklines", "insert_symbol",
        "add_comment", "del_comment", "goal_seek", "smart_fill", "flash_fill", "autosum",
        "wrap_iferror", "apply_table_theme", "wall_street_colors",
        "toggle_autofilter", "toggle_autofilter_toggle", "clear_filter",
        "open_rule_builder", "open_solver_scenarios", "quality_audit", "workbook_audit",
    }

    def _on_ribbon_command(self, cmd: str, arg: Any) -> None:
        if cmd in self._PROTECTED_MUTATION_CMDS and self._is_sheet_protected():
            return
        if cmd == "autosave":
            self._config["autosave"] = bool(arg)
            save_portable_config(self._config)
        elif cmd == "save":
            self._save_workbook(force_as=False)
        elif cmd == "save_as":
            self._save_workbook(force_as=True)
        elif cmd == "open":
            path, _ = QFileDialog.getOpenFileName(
                self, "Buka File Excel / Data Kantor", "",
                "All Office Data (*.xlsx *.xlsm *.csv *.tsv *.json *.db *.sqlite);;Excel Workbooks (*.xlsx *.xlsm);;CSV/TSV (*.csv *.tsv);;JSON/SQLite (*.json *.db *.sqlite);;All Files (*.*)"
            )
            if path:
                self.open_any_data_file(path)
        elif cmd == "new":
            self._new_blank_workbook()
        elif cmd == "load_sample":
            self._load_sample()
        elif cmd == "load_template":
            if str(arg) == "sales":
                self._load_sample()
            else:
                if str(arg) == "enterprise":
                    from engine.accounting_engine import create_enterprise_sample_workbook
                    self.model = create_enterprise_sample_workbook()
                else:
                    self.model = create_template_workbook(str(arg))
                self._has_disk_path = False
                self._undo_stack.clear()
                self._redo_stack.clear()
                self._reset_transient_ui_state()
                self._apply_model_preferences()
                self.current_sheet = self.model.sheets[0]
                self._active_row, self._active_col = 1, 1
                self._sync_entire_ui()
        elif cmd == "format_painter":
            if bool(arg):
                ci = self._current_cell_info()
                self._painter_style = copy.deepcopy(ci.style) if ci else CellStyle()
                self.status_bar.lbl_mode.setText("Format Painter aktif — klik sel tujuan untuk menerapkan gaya")
            else:
                self._painter_style = None
                self.status_bar.lbl_mode.setText("Ready")
        elif cmd == "undo":
            self._undo()
        elif cmd == "redo":
            self._redo()
        elif cmd == "copy":
            self._copy_selection(is_cut=False)
        elif cmd == "copy_visible":
            self._copy_selection(is_cut=False, visible_only=True)
        elif cmd == "copy_markdown":
            self._copy_selection_as_markdown()
        elif cmd == "cut":
            self._copy_selection(is_cut=True)
        elif cmd == "paste":
            self._paste_at_active("all")
        elif cmd == "paste_values":
            self._paste_at_active("values")
        elif cmd == "paste_formulas":
            self._paste_at_active("formulas")
        elif cmd == "paste_transpose":
            self._paste_at_active("transpose")
        elif cmd == "convert_to_values":
            self._convert_selection_to_values()
        elif cmd == "fill_blanks_sel":
            self._fill_blanks_in_selection()
        elif cmd == "transform_sel":
            self._transform_selection(str(arg or "upper"))
        elif cmd == "clear":
            self._push_undo()
            for _r, _c, coord in self._selected_coords():
                self.model.set_cell(self.current_sheet, coord, "")
            self._sync_entire_ui(preserve_cursor=True)
        elif cmd == "clear_formats":
            self._push_undo()
            for _r, _c, coord in self._selected_coords():
                ci = self.model.cells.get((self.current_sheet, coord))
                if ci:
                    ci.style = CellStyle()
            self.model.is_dirty = True
            self._sync_entire_ui(preserve_cursor=True)
        elif cmd == "clear_comments":
            self._push_undo()
            for _r, _c, coord in self._selected_coords():
                self.model.set_comment(self.current_sheet, coord, None)
            self._populate_grid(preserve_cursor=True)
        elif cmd == "clear_all":
            self._push_undo()
            for _r, _c, coord in self._selected_coords():
                self.model.set_cell(self.current_sheet, coord, "")
                self.model.cells.pop((self.current_sheet, coord), None)
                self.model.set_comment(self.current_sheet, coord, None)
                self.model.data_validations.pop((self.current_sheet, coord.upper()), None)
                self.model.sparklines.pop((self.current_sheet, coord.upper()), None)
            self._sync_entire_ui(preserve_cursor=True)
        elif cmd in ("bold", "italic", "underline", "strike", "wrap_text"):
            self._push_undo()
            for _r, _c, coord in self._selected_coords():
                self.model.set_cell_style(self.current_sheet, coord, **{cmd: bool(arg)})
            self._populate_grid(preserve_cursor=True)
        elif cmd == "font_family":
            self._push_undo()
            for _r, _c, coord in self._selected_coords():
                self.model.set_cell_style(self.current_sheet, coord, font_family=str(arg))
            self._populate_grid(preserve_cursor=True)
        elif cmd == "font_size":
            self._push_undo()
            for _r, _c, coord in self._selected_coords():
                self.model.set_cell_style(self.current_sheet, coord, font_size=int(arg))
            self._populate_grid(preserve_cursor=True)
        elif cmd in ("font_inc", "font_dec"):
            delta = 1 if cmd == "font_inc" else -1
            self._push_undo()
            for _r, _c, coord in self._selected_coords():
                ci = self.model.cells.get((self.current_sheet, coord))
                sz = (ci.style.font_size if ci else 11) + delta
                self.model.set_cell_style(self.current_sheet, coord, font_size=max(8, min(72, sz)))
            self._populate_grid(preserve_cursor=True)
        elif cmd == "fill_color":
            self._push_undo()
            for _r, _c, coord in self._selected_coords():
                self.model.set_cell_style(self.current_sheet, coord, bg_color=arg)
            self._populate_grid(preserve_cursor=True)
        elif cmd == "font_color":
            self._push_undo()
            for _r, _c, coord in self._selected_coords():
                self.model.set_cell_style(self.current_sheet, coord, fg_color=str(arg))
            self._populate_grid(preserve_cursor=True)
        elif cmd == "border_mode":
            self._push_undo()
            mode = str(arg or "all")
            for _r, _c, coord in self._selected_coords():
                if mode == "all":
                    self.model.set_cell_style(self.current_sheet, coord, border_thin=True, border_top=True, border_bottom="thin", border_left=True, border_right=True)
                elif mode == "bottom":
                    self.model.set_cell_style(self.current_sheet, coord, border_thin=False, border_top=False, border_bottom="thin", border_left=False, border_right=False)
                elif mode == "double_bottom":
                    self.model.set_cell_style(self.current_sheet, coord, border_thin=False, border_top=True, border_bottom="double", border_left=False, border_right=False)
                else:
                    self.model.set_cell_style(self.current_sheet, coord, border_thin=False, border_top=False, border_bottom="", border_left=False, border_right=False)
            self._populate_grid(preserve_cursor=True)
        elif cmd == "merge_center":
            ranges = self.grid.selectedRanges()
            if ranges:
                sel = ranges[0]
                self._push_undo()
                merged = self.model.toggle_merge(
                    self.current_sheet, sel.topRow() + 1, sel.leftColumn() + 1, sel.bottomRow() + 1, sel.rightColumn() + 1
                )
                if merged:
                    tl = f"{get_column_letter(sel.leftColumn() + 1)}{sel.topRow() + 1}"
                    self.model.set_cell_style(self.current_sheet, tl, h_align="center")
                self._populate_grid(preserve_cursor=True)
        elif cmd == "unmerge_cells":
            ranges = self.grid.selectedRanges()
            if ranges:
                sel = ranges[0]
                r1, c1 = sel.topRow() + 1, sel.leftColumn() + 1
                r2, c2 = sel.bottomRow() + 1, sel.rightColumn() + 1
                cur_merges = self.model.merged_ranges.get(self.current_sheet, [])
                kept = [
                    m for m in cur_merges
                    if m[2] < r1 or m[0] > r2 or m[3] < c1 or m[1] > c2
                ]
                if len(kept) != len(cur_merges):
                    self._push_undo()
                    self.model.merged_ranges[self.current_sheet] = kept
                    self.model.is_dirty = True
                    self._populate_grid(preserve_cursor=True)
        elif cmd == "decimal_delta":
            delta = int(arg or 0)
            self._push_undo()
            for _r, _c, coord in self._selected_coords():
                ci = self.model.cells.get((self.current_sheet, coord))
                fmt = ci.style.number_format if ci else "General"
                dec = 0
                if "." in fmt:
                    dec = sum(1 for ch in fmt.split(".", 1)[1] if ch in ("0", "#"))
                new_dec = max(0, min(6, dec + delta))
                is_pct = "%" in fmt
                base = "0" if is_pct else "#,##0"
                new_fmt = f"{base}.{('0' * new_dec)}" if new_dec > 0 else base
                if is_pct:
                    new_fmt += "%"
                elif "$" in fmt:
                    new_fmt = f"${new_fmt}"
                elif "USD" in fmt:
                    new_fmt = f"USD {new_fmt}"
                elif "Rp" in fmt:
                    new_fmt = f'"Rp "{new_fmt}'
                self.model.set_cell_style(self.current_sheet, coord, number_format=new_fmt)
            self._populate_grid(preserve_cursor=True)
        elif cmd == "auto_format_table":
            self._push_undo()
            self.model.auto_format_table(self.current_sheet)
            self._sync_entire_ui(preserve_cursor=True)
            self.status_bar.lbl_mode.setText("Tabel dirapikan otomatis!")
        elif cmd == "auto_total_row":
            self._push_undo()
            cnt = self.model.auto_create_total_row(self.current_sheet)
            self._sync_entire_ui(preserve_cursor=True)
            self.status_bar.lbl_mode.setText(f"Baris TOTAL otomatis ditambahkan ({cnt} kolom SUM)!" if cnt else "Baris TOTAL sudah ada atau tidak ada kolom angka.")
        elif cmd == "protect_all_iferror" or cmd == "wrap_iferror_sheet":
            self._push_undo()
            cnt = self.model.protect_all_formulas(self.current_sheet)
            self._sync_entire_ui(preserve_cursor=True)
            self.status_bar.lbl_mode.setText(f"{cnt} rumus dilindungi dengan IFERROR!")
        elif cmd == "align_h":
            self._push_undo()
            for _r, _c, coord in self._selected_coords():
                self.model.set_cell_style(self.current_sheet, coord, h_align=str(arg))
            self._populate_grid(preserve_cursor=True)
        elif cmd == "align_v":
            self._push_undo()
            for _r, _c, coord in self._selected_coords():
                self.model.set_cell_style(self.current_sheet, coord, v_align=str(arg))
            self._populate_grid(preserve_cursor=True)
        elif cmd == "cond_format":
            mode = str(arg or "databar")
            rng = self._selected_range_a1()
            if mode == "clear":
                self._push_undo()
                self.model.clear_conditional_rules(self.current_sheet)
                self._populate_grid(preserve_cursor=True)
                self.status_bar.lbl_mode.setText("Conditional Formatting cleared.")
            elif mode == "databar":
                self._push_undo()
                self.model.add_conditional_rule(
                    ConditionalRule(self.current_sheet, rng, "databar", bar_color="#63BE7B")
                )
                self._populate_grid(preserve_cursor=True)
                self.status_bar.lbl_mode.setText(f"Data Bars applied to {rng}")
            elif mode == "colorscale":
                self._push_undo()
                self.model.add_conditional_rule(ConditionalRule(self.current_sheet, rng, "colorscale"))
                self._populate_grid(preserve_cursor=True)
                self.status_bar.lbl_mode.setText(f"3-Color Scale applied to {rng}")
            elif mode == "duplicate":
                self._push_undo()
                self.model.add_conditional_rule(ConditionalRule(self.current_sheet, rng, "duplicate"))
                self._populate_grid(preserve_cursor=True)
                self.status_bar.lbl_mode.setText(f"Duplicate highlight applied to {rng}")
            elif mode == "gt_dialog":
                val, ok = QInputDialog.getDouble(
                    self, "Highlight Greater Than", f"Format cells in {rng} greater than:", 0.0, -1e12, 1e12, 2
                )
                if ok:
                    self._push_undo()
                    self.model.add_conditional_rule(
                        ConditionalRule(
                            self.current_sheet, rng, "gt", val1=val,
                            bg_color="#FFC7CE", fg_color="#9C0006"
                        )
                    )
                    self._populate_grid(preserve_cursor=True)
                    self.status_bar.lbl_mode.setText(f"Rule (> {val:g}) applied to {rng}")
            elif mode == "lt_dialog":
                val, ok = QInputDialog.getDouble(
                    self, "Highlight Less Than", f"Format cells in {rng} less than:", 0.0, -1e12, 1e12, 2
                )
                if ok:
                    self._push_undo()
                    self.model.add_conditional_rule(
                        ConditionalRule(
                            self.current_sheet, rng, "lt", val1=val,
                            bg_color="#FFEB9C", fg_color="#9C6500"
                        )
                    )
                    self._populate_grid(preserve_cursor=True)
                    self.status_bar.lbl_mode.setText(f"Rule (< {val:g}) applied to {rng}")
            elif mode == "contains_dialog":
                txt, ok = QInputDialog.getText(
                    self, "Highlight Text Contains", f"Format cells in {rng} containing text:"
                )
                if ok and txt.strip():
                    self._push_undo()
                    self.model.add_conditional_rule(
                        ConditionalRule(
                            self.current_sheet, rng, "contains", val1=txt.strip(),
                            bg_color="#C6EFCE", fg_color="#006100"
                        )
                    )
                    self._populate_grid(preserve_cursor=True)
                    self.status_bar.lbl_mode.setText(f"Rule (contains '{txt.strip()}') applied to {rng}")
        elif cmd == "data_validation":
            coords = [c for _, _, c in self._selected_coords()]
            dlg = DataValidationDialog(self.model, self.current_sheet, coords, self)
            def _on_dv_applied(rtype: str, payload: Dict[str, Any]) -> None:
                self._push_undo()
                if rtype == "clear":
                    self.model.set_dropdown_validation(self.current_sheet, coords, [])
                    self.model.set_validation_rule(self.current_sheet, coords, None)
                    self._populate_grid(preserve_cursor=True)
                    self.status_bar.lbl_mode.setText("Data validation cleared.")
                    return
                if rtype == "list":
                    self.model.set_validation_rule(self.current_sheet, coords, None)
                    s_txt = str(payload.get("formula1", "")).strip()
                    if s_txt.startswith("="):
                        self.model.set_dynamic_dropdown_validation(self.current_sheet, coords, s_txt)
                        self.status_bar.lbl_mode.setText(f"Dynamic dropdown formula {s_txt} applied.")
                    else:
                        opts = [x.strip() for x in s_txt.split(",") if x.strip()]
                        self.model.set_dropdown_validation(self.current_sheet, coords, opts)
                        self.status_bar.lbl_mode.setText(f"Dropdown validation ({len(opts)} items) applied.")
                else:
                    self.model.set_dropdown_validation(self.current_sheet, coords, [])
                    self.model.set_validation_rule(self.current_sheet, coords, payload)
                    self.status_bar.lbl_mode.setText(f"Validation rule ({rtype}) applied to {len(coords)} cell(s).")
                self._populate_grid(preserve_cursor=True)
            dlg.validationApplied.connect(_on_dv_applied)
            dlg.exec()
        elif cmd == "num_fmt":
            self._push_undo()
            for _r, _c, coord in self._selected_coords():
                self.model.set_cell_style(self.current_sheet, coord, number_format=str(arg))
            self._populate_grid(preserve_cursor=True)
        elif cmd == "audit_mode":
            self.grid.audit_mode = bool(arg)
            self.ribbon.sync_view_toggles(self.grid.audit_mode, self.grid.show_formulas)
            self.status_bar.sync_toggles(self.grid.audit_mode, self.grid.show_formulas, self.isFullScreen())
            self._populate_grid(preserve_cursor=True)
        elif cmd == "show_formulas":
            self.grid.show_formulas = bool(arg)
            self.ribbon.sync_view_toggles(self.grid.audit_mode, self.grid.show_formulas)
            self.status_bar.sync_toggles(self.grid.audit_mode, self.grid.show_formulas, self.isFullScreen())
            self._populate_grid(preserve_cursor=True)
        elif cmd == "fullscreen":
            self._toggle_fullscreen(bool(arg))
        elif cmd == "set_language":
            if arg:
                lang_code = str(arg)
                if QApplication.activePopupWidget() is not None:
                    self._lang = lang_code
                    QTimer.singleShot(0, lambda c=lang_code: self._apply_language(c))
                else:
                    self._apply_language(lang_code)
        elif cmd == "find_replace":
            snap_before = self.model.snapshot()
            dlg = FindReplaceDialog(self.model, self.current_sheet, self)
            dlg.jumpRequested.connect(self._jump_to_sheet_coord)
            def _on_fr_applied():
                nonlocal snap_before
                self._undo_stack.append(snap_before)
                if len(self._undo_stack) > 40:
                    self._undo_stack.pop(0)
                self._redo_stack.clear()
                snap_before = self.model.snapshot()
                self._sync_entire_ui(preserve_cursor=True)
            dlg.replacedApplied.connect(_on_fr_applied)
            dlg.exec()
        elif cmd == "goal_seek":
            coord = f"{get_column_letter(self._active_col)}{self._active_row}"
            dlg = GoalSeekDialog(self.model, self.current_sheet, coord, self)
            dlg.solutionApplied.connect(lambda sh, c, v: (self._push_undo(), self.model.set_cell(sh, c, v), self._sync_entire_ui(preserve_cursor=True)))
            dlg.exec()
        elif cmd == "sensitivity_1d":
            snap_before = self.model.snapshot()
            dlg = SensitivityDialog(self.model, self.current_sheet, self)
            dlg.sheetCreated.connect(lambda sh: (self._undo_stack.append(snap_before), self._redo_stack.clear(), setattr(self, "current_sheet", sh), self._sync_entire_ui()))
            dlg.exec()
        elif cmd == "auto_pivot":
            snap_before = self.model.snapshot()
            dlg = AutoPivotDialog(self.model, self.current_sheet, self)
            dlg.pivotCreated.connect(lambda sh: (self._undo_stack.append(snap_before), self._redo_stack.clear(), setattr(self, "current_sheet", sh), self._sync_entire_ui()))
            dlg.exec()
        elif cmd == "quick_chart":
            QuickChartDialog(self.model, self.current_sheet, self, initial_type=str(arg or "Column")).exec()
        elif cmd == "remove_duplicates":
            self._push_undo()
            cnt = remove_duplicate_rows(self.model, self.current_sheet, self._active_col)
            self._sync_entire_ui(preserve_cursor=True)
            self.status_bar.lbl_mode.setText(f"{cnt} baris duplikat dihapus.")
        elif cmd == "trim_clean":
            self._push_undo()
            cnt = trim_clean_sheet(self.model, self.current_sheet)
            self._sync_entire_ui(preserve_cursor=True)
            self.status_bar.lbl_mode.setText(f"{cnt} sel teks dibersihkan.")
        elif cmd == "import_csv":
            self._import_via_dialog("Import CSV / TSV", "CSV/TSV/Text (*.csv *.tsv *.txt);;All Files (*.*)")
        elif cmd == "import_json":
            self._import_via_dialog("Import JSON Records", "JSON Files (*.json);;All Files (*.*)")
        elif cmd == "import_sqlite":
            self._import_via_dialog("Import SQLite Database", "SQLite DB (*.db *.sqlite *.sqlite3);;All Files (*.*)")
        elif cmd == "export_sqlite":
            path, _ = QFileDialog.getSaveFileName(self, "Export Workbook to SQLite", "workbook.db", "SQLite DB (*.db)")
            if path:
                try:
                    cnt = export_workbook_sqlite(self.model, path)
                    self.status_bar.lbl_mode.setText(f"Exported {cnt} table(s) to {os.path.basename(path)}")
                except Exception as exc:
                    QMessageBox.warning(self, "Export Failed", str(exc))
        elif cmd == "lookup_merge":
            snap_before = self.model.snapshot()
            dlg = LookupMergeDialog(self.model, self.current_sheet, self)
            dlg.mergeApplied.connect(lambda cnt: (self._undo_stack.append(snap_before), self._redo_stack.clear(), self._sync_entire_ui(preserve_cursor=True), self.status_bar.lbl_mode.setText(f"Merged {cnt} XLOOKUP formula cell(s).")))
            dlg.exec()
        elif cmd == "reconcile_sheets":
            snap_before = self.model.snapshot()
            dlg = ReconcileSheetsDialog(self.model, self.current_sheet, self)
            dlg.reconcileCreated.connect(lambda sh: (self._undo_stack.append(snap_before), self._redo_stack.clear(), setattr(self, "current_sheet", sh), self._sync_entire_ui(), self.status_bar.lbl_mode.setText(f"Created reconciliation sheet '{sh}'.")))
            dlg.exec()
        elif cmd == "clean_office_data":
            snap_before = self.model.snapshot()
            dlg = CleanStandardizeDialog(self.model, self.current_sheet, self._active_col, self)
            dlg.cleanedApplied.connect(lambda cnt: (self._undo_stack.append(snap_before), self._redo_stack.clear(), self._sync_entire_ui(preserve_cursor=True), self.status_bar.lbl_mode.setText(f"Cleaned & standardized {cnt} item(s).")))
            dlg.exec()
        elif cmd == "split_by_col":
            self._push_undo()
            created = split_sheet_by_column(self.model, self.current_sheet, self._active_col)
            if created:
                self.current_sheet = created[0]
                self._sync_entire_ui()
                self.status_bar.lbl_mode.setText(f"Split sheet into {len(created)} sheet(s).")
        elif cmd == "consolidate_sheets":
            self._push_undo()
            out_sh = consolidate_sheets(self.model)
            self.current_sheet = out_sh
            self._sync_entire_ui()
            self.status_bar.lbl_mode.setText(f"Consolidated sheets into '{out_sh}'.")
        elif cmd == "unpivot_sheet":
            snap_before = self.model.snapshot()
            dlg = UnpivotDialog(self.model, self.current_sheet, self)
            dlg.unpivotCreated.connect(lambda sh: (self._undo_stack.append(snap_before), self._redo_stack.clear(), setattr(self, "current_sheet", sh), self._sync_entire_ui(), self.status_bar.lbl_mode.setText(f"Unpivoted to '{sh}'.")))
            dlg.exec()
        elif cmd == "combine_folder":
            folder = QFileDialog.getExistingDirectory(self, "Pilih Folder Berisi File CSV / TSV / XLSX")
            if folder:
                try:
                    self._push_undo()
                    out_sh, f_cnt = combine_folder_files(self.model, folder)
                    self.current_sheet = out_sh
                    self._sync_entire_ui()
                    self.status_bar.lbl_mode.setText(f"Combined {f_cnt} file(s) from folder into '{out_sh}'.")
                except Exception as e:
                    QMessageBox.warning(self, "Combine Folder", str(e))
        elif cmd == "compare_sheets":
            snap_before = self.model.snapshot()
            dlg = SheetDiffDialog(self.model, self.current_sheet, self)
            dlg.diffCreated.connect(lambda sh: (self._undo_stack.append(snap_before), self._redo_stack.clear(), setattr(self, "current_sheet", sh), self._sync_entire_ui(), self.status_bar.lbl_mode.setText(f"Created diff report '{sh}'.")))
            dlg.exec()
        elif cmd == "automation_recipes":
            snap_before = self.model.snapshot()
            dlg = AutomationRecipeDialog(self.model, self.current_sheet, self._active_col, self)
            dlg.recipeApplied.connect(lambda msg: (self._undo_stack.append(snap_before), self._redo_stack.clear(), self._sync_entire_ui(preserve_cursor=True), self.status_bar.lbl_mode.setText(msg)))
            dlg.exec()
        elif cmd == "open_stats_studio":
            snap_before = self.model.snapshot()
            dlg = StatsStudioDialog(self.model, self.current_sheet, self._active_col, self)
            dlg.reportExported.connect(lambda sh: (self._undo_stack.append(snap_before), self._redo_stack.clear(), setattr(self, "current_sheet", sh), self._sync_entire_ui(), self.status_bar.lbl_mode.setText(f"Created statistical report '{sh}'.")))
            dlg.exec()
        elif cmd == "open_sql_runner":
            self._open_sql_rest_connector(0)
        elif cmd == "open_rest_connector":
            self._open_sql_rest_connector(1)
        elif cmd == "open_monte_carlo":
            snap_before = self.model.snapshot()
            coord = f"{get_column_letter(self._active_col)}{self._active_row}"
            dlg = MonteCarloDialog(self.model, self.current_sheet, coord, self)
            dlg.sheetCreated.connect(lambda sh: (self._undo_stack.append(snap_before), self._redo_stack.clear(), setattr(self, "current_sheet", sh), self._sync_entire_ui(), self.status_bar.lbl_mode.setText(f"Created Monte Carlo sheet '{sh}'.")))
            dlg.exec()
        elif cmd == "open_mcp_hub":
            snap_before = self.model.snapshot()
            dlg = McpHubDialog(self.model, self)
            dlg.modelMutated.connect(lambda: (self._undo_stack.append(snap_before), self._redo_stack.clear(), self._sync_entire_ui(preserve_cursor=True)))
            dlg.exec()
        elif cmd == "open_rule_builder":
            snap_before = self.model.snapshot()
            dlg = RuleBuilderDialog(self.model, self.current_sheet, self)
            dlg.rulesApplied.connect(lambda msg: (self._undo_stack.append(snap_before), self._redo_stack.clear(), self._sync_entire_ui(preserve_cursor=True), self.status_bar.lbl_mode.setText(msg)))
            dlg.exec()
        elif cmd == "open_accounting_studio":
            self._open_accounting_studio(0)
        elif cmd == "open_payroll_bep":
            self._open_accounting_studio(4)
        elif cmd == "open_addin_manager":
            cur = list(self._config.get("enabled_addins", ["accounting", "statistics", "hr_payroll", "connectors"]))
            dlg = AddInManagerDialog(cur, self)
            def _save_addins(enabled: List[str]) -> None:
                self._config["enabled_addins"] = list(enabled)
                save_portable_config(self._config)
                self.ribbon.sync_addins(list(enabled))
                self.status_bar.lbl_mode.setText(
                    f"Add-ins updated ({len(enabled)} active)." if enabled else "Core-Only Mode active (0 optional plugins)."
                )
            dlg.addinsUpdated.connect(_save_addins)
            dlg.exec()
        elif cmd == "combine_columns_wizard":
            cols_sel = sorted({c for _r, c, _cd in self._selected_coords()})
            if len(cols_sel) < 2:
                _, mc = self.model.sheet_dims.get(self.current_sheet, (1, 2))
                cols_sel = [1, 2] if mc >= 2 else [1]
            sep, ok = QInputDialog.getText(self, "Combine Columns (=TEXTJOIN)", "Separator:", text=" ")
            if ok and len(cols_sel) >= 2:
                self._push_undo()
                dest_c, cnt = combine_columns_to_target(self.model, self.current_sheet, cols_sel, separator=sep)
                self._sync_entire_ui(preserve_cursor=True)
                self.status_bar.lbl_mode.setText(f"Combined {len(cols_sel)} columns into {get_column_letter(dest_c)} ({cnt} formulas).")
        elif cmd == "regex_extract_wizard":
            pat, ok = QInputDialog.getText(self, "Regex Extract (=REGEXEXTRACT)", "Regex pattern (e.g. \\d+ or [\\w.%+-]+@[\\w.-]+\\.[A-Za-z]{2,}):", text=r"\d+")
            if ok and pat:
                try:
                    self._push_undo()
                    dest_c, cnt = regex_extract_column(self.model, self.current_sheet, self._active_col, pat)
                    self._sync_entire_ui(preserve_cursor=True)
                    self.status_bar.lbl_mode.setText(f"Regex extracted {cnt} row(s) into col {get_column_letter(dest_c)}.")
                except Exception as exc:
                    self._undo_stack.pop()
                    QMessageBox.warning(self, "Regex Error", str(exc))
        elif cmd == "fuzzy_duplicates":
            self._push_undo()
            matches = find_fuzzy_duplicates(self.model, self.current_sheet, self._active_col, threshold=0.82, mark_only=True)
            if matches:
                self._sync_entire_ui(preserve_cursor=True)
                preview = "\n".join(f"Row {m['row1']} '{m['val1']}' ~ Row {m['row2']} '{m['val2']}' ({m['similarity']:.0%})" for m in matches[:10])
                QMessageBox.information(self, "Fuzzy Near-Duplicates Highlighted", f"Found {len(matches)} near-duplicate pair(s):\n\n{preview}")
            else:
                self._undo_stack.pop()
                self.status_bar.lbl_mode.setText("No fuzzy near-duplicates found in active column.")
        elif cmd == "sort_sheets_az":
            self._push_undo()
            sort_workbook_sheets(self.model, descending=False)
            self._sync_entire_ui(preserve_cursor=True)
            self.status_bar.lbl_mode.setText("Sorted workbook sheet tabs alphabetically (A -> Z).")
        elif cmd == "export_csv":
            path, _ = QFileDialog.getSaveFileName(self, "Export Sheet CSV", f"{self.current_sheet}.csv", "CSV (*.csv)")
            if path:
                try:
                    export_sheet_csv(self.model, self.current_sheet, path)
                    self.status_bar.lbl_mode.setText(f"Exported CSV: {os.path.basename(path)}")
                except Exception as exc:
                    QMessageBox.warning(self, "Export Failed", str(exc))
        elif cmd == "export_json":
            path, _ = QFileDialog.getSaveFileName(self, "Export Workbook JSON", "workbook.json", "JSON (*.json)")
            if path:
                try:
                    export_workbook_json(self.model, path)
                    self.status_bar.lbl_mode.setText(f"Exported JSON: {os.path.basename(path)}")
                except Exception as exc:
                    QMessageBox.warning(self, "Export Failed", str(exc))
        elif cmd == "export_html":
            path, _ = QFileDialog.getSaveFileName(self, "Export Sheet HTML", f"{self.current_sheet}.html", "HTML (*.html)")
            if path:
                try:
                    export_sheet_html(self.model, self.current_sheet, path)
                    self.status_bar.lbl_mode.setText(f"Exported HTML: {os.path.basename(path)}")
                except Exception as exc:
                    QMessageBox.warning(self, "Export Failed", str(exc))
        elif cmd == "gridlines":
            self.grid.set_gridlines_visible(bool(arg))
            self.ribbon.sync_sheet_toggles(self.grid.show_gridlines, self.grid.show_headings, self.current_sheet in self.model.autofilter_ranges)
        elif cmd == "headings":
            self.grid.set_headings_visible(bool(arg))
            self.ribbon.sync_sheet_toggles(self.grid.show_gridlines, self.grid.show_headings, self.current_sheet in self.model.autofilter_ranges)
        elif cmd == "formula_bar_vis":
            self.formula_bar.setVisible(bool(arg))
        elif cmd == "task_pane_vis":
            self._set_task_pane_visible(bool(arg))
        elif cmd == "insert_row":
            self._push_undo()
            self.model.insert_row(self.current_sheet, self._active_row)
            self._sync_entire_ui(preserve_cursor=True)
        elif cmd == "delete_row":
            self._push_undo()
            self.model.delete_row(self.current_sheet, self._active_row)
            self._sync_entire_ui(preserve_cursor=True)
        elif cmd == "insert_col":
            self._push_undo()
            self.model.insert_col(self.current_sheet, self._active_col)
            self._sync_entire_ui(preserve_cursor=True)
        elif cmd == "delete_col":
            self._push_undo()
            self.model.delete_col(self.current_sheet, self._active_col)
            self._sync_entire_ui(preserve_cursor=True)
        elif cmd == "autofit":
            self._push_undo()
            self.grid.resizeColumnsToContents()
            _, max_c = self.model.sheet_dims.get(self.current_sheet, (1, 1))
            for c in range(1, max_c + 1):
                self.model.col_widths[(self.current_sheet, c)] = round(self.grid.columnWidth(c - 1) / 8.2, 2)
            self.model.is_dirty = True
            self.grid._sync_frozen_panes()
            self._update_title()
        elif cmd == "fit_row_height":
            self._push_undo()
            self.grid.resizeRowsToContents()
            max_r, _ = self.model.sheet_dims.get(self.current_sheet, (1, 1))
            for r in range(1, max_r + 1):
                self.model.row_heights[(self.current_sheet, r)] = round(self.grid.rowHeight(r - 1) * 0.75, 2)
            self.model.is_dirty = True
            self.grid._sync_frozen_panes()
            self._update_title()
        elif cmd == "delete_sheet":
            self._delete_sheet(self.current_sheet)
        elif cmd == "rename_sheet":
            new_n, ok = QInputDialog.getText(self, "Rename Sheet", "New sheet name:", text=self.current_sheet)
            if ok and new_n.strip():
                self._rename_sheet(self.current_sheet, new_n.strip())
        elif cmd == "protect_sheet_toggle":
            is_prot = self.current_sheet in self.model.protected_sheets
            self.ribbon.btn_protect_sheet.setChecked(not is_prot)
            self._on_ribbon_command("protect_sheet", not is_prot)
        elif cmd == "toggle_autofilter_toggle":
            active = self.current_sheet in self.model.autofilter_ranges
            self.ribbon.btn_autofilter.setChecked(not active)
            self._on_ribbon_command("toggle_autofilter", not active)
        elif cmd == "goto_dialog":
            ref, ok = QInputDialog.getText(
                self, "Go To", "Reference (e.g. C5 or Summary!B2):",
                text=f"{get_column_letter(self._active_col)}{self._active_row}",
            )
            if ok and ref.strip():
                self._on_name_box_jump(ref.strip())
        elif cmd == "select_formulas":
            self._select_special_cells(kind="formulas")
        elif cmd == "select_errors":
            self._select_special_cells(kind="errors")
        elif cmd == "select_blanks":
            self._select_special_cells(kind="blanks")
        elif cmd == "select_constants":
            self._select_special_cells(kind="constants")
        elif cmd == "select_visible":
            self._select_special_cells(kind="visible")
        elif cmd == "autosum":
            fn = str(arg or "SUM")
            formula = auto_agg_formula(self.model, self.current_sheet, self._active_row, self._active_col, fn)
            self._insert_automated_formula(formula, fill_all=False)
        elif cmd == "smart_fill":
            self._smart_fill_current_column()
        elif cmd == "flash_fill":
            self._push_undo()
            cnt, msg = flash_fill_column(self.model, self.current_sheet, self._active_col)
            if cnt > 0:
                self._sync_entire_ui(preserve_cursor=True)
                self.status_bar.lbl_mode.setText(f"Flash Fill filled {cnt} cell(s) ({msg}).")
            else:
                self._undo_stack.pop()
                self.status_bar.lbl_mode.setText(msg)
        elif cmd == "evaluate_formula":
            coord = f"{get_column_letter(self._active_col)}{self._active_row}"
            EvaluateFormulaDialog(self.model, self.current_sheet, coord, self).exec()
        elif cmd == "open_solver_scenarios":
            snap_before = self.model.snapshot()
            coord = f"{get_column_letter(self._active_col)}{self._active_row}"
            dlg = SolverAndScenarioDialog(self.model, self.current_sheet, coord, self)
            dlg.workbookUpdated.connect(lambda sh: (self._undo_stack.append(snap_before), self._redo_stack.clear(), setattr(self, "current_sheet", sh), self._sync_entire_ui(preserve_cursor=True)))
            dlg.exec()
        elif cmd == "wrap_iferror":
            ci = self._current_cell_info()
            if ci and ci.is_formula:
                self._insert_automated_formula(wrap_with_iferror(str(ci.raw), "0"), fill_all=False)
        elif cmd == "open_wizard":
            self._open_wizard(str(arg or ""))
        elif cmd == "open_ai_assistant":
            self._set_task_pane_visible(True)
            self.task_pane.open_ai_tab()
        elif cmd == "search_goal":
            self._set_task_pane_visible(True)
            self.task_pane.open_search_goal(str(arg or ""))
        elif cmd == "dissect_cell":
            self._set_task_pane_visible(True)
            self.task_pane.open_audit_tab()
        elif cmd == "trace_precedents":
            self._trace_cell(precedents=True)
        elif cmd == "trace_dependents":
            self._trace_cell(precedents=False)
        elif cmd == "clear_trace":
            self.grid.trace_origin = None
            self.grid.trace_precedents.clear()
            self.grid.trace_dependents.clear()
            self.grid.viewport().update()
        elif cmd == "recalc":
            self.model.recalculate(only_missing=False)
            self._sync_entire_ui(preserve_cursor=True)
            self.status_bar.lbl_mode.setText("Recalculated all formulas")
        elif cmd == "export_md":
            self._set_task_pane_visible(True)
            self.task_pane.open_rules_tab()
            self.task_pane.generate_export("md")
        elif cmd == "export_py":
            self._set_task_pane_visible(True)
            self.task_pane.open_rules_tab()
            self.task_pane.generate_export("py")
        elif cmd == "sort":
            self._sort_by_active_col(ascending=bool(arg))
        elif cmd == "indent_delta":
            delta = int(arg or 0)
            self._push_undo()
            for _r, _c, coord in self._selected_coords():
                ci = self.model.cells.get((self.current_sheet, coord))
                ind = max(0, min(6, (ci.style.indent if ci else 0) + delta))
                self.model.set_cell_style(self.current_sheet, coord, indent=ind)
            self._populate_grid(preserve_cursor=True)
        elif cmd == "preset_style":
            sty = str(arg or "header")
            self._push_undo()
            for _r, _c, coord in self._selected_coords():
                if sty == "header":
                    self.model.set_cell_style(self.current_sheet, coord, bold=True, fg_color="#FFFFFF", bg_color="#107C41", h_align="center")
                elif sty == "total":
                    self.model.set_cell_style(self.current_sheet, coord, bold=True, border_top=True, border_bottom="double", bg_color="#F3F2F1")
                elif sty == "good":
                    self.model.set_cell_style(self.current_sheet, coord, fg_color="#006100", bg_color="#C6EFCE")
                elif sty == "neutral":
                    self.model.set_cell_style(self.current_sheet, coord, fg_color="#9C6500", bg_color="#FFEB9C")
                elif sty == "bad":
                    self.model.set_cell_style(self.current_sheet, coord, fg_color="#9C0006", bg_color="#FFC7CE")
                elif sty == "reset":
                    self.model.set_cell_style(self.current_sheet, coord, bold=False, italic=False, underline=False, strike=False, fg_color=None, bg_color=None, indent=0)
            self._populate_grid(preserve_cursor=True)
        elif cmd == "add_sheet":
            self._add_sheet()
        elif cmd == "set_row_height":
            h_px, ok = QInputDialog.getInt(self, "Row Height", "Row height in pixels:", 26, 16, 200)
            if ok:
                self._push_undo()
                for r, _c, _coord in self._selected_coords():
                    self.model.row_heights[(self.current_sheet, r)] = round(h_px * 0.75, 2)
                    self.grid.setRowHeight(r - 1, h_px)
                self.model.is_dirty = True
                self._update_title()
        elif cmd == "set_col_width":
            w_ch, ok = QInputDialog.getInt(self, "Column Width", "Column width (characters):", 14, 4, 80)
            if ok:
                self._push_undo()
                for _r, c, _coord in self._selected_coords():
                    self.model.col_widths[(self.current_sheet, c)] = float(w_ch)
                    self.grid.setColumnWidth(c - 1, int(w_ch * 8.2))
                self.model.is_dirty = True
                self._update_title()
        elif cmd == "insert_sparkline":
            kind = str(arg or "line")
            coord = f"{get_column_letter(self._active_col)}{self._active_row}"
            rng, ok = QInputDialog.getText(
                self, "Insert Sparkline", f"Data range for {kind.title()} Sparkline in {coord}:",
                text=f"C{self._active_row}:D{self._active_row}"
            )
            if ok and rng.strip():
                self._push_undo()
                self.model.set_sparkline(self.current_sheet, coord, rng.strip(), kind=kind)
                self._populate_grid(preserve_cursor=True)
                self.status_bar.lbl_mode.setText(f"Sparkline ({kind}) added at {coord}")
        elif cmd == "clear_sparklines":
            self._push_undo()
            self.model.clear_sparklines(self.current_sheet)
            self._populate_grid(preserve_cursor=True)
        elif cmd == "insert_symbol":
            sym = str(arg or "")
            if sym:
                coord = f"{get_column_letter(self._active_col)}{self._active_row}"
                ci = self.model.cells.get((self.current_sheet, coord))
                cur = str(ci.raw) if (ci and ci.raw is not None) else ""
                self._push_undo()
                self.model.set_cell(self.current_sheet, coord, cur + sym)
                self._sync_entire_ui(preserve_cursor=True)
        elif cmd == "draw_tool":
            self.grid.set_draw_tool(str(arg or "select"))
            self.status_bar.lbl_mode.setText(f"Draw Tool: {arg}")
        elif cmd == "ink_replay":
            self.grid.start_ink_replay()
        elif cmd == "clear_ink":
            self.grid.clear_ink(self.current_sheet)
            self.status_bar.lbl_mode.setText("Ink cleared on active sheet.")
        elif cmd == "set_theme":
            self._schedule_theme_apply(str(arg or "obsidian_pro"))
        elif cmd == "set_icon_pack":
            self._config["icon_pack"] = str(arg or "auto")
            self._schedule_theme_apply(self._theme)
        elif cmd == "toggle_theme":
            self._schedule_theme_apply("emerald_modern" if is_dark_theme(self._theme) else "obsidian_pro")
        elif cmd == "page_margins":
            self._push_undo()
            self.model.page_setup.setdefault(self.current_sheet, {})["margins"] = str(arg or "normal")
            self.model.is_dirty = True
            self._update_title()
            self.status_bar.lbl_mode.setText(f"Page Margins: {arg}")
        elif cmd == "page_orientation":
            self._push_undo()
            self.model.page_setup.setdefault(self.current_sheet, {})["orientation"] = str(arg or "portrait")
            self.model.is_dirty = True
            self._update_title()
            self.status_bar.lbl_mode.setText(f"Page Orientation: {arg}")
        elif cmd == "set_print_area":
            coords = self._selected_coords()
            if coords:
                self._push_undo()
                r1 = min(r for r, _, _ in coords)
                r2 = max(r for r, _, _ in coords)
                c1 = min(c for _, c, _ in coords)
                c2 = max(c for _, c, _ in coords)
                self.model.page_setup.setdefault(self.current_sheet, {})["print_area"] = (r1, c1, r2, c2)
                self.model.is_dirty = True
                self._update_title()
                self._populate_grid(preserve_cursor=True)
                self.status_bar.lbl_mode.setText(f"Print Area set to {self._selected_range_a1()}")
        elif cmd == "clear_print_area":
            self._push_undo()
            self.model.page_setup.setdefault(self.current_sheet, {}).pop("print_area", None)
            self.model.is_dirty = True
            self._update_title()
            self._populate_grid(preserve_cursor=True)
        elif cmd == "export_pdf":
            self._export_pdf(all_sheets=False)
        elif cmd == "export_pdf_all":
            self._export_pdf(all_sheets=True)
        elif cmd == "name_manager":
            snap_before = self.model.snapshot()
            dlg = NameManagerDialog(self.model, self.current_sheet, self._selected_range_a1(), self)
            dlg.namesChanged.connect(lambda: (self._undo_stack.append(snap_before), self._redo_stack.clear(), self._sync_entire_ui(preserve_cursor=True)))
            dlg.exec()
        elif cmd == "watch_window":
            if self._watch_dlg is None:
                self._watch_dlg = WatchWindowDialog(self.model, self)
                self._watch_dlg.bind_active_cell_getter(
                    lambda: (self.current_sheet, f"{get_column_letter(self._active_col)}{self._active_row}")
                )
                self._watch_dlg.jumpRequested.connect(self._jump_to_sheet_coord)
            else:
                self._watch_dlg.model = self.model
            self._watch_dlg.add_watch(self.current_sheet, f"{get_column_letter(self._active_col)}{self._active_row}")
            self._watch_dlg.show()
            self._watch_dlg.raise_()
        elif cmd == "error_checking":
            hit = self.model.find_next_error(self.current_sheet, self._active_row, self._active_col)
            if hit:
                self._jump_to_sheet_coord(*hit)
                self.status_bar.lbl_mode.setText(f"Error detected at {hit[1]} (right-click -> Wrap IFERROR)")
            else:
                QMessageBox.information(self, "Error Checking", "Zero formula errors found in active sheet.")
        elif cmd == "set_auto_calc":
            self.model.auto_recalc = bool(arg)
            if self.model.auto_recalc:
                self.model.recalculate(only_missing=False)
                self._sync_entire_ui(preserve_cursor=True)
            self.status_bar.lbl_mode.setText(f"Calculation: {'Automatic' if self.model.auto_recalc else 'Manual (F9)'}")
        elif cmd == "toggle_autofilter":
            if bool(arg):
                _, max_c = self.model.sheet_dims.get(self.current_sheet, (1, 1))
                self.model.autofilter_ranges[self.current_sheet] = f"A1:{get_column_letter(max_c)}1"
                self.model.is_dirty = True
                self._populate_grid(preserve_cursor=True)
                self.ribbon.sync_sheet_toggles(self.grid.show_gridlines, self.grid.show_headings, True)
                self.status_bar.lbl_mode.setText("AutoFilter active — click green 'v' badge on column headers.")
            else:
                self.model.clear_filters(self.current_sheet)
                self._populate_grid(preserve_cursor=True)
                self.ribbon.sync_sheet_toggles(self.grid.show_gridlines, self.grid.show_headings, False)
                self.status_bar.lbl_mode.setText("AutoFilter cleared.")
        elif cmd == "clear_filter":
            self.model.clear_filters(self.current_sheet)
            self.ribbon.sync_sheet_toggles(self.grid.show_gridlines, self.grid.show_headings, False)
            self._populate_grid(preserve_cursor=True)
        elif cmd == "text_to_columns":
            snap_before = self.model.snapshot()
            dlg = TextToColumnsDialog(self.model, self.current_sheet, self._active_col, self)
            dlg.splitApplied.connect(lambda cnt: (self._undo_stack.append(snap_before), self._redo_stack.clear(), self._sync_entire_ui(preserve_cursor=True), self.status_bar.lbl_mode.setText(f"Split {cnt} row(s) across columns.")))
            dlg.exec()
        elif cmd == "add_comment":
            coord = f"{get_column_letter(self._active_col)}{self._active_row}"
            existing = self.model.comments.get((self.current_sheet, coord), "")
            txt, ok = QInputDialog.getText(self, f"Comment on {coord}", "Comment / Note:", text=existing)
            if ok:
                self._push_undo()
                self.model.set_comment(self.current_sheet, coord, txt)
                self._populate_grid(preserve_cursor=True)
        elif cmd == "del_comment":
            coord = f"{get_column_letter(self._active_col)}{self._active_row}"
            self._push_undo()
            self.model.set_comment(self.current_sheet, coord, None)
            self._populate_grid(preserve_cursor=True)
        elif cmd == "list_comments":
            cmts = [f"{sh}!{c}: {txt}" for (sh, c), txt in sorted(self.model.comments.items()) if txt]
            QMessageBox.information(self, "Workbook Comments", "\n".join(cmts) if cmts else "No comments found in workbook.")
        elif cmd == "workbook_stats":
            WorkbookStatsDialog(self.model.get_workbook_statistics(), self).exec()
        elif cmd == "accessibility_check":
            issues = self.model.run_accessibility_audit(self.current_sheet)
            QMessageBox.information(self, "Accessibility & Model Audit", "\n\n".join(issues))
        elif cmd == "protect_sheet":
            self._push_undo()
            if bool(arg):
                self.model.protected_sheets.add(self.current_sheet)
                self.status_bar.lbl_mode.setText(f"Sheet '{self.current_sheet}' is now Protected (Read-Only).")
            else:
                self.model.protected_sheets.discard(self.current_sheet)
                self.status_bar.lbl_mode.setText(f"Sheet '{self.current_sheet}' Unprotected.")
            self.model.is_dirty = True
            self.grid.read_only_mode = bool(arg)
            self._update_title()
        elif cmd == "set_zoom":
            z = int(arg or 100)
            self.status_bar.slider_zoom.setValue(max(50, min(200, z)))
        elif cmd == "zoom_to_selection":
            ranges = self.grid.selectedRanges()
            if ranges:
                sel = ranges[0]
                span_cols = max(1, sel.columnCount())
                target_z = max(60, min(180, int(100 * 6 / span_cols)))
                self.status_bar.slider_zoom.setValue(target_z)
        elif cmd == "freeze_mode":
            m = str(arg or "top_row")
            if m == "at_cursor":
                target_f: Optional[str] = f"{get_column_letter(self._active_col)}{self._active_row}"
                if target_f == "A1":
                    target_f = None
            else:
                mapping_f = {"top_row": "A2", "first_col": "B1", "both": "B2", "none": None}
                target_f = mapping_f.get(m)
            self._push_undo()
            self.model.freeze_panes[self.current_sheet] = target_f
            self.model.is_dirty = True
            self._populate_grid(preserve_cursor=True)
            self._update_title()
            self.status_bar.lbl_mode.setText(f"Freeze Panes: {target_f or 'Unfrozen'}")
        elif cmd == "function_help":
            dlg = FunctionHelpDialog(self)
            dlg.wizardRequested.connect(lambda fn: self._open_wizard(fn))
            dlg.exec()
        elif cmd == "about_licenses":
            AboutLicensesDialog(self).exec()
        elif cmd == "shortcuts_help":
            QMessageBox.information(
                self, "AutoXsheet Shortcuts",
                "Ctrl+S: Save   |   Ctrl+O: Open   |   Ctrl+N: New\n"
                "Ctrl+Z/Y: Undo / Redo   |   Ctrl+C/X/V: Copy/Cut/Paste\n"
                "Ctrl+Shift+C: Copy Selection as Markdown Table\n"
                "Ctrl+B/I/U: Bold/Italic/Underline\n"
                "Ctrl+F / Ctrl+H: Find & Replace\n"
                "Ctrl+;: Insert Date   |   Ctrl+Shift+;: Insert Time\n"
                "Ctrl+K: SPSS/SmartPLS/AMOS/EViews Studio   |   Ctrl+Shift+M: MCP Hub\n"
                "Alt+=: AutoSum   |   F9: Calculate Now\n"
                "Ctrl+`: Show Formulas   |   F11: Full Screen"
            )
        elif cmd == "apply_table_theme":
            self._push_undo()
            tkey = str(arg or "ib")
            apply_pro_table_theme(self.model, self.current_sheet, tkey)
            self._sync_entire_ui(preserve_cursor=True)
            self.status_bar.lbl_mode.setText(f"Applied pro table theme: {tkey}")
        elif cmd == "wall_street_colors":
            self._push_undo()
            cnt = apply_wall_street_color_coding(self.model, self.current_sheet)
            self._sync_entire_ui(preserve_cursor=True)
            self.status_bar.lbl_mode.setText(f"Wall Street Color Coding applied to {cnt} cell(s).")
        elif cmd == "quality_audit" or cmd == "workbook_audit":
            snap_before = self.model.snapshot()
            dlg = WorkbookAuditDialog(self.model, self.current_sheet, self)
            dlg.jumpRequested.connect(self._jump_to_sheet_coord)
            def _on_audit_fixed():
                nonlocal snap_before
                self._undo_stack.append(snap_before)
                if len(self._undo_stack) > 40:
                    self._undo_stack.pop(0)
                self._redo_stack.clear()
                snap_before = self.model.snapshot()
                self._sync_entire_ui(preserve_cursor=True)
            dlg.modelFixed.connect(_on_audit_fixed)
            dlg.exec()
        elif cmd == "data_profile":
            DataProfileDialog(self.model, self.current_sheet, self).exec()
        elif cmd == "load_dcf":
            self._on_ribbon_command("load_template", "dcf")
        elif cmd == "load_3stmt":
            self._on_ribbon_command("load_template", "three_statement")
        elif cmd == "load_comps":
            self._on_ribbon_command("load_template", "comps")
        elif cmd == "excel_options":
            self._open_excel_options()

    def _open_autofilter_col(self, col_1b: int) -> None:
        dlg = AutoFilterDialog(self.model, self.current_sheet, col_1b, self)
        dlg.filterApplied.connect(lambda: self._populate_grid(preserve_cursor=True))
        dlg.exec()

    def _export_pdf(self, all_sheets: bool = False) -> None:
        def_name = f"{os.path.splitext(os.path.basename(self.model.file_path or 'Workbook'))[0]}.pdf" if all_sheets else f"{self.current_sheet}.pdf"
        title = "Export Entire Workbook as PDF" if all_sheets else "Export Sheet as PDF"
        path, _ = QFileDialog.getSaveFileName(self, title, def_name, "PDF File (*.pdf)")
        if not path:
            return
        sheets_to_export = list(self.model.sheets) if all_sheets else [self.current_sheet]
        ps = self.model.page_setup.get(self.current_sheet, {})
        writer = QPdfWriter(path)
        ori = QPageLayout.Orientation.Landscape if ps.get("orientation") == "landscape" else QPageLayout.Orientation.Portrait
        m_map = {"narrow": 8.0, "wide": 25.0, "normal": 15.0}
        m_val = m_map.get(ps.get("margins", "normal"), 15.0)
        writer.setPageLayout(QPageLayout(QPageSize(QPageSize.PageSizeId.A4), ori, QMarginsF(m_val, m_val, m_val, m_val)))

        all_sections: List[str] = []
        for idx, sh in enumerate(sheets_to_export):
            sh_ps = self.model.page_setup.get(sh, {})
            max_r, max_c = self.model.sheet_dims.get(sh, (1, 1))
            pa = sh_ps.get("print_area")
            if pa and isinstance(pa, (tuple, list)) and len(pa) == 4:
                r_start, c_start, r_end, c_end = int(pa[0]), int(pa[1]), int(pa[2]), int(pa[3])
            else:
                r_start, c_start, r_end, c_end = 1, 1, max_r, max_c
            page_brk = "style='page-break-before: always;'" if idx > 0 else ""
            rows_html = [f"<h2 {page_brk}>" + html.escape(sh) + "</h2><table border='1' cellspacing='0' cellpadding='4' style='border-collapse:collapse;font-family:Segoe UI;font-size:9pt;'>"]
            for r in range(r_start, r_end + 1):
                if r in self.model.hidden_rows.get(sh, set()):
                    continue
                rows_html.append("<tr>")
                for c in range(c_start, c_end + 1):
                    ci = self.model.cells.get((sh, f"{get_column_letter(c)}{r}"))
                    val = ""
                    bg = ""
                    if ci:
                        v = ci.cached_value if (ci.is_formula or ci.spill_parent is not None) else ci.raw
                        val = html.escape(format_cell_value(v, ci.style.number_format))
                        if ci.style.bg_color:
                            bg = f"background-color:{html.escape(ci.style.bg_color)};"
                    tag = "th" if r == 1 else "td"
                    rows_html.append(f"<{tag} style='{bg}'>{val}</{tag}>")
                rows_html.append("</tr>")
            rows_html.append("</table>")
            all_sections.append("".join(rows_html))

        try:
            doc = QTextDocument()
            doc.setHtml("".join(all_sections))
            doc.print_(writer)
            self.status_bar.lbl_mode.setText(f"Exported PDF ({len(sheets_to_export)} sheet): {os.path.basename(path)}")
        except Exception as exc:
            QMessageBox.warning(self, "Export PDF Failed", str(exc))

    def _on_grid_context_action(self, action_id: str, row: int, col: int) -> None:
        self._active_row, self._active_col = row, col
        mapping = {
            "open_auto_wizard": ("open_wizard", ""),
            "smart_fill_down": ("smart_fill", None),
            "wrap_iferror": ("wrap_iferror", None),
            "dissect_cell": ("dissect_cell", None),
            "add_comment": ("add_comment", None),
            "del_comment": ("del_comment", None),
            "cut": ("cut", None),
            "copy": ("copy", None),
            "paste": ("paste", None),
            "clear": ("clear", None),
            "insert_row": ("insert_row", None),
            "delete_row": ("delete_row", None),
            "insert_col": ("insert_col", None),
            "delete_col": ("delete_col", None),
        }
        if action_id in mapping:
            cmd, arg = mapping[action_id]
            self._on_ribbon_command(cmd, arg)

    def _on_status_view_clicked(self, mode: str) -> None:
        if mode == "normal":
            self._on_ribbon_command("audit_mode", False)
        elif mode == "audit":
            self._on_ribbon_command("audit_mode", True)
        elif mode == "formulas":
            self._on_ribbon_command("show_formulas", not self.grid.show_formulas)
        elif mode == "fullscreen":
            self._toggle_fullscreen(not self.isFullScreen())

    def _trace_cell(self, precedents: bool) -> None:
        self.grid.trace_precedents.clear()
        self.grid.trace_dependents.clear()
        ci = self._current_cell_info()
        if not ci:
            self.grid.trace_origin = None
            self.grid.viewport().update()
            return
        self.grid.trace_origin = (ci.row, ci.col)
        targets = ci.precedents if precedents else ci.dependents
        cross_refs: List[str] = []
        for sh, coord in targets:
            if sh != self.current_sheet:
                cross_refs.append(f"{sh}!{coord}")
                continue
            pci = self.model.cells.get((sh, coord))
            if pci:
                if precedents:
                    self.grid.trace_precedents.add((pci.row, pci.col))
                else:
                    self.grid.trace_dependents.add((pci.row, pci.col))
        self.grid.viewport().update()
        kind_lbl = "Precedents" if precedents else "Dependents"
        local_cnt = len(self.grid.trace_precedents) if precedents else len(self.grid.trace_dependents)
        if cross_refs:
            self.status_bar.lbl_mode.setText(
                f"Trace {kind_lbl} ({ci.coord}): {local_cnt} local + {len(cross_refs)} cross-sheet ({', '.join(cross_refs[:4])})"
            )
        else:
            self.status_bar.lbl_mode.setText(f"Trace {kind_lbl} ({ci.coord}): {local_cnt} cell(s) traced.")

    # ------------------------------------------------------------------
    # COPY / CUT / PASTE & SORT
    # ------------------------------------------------------------------
    def _copy_selection(self, is_cut: bool, visible_only: bool = False) -> None:
        if is_cut and self._is_sheet_protected():
            return
        ranges = self.grid.selectedRanges()
        if not ranges:
            r1 = r2 = self._active_row
            c1 = c2 = self._active_col
        else:
            sel = ranges[0]
            r1, r2 = sel.topRow() + 1, sel.bottomRow() + 1
            c1, c2 = sel.leftColumn() + 1, sel.rightColumn() + 1

        hidden = self.model.hidden_rows.get(self.current_sheet, set()) if visible_only else set()
        matrix: List[List[Tuple[Any, CellStyle, Any]]] = []
        tsv_lines: List[str] = []
        for r in range(r1, r2 + 1):
            if r in hidden:
                continue
            row_data: List[Tuple[Any, CellStyle, Any]] = []
            tsv_row: List[str] = []
            for c in range(c1, c2 + 1):
                ci = self.model.cells.get((self.current_sheet, f"{get_column_letter(c)}{r}"))
                raw = ci.raw if ci else None
                val = (ci.cached_value if (ci and (ci.is_formula or ci.spill_parent)) else raw) if ci else None
                st = copy.deepcopy(ci.style) if ci else CellStyle()
                row_data.append((raw, st, val))
                tsv_row.append("" if raw is None else str(raw))
            matrix.append(row_data)
            tsv_lines.append("\t".join(tsv_row))

        tsv_txt = "\n".join(tsv_lines)
        self._clipboard_matrix = (self.current_sheet, r1, c1, matrix)
        self._clipboard_tsv = tsv_txt
        self._clipboard_is_cut = is_cut
        QApplication.clipboard().setText(tsv_txt)
        self.status_bar.lbl_mode.setText("Copied (Visible Only)" if visible_only else ("Cut" if is_cut else "Copied"))

    def _copy_selection_as_markdown(self) -> None:
        """Copy selected range (or active sheet used range if single cell) as a Markdown pipe table."""
        ranges = self.grid.selectedRanges()
        if not ranges or (
            ranges[0].topRow() == ranges[0].bottomRow()
            and ranges[0].leftColumn() == ranges[0].rightColumn()
        ):
            max_r, max_c = self.model.sheet_dims.get(self.current_sheet, (1, 1))
            r1, c1, r2, c2 = 1, 1, max(1, min(max_r, 500)), max(1, min(max_c, 64))
        else:
            sel = ranges[0]
            r1, r2 = sel.topRow() + 1, sel.bottomRow() + 1
            c1, c2 = sel.leftColumn() + 1, sel.rightColumn() + 1

        hidden = self.model.hidden_rows.get(self.current_sheet, set())
        rows_txt: List[List[str]] = []
        for r in range(r1, r2 + 1):
            if r in hidden:
                continue
            row_vals: List[str] = []
            for c in range(c1, c2 + 1):
                ci = self.model.cells.get((self.current_sheet, f"{get_column_letter(c)}{r}"))
                disp = format_cell_value(ci) if ci else ""
                row_vals.append(str(disp).replace("|", "\\|").replace("\n", " "))
            rows_txt.append(row_vals)
        if not rows_txt:
            return
        headers = [h or f"Col{idx + 1}" for idx, h in enumerate(rows_txt[0])]
        md_lines = [
            "| " + " | ".join(headers) + " |",
            "| " + " | ".join("---" for _ in headers) + " |",
        ]
        for body in rows_txt[1:]:
            md_lines.append("| " + " | ".join(body) + " |")
        md = "\n".join(md_lines)
        QApplication.clipboard().setText(md)
        self.status_bar.lbl_mode.setText(f"Copied {len(rows_txt)} row(s) as Markdown table")

    def _paste_at_active(self, mode: str = "all") -> None:
        if self._is_sheet_protected():
            return
        ext_txt = QApplication.clipboard().text()
        use_internal = (
            self._clipboard_matrix is not None
            and (not ext_txt or ext_txt == self._clipboard_tsv)
        )
        self._push_undo()
        if use_internal and self._clipboard_matrix is not None:
            src_sheet, src_r, src_c, matrix = self._clipboard_matrix
            dr = self._active_row - src_r
            dc = self._active_col - src_c
            # Clear cut sources BEFORE writing destinations so overlapping ranges do not get erased
            if self._clipboard_is_cut:
                for ri, row_data in enumerate(matrix):
                    for ci_idx in range(len(row_data)):
                        src_coord = f"{get_column_letter(src_c + ci_idx)}{src_r + ri}"
                        self.model.set_cell(src_sheet, src_coord, "", recalc=False)
                        if mode == "all":
                            self.model.cells.pop((src_sheet, src_coord), None)

            default_st = CellStyle()
            if mode == "transpose":
                for ri, row_data in enumerate(matrix):
                    for ci_idx, entry in enumerate(row_data):
                        raw, st = entry[0], entry[1]
                        eval_val = entry[2] if len(entry) > 2 else raw
                        dest_r = self._active_row + ci_idx
                        dest_c = self._active_col + ri
                        coord = f"{get_column_letter(dest_c)}{dest_r}"
                        val = eval_val if isinstance(raw, str) and raw.startswith("=") else raw
                        self.model.set_cell(self.current_sheet, coord, "" if val is None else val, recalc=False)
                        if (self.current_sheet, coord) in self.model.cells:
                            self.model.cells[(self.current_sheet, coord)].style = copy.deepcopy(st)
            else:
                for ri, row_data in enumerate(matrix):
                    for ci_idx, entry in enumerate(row_data):
                        raw, st = entry[0], entry[1]
                        eval_val = entry[2] if len(entry) > 2 else raw
                        dest_r = self._active_row + ri
                        dest_c = self._active_col + ci_idx
                        coord = f"{get_column_letter(dest_c)}{dest_r}"
                        if mode == "values":
                            val = eval_val
                        else:
                            val = raw
                            if isinstance(raw, str) and raw.startswith("=") and (not self._clipboard_is_cut or src_sheet != self.current_sheet):
                                val = shift_formula_references(raw, dr, dc)
                        self.model.set_cell(self.current_sheet, coord, "" if val is None else val, recalc=False)
                        if mode == "all":
                            if (self.current_sheet, coord) in self.model.cells:
                                self.model.cells[(self.current_sheet, coord)].style = copy.deepcopy(st)
                            elif st != default_st:
                                self.model.set_cell_style(self.current_sheet, coord, **vars(copy.deepcopy(st)))
            self.model.recalculate(only_missing=False)
            if self._clipboard_is_cut:
                self._clipboard_matrix = None
                self._clipboard_tsv = ""
                self._clipboard_is_cut = False
        else:
            if ext_txt:
                lines = [ln.split("\t") for ln in ext_txt.splitlines()]
                for ri, row_vals in enumerate(lines):
                    for ci_idx, cell_txt in enumerate(row_vals):
                        dest_r = self._active_row + (ci_idx if mode == "transpose" else ri)
                        dest_c = self._active_col + (ri if mode == "transpose" else ci_idx)
                        coord = f"{get_column_letter(dest_c)}{dest_r}"
                        self.model.set_cell(self.current_sheet, coord, cell_txt, recalc=False)
                self.model.recalculate(only_missing=False)

        self._auto_save_if_enabled()
        self._sync_entire_ui(preserve_cursor=True)

    def _convert_selection_to_values(self) -> None:
        if self._is_sheet_protected():
            return
        coords = self._selected_coords()
        changed = 0
        self._push_undo()
        for _r, _c, coord in coords:
            ci = self.model.cells.get((self.current_sheet, coord))
            if ci and ci.is_formula:
                val = ci.cached_value
                self.model.set_cell(self.current_sheet, coord, "" if val is None else val, recalc=False)
                changed += 1
        if changed:
            self.model.recalculate(only_missing=False)
            self._auto_save_if_enabled()
            self._sync_entire_ui(preserve_cursor=True)
            self.status_bar.lbl_mode.setText(f"Converted {changed} formula cell(s) to static values.")
        else:
            self._undo_stack.pop()
            self.status_bar.lbl_mode.setText("No formula cells in selection.")

    def _transform_selection(self, mode: str) -> None:
        if self._is_sheet_protected():
            return
        coords = self._selected_coords()
        if not coords:
            return
        changed = 0
        self._push_undo()
        for _r, _c, coord in coords:
            ci = self.model.cells.get((self.current_sheet, coord))
            if not ci or ci.is_formula or ci.spill_parent is not None or ci.raw is None:
                continue
            v = ci.raw
            if mode in ("upper", "lower", "proper", "trim") and isinstance(v, str):
                if mode == "upper":
                    nv = v.upper()
                elif mode == "lower":
                    nv = v.lower()
                elif mode == "proper":
                    nv = v.title()
                else:
                    nv = " ".join(v.split())
                if nv != v:
                    self.model.set_cell(self.current_sheet, coord, "'" + nv if nv.startswith("=") else nv, recalc=False)
                    changed += 1
            elif mode in ("div1000", "div1m", "mul1000") and isinstance(v, (int, float)) and not isinstance(v, bool):
                factor = 0.001 if mode == "div1000" else (1e-6 if mode == "div1m" else 1000.0)
                self.model.set_cell(self.current_sheet, coord, v * factor, recalc=False)
                changed += 1
        if changed:
            self.model.recalculate(only_missing=False)
            self._auto_save_if_enabled()
            self._sync_entire_ui(preserve_cursor=True)
            self.status_bar.lbl_mode.setText(f"Transformed {changed} cell(s) ({mode}).")
        else:
            self._undo_stack.pop()
            self.status_bar.lbl_mode.setText("No matching cells to transform in selection.")

    def _fill_blanks_in_selection(self) -> None:
        if self._is_sheet_protected():
            return
        coords = self._selected_coords()
        if not coords:
            return
        by_col: Dict[int, List[int]] = {}
        for r, c, _coord in coords:
            by_col.setdefault(c, []).append(r)
        changed = 0
        self._push_undo()
        for c, rows in by_col.items():
            last_val: Any = None
            col_let = get_column_letter(c)
            for r in sorted(rows):
                coord = f"{col_let}{r}"
                ci = self.model.cells.get((self.current_sheet, coord))
                val = (ci.cached_value if (ci and (ci.is_formula or ci.spill_parent is not None)) else (ci.raw if ci else None))
                if val is not None and str(val).strip() != "":
                    last_val = val
                elif last_val is not None:
                    self.model.set_cell(self.current_sheet, coord, last_val, recalc=False)
                    changed += 1
        if changed:
            self.model.recalculate(only_missing=False)
            self._auto_save_if_enabled()
            self._sync_entire_ui(preserve_cursor=True)
            self.status_bar.lbl_mode.setText(f"Filled {changed} blank cell(s) down in selection.")
        else:
            self._undo_stack.pop()
            self.status_bar.lbl_mode.setText("No fillable blank cells in selection.")

    def _select_special_cells(self, kind: str = "formulas") -> None:
        matches: List[Tuple[int, int]] = []
        hidden = self.model.hidden_rows.get(self.current_sheet, set())
        if kind == "blanks":
            for r, c, coord in self._selected_coords():
                ci = self.model.cells.get((self.current_sheet, coord))
                if ci is None or ci.raw is None or str(ci.raw).strip() == "":
                    matches.append((r, c))
            if not matches:
                max_r, max_c = self.model.sheet_dims.get(self.current_sheet, (1, 1))
                for r in range(1, max_r + 1):
                    for c in range(1, max_c + 1):
                        ci = self.model.cells.get((self.current_sheet, f"{get_column_letter(c)}{r}"))
                        if ci is None or ci.raw is None or str(ci.raw).strip() == "":
                            matches.append((r, c))
        elif kind == "visible":
            ranges = self.grid.selectedRanges()
            if ranges:
                sel = ranges[0]
                for r in range(sel.topRow() + 1, sel.bottomRow() + 2):
                    if r not in hidden:
                        for c in range(sel.leftColumn() + 1, sel.rightColumn() + 2):
                            matches.append((r, c))
            else:
                for (sh, _coord), ci in self.model.cells.items():
                    if sh == self.current_sheet and ci.row not in hidden and (ci.raw is not None or ci.spill_parent is not None):
                        matches.append((ci.row, ci.col))
        else:
            for (sh, _coord), ci in self.model.cells.items():
                if sh != self.current_sheet:
                    continue
                if kind == "formulas" and ci.is_formula:
                    matches.append((ci.row, ci.col))
                elif kind == "errors" and ci.error_text:
                    matches.append((ci.row, ci.col))
                elif kind == "constants" and not ci.is_formula and ci.raw is not None and str(ci.raw).strip() != "":
                    matches.append((ci.row, ci.col))
        if not matches:
            self.status_bar.lbl_mode.setText(f"No {kind} cells found on '{self.current_sheet}'.")
            return
        matches.sort()
        self.grid.clearSelection()
        first_r, first_c = matches[0]
        self.grid.setCurrentCell(first_r - 1, first_c - 1)
        for r, c in matches:
            if r - 1 < self.grid.rowCount() and c - 1 < self.grid.columnCount():
                self.grid.setRangeSelected(QTableWidgetSelectionRange(r - 1, c - 1, r - 1, c - 1), True)
        self.status_bar.lbl_mode.setText(f"Selected {len(matches)} {kind} cell(s).")

    def _sort_by_active_col(self, ascending: bool = True) -> None:
        if self._is_sheet_protected():
            return
        sh = self.current_sheet
        max_r, max_c = self.model.sheet_dims.get(sh, (1, 1))
        if max_r < 3:
            return
        # Sort data rows 2..max_r excluding summary rows at bottom
        data_rows: List[int] = []
        for r in range(2, max_r + 1):
            a_ci = self.model.cells.get((sh, f"A{r}"))
            b_ci = self.model.cells.get((sh, f"B{r}"))
            lbl = (a_ci.raw if a_ci else "") or (b_ci.raw if b_ci else "")
            if isinstance(lbl, str) and lbl.strip().lower() in ("total", "jumlah", "grand total", "rata-rata", "omzet vip"):
                break
            has_any = any(self.model.cells.get((sh, f"{get_column_letter(c)}{r}")) is not None for c in range(1, max_c + 1))
            if has_any:
                data_rows.append(r)
        if len(data_rows) < 2:
            return

        def sort_key(r_idx: int):
            ci = self.model.cells.get((sh, f"{get_column_letter(self._active_col)}{r_idx}"))
            v = (ci.cached_value if ci.is_formula else ci.raw) if ci else None
            if v is None:
                return (2, 0, "")
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                return (0, float(v), "")
            return (1, 0, str(v).lower())

        self._push_undo()
        sorted_rows = sorted(data_rows, key=sort_key, reverse=not ascending)
        snapshot_rows: List[Dict[int, Tuple[Any, CellStyle]]] = []
        for r_idx in sorted_rows:
            row_map: Dict[int, Tuple[Any, CellStyle]] = {}
            delta_row = data_rows[len(snapshot_rows)] - r_idx
            for c in range(1, max_c + 1):
                ci = self.model.cells.get((sh, f"{get_column_letter(c)}{r_idx}"))
                if ci:
                    raw = shift_formula_references(str(ci.raw), delta_row, 0) if ci.is_formula else ci.raw
                    row_map[c] = (raw, copy.deepcopy(ci.style))
            snapshot_rows.append(row_map)

        for target_r, row_map in zip(data_rows, snapshot_rows):
            for c in range(1, max_c + 1):
                coord = f"{get_column_letter(c)}{target_r}"
                if c in row_map:
                    raw, st = row_map[c]
                    self.model.set_cell(sh, coord, "" if raw is None else raw)
                    if (sh, coord) in self.model.cells:
                        self.model.cells[(sh, coord)].style = st
                else:
                    self.model.set_cell(sh, coord, "")

        self._auto_save_if_enabled()
        self._sync_entire_ui(preserve_cursor=True)

    # ------------------------------------------------------------------
    # SHEET TAB OPERATIONS
    # ------------------------------------------------------------------
    def _switch_sheet(self, name: str) -> None:
        if name in self.model.sheets and name != self.current_sheet:
            self.current_sheet = name
            self._active_row, self._active_col = 1, 1
            self.grid.trace_origin = None
            self.grid.trace_precedents.clear()
            self.grid.trace_dependents.clear()
            self._sync_entire_ui(preserve_cursor=True)
            self.grid.scrollToTop()
            self.grid.horizontalScrollBar().setValue(0)

    def _add_sheet(self) -> None:
        self._push_undo()
        new_name = self.model.add_sheet()
        self.current_sheet = new_name
        self._active_row, self._active_col = 1, 1
        self.grid.trace_origin = None
        self.grid.trace_precedents.clear()
        self.grid.trace_dependents.clear()
        self._sync_entire_ui(preserve_cursor=True)
        self.grid.scrollToTop()
        self.grid.horizontalScrollBar().setValue(0)

    def _rename_sheet(self, old_name: str, new_name: str) -> None:
        self._push_undo()
        if self.model.rename_sheet(old_name, new_name):
            if old_name in self.grid.ink_strokes:
                self.grid.ink_strokes[new_name] = self.grid.ink_strokes.pop(old_name)
            if self.current_sheet == old_name:
                self.current_sheet = new_name
            self._sync_entire_ui(preserve_cursor=True)

    def _move_sheet(self, name: str, delta: int) -> None:
        if name not in self.model.sheets:
            return
        self._push_undo()
        if self.model.move_sheet(name, delta):
            self._sync_entire_ui(preserve_cursor=True)

    def _import_via_dialog(self, title: str, file_filter: str) -> None:
        path, _ = QFileDialog.getOpenFileName(self, title, "", file_filter)
        if path:
            self.open_any_data_file(path)

    def _open_accounting_studio(self, initial_tab: int = 0) -> None:
        snap_before = self.model.snapshot()
        country = str(self._config.get("accounting_standard", "INTL"))
        dlg = AccountingBizDialog(self.model, self.current_sheet, self, initial_tab=initial_tab, country_code=country)
        dlg.countryStandardChanged.connect(
            lambda code: (
                self._config.__setitem__("accounting_standard", code),
                save_portable_config(self._config),
            )
        )
        dlg.workbookMutated.connect(
            lambda msg: (
                self._undo_stack.append(snap_before),
                self._redo_stack.clear(),
                self._sync_entire_ui(preserve_cursor=True),
                self.status_bar.lbl_mode.setText(msg),
            )
        )
        dlg.enterpriseTemplateRequested.connect(lambda: self._on_ribbon_command("load_template", "enterprise"))
        dlg.exec()

    def _open_sql_rest_connector(self, tab_idx: int = 0) -> None:
        snap_before = self.model.snapshot()
        dlg = SqlRestConnectorDialog(self.model, self.current_sheet, self)
        if tab_idx > 0:
            tabs = dlg.findChild(QTabWidget)
            if tabs and tabs.count() > tab_idx:
                tabs.setCurrentIndex(tab_idx)
        dlg.sheetCreated.connect(
            lambda sh: (
                self._undo_stack.append(snap_before),
                self._redo_stack.clear(),
                setattr(self, "current_sheet", sh),
                self._sync_entire_ui(),
                self.status_bar.lbl_mode.setText(f"Loaded query/API sheet '{sh}'."),
            )
        )
        dlg.exec()

    def _delete_sheet(self, name: str) -> None:
        self._push_undo()
        if self.model.delete_sheet(name):
            self.grid.ink_strokes.pop(name, None)
            if self.current_sheet == name:
                self.current_sheet = self.model.sheets[0]
            self._sync_entire_ui(preserve_cursor=True)
