"""
AutoXslide Modular Tool & Studio Dialogs (Chart Editor, Table Editor, Deck Audit,
Find & Replace, Recipes, MCP Hub, AI Provider Config, Persona Editor, Options, About).
All dialogs respect 1024x680 windowed bounds with QScrollArea/wordWrap.
"""

from __future__ import annotations
from datetime import datetime
import json
from typing import Any, Dict, List, Optional, Tuple

from PySide6.QtCore import Qt, Signal
from PySide6.QtWidgets import (
    QCheckBox, QComboBox, QDialog, QDoubleSpinBox, QFileDialog, QFormLayout, QGridLayout,
    QHBoxLayout, QInputDialog, QLabel, QLineEdit, QListWidget, QListWidgetItem, QMessageBox,
    QPlainTextEdit, QPushButton, QScrollArea, QSpinBox, QTableWidget, QTableWidgetItem,
    QVBoxLayout, QWidget,
)

from engine.ai_assistant import (
    AI_PERSONA_PRESETS, DECK_MAKER_STYLES, PROVIDER_INFO,
    _synthesize_grounded_offline_specs, extract_source_text_from_file,
    generate_ai_slide_deck, list_ollama_models, list_openai_local_models,
)
from engine.deck_audit import audit_deck, auto_fix_deck_issues
from engine.deck_model import DECK_THEMES, DeckModel, SlideElement, build_deck_from_outline_text
from engine.i18n import SUPPORTED_LANGUAGES
from engine.mcp_client import McpServerEntry, test_mcp_server
from engine.mcp_server import dispatch_tool
from engine.pptx_io import open_any_deck_file
from engine.recipe_engine import (
    delete_user_recipe, find_replace_in_deck, load_all_recipes, run_recipe, save_user_recipe,
)
from .slide_icons import ICON_THEME_ORDER, ICON_THEMES, make_app_window_icon
from .slide_styles import THEME_META, THEME_ORDER, apply_combo_theme


class ChartEditorDialog(QDialog):
    """Edit Bar / Line / Pie chart title, categories, and values live."""

    def __init__(self, el: SlideElement, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.el = el
        self.setWindowTitle("Edit Chart Data")
        self.resize(580, 420)
        cd = dict(el.chart_data or {})
        self.cats = list(cd.get("categories") or ["Q1", "Q2", "Q3", "Q4"])
        self.series = list(cd.get("series") or [{"name": "Series 1", "values": [20, 40, 60, 80]}])

        lay = QVBoxLayout(self)
        form = QFormLayout()
        self.ed_title = QLineEdit(str(cd.get("title") or "Chart"))
        self.cmb_kind = QComboBox()
        for k, lbl in [
            ("chart_bar", "Bar Chart"),
            ("chart_hbar", "Horizontal Bar Chart"),
            ("chart_stacked", "Stacked Bar Chart"),
            ("chart_line", "Line Chart"),
            ("chart_area", "Area Chart"),
            ("chart_pie", "Pie Chart"),
            ("chart_doughnut", "Doughnut Chart"),
        ]:
            self.cmb_kind.addItem(lbl, k)
        idx = self.cmb_kind.findData(el.kind)
        if idx >= 0:
            self.cmb_kind.setCurrentIndex(idx)
        self.chk_labels = QCheckBox("Show Data Labels on Chart")
        self.chk_labels.setChecked(bool(cd.get("show_labels", False)))
        self.chk_trend = QCheckBox("Show Linear OLS Trendline")
        self.chk_trend.setChecked(bool(cd.get("show_trendline", False)))
        form.addRow("Chart Title:", self.ed_title)
        form.addRow("Chart Type:", self.cmb_kind)
        form.addRow("", self.chk_labels)
        form.addRow("", self.chk_trend)
        lay.addLayout(form)

        self.tbl = QTableWidget(len(self.cats), 1 + len(self.series))
        headers = ["Category"] + [str(s.get("name") or f"Series {i + 1}") for i, s in enumerate(self.series)]
        self.tbl.setHorizontalHeaderLabels(headers)
        for ri, cat in enumerate(self.cats):
            self.tbl.setItem(ri, 0, QTableWidgetItem(str(cat)))
            for si, ser in enumerate(self.series):
                vals = ser.get("values") or []
                v = vals[ri] if ri < len(vals) else 0
                self.tbl.setItem(ri, 1 + si, QTableWidgetItem(str(v)))
        lay.addWidget(self.tbl, 1)

        row_btns = QHBoxLayout()
        b_add_row = QPushButton("+ Category")
        b_del_row = QPushButton("- Category")
        b_add_ser = QPushButton("+ Series")
        b_del_ser = QPushButton("- Series")
        b_add_row.clicked.connect(lambda: self.tbl.setRowCount(self.tbl.rowCount() + 1))
        b_del_row.clicked.connect(self._remove_category)
        b_add_ser.clicked.connect(self._add_series)
        b_del_ser.clicked.connect(self._remove_series)
        b_ok = QPushButton("Apply Chart")
        b_ok.setObjectName("slidePrimary")
        b_ok.clicked.connect(self._apply)
        b_cancel = QPushButton("Cancel")
        b_cancel.clicked.connect(self.reject)
        for b in (b_add_row, b_del_row, b_add_ser, b_del_ser):
            row_btns.addWidget(b)
        row_btns.addStretch(1)
        row_btns.addWidget(b_cancel)
        row_btns.addWidget(b_ok)
        lay.addLayout(row_btns)

    def _remove_category(self) -> None:
        if self.tbl.rowCount() <= 1:
            return
        cur = self.tbl.currentRow()
        self.tbl.removeRow(cur if cur >= 0 else self.tbl.rowCount() - 1)

    def _add_series(self) -> None:
        name, ok = QInputDialog.getText(self, "Add Chart Series", "Series Name:", text=f"Series {self.tbl.columnCount()}")
        if not ok:
            return
        col_idx = self.tbl.columnCount()
        self.tbl.insertColumn(col_idx)
        self.tbl.setHorizontalHeaderItem(col_idx, QTableWidgetItem(name.strip() or f"Series {col_idx}"))
        for r in range(self.tbl.rowCount()):
            self.tbl.setItem(r, col_idx, QTableWidgetItem("0"))

    def _remove_series(self) -> None:
        if self.tbl.columnCount() <= 2:
            return
        cur = self.tbl.currentColumn()
        col_idx = cur if cur >= 1 else self.tbl.columnCount() - 1
        self.tbl.removeColumn(col_idx)

    def _apply(self) -> None:
        cats: List[str] = []
        new_series = [{"name": self.tbl.horizontalHeaderItem(c).text(), "values": []} for c in range(1, self.tbl.columnCount())]
        for r in range(self.tbl.rowCount()):
            it_cat = self.tbl.item(r, 0)
            cat_txt = it_cat.text().strip() if it_cat else ""
            if not cat_txt:
                continue
            cats.append(cat_txt)
            for si in range(len(new_series)):
                it_v = self.tbl.item(r, 1 + si)
                try:
                    val = float(it_v.text().strip()) if it_v and it_v.text().strip() else 0.0
                except ValueError:
                    val = 0.0
                new_series[si]["values"].append(val)
        if not cats:
            cats = ["Item 1"]
            for s in new_series:
                s["values"] = [0.0]
        self.el.kind = str(self.cmb_kind.currentData() or "chart_bar")
        cd = dict(self.el.chart_data or {})
        cd["title"] = self.ed_title.text().strip() or "Chart"
        cd["categories"] = cats
        cd["series"] = new_series
        cd["show_labels"] = self.chk_labels.isChecked()
        cd["show_trendline"] = self.chk_trend.isChecked()
        self.el.chart_data = cd
        self.accept()


class TableEditorDialog(QDialog):
    """Interactive grid editor for slide tables."""

    def __init__(self, el: SlideElement, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.el = el
        self.setWindowTitle("Edit Slide Table")
        self.resize(620, 420)
        rows = el.table_data or [["Metric", "Q1", "Q2"], ["Revenue", "$100K", "$125K"]]
        ncols = max((len(r) for r in rows), default=2)

        lay = QVBoxLayout(self)
        self.tbl = QTableWidget(len(rows), ncols)
        for ri, row in enumerate(rows):
            for ci in range(ncols):
                self.tbl.setItem(ri, ci, QTableWidgetItem(str(row[ci] if ci < len(row) else "")))
        lay.addWidget(self.tbl, 1)

        btns = QHBoxLayout()
        b_ar = QPushButton("+ Row")
        b_dr = QPushButton("- Row")
        b_ac = QPushButton("+ Column")
        b_dc = QPushButton("- Column")
        b_ar.clicked.connect(lambda: self.tbl.setRowCount(self.tbl.rowCount() + 1))
        b_dr.clicked.connect(lambda: self.tbl.removeRow(self.tbl.currentRow() if self.tbl.currentRow() >= 0 else self.tbl.rowCount() - 1) if self.tbl.rowCount() > 1 else None)
        b_ac.clicked.connect(lambda: self.tbl.setColumnCount(self.tbl.columnCount() + 1))
        b_dc.clicked.connect(lambda: self.tbl.removeColumn(self.tbl.currentColumn() if self.tbl.currentColumn() >= 0 else self.tbl.columnCount() - 1) if self.tbl.columnCount() > 1 else None)
        self.chk_hdr_bold = QCheckBox("Header Row Emphasized")
        self.chk_hdr_bold.setChecked(bool(getattr(el, "bold", True)))
        b_ok = QPushButton("Apply Table")
        b_ok.setObjectName("slidePrimary")
        b_ok.clicked.connect(self._apply)
        b_cancel = QPushButton("Cancel")
        b_cancel.clicked.connect(self.reject)
        for b in (b_ar, b_dr, b_ac, b_dc):
            btns.addWidget(b)
        btns.addWidget(self.chk_hdr_bold)
        btns.addStretch(1)
        btns.addWidget(b_cancel)
        btns.addWidget(b_ok)
        lay.addLayout(btns)

    def _apply(self) -> None:
        out: List[List[str]] = []
        for r in range(self.tbl.rowCount()):
            row_vals = []
            for c in range(self.tbl.columnCount()):
                it = self.tbl.item(r, c)
                row_vals.append(it.text() if it else "")
            out.append(row_vals)
        self.el.table_data = out
        self.el.bold = self.chk_hdr_bold.isChecked()
        self.accept()


class DeckAuditDialog(QDialog):
    """Deck Quality, Typography & Contrast Audit Dialog."""

    def __init__(self, deck: DeckModel, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.deck = deck
        self.fixed_any = False
        self.setWindowTitle("Deck Quality & Readability Audit")
        self.resize(700, 460)

        lay = QVBoxLayout(self)
        self.lbl_summary = QLabel()
        self.lbl_summary.setWordWrap(True)
        lay.addWidget(self.lbl_summary)

        self.lst = QListWidget()
        lay.addWidget(self.lst, 1)

        btns = QHBoxLayout()
        self.btn_fix = QPushButton("Auto-Fix Fixable Issues")
        self.btn_fix.setObjectName("slidePrimary")
        self.btn_fix.clicked.connect(self._auto_fix)
        b_close = QPushButton("Close")
        b_close.clicked.connect(self.accept)
        btns.addWidget(self.btn_fix)
        btns.addStretch(1)
        btns.addWidget(b_close)
        lay.addLayout(btns)
        self._refresh()

    def _refresh(self) -> None:
        self.lst.clear()
        findings = audit_deck(self.deck)
        self.lbl_summary.setText(
            f"Presentation: {self.deck.title} ({len(self.deck.slides)} slides) — Found {len(findings)} audit finding(s)."
        )
        if not findings:
            self.lst.addItem("All checks passed! Contrast, font sizes, bounds, and notes look healthy.")
            self.btn_fix.setEnabled(False)
            return
        self.btn_fix.setEnabled(any(f.fixable for f in findings))
        for f in findings:
            fix_tag = " [Auto-Fixable]" if f.fixable else ""
            self.lst.addItem(f"[{f.severity.upper()}] {f.code}{fix_tag} — {f.message}")

    def _auto_fix(self) -> None:
        n = auto_fix_deck_issues(self.deck)
        if n > 0:
            self.fixed_any = True
        QMessageBox.information(self, "Auto-Fix", f"Resolved {n} issue(s).")
        self._refresh()


class FindReplaceDialog(QDialog):
    """Find & Replace across slide titles, shapes, tables & speaker notes."""

    def __init__(self, deck: DeckModel, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.deck = deck
        self.replaced = 0
        self.setWindowTitle("Find & Replace Across Deck")
        self.resize(440, 200)
        lay = QVBoxLayout(self)
        form = QFormLayout()
        self.ed_find = QLineEdit()
        self.ed_rep = QLineEdit()
        self.chk_case = QCheckBox("Match case")
        form.addRow("Find text:", self.ed_find)
        form.addRow("Replace with:", self.ed_rep)
        form.addRow("", self.chk_case)
        lay.addLayout(form)

        btns = QHBoxLayout()
        b_run = QPushButton("Replace All")
        b_run.setObjectName("slidePrimary")
        b_run.clicked.connect(self._run)
        b_close = QPushButton("Close")
        b_close.clicked.connect(self.accept)
        btns.addStretch(1)
        btns.addWidget(b_close)
        btns.addWidget(b_run)
        lay.addLayout(btns)

    def _run(self) -> None:
        n = find_replace_in_deck(self.deck, self.ed_find.text(), self.ed_rep.text(), self.chk_case.isChecked())
        self.replaced += n
        QMessageBox.information(self, "Find & Replace", f"Replaced {n} occurrence(s) across deck.")


class RecipeDialog(QDialog):
    """Manage and execute built-in & custom slide automation recipes."""

    def __init__(self, deck: DeckModel, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.deck = deck
        self.mutated = False
        self.setWindowTitle("Slide Automation Recipes")
        self.resize(660, 440)
        lay = QVBoxLayout(self)
        self.lst = QListWidget()
        lay.addWidget(self.lst, 1)

        form = QHBoxLayout()
        self.ed_name = QLineEdit()
        self.ed_name.setPlaceholderText("New recipe name (saves Stamp Numbers + Fade All)...")
        b_save = QPushButton("Save Current Macro")
        b_save.clicked.connect(self._save_custom)
        form.addWidget(self.ed_name, 1)
        form.addWidget(b_save)
        lay.addLayout(form)

        btns = QHBoxLayout()
        b_run = QPushButton("Run Selected Recipe")
        b_run.setObjectName("slidePrimary")
        b_run.clicked.connect(self._run)
        b_del = QPushButton("Delete Custom")
        b_del.clicked.connect(self._del)
        b_close = QPushButton("Close")
        b_close.clicked.connect(self.accept)
        btns.addWidget(b_run)
        btns.addWidget(b_del)
        btns.addStretch(1)
        btns.addWidget(b_close)
        lay.addLayout(btns)
        self._recipes: List[Dict[str, Any]] = []
        self._reload()

    def _reload(self) -> None:
        self.lst.clear()
        self._recipes = load_all_recipes()
        for r in self._recipes:
            tag = "[Built-in]" if r.get("builtin") else "[Custom]"
            it = QListWidgetItem(f"{tag} {r.get('name')} — {r.get('description', '')}")
            self.lst.addItem(it)

    def _run(self) -> None:
        row = self.lst.currentRow()
        if not (0 <= row < len(self._recipes)):
            return
        msg = run_recipe(self.deck, self._recipes[row])
        self.mutated = True
        QMessageBox.information(self, "Recipe Executed", msg)

    def _save_custom(self) -> None:
        nm = self.ed_name.text().strip()
        if not nm:
            return
        save_user_recipe(nm, "Stamp numbers + Fade transition", [{"action": "stamp_slide_numbers"}, {"action": "set_transition_all", "transition": "fade", "ms": 350}])
        self.ed_name.clear()
        self._reload()

    def _del(self) -> None:
        row = self.lst.currentRow()
        if 0 <= row < len(self._recipes):
            r = self._recipes[row]
            if r.get("builtin"):
                return
            delete_user_recipe(str(r.get("id")))
            self._reload()


class McpHubDialog(QDialog):
    """Built-in MCP Server Tester & External MCP Connections Hub."""

    def __init__(self, deck: DeckModel, cfg: Dict[str, Any], parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.deck = deck
        self.cfg = cfg
        self.setWindowTitle("AutoXslide MCP Hub (JSON-RPC 2.0)")
        self.resize(720, 480)
        lay = QVBoxLayout(self)

        lbl = QLabel(
            "CLI Stdio: AutoXslide_Portable.exe --mcp --deck sample_deck.pptx\n"
            "Local HTTP: AutoXslide_Portable.exe --mcp --http 8766 --deck sample_deck.pptx"
        )
        lbl.setWordWrap(True)
        lay.addWidget(lbl)

        row_srv = QHBoxLayout()
        self.ed_url = QLineEdit("http://127.0.0.1:8766")
        b_test_ext = QPushButton("Test External HTTP MCP")
        b_test_ext.clicked.connect(self._test_external)
        row_srv.addWidget(self.ed_url, 1)
        row_srv.addWidget(b_test_ext)
        lay.addLayout(row_srv)

        row_tool = QHBoxLayout()
        self.cmb_tool = QComboBox()
        for tname in (
            "deck_summary", "read_slide", "audit_deck",
            "add_slide", "delete_slide", "duplicate_slide", "find_replace", "export_deck",
        ):
            self.cmb_tool.addItem(tname, tname)
        self.ed_args = QLineEdit("{}")
        self.ed_args.setPlaceholderText('Tool JSON args, e.g. {"slide_number": 1}')
        b_run_sum = QPushButton("Run In-Process Tool")
        b_run_sum.setObjectName("slidePrimary")
        b_run_sum.clicked.connect(self._test_local)
        row_tool.addWidget(self.cmb_tool)
        row_tool.addWidget(self.ed_args, 1)
        row_tool.addWidget(b_run_sum)
        lay.addLayout(row_tool)

        self.out = QPlainTextEdit()
        self.out.setReadOnly(True)
        lay.addWidget(self.out, 1)

        b_close = QPushButton("Close")
        b_close.clicked.connect(self.accept)
        lay.addWidget(b_close, alignment=Qt.AlignmentFlag.AlignRight)
        self._test_local()

    def _test_local(self) -> None:
        tname = str(self.cmb_tool.currentData() or "deck_summary")
        raw_args = self.ed_args.text().strip() or "{}"
        try:
            args = json.loads(raw_args)
            if not isinstance(args, dict):
                args = {}
        except Exception as ex:
            self.out.setPlainText(f"Invalid JSON args: {ex}")
            return
        res = dispatch_tool(self.deck, tname, args)
        self.out.setPlainText(json.dumps(res, indent=2, ensure_ascii=False))

    def _test_external(self) -> None:
        try:
            res = test_mcp_server(McpServerEntry("External", "http", self.ed_url.text().strip()))
            self.out.setPlainText(json.dumps(res, indent=2, ensure_ascii=False))
        except Exception as ex:
            self.out.setPlainText(f"MCP connection error: {ex}")


class AiEngineDialog(QDialog):
    """Configure AI Provider, API Key, Model & Ollama URL cleanly."""

    def __init__(self, cfg: Dict[str, Any], parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.cfg = cfg
        self.setWindowTitle("AI Engine & Multi-Provider Settings")
        self.resize(520, 320)
        lay = QVBoxLayout(self)
        form = QFormLayout()

        self.cmb_prov = QComboBox()
        for pid, info in PROVIDER_INFO.items():
            self.cmb_prov.addItem(info["label"], pid)
        idx = self.cmb_prov.findData(str(cfg.get("ai_provider") or "local"))
        if idx >= 0:
            self.cmb_prov.setCurrentIndex(idx)
        self.cmb_prov.currentIndexChanged.connect(self._on_prov_changed)

        self.ed_model = QLineEdit()
        self.ed_key = QLineEdit()
        self.ed_key.setEchoMode(QLineEdit.EchoMode.Password)
        self.ed_url = QLineEdit()
        self.b_ollama = QPushButton("Detect Local Models (Unlimited)")
        self.b_ollama.clicked.connect(self._detect_ollama)

        form.addRow("Provider:", self.cmb_prov)
        form.addRow("Model:", self.ed_model)
        form.addRow("API Key (None for Local):", self.ed_key)
        form.addRow("Local / Custom URL:", self.ed_url)
        form.addRow("", self.b_ollama)
        lay.addLayout(form)

        self._on_prov_changed()
        btns = QHBoxLayout()
        b_save = QPushButton("Save Engine")
        b_save.setObjectName("slidePrimary")
        b_save.clicked.connect(self._save)
        b_cancel = QPushButton("Cancel")
        b_cancel.clicked.connect(self.reject)
        btns.addStretch(1)
        btns.addWidget(b_cancel)
        btns.addWidget(b_save)
        lay.addLayout(btns)

    def _on_prov_changed(self) -> None:
        pid = str(self.cmb_prov.currentData() or "local")
        info = PROVIDER_INFO[pid]
        self.ed_model.setText(str(self.cfg.get(f"{pid}_model") or info["default_model"]))
        self.ed_key.setText(str(self.cfg.get(f"{pid}_api_key") or ""))
        needs_key = bool(info.get("needs_key", True))
        self.ed_key.setEnabled(needs_key)
        is_local_srv = pid in ("ollama", "lmstudio", "llamacpp", "custom")
        self.ed_url.setText(str(self.cfg.get(f"{pid}_url") or info["url"]))
        self.ed_url.setEnabled(is_local_srv)
        self.b_ollama.setEnabled(pid in ("ollama", "lmstudio", "llamacpp"))

    def _detect_ollama(self) -> None:
        pid = str(self.cmb_prov.currentData() or "ollama")
        url = self.ed_url.text().strip()
        if pid == "ollama":
            models, err = list_ollama_models(url)
        else:
            models, err = list_openai_local_models(url)
        if models:
            self.ed_model.setText(models[0])
            QMessageBox.information(self, "Local LLM Detected", f"Unlimited local models: {', '.join(models[:8])}")
        else:
            QMessageBox.warning(self, "Local Server Not Running", f"Could not reach {pid}: {err}")

    def _save(self) -> None:
        pid = str(self.cmb_prov.currentData() or "local")
        info = PROVIDER_INFO[pid]
        self.cfg["ai_provider"] = pid
        self.cfg[f"{pid}_model"] = self.ed_model.text().strip()
        if info.get("needs_key", True):
            self.cfg[f"{pid}_api_key"] = self.ed_key.text().strip()
        if pid in ("ollama", "lmstudio", "llamacpp", "custom"):
            self.cfg[f"{pid}_url"] = self.ed_url.text().strip()
            if pid == "custom":
                self.cfg["custom_ai_url"] = self.ed_url.text().strip()
        self.accept()


class PersonaEditorDialog(QDialog):
    """Select Recommended Persona or write custom AI Persona instructions."""

    def __init__(self, cfg: Dict[str, Any], parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.cfg = cfg
        self.setWindowTitle("AI Persona Workspace")
        self.resize(520, 340)
        lay = QVBoxLayout(self)

        self.cmb_pers = QComboBox()
        for p in AI_PERSONA_PRESETS:
            self.cmb_pers.addItem(p["name"], p["id"])
        idx = self.cmb_pers.findData(str(cfg.get("ai_persona") or "direct"))
        if idx >= 0:
            self.cmb_pers.setCurrentIndex(idx)
        self.cmb_pers.currentIndexChanged.connect(self._on_changed)
        lay.addWidget(QLabel("Persona Preset:"))
        lay.addWidget(self.cmb_pers)

        lay.addWidget(QLabel("Custom Persona / Tone Instruction:"))
        self.ed_custom = QPlainTextEdit(str(cfg.get("ai_custom_persona") or ""))
        self.ed_custom.setPlaceholderText("E.g.: Always respond with max 3 bullet points, C-level executive tone...")
        lay.addWidget(self.ed_custom, 1)
        self._on_changed()

        btns = QHBoxLayout()
        b_ok = QPushButton("Save Persona")
        b_ok.setObjectName("slidePrimary")
        b_ok.clicked.connect(self._save)
        b_cancel = QPushButton("Cancel")
        b_cancel.clicked.connect(self.reject)
        btns.addStretch(1)
        btns.addWidget(b_cancel)
        btns.addWidget(b_ok)
        lay.addLayout(btns)

    def _on_changed(self) -> None:
        pid = str(self.cmb_pers.currentData() or "direct")
        if pid != "custom" and not self.ed_custom.toPlainText().strip():
            inst = next((p["instruction"] for p in AI_PERSONA_PRESETS if p["id"] == pid), "")
            self.ed_custom.setPlaceholderText(inst)

    def _save(self) -> None:
        self.cfg["ai_persona"] = str(self.cmb_pers.currentData() or "direct")
        self.cfg["ai_custom_persona"] = self.ed_custom.toPlainText().strip()
        self.accept()


class SlideOptionsDialog(QDialog):
    """Preferences dialog wrapped in QScrollArea for guaranteed windowed fit."""

    def __init__(self, cfg: Dict[str, Any], parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.cfg = cfg
        self.setWindowTitle("AutoXslide Options & ThemePack Studio")
        self.resize(560, 440)

        outer = QVBoxLayout(self)
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QScrollArea.Shape.NoFrame)
        body = QWidget()
        form = QFormLayout(body)
        form.setSpacing(10)

        self.cmb_theme = QComboBox()
        for tid in THEME_ORDER:
            meta = THEME_META[tid]
            self.cmb_theme.addItem(f"{meta['label']} ({meta['mode']})", tid)
        idx_t = self.cmb_theme.findData(str(cfg.get("theme") or "obsidian_pro"))
        if idx_t >= 0:
            self.cmb_theme.setCurrentIndex(idx_t)

        self.cmb_icons = QComboBox()
        self.cmb_icons.addItem("Auto (Follow Theme)", "auto")
        for ip in ICON_THEME_ORDER:
            self.cmb_icons.addItem(ICON_THEMES[ip]["name"], ip)
        idx_i = self.cmb_icons.findData(str(cfg.get("icon_pack") or "auto"))
        if idx_i >= 0:
            self.cmb_icons.setCurrentIndex(idx_i)

        self.cmb_lang = QComboBox()
        for code, lbl in SUPPORTED_LANGUAGES:
            self.cmb_lang.addItem(lbl, code)
        idx_l = self.cmb_lang.findData(str(cfg.get("language") or "en"))
        if idx_l >= 0:
            self.cmb_lang.setCurrentIndex(idx_l)

        self.cmb_aspect = QComboBox()
        self.cmb_aspect.addItem("16:9 Widescreen (960x540 pt)", "16:9")
        self.cmb_aspect.addItem("4:3 Standard (720x540 pt)", "4:3")
        idx_a = self.cmb_aspect.findData(str(cfg.get("default_aspect") or "16:9"))
        if idx_a >= 0:
            self.cmb_aspect.setCurrentIndex(idx_a)

        self.chk_notes = QCheckBox("Show Speaker Notes Bar by default")
        self.chk_notes.setChecked(bool(cfg.get("show_notes", True)))
        self.chk_grid = QCheckBox("Show Canvas Gridlines")
        self.chk_grid.setChecked(bool(cfg.get("show_grid", False)))

        form.addRow("UI ThemePack:", self.cmb_theme)
        form.addRow("Icon Pack:", self.cmb_icons)
        form.addRow("Display Language:", self.cmb_lang)
        form.addRow("Default Slide Size:", self.cmb_aspect)
        form.addRow("", self.chk_notes)
        form.addRow("", self.chk_grid)
        scroll.setWidget(body)
        outer.addWidget(scroll, 1)

        btns = QHBoxLayout()
        b_ok = QPushButton("Apply && Save")
        b_ok.setObjectName("slidePrimary")
        b_ok.clicked.connect(self._apply)
        b_cancel = QPushButton("Cancel")
        b_cancel.clicked.connect(self.reject)
        btns.addStretch(1)
        btns.addWidget(b_cancel)
        btns.addWidget(b_ok)
        outer.addLayout(btns)

    def _apply(self) -> None:
        self.cfg["theme"] = str(self.cmb_theme.currentData() or "obsidian_pro")
        self.cfg["icon_pack"] = str(self.cmb_icons.currentData() or "auto")
        self.cfg["language"] = str(self.cmb_lang.currentData() or "en")
        self.cfg["default_aspect"] = str(self.cmb_aspect.currentData() or "16:9")
        self.cfg["show_notes"] = self.chk_notes.isChecked()
        self.cfg["show_grid"] = self.chk_grid.isChecked()
        self.accept()


class AboutDialog(QDialog):
    """Clean, factual About AutoXslide & Open-Source Notices dialog."""

    def __init__(self, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setWindowTitle("About AutoXslide & Open-Source Licenses")
        self.resize(620, 440)
        lay = QVBoxLayout(self)

        hdr = QHBoxLayout()
        ico_lbl = QLabel()
        ico_lbl.setPixmap(make_app_window_icon().pixmap(48, 48))
        title_box = QVBoxLayout()
        t1 = QLabel("AutoXslide v1.0.0")
        t1.setStyleSheet("font-size:15pt; font-weight:800;")
        t2 = QLabel("Desktop Presentation, Visual Analytics & Automation Studio")
        t2.setWordWrap(True)
        title_box.addWidget(t1)
        title_box.addWidget(t2)
        hdr.addWidget(ico_lbl)
        hdr.addLayout(title_box, 1)
        lay.addLayout(hdr)

        txt = QPlainTextEdit()
        txt.setReadOnly(True)
        txt.setPlainText(
            "AutoXslide v1.0.0 — Portable Windows Application\n\n"
            "Core Capabilities:\n"
            "- Native OOXML (.pptx) Reader & Writer (shapes, rich text, tables, charts, images, speaker notes)\n"
            "- Interactive Vector Canvas, Slide Sorter Grid & Fullscreen Presenter Console\n"
            "- Multi-Format Export: .pptx, Vector PDF, Self-Contained HTML5 Slideshow, PNG Deck, Markdown\n"
            "- Quality Audit Engine: readability, contrast ratio, font scale & out-of-bounds auto-fix\n"
            "- AI & MCP: Built-in Slide AI, Multi-Provider Profiles (Ollama, Gemini, OpenAI, DeepSeek, Copilot) & MCP JSON-RPC 2.0\n\n"
            "Third-Party Open-Source Software Notices:\n"
            "1. PySide6 / Qt for Python — GNU Lesser General Public License v3.0 (LGPLv3)\n"
            "   See THIRD_PARTY_NOTICES.txt in the distribution folder for full license terms.\n"
            "2. shiboken6 — GNU Lesser General Public License v3.0 (LGPLv3)\n"
            "3. Pillow — HPND / MIT-CMU License\n"
            "4. Python Standard Library — Python Software Foundation (PSF) License v2"
        )
        lay.addWidget(txt, 1)

        b_close = QPushButton("Close")
        b_close.setObjectName("slidePrimary")
        b_close.clicked.connect(self.accept)
        lay.addWidget(b_close, alignment=Qt.AlignmentFlag.AlignRight)

class HeaderFooterDialog(QDialog):
    """Configure slide numbers, footer text, and date stamps across slides."""

    def __init__(self, deck: DeckModel, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.deck = deck
        self.applied = False
        self.setWindowTitle("Header & Footer")
        self.resize(440, 260)
        lay = QVBoxLayout(self)

        self.chk_num = QCheckBox("Slide number")
        self.chk_num.setChecked(True)
        self.chk_date = QCheckBox("Date stamp (ISO today)")
        self.chk_skip = QCheckBox("Don't show on title slide")
        self.chk_skip.setChecked(True)
        self.ed_footer = QLineEdit()
        self.ed_footer.setPlaceholderText("E.g.: Confidential • AutoXslide Studio")

        form = QFormLayout()
        form.addRow("", self.chk_num)
        form.addRow("", self.chk_date)
        form.addRow("Footer text:", self.ed_footer)
        form.addRow("", self.chk_skip)
        lay.addLayout(form)
        lay.addStretch(1)

        btns = QHBoxLayout()
        b_ok = QPushButton("Apply to All")
        b_ok.setObjectName("slidePrimary")
        b_ok.clicked.connect(self._apply)
        b_cancel = QPushButton("Cancel")
        b_cancel.clicked.connect(self.reject)
        btns.addStretch(1)
        btns.addWidget(b_cancel)
        btns.addWidget(b_ok)
        lay.addLayout(btns)

    def _apply(self) -> None:
        self.deck.apply_header_footer(
            show_slide_number=self.chk_num.isChecked(),
            footer_text=self.ed_footer.text(),
            show_date=self.chk_date.isChecked(),
            skip_title_slide=self.chk_skip.isChecked(),
        )
        self.applied = True
        self.accept()


class SlideCommentsDialog(QDialog):
    """Add, resolve, and delete review comments on the active slide."""

    def __init__(self, deck: DeckModel, slide_idx: int, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.deck = deck
        self.slide_idx = slide_idx
        self.mutated = False
        self.setWindowTitle(f"Slide {slide_idx + 1} Review Comments")
        self.resize(540, 380)
        lay = QVBoxLayout(self)

        self.lst = QListWidget()
        lay.addWidget(self.lst, 1)

        row_in = QHBoxLayout()
        self.ed_author = QLineEdit("Reviewer")
        self.ed_author.setFixedWidth(110)
        self.ed_text = QLineEdit()
        self.ed_text.setPlaceholderText("Write comment for this slide...")
        b_add = QPushButton("Add Comment")
        b_add.setObjectName("slidePrimary")
        b_add.clicked.connect(self._add)
        row_in.addWidget(self.ed_author)
        row_in.addWidget(self.ed_text, 1)
        row_in.addWidget(b_add)
        lay.addLayout(row_in)

        btns = QHBoxLayout()
        b_res = QPushButton("Resolve Selected")
        b_del = QPushButton("Delete Selected")
        b_close = QPushButton("Close")
        b_res.clicked.connect(self._resolve)
        b_del.clicked.connect(self._delete)
        b_close.clicked.connect(self.accept)
        btns.addWidget(b_res)
        btns.addWidget(b_del)
        btns.addStretch(1)
        btns.addWidget(b_close)
        lay.addLayout(btns)
        self._refresh()

    def _refresh(self) -> None:
        self.lst.clear()
        s = self.deck.slides[self.slide_idx]
        for idx, c in enumerate(s.comments):
            st = "[Resolved] " if c.get("resolved") else ""
            self.lst.addItem(f"{idx + 1}. {st}{c.get('author', 'Reviewer')} ({c.get('time', '')}): {c.get('text', '')}")

    def _add(self) -> None:
        txt = self.ed_text.text().strip()
        if not txt:
            return
        self.deck.push_undo()
        self.deck.slides[self.slide_idx].comments.append({
            "author": self.ed_author.text().strip() or "Reviewer",
            "text": txt,
            "time": datetime.now().strftime("%Y-%m-%d %H:%M"),
            "resolved": False,
        })
        self.ed_text.clear()
        self.deck.is_dirty = True
        self.mutated = True
        self._refresh()

    def _resolve(self) -> None:
        row = self.lst.currentRow()
        cmts = self.deck.slides[self.slide_idx].comments
        if 0 <= row < len(cmts):
            self.deck.push_undo()
            cmts[row]["resolved"] = not bool(cmts[row].get("resolved"))
            self.deck.is_dirty = True
            self.mutated = True
            self._refresh()

    def _delete(self) -> None:
        row = self.lst.currentRow()
        cmts = self.deck.slides[self.slide_idx].comments
        if 0 <= row < len(cmts):
            self.deck.push_undo()
            cmts.pop(row)
            self.deck.is_dirty = True
            self.mutated = True
            self._refresh()


class DeckCompareDialog(QDialog):
    """Compare current presentation against another .pptx / .axslide / .md deck."""

    def __init__(self, deck: DeckModel, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.deck = deck
        self.setWindowTitle("Compare Two Presentations")
        self.resize(680, 440)
        lay = QVBoxLayout(self)

        top = QHBoxLayout()
        self.lbl_file = QLabel("Select a second presentation file to compare slide-by-slide:")
        self.lbl_file.setWordWrap(True)
        b_pick = QPushButton("Choose File...")
        b_pick.setObjectName("slidePrimary")
        b_pick.clicked.connect(self._pick_and_compare)
        top.addWidget(self.lbl_file, 1)
        top.addWidget(b_pick)
        lay.addLayout(top)

        self.tbl = QTableWidget(0, 3)
        self.tbl.setHorizontalHeaderLabels(["Slide", "Status", "Details"])
        self.tbl.horizontalHeader().setStretchLastSection(True)
        lay.addWidget(self.tbl, 1)

        b_close = QPushButton("Close")
        b_close.clicked.connect(self.accept)
        lay.addWidget(b_close, alignment=Qt.AlignmentFlag.AlignRight)

    def _pick_and_compare(self) -> None:
        fp, _ = QFileDialog.getOpenFileName(self, "Compare Presentation", "", "Presentations (*.pptx *.axslide *.json *.md)")
        if not fp:
            return
        try:
            other = open_any_deck_file(fp)
            diffs = self.deck.compare_decks(other)
            self.lbl_file.setText(f"Comparing against: {fp}")
            self.tbl.setRowCount(len(diffs))
            for r, d in enumerate(diffs):
                self.tbl.setItem(r, 0, QTableWidgetItem(d["slide"]))
                self.tbl.setItem(r, 1, QTableWidgetItem(d["status"]))
                self.tbl.setItem(r, 2, QTableWidgetItem(d["detail"]))
        except Exception as ex:
            QMessageBox.warning(self, "Compare Error", str(ex))


class OutlineDeckGeneratorDialog(QDialog):
    """Generate an entire multi-slide themed deck from pasted structured outline text."""

    def __init__(self, theme_id: str = "corporate_coral", parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.generated_deck: Optional[DeckModel] = None
        self.setWindowTitle("Outline-to-Deck Slide Generator")
        self.resize(640, 460)
        lay = QVBoxLayout(self)
        lay.addWidget(QLabel("Paste headings (`# Slide Title`) and bullets (`- point`) below:"))

        self.ed_outline = QPlainTextEdit(
            "# Q1 Strategic Plan\n- Expand enterprise pipeline\n- Launch self-serve analytics\n\n"
            "# Market Opportunity\n- TAM reached $14B (+22% YoY)\n- Underserved mid-market segment\n\n"
            "# 90-Day Roadmap\n- Month 1: Core rollout\n- Month 2: Partner onboarding\n- Month 3: KPI audit"
        )
        lay.addWidget(self.ed_outline, 1)

        row_th = QHBoxLayout()
        row_th.addWidget(QLabel("Theme Preset:"))
        self.cmb_theme = QComboBox()
        for tid, preset in DECK_THEMES.items():
            self.cmb_theme.addItem(preset.name, tid)
        idx = self.cmb_theme.findData(theme_id)
        if idx >= 0:
            self.cmb_theme.setCurrentIndex(idx)
        row_th.addWidget(self.cmb_theme, 1)
        lay.addLayout(row_th)

        btns = QHBoxLayout()
        b_gen = QPushButton("Generate Deck")
        b_gen.setObjectName("slidePrimary")
        b_gen.clicked.connect(self._generate)
        b_cancel = QPushButton("Cancel")
        b_cancel.clicked.connect(self.reject)
        btns.addStretch(1)
        btns.addWidget(b_cancel)
        btns.addWidget(b_gen)
        lay.addLayout(btns)

    def _generate(self) -> None:
        raw = self.ed_outline.toPlainText().strip()
        if not raw:
            return
        self.generated_deck = build_deck_from_outline_text(
            raw, theme_id=str(self.cmb_theme.currentData() or "corporate_coral")
        )
        self.accept()


class AISlideMakerDialog(QDialog):
    """Unlimited / Zero-Credit AI Slide Maker supporting Topic, Notes, & .docx Thesis Grounding."""

    def __init__(
        self,
        cfg: Dict[str, Any],
        theme_id: str = "corporate_coral",
        lang: str = "id",
        preset_topic: str = "",
        preset_style: str = "executive",
        parent: Optional[QWidget] = None,
    ):
        super().__init__(parent)
        self.cfg = cfg
        self.generated_deck: Optional[DeckModel] = None
        self.generation_report: str = ""
        self.setWindowTitle("AI Slide Maker — Unlimited & Zero-Hallucination")
        self.resize(700, 540)
        lay = QVBoxLayout(self)

        # Active Unlimited/Free Engine Banner + Config Button
        bar = QHBoxLayout()
        self.lbl_engine = QLabel()
        self.lbl_engine.setWordWrap(True)
        self.lbl_engine.setStyleSheet("font-weight:700;")
        b_cfg = QPushButton("Switch Unlimited Engine...")
        b_cfg.clicked.connect(self._open_engine_cfg)
        bar.addWidget(self.lbl_engine, 1)
        bar.addWidget(b_cfg)
        lay.addLayout(bar)
        self._refresh_engine_lbl()

        form = QFormLayout()
        self.ed_topic = QLineEdit(preset_topic)
        self.ed_topic.setPlaceholderText("Contoh: Sidang Skripsi Sistem Deteksi Anomali / Q1 Strategy...")

        self.cmb_style = QComboBox()
        for sid, slbl in DECK_MAKER_STYLES:
            self.cmb_style.addItem(slbl, sid)
        idx_s = self.cmb_style.findData(preset_style)
        if idx_s >= 0:
            self.cmb_style.setCurrentIndex(idx_s)

        opt_row = QHBoxLayout()
        self.spn_slides = QSpinBox()
        self.spn_slides.setRange(3, 12)
        self.spn_slides.setValue(6)
        self.spn_slides.setMinimumWidth(78)
        self.cmb_theme = QComboBox()
        for tid, preset in DECK_THEMES.items():
            self.cmb_theme.addItem(preset.name, tid)
        idx_t = self.cmb_theme.findData(theme_id)
        if idx_t >= 0:
            self.cmb_theme.setCurrentIndex(idx_t)
        self.cmb_lang = QComboBox()
        self.cmb_lang.addItem("Indonesia", "id")
        self.cmb_lang.addItem("English", "en")
        idx_l = self.cmb_lang.findData(lang if lang in ("id", "en") else "id")
        if idx_l >= 0:
            self.cmb_lang.setCurrentIndex(idx_l)
        opt_row.addWidget(QLabel("Slides:"))
        opt_row.addWidget(self.spn_slides)
        opt_row.addWidget(QLabel("Theme:"))
        opt_row.addWidget(self.cmb_theme, 1)
        opt_row.addWidget(QLabel("Lang:"))
        opt_row.addWidget(self.cmb_lang)

        ui_tid = str(self.cfg.get("theme") or "obsidian_pro")
        for cmb in (self.cmb_style, self.cmb_theme, self.cmb_lang):
            apply_combo_theme(cmb, ui_tid)

        form.addRow("Topic / Deck Title:", self.ed_topic)
        form.addRow("Deck Blueprint:", self.cmb_style)
        form.addRow("Settings:", opt_row)
        lay.addLayout(form)

        src_hdr = QHBoxLayout()
        src_hdr.addWidget(QLabel("<b>Source Material / Notes / Skripsi Text (Optional — Anti-Hallucination Grounding):</b>"), 1)
        b_imp = QPushButton("Import .docx / .md / .txt...")
        b_imp.clicked.connect(self._import_source_file)
        src_hdr.addWidget(b_imp)
        lay.addLayout(src_hdr)

        self.ed_source = QPlainTextEdit()
        self.ed_source.setPlaceholderText(
            "Tempel isi makalah, BAB Skripsi, catatan kuliah, atau tabel angka (contoh: 'Akurasi: 94.2').\n"
            "Atau biarkan kosong untuk membuat struktur presentasi jujur tanpa mengarang angka palsu."
        )
        lay.addWidget(self.ed_source, 1)

        info_lbl = QLabel(
            "Anti-Hallucination Guarantee: Built-in Unlimited AI bekerja 100% offline tanpa kuota/kredit, "
            "dan hanya membuat grafik dari angka yang benar-benar ada pada Source Material Anda."
        )
        info_lbl.setWordWrap(True)
        info_lbl.setStyleSheet("font-size:8.5pt; opacity:0.85;")
        lay.addWidget(info_lbl)

        self.lbl_plan = QLabel("")
        self.lbl_plan.setWordWrap(True)
        self.lbl_plan.setVisible(False)
        self.lbl_plan.setStyleSheet("font-size:8.5pt; padding:6px; border:1px solid rgba(128,128,128,0.35); border-radius:6px;")
        lay.addWidget(self.lbl_plan)

        btns = QHBoxLayout()
        b_prev = QPushButton("Preview Slide Plan")
        b_prev.clicked.connect(self._preview_plan)
        b_cancel = QPushButton("Cancel")
        b_cancel.clicked.connect(self.reject)
        b_gen = QPushButton("Generate AI Slide Deck")
        b_gen.setObjectName("slidePrimary")
        b_gen.clicked.connect(self._generate)
        btns.addWidget(b_prev)
        btns.addStretch(1)
        btns.addWidget(b_cancel)
        btns.addWidget(b_gen)
        lay.addLayout(btns)

    def _refresh_engine_lbl(self) -> None:
        prov = str(self.cfg.get("ai_provider") or "local").lower()
        info = PROVIDER_INFO.get(prov, PROVIDER_INFO["local"])
        mod = str(self.cfg.get(f"{prov}_model") or info["default_model"])
        self.lbl_engine.setText(f"Active AI Engine: {info['label']} ({mod})")

    def _open_engine_cfg(self) -> None:
        dlg = AiEngineDialog(self.cfg, self)
        if dlg.exec() == QDialog.DialogCode.Accepted:
            self._refresh_engine_lbl()

    def _import_source_file(self) -> None:
        fp, _ = QFileDialog.getOpenFileName(
            self, "Import Source Text / Word Thesis", "", "Documents (*.docx *.md *.txt *.csv)"
        )
        if not fp:
            return
        try:
            txt = extract_source_text_from_file(fp)
            self.ed_source.setPlainText(txt[:25000])
            if not self.ed_topic.text().strip():
                import os as _os
                self.ed_topic.setText(_os.path.splitext(_os.path.basename(fp))[0].replace("_", " "))
        except Exception as ex:
            QMessageBox.warning(self, "Import Source Error", str(ex))

    def _preview_plan(self) -> None:
        topic = self.ed_topic.text().strip() or "Presentasi Dari Materi Sumber"
        src = self.ed_source.toPlainText().strip()
        specs = _synthesize_grounded_offline_specs(
            topic=topic,
            source_text=src,
            deck_style=str(self.cmb_style.currentData() or "executive"),
            slide_count=self.spn_slides.value(),
            lang=str(self.cmb_lang.currentData() or "id"),
        )
        lines = []
        for idx, sp in enumerate(specs, 1):
            lt = str(sp.get("layout") or "title_content")
            extras = []
            if sp.get("chart"):
                extras.append("Chart")
            if sp.get("table_data"):
                extras.append("Table")
            ex_txt = f" + {'/'.join(extras)}" if extras else ""
            lines.append(f"{idx}. [{lt}{ex_txt}] {sp.get('title', '')}")
        self.lbl_plan.setText("\n".join(lines))
        self.lbl_plan.setVisible(True)

    def _generate(self) -> None:
        topic = self.ed_topic.text().strip()
        src = self.ed_source.toPlainText().strip()
        if not topic and not src:
            QMessageBox.warning(self, "AI Slide Maker", "Enter a presentation topic or paste/import source text first.")
            return
        deck, report = generate_ai_slide_deck(
            topic=topic or "Presentasi Dari Materi Sumber",
            source_text=src,
            deck_style=str(self.cmb_style.currentData() or "executive"),
            slide_count=self.spn_slides.value(),
            theme_id=str(self.cmb_theme.currentData() or "corporate_coral"),
            lang=str(self.cmb_lang.currentData() or "id"),
            cfg=self.cfg,
        )
        self.generated_deck = deck
        self.generation_report = report
        self.accept()


class WordCountStatsDialog(QDialog):
    """Display comprehensive presentation statistics (Review -> Word Count & Stats)."""

    def __init__(self, deck: DeckModel, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setWindowTitle("Presentation Word Count & Statistics")
        self.resize(440, 320)
        lay = QVBoxLayout(self)
        st = deck.get_deck_statistics()
        txt = QPlainTextEdit()
        txt.setReadOnly(True)
        txt.setPlainText(
            f"Presentation Title : {deck.title}\n"
            f"Aspect Ratio       : {deck.aspect} ({deck.slide_w:.0f} x {deck.slide_h:.0f} pt)\n"
            f"Theme Preset       : {deck.theme.name}\n\n"
            f"Total Slides       : {st['slides']}\n"
            f"Hidden Slides      : {st['hidden_slides']}\n"
            f"Slide Text Words   : {st['words']}\n"
            f"Speaker Notes Words: {st['notes_words']}\n"
            f"Shapes & Text Boxes: {st['shapes_and_text']}\n"
            f"Tables             : {st['tables']}\n"
            f"Charts             : {st['charts']}\n"
            f"Embedded Images    : {st['images']}\n"
            f"Review Comments    : {st['comments']}\n"
            f"Rehearsed Duration : {st['rehearsed_sec']} sec"
        )
        lay.addWidget(txt, 1)
        b_close = QPushButton("Close")
        b_close.setObjectName("slidePrimary")
        b_close.clicked.connect(self.accept)
        lay.addWidget(b_close, alignment=Qt.AlignmentFlag.AlignRight)

class ShortcutsDialog(QDialog):
    """Reference guide for Editor & Slideshow Presenter shortcuts."""

    def __init__(self, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setWindowTitle("AutoXslide Keyboard Shortcuts")
        self.resize(520, 400)
        lay = QVBoxLayout(self)
        txt = QPlainTextEdit()
        txt.setReadOnly(True)
        txt.setPlainText(
            "EDITOR SHORTCUTS\n"
            "  Ctrl + S        Save Presentation (.pptx)\n"
            "  Ctrl + Z / Y    Undo / Redo\n"
            "  Ctrl + M        Insert New Slide\n"
            "  Ctrl + D        Duplicate Selected Element\n"
            "  Ctrl + F / H    Find & Replace\n"
            "  F5              Start Slide Show from Beginning\n"
            "  Shift + F5      Start Slide Show from Current Slide\n"
            "  F11             Toggle Fullscreen Studio\n"
            "  Double-Click    Edit Text / Table / Chart Data Inline\n"
            "  Arrow Keys      Nudge Element (Hold Shift for faster step)\n"
            "  Delete          Remove Selected Element\n\n"
            "SLIDESHOW PRESENTER SHORTCUTS\n"
            "  Right / Space   Next Slide\n"
            "  Left / Backsp   Previous Slide\n"
            "  L               Toggle Laser Pointer\n"
            "  P               Toggle Live Ink Pen\n"
            "  E               Clear Live Ink Annotations\n"
            "  B / W           Blackout / Whiteout Screen\n"
            "  Esc             Exit Slide Show"
        )
        lay.addWidget(txt, 1)
        b_close = QPushButton("Close")
        b_close.setObjectName("slidePrimary")
        b_close.clicked.connect(self.accept)
        lay.addWidget(b_close, alignment=Qt.AlignmentFlag.AlignRight)


class SlideMasterDialog(QDialog):
    """Edit Slide Master branding, accent bar position, and typography pair across slides."""

    def __init__(self, deck: DeckModel, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.deck = deck
        self.applied = False
        self.setWindowTitle("Slide Master Studio")
        self.resize(460, 290)
        lay = QVBoxLayout(self)
        form = QFormLayout()

        mc = dict(deck.master_config or {})
        self.cmb_accent = QComboBox()
        for pos, lbl in [("top", "Top Accent Stripe"), ("left", "Left Sidebar Stripe"), ("bottom", "Bottom Stripe"), ("none", "No Master Accent")]:
            self.cmb_accent.addItem(lbl, pos)
        idx = self.cmb_accent.findData(str(mc.get("accent_pos") or "top"))
        if idx >= 0:
            self.cmb_accent.setCurrentIndex(idx)

        self.ed_badge = QLineEdit(str(mc.get("header_badge") or ""))
        self.ed_badge.setPlaceholderText("E.g.: CONFIDENTIAL / Q4 2026")
        self.cmb_fh = QComboBox()
        self.cmb_fh.addItems(["Segoe UI", "Inter", "Arial", "Calibri", "Georgia", "Consolas"])
        self.cmb_fh.setCurrentText(str(mc.get("font_heading") or deck.theme.font_heading))
        self.cmb_fb = QComboBox()
        self.cmb_fb.addItems(["Segoe UI", "Inter", "Arial", "Calibri", "Georgia", "Consolas"])
        self.cmb_fb.setCurrentText(str(mc.get("font_body") or deck.theme.font_body))

        form.addRow("Master Accent Position:", self.cmb_accent)
        form.addRow("Corner Brand Badge:", self.ed_badge)
        form.addRow("Heading Font:", self.cmb_fh)
        form.addRow("Body Font:", self.cmb_fb)
        lay.addLayout(form)

        btns = QHBoxLayout()
        b_ok = QPushButton("Apply Master to All Slides")
        b_ok.setObjectName("slidePrimary")
        b_ok.clicked.connect(self._apply)
        b_cancel = QPushButton("Cancel")
        b_cancel.clicked.connect(self.reject)
        btns.addStretch(1)
        btns.addWidget(b_cancel)
        btns.addWidget(b_ok)
        lay.addLayout(btns)

    def _apply(self) -> None:
        self.deck.apply_master_config({
            "accent_pos": str(self.cmb_accent.currentData() or "top"),
            "header_badge": self.ed_badge.text().strip(),
            "font_heading": self.cmb_fh.currentText(),
            "font_body": self.cmb_fb.currentText(),
        })
        self.applied = True
        self.accept()


class InsertLinkDialog(QDialog):
    """Assign an interactive slide jump (`slide:N`) or web URL hyperlink to selected element."""

    def __init__(self, deck: DeckModel, el: SlideElement, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.el = el
        self.applied = False
        self.setWindowTitle("Insert / Edit Action Hyperlink")
        self.resize(460, 220)
        lay = QVBoxLayout(self)
        form = QFormLayout()

        self.cmb_slide = QComboBox()
        self.cmb_slide.addItem("-- External URL Below --", "")
        for i, s in enumerate(deck.slides, start=1):
            self.cmb_slide.addItem(f"Jump to Slide {i}: {s.title}", f"slide:{i}")

        self.ed_url = QLineEdit(str(el.link_target or ""))
        self.ed_url.setPlaceholderText("https://example.com  OR  slide:3")
        self.cmb_slide.currentIndexChanged.connect(
            lambda: self.ed_url.setText(str(self.cmb_slide.currentData() or self.ed_url.text()))
        )

        form.addRow("Jump to Slide:", self.cmb_slide)
        form.addRow("Target URI / Action:", self.ed_url)
        lay.addLayout(form)

        btns = QHBoxLayout()
        b_clr = QPushButton("Remove Link")
        b_clr.clicked.connect(self._clear)
        b_ok = QPushButton("Save Link")
        b_ok.setObjectName("slidePrimary")
        b_ok.clicked.connect(self._save)
        b_cancel = QPushButton("Cancel")
        b_cancel.clicked.connect(self.reject)
        btns.addWidget(b_clr)
        btns.addStretch(1)
        btns.addWidget(b_cancel)
        btns.addWidget(b_ok)
        lay.addLayout(btns)

    def _clear(self) -> None:
        self.el.link_target = ""
        self.applied = True
        self.accept()

    def _save(self) -> None:
        self.el.link_target = self.ed_url.text().strip()
        self.applied = True
        self.accept()


class SymbolEquationDialog(QDialog):
    """Insert math equations & Unicode symbols cleanly into slide text."""

    TEMPLATES = [
        ("Quadratic Formula", "x = (-b ± √(b² - 4ac)) / 2a"),
        ("CAGR Growth", "CAGR = (EV / BV)^(1/n) - 1"),
        ("Net Present Value", "NPV = Σ [ CFₜ / (1 + r)ᵗ ] - C₀"),
        ("Variance / Sigma", "σ² = Σ(xᵢ - μ)² / N"),
        ("ROI Percentage", "ROI = ((Gain - Cost) / Cost) × 100%"),
        ("Greek & Ops", "α  β  γ  Δ  Σ  π  μ  σ  ≤  ≥  ≠  ≈  ±  ×  ÷  →"),
    ]

    def __init__(self, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.chosen_text = ""
        self.setWindowTitle("Equation & Math Symbols")
        self.resize(480, 310)
        lay = QVBoxLayout(self)
        lay.addWidget(QLabel("Select an equation or symbol set to insert onto the active slide:"))
        grid = QGridLayout()
        for idx, (lbl, expr) in enumerate(self.TEMPLATES):
            b = QPushButton(f"{lbl}:  {expr}")
            b.clicked.connect(lambda _=False, txt=expr: self._pick(txt))
            grid.addWidget(b, idx, 0)
        lay.addLayout(grid)
        b_close = QPushButton("Cancel")
        b_close.clicked.connect(self.reject)
        lay.addWidget(b_close, alignment=Qt.AlignmentFlag.AlignRight)

    def _pick(self, txt: str) -> None:
        self.chosen_text = txt
        self.accept()


class CustomSlideSizeDialog(QDialog):
    """Configure custom slide dimensions (W x H inches or presets)."""

    def __init__(self, deck: DeckModel, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.deck = deck
        self.applied = False
        self.setWindowTitle("Slide Size & Orientation")
        self.resize(420, 230)
        lay = QVBoxLayout(self)
        form = QFormLayout()

        self.cmb_preset = QComboBox()
        self.cmb_preset.addItem("Widescreen 16:9 (13.33 x 7.50 in)", (960.0, 540.0))
        self.cmb_preset.addItem("Standard 4:3 (10.00 x 7.50 in)", (720.0, 540.0))
        self.cmb_preset.addItem("Portrait Slide (7.50 x 10.00 in)", (540.0, 720.0))
        self.cmb_preset.addItem("A4 Landscape (11.69 x 8.27 in)", (842.0, 595.0))
        self.cmb_preset.currentIndexChanged.connect(self._on_preset)

        self.spn_w = QDoubleSpinBox()
        self.spn_w.setRange(360.0, 2400.0)
        self.spn_w.setValue(deck.slide_w)
        self.spn_h = QDoubleSpinBox()
        self.spn_h.setRange(270.0, 1800.0)
        self.spn_h.setValue(deck.slide_h)

        form.addRow("Preset Size:", self.cmb_preset)
        form.addRow("Width (pt):", self.spn_w)
        form.addRow("Height (pt):", self.spn_h)
        lay.addLayout(form)

        btns = QHBoxLayout()
        b_ok = QPushButton("Apply Slide Size")
        b_ok.setObjectName("slidePrimary")
        b_ok.clicked.connect(self._apply)
        b_cancel = QPushButton("Cancel")
        b_cancel.clicked.connect(self.reject)
        btns.addStretch(1)
        btns.addWidget(b_cancel)
        btns.addWidget(b_ok)
        lay.addLayout(btns)

    def _on_preset(self) -> None:
        sz = self.cmb_preset.currentData()
        if sz:
            self.spn_w.setValue(sz[0])
            self.spn_h.setValue(sz[1])

    def _apply(self) -> None:
        self.deck.set_custom_slide_size(self.spn_w.value(), self.spn_h.value())
        self.applied = True
        self.accept()


class ReplaceFontDialog(QDialog):
    """Replace one font family across the entire presentation (Home -> Replace Fonts)."""

    def __init__(self, deck: DeckModel, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.deck = deck
        self.count = 0
        self.setWindowTitle("Replace Fonts Across Deck")
        self.resize(400, 180)
        lay = QVBoxLayout(self)
        form = QFormLayout()
        fonts = sorted({el.font_family for s in deck.slides for el in s.elements if el.font_family} | {"Segoe UI", "Inter", "Arial", "Calibri", "Georgia", "Consolas"})
        self.cmb_old = QComboBox()
        self.cmb_old.addItems(fonts)
        self.cmb_new = QComboBox()
        self.cmb_new.addItems(["Segoe UI", "Inter", "Arial", "Calibri", "Georgia", "Consolas"])
        form.addRow("Replace Font:", self.cmb_old)
        form.addRow("With Font:", self.cmb_new)
        lay.addLayout(form)

        btns = QHBoxLayout()
        b_ok = QPushButton("Replace All")
        b_ok.setObjectName("slidePrimary")
        b_ok.clicked.connect(self._run)
        b_close = QPushButton("Close")
        b_close.clicked.connect(self.accept)
        btns.addStretch(1)
        btns.addWidget(b_close)
        btns.addWidget(b_ok)
        lay.addLayout(btns)

    def _run(self) -> None:
        n = self.deck.replace_font_in_deck(self.cmb_old.currentText(), self.cmb_new.currentText())
        self.count += n
        QMessageBox.information(self, "Replace Fonts", f"Updated {n} element(s).")


class SectionManagerDialog(QDialog):
    """Assign and organize Slide Section names cleanly across the deck."""

    def __init__(self, deck: DeckModel, slide_idx: int, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.deck = deck
        self.slide_idx = slide_idx
        self.applied = False
        self.setWindowTitle("Manage Slide Sections")
        self.resize(460, 320)
        lay = QVBoxLayout(self)
        self.lst = QListWidget()
        lay.addWidget(self.lst, 1)

        row = QHBoxLayout()
        cur_sec = deck.slides[slide_idx].section_name if 0 <= slide_idx < len(deck.slides) else ""
        self.ed_sec = QLineEdit(cur_sec)
        self.ed_sec.setPlaceholderText(f"Section label starting at Slide {slide_idx + 1}...")
        b_set = QPushButton("Set Section Here")
        b_set.setObjectName("slidePrimary")
        b_set.clicked.connect(self._set_sec)
        row.addWidget(self.ed_sec, 1)
        row.addWidget(b_set)
        lay.addLayout(row)

        b_close = QPushButton("Close")
        b_close.clicked.connect(self.accept)
        lay.addWidget(b_close, alignment=Qt.AlignmentFlag.AlignRight)
        self._refresh()

    def _refresh(self) -> None:
        self.lst.clear()
        for i, s in enumerate(self.deck.slides, start=1):
            sec = f"[{s.section_name}] " if s.section_name else ""
            self.lst.addItem(f"Slide {i}: {sec}{s.title}")

    def _set_sec(self) -> None:
        if 0 <= self.slide_idx < len(self.deck.slides):
            self.deck.push_undo()
            self.deck.slides[self.slide_idx].section_name = self.ed_sec.text().strip()
            self.deck.is_dirty = True
            self.applied = True
            self._refresh()


def extract_image_palette(image_b64: str, max_colors: int = 5) -> List[str]:
    """Quantizes an embedded base64 image into up to `max_colors` dominant hex swatches."""
    import base64
    from PySide6.QtGui import QImage
    raw = base64.b64decode(image_b64) if image_b64 else b""
    if not raw:
        return []
    img = QImage.fromData(raw)
    if img.isNull():
        return []
    tiny = img.scaled(24, 24, Qt.AspectRatioMode.IgnoreAspectRatio, Qt.TransformationMode.SmoothTransformation)
    buckets: Dict[Tuple[int, int, int], int] = {}
    for y in range(tiny.height()):
        for x in range(tiny.width()):
            c = tiny.pixelColor(x, y)
            if c.alpha() < 80:
                continue
            qr = min(240, (c.red() // 24) * 24)
            qg = min(240, (c.green() // 24) * 24)
            qb = min(240, (c.blue() // 24) * 24)
            buckets[(qr, qg, qb)] = buckets.get((qr, qg, qb), 0) + 1
    ranked = sorted(buckets.items(), key=lambda kv: -kv[1])
    out: List[str] = []
    for (r, g, b), _ in ranked:
        hx = f"#{r:02X}{g:02X}{b:02X}"
        if all(sum(abs(int(hx[i:i+2], 16) - int(ex[i:i+2], 16)) for i in (1, 3, 5)) > 48 for ex in out):
            out.append(hx)
        if len(out) >= max_colors:
            break
    return out


class ImagePaletteDialog(QDialog):
    """Extract dominant palette from selected image & apply to slide theme accents/background."""

    paletteApplied = Signal(str, str)  # bg_hex, accent_hex

    def __init__(self, image_b64: str, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setWindowTitle("Image Color Palette Extractor")
        self.resize(420, 220)
        self.swatches = extract_image_palette(image_b64, max_colors=5) or ["#1E293B", "#2563EB", "#10B981"]
        lay = QVBoxLayout(self)
        lay.addWidget(QLabel("Dominant colors detected in selected image:"))
        row = QHBoxLayout()
        for hx in self.swatches:
            lbl = QLabel(hx)
            lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
            r, g, b = int(hx[1:3], 16), int(hx[3:5], 16), int(hx[5:7], 16)
            fg = "#0F172A" if (0.299 * r + 0.587 * g + 0.114 * b) > 150 else "#FFFFFF"
            lbl.setFixedSize(72, 52)
            lbl.setStyleSheet(f"background:{hx}; color:{fg}; font-weight:700; border-radius:6px;")
            row.addWidget(lbl)
        lay.addLayout(row)

        btns = QHBoxLayout()
        b_apply = QPushButton("Apply Swatch to Active Slide")
        b_apply.setObjectName("slidePrimary")
        b_cls = QPushButton("Close")
        b_apply.clicked.connect(lambda: (self.paletteApplied.emit(self.swatches[0], self.swatches[1 % len(self.swatches)]), self.accept()))
        b_cls.clicked.connect(self.reject)
        btns.addStretch(1)
        btns.addWidget(b_cls)
        btns.addWidget(b_apply)
        lay.addLayout(btns)


class RehearsalTimingsDialog(QDialog):
    """Summarizes per-slide rehearsed speaking timings and pacing shares."""

    timingsReset = Signal()

    def __init__(self, deck: DeckModel, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.deck = deck
        self.setWindowTitle("Rehearsal Timings Report")
        self.resize(540, 340)
        lay = QVBoxLayout(self)

        total = sum(max(0.0, float(s.rehearsed_sec or 0.0)) for s in deck.slides)
        lbl = QLabel(f"<b>Total Rehearsed Time:</b> {total:.1f}s across {len(deck.slides)} slide(s)")
        lay.addWidget(lbl)

        tbl = QTableWidget(len(deck.slides), 4)
        tbl.setHorizontalHeaderLabels(["Slide #", "Title", "Rehearsed (s)", "Share (%)"])
        tbl.horizontalHeader().setStretchLastSection(True)
        for i, s in enumerate(deck.slides):
            sec = max(0.0, float(s.rehearsed_sec or 0.0))
            pct = (sec / total * 100.0) if total > 0 else 0.0
            tbl.setItem(i, 0, QTableWidgetItem(str(i + 1)))
            tbl.setItem(i, 1, QTableWidgetItem(s.title))
            tbl.setItem(i, 2, QTableWidgetItem(f"{sec:.1f}s"))
            tbl.setItem(i, 3, QTableWidgetItem(f"{pct:.1f}%"))
        lay.addWidget(tbl, 1)

        btns = QHBoxLayout()
        b_rst = QPushButton("Reset All Timings")
        b_cls = QPushButton("Close")
        b_rst.clicked.connect(self._reset)
        b_cls.clicked.connect(self.accept)
        btns.addWidget(b_rst)
        btns.addStretch(1)
        btns.addWidget(b_cls)
        lay.addLayout(btns)

    def _reset(self) -> None:
        self.deck.push_undo()
        for s in self.deck.slides:
            s.rehearsed_sec = 0.0
        self.deck.is_dirty = True
        self.timingsReset.emit()
        self.accept()
