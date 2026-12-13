"""
AutoXsheet Docked Right Task Pane (Zero Emojis, Fluent Design):
1. Automate: 1-Click Table Automation, Contextual Suggestions, NLP Search, Guided Visual Builder
2. AI Assistant: Offline Grounded AI + Ollama, Gemini, DeepSeek, Copilot, OpenAI & MCP
3. Inspect: Formula Dissector & Dependency Audit + Multi-Language Code Transpiler
4. Export: Business Rules & Multi-Language Code / Blueprint Exporter
"""

from __future__ import annotations
import copy
import re
import uuid
from typing import Any, Dict, List, Optional, Tuple
from PySide6.QtCore import Qt, QSize, QTimer, Signal
from PySide6.QtGui import QFont
from PySide6.QtWidgets import (
    QApplication, QCheckBox, QComboBox, QDialog, QFileDialog, QFormLayout, QFrame, QGridLayout, QGroupBox,
    QHBoxLayout, QLabel, QLineEdit, QListWidget, QListWidgetItem, QMessageBox,
    QPushButton, QScrollArea, QSizePolicy, QTabWidget, QTextEdit, QToolButton,
    QTreeWidget, QTreeWidgetItem, QVBoxLayout, QWidget
)
from openpyxl.utils import get_column_letter

from engine.ai_assistant import (
    AI_PERSONAS, AI_PROVIDER_PRESETS, DEFAULT_PERSONA_ID, EXCEL_JOB_SKILLS,
    AssistantReply, ask_ai_provider, fetch_provider_models, list_ollama_models,
)
from engine.portable_config import load_portable_config, save_portable_config
from engine.auto_formula import (
    AutoSuggestion, natural_goal_to_suggestions, suggest_formulas_for_cell
)
from engine.code_transpiler import PROGRAM_LANGUAGES, export_workbook_code, transpile_formula
from engine.formula_kb import FUNCTION_KB, FunctionSpec, dissect_formula
from engine.formula_parser import parse_formula
from engine.i18n import explain_ast_lang, tr
from engine.intent_builder import build_formula_from_spec, search_intents
from .excel_icons import make_excel_icon
from .excel_styles import is_dark_theme, resolve_theme_key


class AutomationTaskPane(QWidget):
    """AutoXsheet Fluent Task Pane for Formula Automation, Skills & Multi-Provider AI."""

    insertFormulaRequested = Signal(str, bool)  # (formula, fill_all_rows)
    smartFillRequested = Signal()
    batchActionRequested = Signal(str)
    jumpToCellRequested = Signal(str, str)      # (sheet, coord)
    pickModeChanged = Signal(bool)
    closedRequested = Signal()

    def __init__(self, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setObjectName("AutomationTaskPane")
        self.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)
        self.setMinimumWidth(350)
        self.setMaximumWidth(580)

        self._model = None
        self._sheet: str = "Sheet1"
        self._row: int = 1
        self._col: int = 1
        self._lang: str = "id"
        self._current_spec: Optional[FunctionSpec] = None
        self._builder_inputs: List[QLineEdit] = []
        self._picker_buttons: List[QToolButton] = []
        self._active_pick_idx: Optional[int] = None
        self._on_dark: bool = True

        root = QVBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)

        hdr = QWidget()
        hdr.setObjectName("PaneHeader")
        hdr.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)
        hl = QHBoxLayout(hdr)
        hl.setContentsMargins(12, 8, 8, 8)
        title_box = QVBoxLayout()
        title_box.setSpacing(2)
        title_row = QHBoxLayout()
        title_row.setContentsMargins(0, 0, 0, 0)
        title_row.setSpacing(6)
        self.lbl_pane_title = QLabel("Asisten Rumus & AI")
        self.lbl_pane_title.setObjectName("PaneTitleLabel")
        self.lbl_pane_title.setFont(QFont("Segoe UI", 11, QFont.Weight.Bold))
        badge_pro = QLabel("PRO")
        badge_pro.setObjectName("PaneProBadge")
        badge_pro.setAlignment(Qt.AlignmentFlag.AlignCenter)
        title_row.addWidget(self.lbl_pane_title)
        title_row.addWidget(badge_pro)
        title_row.addStretch()
        self.lbl_target_cell = QLabel("Sel Aktif: Sheet1!A1")
        self.lbl_target_cell.setObjectName("PaneMutedLabel")
        title_box.addLayout(title_row)
        title_box.addWidget(self.lbl_target_cell)
        hl.addLayout(title_box, 1)

        btn_close = QToolButton()
        btn_close.setObjectName("PaneCloseBtn")
        btn_close.setText("X")
        btn_close.setToolTip("Tutup Panel")
        btn_close.clicked.connect(self.closedRequested.emit)
        hl.addWidget(btn_close)
        root.addWidget(hdr)

        self.tabs = QTabWidget()
        root.addWidget(self.tabs, 1)
        self.tabs.addTab(self._build_auto_tab(), "Otomatis")
        self.tabs.addTab(self._build_ai_tab(), "AI Assistant")
        self.tabs.addTab(self._build_audit_tab(), "Bedah Sel")
        self.tabs.addTab(self._build_rules_export_tab(), "Export")

        self._refresh_intent_list("")
        if self.list_intents.count() > 0:
            self.list_intents.setCurrentRow(0)

    # ------------------------------------------------------------------
    # TAB 1: ZERO-FORMULA SMART BUILDER
    # ------------------------------------------------------------------
    def _build_auto_tab(self) -> QWidget:
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        scroll.setFrameShape(QFrame.Shape.NoFrame)

        w = QWidget()
        lay = QVBoxLayout(w)
        lay.setContentsMargins(10, 8, 10, 10)
        lay.setSpacing(8)

        # Quick 1-click Sheet Automation Strip (fits cleanly inside narrow panes without clipping)
        self.grp_batch = QGroupBox("Automasi Tabel 1-Klik")
        bl = QGridLayout(self.grp_batch)
        bl.setContentsMargins(6, 6, 6, 6)
        bl.setSpacing(5)
        self._batch_buttons: List[Tuple[str, QPushButton]] = []
        for idx, (lbl, key, act, tip) in enumerate([
            ("+ Baris Total", "btn_total_row", "auto_total_row", "Otomatis tambah baris TOTAL + =SUM(...) di bawah tabel"),
            ("Anti-Error", "btn_anti_err", "protect_all_iferror", "Lindungi semua rumus di sheet ini dengan IFERROR"),
            ("Rapikan", "btn_tidy", "auto_format_table", "Beri header hijau, border, dan format angka otomatis"),
        ]):
            b = QPushButton(lbl)
            b.setProperty("excelSecondary", True)
            b.setToolTip(tip)
            b.setMinimumWidth(0)
            b.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
            b.setStyleSheet("padding: 5px 6px; font-size: 11px;")
            b.clicked.connect(lambda _=False, a=act: self.batchActionRequested.emit(a))
            bl.addWidget(b, 0, idx)
            self._batch_buttons.append((key, b))
        lay.addWidget(self.grp_batch)

        # Contextual 1-Click Suggestions (right near top for instant visibility!)
        self.grp_suggest = QGroupBox("Saran Rumus Otomatis untuk Sel Ini")
        self.grp_suggest.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Minimum)
        self.suggest_lay = QVBoxLayout(self.grp_suggest)
        self.suggest_lay.setSizeConstraint(QVBoxLayout.SizeConstraint.SetMinAndMaxSize)
        self.suggest_lay.setSpacing(6)
        lay.addWidget(self.grp_suggest)

        # Natural Goal Search + NLP Synthesis
        self.grp_goal = QGroupBox("Ketik Keinginan Anda (Bahasa Sehari-hari)")
        gl = QVBoxLayout(self.grp_goal)
        gl.setSpacing(6)

        srow = QHBoxLayout()
        self.txt_intent_search = QLineEdit()
        self.txt_intent_search.setPlaceholderText("Contoh: 'kalikan qty dan harga', 'jika vip diskon 10%'...")
        self.txt_intent_search.textChanged.connect(self._on_search_changed)
        srow.addWidget(self.txt_intent_search, 1)

        self.cmb_category = QComboBox()
        for cat_id, cat_lbl in [
            ("all", "Semua"),
            ("Logika", "Logika"),
            ("Pencarian", "Pencarian"),
            ("Rekap & Hitung", "Rekap & Hitung"),
            ("Teks", "Teks"),
            ("Tanggal & Waktu", "Tanggal & Waktu"),
            ("Keuangan", "Keuangan"),
            ("Dynamic Array", "Dynamic Array"),
        ]:
            self.cmb_category.addItem(cat_lbl, cat_id)
        self.cmb_category.setFixedWidth(112)
        self.cmb_category.currentIndexChanged.connect(lambda: self._refresh_intent_list(self.txt_intent_search.text()))
        srow.addWidget(self.cmb_category)
        gl.addLayout(srow)

        chips_row = QGridLayout()
        chips_row.setSpacing(4)
        self._ex_chips: List[Tuple[str, QPushButton]] = []
        for idx, (ckey, chip_txt) in enumerate([
            ("chip_ex_1", "kalikan qty && harga"),
            ("chip_ex_2", "jika vip diskon 10%"),
            ("chip_ex_3", "total jika vip"),
        ]):
            cb = QPushButton(chip_txt)
            cb.setProperty("chipBtn", True)
            cb.setMinimumWidth(0)
            cb.clicked.connect(lambda _=False, btn=cb: self.txt_intent_search.setText(btn.text().replace("&&", "&")))
            chips_row.addWidget(cb, idx // 2, idx % 2)
            self._ex_chips.append((ckey, cb))
        gl.addLayout(chips_row)

        self.list_intents = QListWidget()
        self.list_intents.setMaximumHeight(115)
        self.list_intents.setAlternatingRowColors(True)
        self.list_intents.currentItemChanged.connect(self._on_intent_selected)
        gl.addWidget(self.list_intents)
        lay.addWidget(self.grp_goal)

        # Visual Parameter Form
        self.grp_form = QGroupBox("Isi Parameter (Klik Pick lalu klik sel di sheet)")
        fl_outer = QVBoxLayout(self.grp_form)
        self.lbl_builder_title = QLabel("")
        self.lbl_builder_title.setObjectName("PaneTitleLabel")
        self.lbl_builder_title.setFont(QFont("Segoe UI", 10, QFont.Weight.Bold))
        self.lbl_builder_title.setWordWrap(True)
        self.lbl_builder_title.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Minimum)
        self.lbl_builder_desc = QLabel("")
        self.lbl_builder_desc.setObjectName("PaneMutedLabel")
        self.lbl_builder_desc.setWordWrap(True)
        self.lbl_builder_desc.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Minimum)
        fl_outer.addWidget(self.lbl_builder_title)
        fl_outer.addWidget(self.lbl_builder_desc)

        self.form_container = QWidget()
        self.form_layout = QFormLayout(self.form_container)
        self.form_layout.setFieldGrowthPolicy(QFormLayout.FieldGrowthPolicy.ExpandingFieldsGrow)
        self.form_layout.setContentsMargins(0, 4, 0, 4)
        self.form_layout.setSpacing(6)
        fl_outer.addWidget(self.form_container)

        self.txt_built_formula = QLineEdit()
        self.txt_built_formula.setObjectName("PaneFormulaPreview")
        self.txt_built_formula.setReadOnly(True)
        self.txt_built_formula.setFont(QFont("Consolas", 10, QFont.Weight.Bold))
        fl_outer.addWidget(self.txt_built_formula)

        self.lbl_built_explain = QLabel("")
        self.lbl_built_explain.setObjectName("PaneExplainPill")
        self.lbl_built_explain.setWordWrap(True)
        self.lbl_built_explain.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Minimum)
        fl_outer.addWidget(self.lbl_built_explain)

        brow = QHBoxLayout()
        self.btn_insert_cell = QPushButton("Sisipkan ke Sel Aktif")
        self.btn_insert_cell.setProperty("excelPrimary", True)
        self.btn_insert_cell.clicked.connect(lambda: self._apply_built_formula(fill_all=False))
        self.btn_fill_rows = QPushButton("+ Isi Semua Baris")
        self.btn_fill_rows.setProperty("excelSecondary", True)
        self.btn_fill_rows.setToolTip("Sisipkan rumus ke sel aktif lalu salin otomatis ke seluruh baris tabel di bawah")
        self.btn_fill_rows.clicked.connect(lambda: self._apply_built_formula(fill_all=True))
        brow.addWidget(self.btn_insert_cell, 1)
        brow.addWidget(self.btn_fill_rows)
        fl_outer.addLayout(brow)

        lay.addWidget(self.grp_form)
        lay.addStretch()

        scroll.setWidget(w)
        return scroll

    # ------------------------------------------------------------------
    # TAB 2: FREE AI ASSISTANT (OFFLINE LOCAL + OPTIONAL OLLAMA / MULTI-API)
    # ------------------------------------------------------------------
    def _build_ai_tab(self) -> QWidget:
        w = QWidget()
        lay = QVBoxLayout(w)
        lay.setContentsMargins(8, 8, 8, 8)
        lay.setSpacing(6)

        # Compact Config Pill Bar + Collapsible Drawer (keeps chat viewport roomy on all DPIs)
        self.summary_bar = QFrame()
        self.summary_bar.setObjectName("AiConfigSummaryBar")
        self.summary_bar.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
        sbl = QVBoxLayout(self.summary_bar)
        sbl.setContentsMargins(8, 5, 8, 5)
        sbl.setSpacing(0)

        pill_row = QHBoxLayout()
        pill_row.setSpacing(6)
        self.lbl_ollama_status = QLabel("● Built-in Free AI • Auto Router • To the Point")
        self.lbl_ollama_status.setObjectName("PaneMutedLabel")
        self.lbl_ollama_status.setWordWrap(False)
        self.lbl_ollama_status.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Fixed)
        self.lbl_ollama_status.setMinimumHeight(22)
        pill_row.addWidget(self.lbl_ollama_status, 1)

        self.btn_toggle_config = QPushButton("Atur")
        self.btn_toggle_config.setCheckable(True)
        self.btn_toggle_config.setMinimumHeight(24)
        self.btn_toggle_config.setProperty("excelSecondary", True)
        self.btn_toggle_config.setToolTip("Tampilkan/sembunyikan pengaturan Engine, Skill, & Persona AI")
        self.btn_toggle_config.toggled.connect(self._toggle_ai_drawer)
        pill_row.addWidget(self.btn_toggle_config)
        sbl.addLayout(pill_row)

        self.ai_config_drawer = QFrame()
        self.ai_config_drawer.setObjectName("AiConfigDrawer")
        self.ai_config_drawer.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
        self.ai_config_drawer.setMinimumHeight(86)
        pv = QVBoxLayout(self.ai_config_drawer)
        pv.setContentsMargins(8, 4, 8, 4)
        pv.setSpacing(3)

        pl = QHBoxLayout()
        pl.setSpacing(5)
        pl.addWidget(QLabel("Engine:"))
        self.cmb_ai_provider = QComboBox()
        self.cmb_ai_provider.setMinimumHeight(25)
        self.cmb_ai_provider.setSizeAdjustPolicy(QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon)
        self.cmb_ai_provider.setMinimumContentsLength(8)
        self.cmb_ai_provider.currentIndexChanged.connect(lambda _idx=0: self._update_ai_summary_pill())
        pl.addWidget(self.cmb_ai_provider, 1)

        self.b_scan_ollama = QPushButton("Ollama")
        self.b_scan_ollama.setMinimumHeight(25)
        self.b_scan_ollama.setProperty("excelSecondary", True)
        self.b_scan_ollama.setToolTip("Scan model Ollama lokal (localhost:11434)")
        self.b_scan_ollama.clicked.connect(self._scan_ollama)
        pl.addWidget(self.b_scan_ollama)

        self.b_api_cfg = QPushButton("Atur API...")
        self.b_api_cfg.setMinimumHeight(25)
        self.b_api_cfg.setProperty("excelSecondary", True)
        self.b_api_cfg.setToolTip("Tambah satu atau banyak API Key (Gemini, Kimi, Zhipu GLM, Groq, OpenRouter, DeepSeek, Copilot) & cek model tersedia")
        self.b_api_cfg.clicked.connect(self._configure_ai_keys)
        pl.addWidget(self.b_api_cfg)
        pv.addLayout(pl)

        skill_row = QHBoxLayout()
        skill_row.setSpacing(5)
        skill_row.addWidget(QLabel("Skill:"))
        self.cmb_ai_skill = QComboBox()
        self.cmb_ai_skill.setMinimumHeight(25)
        self.cmb_ai_skill.setSizeAdjustPolicy(QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon)
        self.cmb_ai_skill.setMinimumContentsLength(8)
        for sk in EXCEL_JOB_SKILLS:
            self.cmb_ai_skill.addItem(sk["name"], sk["id"])
        self.cmb_ai_skill.currentIndexChanged.connect(lambda _idx=0: self._update_ai_summary_pill())
        skill_row.addWidget(self.cmb_ai_skill, 1)
        pv.addLayout(skill_row)

        persona_row = QHBoxLayout()
        persona_row.setSpacing(5)
        persona_row.addWidget(QLabel("Persona:"))
        self.cmb_ai_persona = QComboBox()
        self.cmb_ai_persona.setMinimumHeight(25)
        self.cmb_ai_persona.setSizeAdjustPolicy(QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon)
        self.cmb_ai_persona.setMinimumContentsLength(8)
        for ps in AI_PERSONAS:
            self.cmb_ai_persona.addItem(ps["name"], ps["id"])
        cfg_init = load_portable_config()
        saved_pid = str(cfg_init.get("ai_persona") or DEFAULT_PERSONA_ID)
        p_idx = self.cmb_ai_persona.findData(saved_pid)
        self.cmb_ai_persona.setCurrentIndex(max(0, p_idx))
        self.cmb_ai_persona.currentIndexChanged.connect(self._on_persona_changed)

        self.b_edit_persona = QPushButton("Edit...")
        self.b_edit_persona.setMinimumHeight(25)
        self.b_edit_persona.setProperty("excelSecondary", True)
        self.b_edit_persona.setToolTip("Atur atau tulis Custom AI Persona (default: To the Point Recommended)")
        self.b_edit_persona.clicked.connect(self._configure_ai_persona)

        persona_row.addWidget(self.cmb_ai_persona, 1)
        persona_row.addWidget(self.b_edit_persona)
        pv.addLayout(persona_row)

        self.ai_config_drawer.setVisible(False)
        lay.addWidget(self.summary_bar, 0)
        lay.addWidget(self.ai_config_drawer, 0)
        self._populate_ai_providers([])
        self._update_ai_summary_pill()

        # Quick prompt bar (compact 2x3 grid)
        self.q_wrap = QWidget()
        self.q_wrap.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Minimum)
        q_row = QGridLayout(self.q_wrap)
        q_row.setContentsMargins(0, 0, 0, 0)
        q_row.setSpacing(3)
        for idx, q_lbl in enumerate([
            "Summarize sheet", "Debug formula",
            "Data hygiene", "SPSS Stats",
            "EViews OLS", "Add total row",
        ]):
            qb = QPushButton(q_lbl)
            qb.setProperty("chipBtn", True)
            qb.setMinimumWidth(0)
            qb.clicked.connect(lambda _=False, text=q_lbl: self._send_ai_prompt(text))
            q_row.addWidget(qb, idx // 3, idx % 3)
        lay.addWidget(self.q_wrap, 0)

        # Chat history scroll area (flexes cleanly from 0+ so upper controls & bottom prompt bar NEVER overlap)
        self.ai_scroll = QScrollArea()
        self.ai_scroll.setWidgetResizable(True)
        self.ai_scroll.setMinimumHeight(0)
        self.ai_scroll.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Ignored)
        self.ai_scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.ai_scroll.setFrameShape(QFrame.Shape.NoFrame)

        self.ai_feed_widget = QWidget()
        self.ai_feed_lay = QVBoxLayout(self.ai_feed_widget)
        self.ai_feed_lay.setSizeConstraint(QVBoxLayout.SizeConstraint.SetMinAndMaxSize)
        self.ai_feed_lay.setContentsMargins(2, 4, 2, 4)
        self.ai_feed_lay.setSpacing(8)
        self.ai_feed_lay.addStretch()
        self.ai_scroll.setWidget(self.ai_feed_widget)
        lay.addWidget(self.ai_scroll, 1)

        # Prompt input bar (pinned cleanly inside modern composer card)
        chat_box = QFrame()
        chat_box.setObjectName("AiChatInputBox")
        in_row = QHBoxLayout(chat_box)
        in_row.setContentsMargins(6, 5, 6, 5)
        in_row.setSpacing(5)
        self.txt_ai_prompt = QLineEdit()
        self.txt_ai_prompt.setMinimumHeight(28)
        self.txt_ai_prompt.setPlaceholderText(tr(self._lang, "ai_ph"))
        self.txt_ai_prompt.returnPressed.connect(lambda: self._send_ai_prompt(self.txt_ai_prompt.text()))
        self.btn_ai_send = QPushButton(tr(self._lang, "ai_send"))
        self.btn_ai_send.setMinimumHeight(28)
        self.btn_ai_send.setProperty("excelPrimary", True)
        self.btn_ai_send.clicked.connect(lambda: self._send_ai_prompt(self.txt_ai_prompt.text()))
        self.btn_ai_clear = QPushButton("Clear")
        self.btn_ai_clear.setMinimumHeight(28)
        self.btn_ai_clear.setProperty("excelSecondary", True)
        self.btn_ai_clear.clicked.connect(self._clear_ai_chat)
        in_row.addWidget(self.txt_ai_prompt, 1)
        in_row.addWidget(self.btn_ai_send)
        in_row.addWidget(self.btn_ai_clear)
        lay.addWidget(chat_box, 0)

        return w

    def _toggle_ai_drawer(self, opened: bool) -> None:
        self.ai_config_drawer.setVisible(opened)
        if hasattr(self, "q_wrap"):
            self.q_wrap.setVisible(not opened)
        self.btn_toggle_config.setText(tr(self._lang, "ai_done_btn" if opened else "ai_cfg_btn"))
        if hasattr(self, "ai_config_drawer") and opened:
            self.ai_config_drawer.setMinimumHeight(max(86, self.ai_config_drawer.layout().sizeHint().height()))
        self.ai_config_drawer.updateGeometry()
        if self.ai_config_drawer.parentWidget() and self.ai_config_drawer.parentWidget().layout():
            self.ai_config_drawer.parentWidget().layout().activate()

    def _update_ai_summary_pill(self, engine_override: Optional[str] = None) -> None:
        eng = engine_override if isinstance(engine_override, str) and engine_override else (
            self.cmb_ai_provider.currentText() if hasattr(self, "cmb_ai_provider") else "Built-in Free AI"
        )
        sk = self.cmb_ai_skill.currentText() if hasattr(self, "cmb_ai_skill") else "Auto Router"
        ps = self.cmb_ai_persona.currentText() if hasattr(self, "cmb_ai_persona") else "To the Point"
        eng = eng.replace("(Offline)", "").strip()
        sk = re.sub(r"\s*\([^)]*\)$", "", sk).strip()
        ps = ps.replace("(Recommended)", "").strip()
        self.lbl_ollama_status.setText(f"● {eng} • {sk} • {ps}")

    @staticmethod
    def _clear_layout(layout, keep_tail: int = 0) -> None:
        while layout.count() > keep_tail:
            item = layout.takeAt(0)
            w_child = item.widget()
            if w_child is not None:
                w_child.hide()
                w_child.setParent(None)
                w_child.deleteLater()

    def _clear_ai_chat(self) -> None:
        self._clear_layout(self.ai_feed_lay, keep_tail=1)

    def _populate_ai_providers(self, ollama_models: List[str]) -> None:
        cfg = load_portable_config()
        prev_data = self.cmb_ai_provider.currentData() if self.cmb_ai_provider.count() else None
        prev_id = prev_data.get("id") if isinstance(prev_data, dict) else str(cfg.get("ai_active_profile") or cfg.get("ai_provider") or "local")

        self.cmb_ai_provider.clear()
        self.cmb_ai_provider.addItem(
            "Built-in Free AI (Offline)",
            {"id": "local", "provider": "local", "model": "", "api_key": "", "base_url": "", "label": "Local Free AI"},
        )
        for m in ollama_models:
            self.cmb_ai_provider.addItem(
                f"Ollama: {m}",
                {"id": f"ollama:{m}", "provider": "ollama", "model": m, "api_key": "", "base_url": "", "label": f"Ollama ({m})"},
            )

        profiles: List[Dict[str, Any]] = list(cfg.get("ai_profiles") or [])
        for prof in profiles:
            pid = str(prof.get("id") or "")
            pv_key = str(prof.get("provider") or "openai")
            lbl = str(prof.get("name") or AI_PROVIDER_PRESETS.get(pv_key, {}).get("label", pv_key))
            mod = str(prof.get("model") or AI_PROVIDER_PRESETS.get(pv_key, {}).get("default_model", ""))
            disp = f"{lbl} ({mod})" if mod else lbl
            self.cmb_ai_provider.addItem(disp, {
                "id": pid,
                "provider": pv_key,
                "model": mod,
                "api_key": str(prof.get("api_key") or ""),
                "base_url": str(prof.get("base_url") or ""),
                "label": lbl,
            })

        # Keep legacy configured single-provider slots accessible seamlessly
        legacy_slots = [
            ("gemini", "Google Gemini", str(cfg.get("gemini_model") or "gemini-2.5-flash"), str(cfg.get("gemini_api_key") or "")),
            ("deepseek", "DeepSeek", str(cfg.get("deepseek_model") or "deepseek-chat"), str(cfg.get("deepseek_api_key") or "")),
            ("copilot", "GitHub Copilot", str(cfg.get("copilot_model") or "openai/gpt-4o"), str(cfg.get("copilot_api_key") or "")),
            ("openai", "OpenAI", str(cfg.get("openai_model") or "gpt-4o-mini"), str(cfg.get("openai_api_key") or "")),
        ]
        existing_pairs = {(str(p.get("provider")), str(p.get("api_key"))) for p in profiles if p.get("api_key")}
        for pcode, plbl, pmod, pkey in legacy_slots:
            if (pcode, pkey) in existing_pairs and pkey:
                continue
            self.cmb_ai_provider.addItem(f"{plbl} ({pmod})", {
                "id": pcode, "provider": pcode, "model": pmod, "api_key": pkey, "base_url": "", "label": plbl,
            })

        for idx in range(self.cmb_ai_provider.count()):
            data = self.cmb_ai_provider.itemData(idx)
            if isinstance(data, dict) and (data.get("id") == prev_id or data.get("provider") == prev_id):
                self.cmb_ai_provider.setCurrentIndex(idx)
                break

    def _scan_ollama(self) -> None:
        models = list_ollama_models()
        self._populate_ai_providers(models)
        if models:
            for idx in range(self.cmb_ai_provider.count()):
                d = self.cmb_ai_provider.itemData(idx)
                if isinstance(d, dict) and d.get("provider") == "ollama":
                    self.cmb_ai_provider.setCurrentIndex(idx)
                    break
            self._update_ai_summary_pill(f"Ollama ({len(models)} model)")
        else:
            self.lbl_ollama_status.setText("● Ollama off — pakai Built-in AI / Atur API")

    def _configure_ai_keys(self) -> None:
        cfg = load_portable_config()
        profiles: List[Dict[str, Any]] = copy.deepcopy(list(cfg.get("ai_profiles") or []))
        if not profiles:
            # Seed starter entry cleanly or pull any saved legacy key
            for pcode, kfield, mfield in [
                ("gemini", "gemini_api_key", "gemini_model"),
                ("deepseek", "deepseek_api_key", "deepseek_model"),
                ("copilot", "copilot_api_key", "copilot_model"),
                ("openai", "openai_api_key", "openai_model"),
            ]:
                kval = str(cfg.get(kfield) or "").strip()
                if kval:
                    profiles.append({
                        "id": f"api_{uuid.uuid4().hex[:6]}",
                        "name": AI_PROVIDER_PRESETS[pcode]["label"],
                        "provider": pcode,
                        "api_key": kval,
                        "base_url": AI_PROVIDER_PRESETS[pcode]["base_url"],
                        "model": str(cfg.get(mfield) or AI_PROVIDER_PRESETS[pcode]["default_model"]),
                        "models": [],
                    })

        dlg = QDialog(self)
        dlg.setWindowTitle("Multi-API AI & Cek Model Tersedia")
        dlg.resize(620, 440)
        lay = QVBoxLayout(dlg)

        split = QHBoxLayout()
        left_col = QVBoxLayout()
        lst = QListWidget()
        lst.setMinimumWidth(190)
        left_col.addWidget(QLabel("Daftar API Key:"))
        left_col.addWidget(lst, 1)

        btn_lr = QHBoxLayout()
        b_add = QPushButton("+ Tambah API")
        b_add.setProperty("excelSecondary", True)
        b_del = QPushButton("Hapus")
        b_del.setProperty("excelSecondary", True)
        btn_lr.addWidget(b_add)
        btn_lr.addWidget(b_del)
        left_col.addLayout(btn_lr)
        split.addLayout(left_col, 2)

        right_form = QFormLayout()
        e_name = QLineEdit()
        e_name.setPlaceholderText("Contoh: Kimi Gratis / Gemini Work")
        cmb_prov = QComboBox()
        for pk, pinfo in AI_PROVIDER_PRESETS.items():
            cmb_prov.addItem(pinfo["label"], pk)
        e_key = QLineEdit()
        e_key.setEchoMode(QLineEdit.EchoMode.Password)
        e_key.setPlaceholderText("Tempel API Key / Token Anda di sini")
        chk_show = QCheckBox("Tampilkan API Key")
        chk_show.toggled.connect(lambda s: e_key.setEchoMode(QLineEdit.EchoMode.Normal if s else QLineEdit.EchoMode.Password))
        e_url = QLineEdit()
        e_url.setPlaceholderText("Base URL (otomatis terisi sesuai provider)")

        cmb_mod = QComboBox()
        cmb_mod.setEditable(True)
        b_check_mods = QPushButton("Cek Model Tersedia")
        b_check_mods.setProperty("excelSecondary", True)
        mod_row = QHBoxLayout()
        mod_row.addWidget(cmb_mod, 1)
        mod_row.addWidget(b_check_mods)
        lbl_check = QLabel("Masukkan API Key lalu klik 'Cek Model Tersedia' untuk melihat model aktif.")
        lbl_check.setWordWrap(True)

        right_form.addRow("Label Profil:", e_name)
        right_form.addRow("Provider AI:", cmb_prov)
        right_form.addRow("API Key / Token:", e_key)
        right_form.addRow("", chk_show)
        right_form.addRow("Base URL:", e_url)
        right_form.addRow("Model:", mod_row)
        right_form.addRow("Status Cek:", lbl_check)
        split.addLayout(right_form, 3)
        lay.addLayout(split, 1)

        state = {"idx": -1, "loading": False}

        def _refresh_list(select_idx: int = 0) -> None:
            lst.blockSignals(True)
            lst.clear()
            for p in profiles:
                p_lbl = p.get("name") or AI_PROVIDER_PRESETS.get(p.get("provider", ""), {}).get("label", "API")
                m_lbl = p.get("model") or "-"
                lst.addItem(f"{p_lbl} [{m_lbl}]")
            lst.blockSignals(False)
            if profiles:
                idx = max(0, min(select_idx, len(profiles) - 1))
                lst.setCurrentRow(idx)
                _load_row(idx)
            else:
                state["idx"] = -1

        def _commit_current() -> None:
            idx = state["idx"]
            if idx < 0 or idx >= len(profiles):
                return
            pcode = str(cmb_prov.currentData() or "gemini")
            profiles[idx]["provider"] = pcode
            profiles[idx]["name"] = e_name.text().strip() or AI_PROVIDER_PRESETS.get(pcode, {}).get("label", pcode)
            profiles[idx]["api_key"] = e_key.text().strip()
            profiles[idx]["base_url"] = e_url.text().strip() or AI_PROVIDER_PRESETS.get(pcode, {}).get("base_url", "")
            profiles[idx]["model"] = cmb_mod.currentText().strip() or AI_PROVIDER_PRESETS.get(pcode, {}).get("default_model", "")
            profiles[idx]["models"] = [cmb_mod.itemText(i) for i in range(cmb_mod.count()) if cmb_mod.itemText(i)]

        def _load_row(idx: int) -> None:
            if idx < 0 or idx >= len(profiles):
                return
            state["loading"] = True
            state["idx"] = idx
            p = profiles[idx]
            e_name.setText(str(p.get("name") or ""))
            pi = cmb_prov.findData(str(p.get("provider") or "gemini"))
            cmb_prov.setCurrentIndex(max(0, pi))
            e_key.setText(str(p.get("api_key") or ""))
            e_url.setText(str(p.get("base_url") or AI_PROVIDER_PRESETS.get(str(p.get("provider")), {}).get("base_url", "")))
            cmb_mod.clear()
            for m in (p.get("models") or []):
                cmb_mod.addItem(m)
            cur_m = str(p.get("model") or AI_PROVIDER_PRESETS.get(str(p.get("provider")), {}).get("default_model", ""))
            if cur_m and cmb_mod.findText(cur_m) < 0:
                cmb_mod.addItem(cur_m)
            cmb_mod.setCurrentText(cur_m)
            state["loading"] = False

        def _on_prov_changed() -> None:
            if state["loading"]:
                return
            pcode = str(cmb_prov.currentData() or "gemini")
            preset = AI_PROVIDER_PRESETS.get(pcode, {})
            e_url.setText(preset.get("base_url", ""))
            cmb_mod.setCurrentText(preset.get("default_model", ""))

        def _on_add() -> None:
            _commit_current()
            pcode = "groq" if any(p.get("provider") == "gemini" for p in profiles) else "gemini"
            preset = AI_PROVIDER_PRESETS[pcode]
            profiles.append({
                "id": f"api_{uuid.uuid4().hex[:6]}",
                "name": preset["label"],
                "provider": pcode,
                "api_key": "",
                "base_url": preset["base_url"],
                "model": preset["default_model"],
                "models": [],
            })
            _refresh_list(len(profiles) - 1)

        def _on_del() -> None:
            idx = state["idx"]
            if 0 <= idx < len(profiles):
                profiles.pop(idx)
                state["idx"] = -1
                _refresh_list(max(0, idx - 1))

        def _on_check_models() -> None:
            _commit_current()
            pcode = str(cmb_prov.currentData() or "gemini")
            mods, status = fetch_provider_models(pcode, e_key.text().strip(), e_url.text().strip())
            lbl_check.setText(status)
            if mods:
                prev = cmb_mod.currentText().strip()
                cmb_mod.clear()
                cmb_mod.addItems(mods)
                if prev in mods:
                    cmb_mod.setCurrentText(prev)
                _commit_current()
                _refresh_list(state["idx"])

        lst.currentRowChanged.connect(lambda r: (_commit_current(), _load_row(r)))
        cmb_prov.currentIndexChanged.connect(_on_prov_changed)
        b_add.clicked.connect(_on_add)
        b_del.clicked.connect(_on_del)
        b_check_mods.clicked.connect(_on_check_models)

        if not profiles:
            _on_add()
        else:
            _refresh_list(0)

        bot = QHBoxLayout()
        bot.addStretch()
        b_save = QPushButton("Simpan & Pakai")
        b_save.setProperty("excelPrimary", True)

        def _save_all() -> None:
            _commit_current()
            valid_profiles = [p for p in profiles if p.get("api_key") or p.get("provider") in ("ollama", "custom")]
            cfg["ai_profiles"] = valid_profiles
            cur_idx = lst.currentRow()
            if 0 <= cur_idx < len(profiles) and profiles[cur_idx] in valid_profiles:
                cfg["ai_active_profile"] = profiles[cur_idx]["id"]
            save_portable_config(cfg)
            self._populate_ai_providers([])
            dlg.accept()

        b_save.clicked.connect(_save_all)
        b_cancel = QPushButton("Batal")
        b_cancel.clicked.connect(dlg.reject)
        bot.addWidget(b_save)
        bot.addWidget(b_cancel)
        lay.addLayout(bot)
        dlg.exec()

    def _on_persona_changed(self) -> None:
        cfg = load_portable_config()
        pid = str(self.cmb_ai_persona.currentData() or DEFAULT_PERSONA_ID)
        cfg["ai_persona"] = pid
        save_portable_config(cfg)
        self._update_ai_summary_pill()

    def _configure_ai_persona(self) -> None:
        cfg = load_portable_config()
        dlg = QDialog(self)
        dlg.setWindowTitle("AI Persona & Custom System Instruction")
        dlg.resize(520, 380)
        lay = QVBoxLayout(dlg)

        info = QLabel(
            "Pilih Recommended Persona (To the Point) atau tulis gaya bahasa & instruksi persona AI Anda sendiri."
        )
        info.setWordWrap(True)
        lay.addWidget(info)

        form = QFormLayout()
        cmb_preset = QComboBox()
        for ps in AI_PERSONAS:
            cmb_preset.addItem(ps["name"], ps["id"])
        cur_pid = str(self.cmb_ai_persona.currentData() or cfg.get("ai_persona") or DEFAULT_PERSONA_ID)
        cmb_preset.setCurrentIndex(max(0, cmb_preset.findData(cur_pid)))
        form.addRow("Recommended / Mode:", cmb_preset)
        lay.addLayout(form)

        lay.addWidget(QLabel("Instruksi Persona (editable saat memilih 'Custom Persona' atau tekan Terapkan ke Custom):"))
        txt_custom = QTextEdit()
        saved_custom = str(cfg.get("ai_custom_persona") or "").strip()
        default_direct = AI_PERSONAS[0]["instruction"]
        txt_custom.setPlainText(saved_custom or default_direct)
        lay.addWidget(txt_custom, 1)

        def _sync_preview() -> None:
            pid = str(cmb_preset.currentData() or DEFAULT_PERSONA_ID)
            if pid == "custom":
                txt_custom.setReadOnly(False)
                if not txt_custom.toPlainText().strip():
                    txt_custom.setPlainText(default_direct)
            else:
                preset_inst = next((x["instruction"] for x in AI_PERSONAS if x["id"] == pid), default_direct)
                txt_custom.setPlainText(preset_inst)
                txt_custom.setReadOnly(True)

        cmb_preset.currentIndexChanged.connect(_sync_preview)
        _sync_preview()

        row_b = QHBoxLayout()
        b_use_rec = QPushButton("Reset ke Recommended (To the Point)")
        b_use_rec.clicked.connect(lambda: (cmb_preset.setCurrentIndex(0), _sync_preview()))
        b_save_p = QPushButton("Simpan Persona")
        b_save_p.setProperty("excelPrimary", True)

        def _save_persona() -> None:
            pid = str(cmb_preset.currentData() or DEFAULT_PERSONA_ID)
            cfg["ai_persona"] = pid
            if pid == "custom":
                cfg["ai_custom_persona"] = txt_custom.toPlainText().strip()
            save_portable_config(cfg)
            self.cmb_ai_persona.blockSignals(True)
            self.cmb_ai_persona.setCurrentIndex(max(0, self.cmb_ai_persona.findData(pid)))
            self.cmb_ai_persona.blockSignals(False)
            self._update_ai_summary_pill()
            dlg.accept()

        b_save_p.clicked.connect(_save_persona)
        b_cls = QPushButton("Batal")
        b_cls.clicked.connect(dlg.reject)
        row_b.addWidget(b_use_rec)
        row_b.addStretch()
        row_b.addWidget(b_save_p)
        row_b.addWidget(b_cls)
        lay.addLayout(row_b)
        dlg.exec()

    def _send_ai_prompt(self, raw_prompt: str) -> None:
        prompt = raw_prompt.strip()
        if not prompt or not self._model:
            return
        self.txt_ai_prompt.clear()
        self._append_user_message(prompt)

        cfg = load_portable_config()
        sel = self.cmb_ai_provider.currentData()
        if isinstance(sel, dict):
            pid = str(sel.get("id") or "local")
            mode = str(sel.get("provider") or "local")
            model_name = str(sel.get("model") or "")
            api_key = str(sel.get("api_key") or "")
            base_url = str(sel.get("base_url") or "")
            prov_label = str(sel.get("label") or "")
        else:
            pid = mode = "local"
            model_name = api_key = base_url = prov_label = ""
        persona_id = str(self.cmb_ai_persona.currentData() or cfg.get("ai_persona") or DEFAULT_PERSONA_ID) if hasattr(self, "cmb_ai_persona") else DEFAULT_PERSONA_ID
        custom_persona = str(cfg.get("ai_custom_persona") or "")
        cfg["ai_provider"] = mode
        cfg["ai_active_profile"] = pid
        cfg["ai_persona"] = persona_id
        save_portable_config(cfg)

        skill_id = str(self.cmb_ai_skill.currentData() or "auto") if hasattr(self, "cmb_ai_skill") else "auto"
        reply = ask_ai_provider(
            mode, prompt, self._model, self._sheet, self._row, self._col,
            model_name=model_name, api_key=api_key, lang=self._lang, skill_id=skill_id,
            base_url=base_url, provider_label=prov_label,
            persona_id=persona_id, custom_persona=custom_persona,
        )
        self._update_ai_summary_pill(reply.provider_used)
        self._append_ai_message(reply.provider_used, reply)

    def _append_user_message(self, text: str) -> None:
        card = QFrame()
        card.setProperty("aiBubble", "user")
        card.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Minimum)
        cl = QVBoxLayout(card)
        cl.setSizeConstraint(QVBoxLayout.SizeConstraint.SetMinAndMaxSize)
        cl.setContentsMargins(8, 6, 8, 6)
        hdr = QLabel("You")
        hdr.setProperty("bubbleSender", "user")
        hdr.setFont(QFont("Segoe UI", 8, QFont.Weight.Bold))
        body = QLabel(text)
        body.setProperty("bubbleBody", "user")
        body.setWordWrap(True)
        body.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Preferred)
        cl.addWidget(hdr)
        cl.addWidget(body)
        self.ai_feed_lay.insertWidget(self.ai_feed_lay.count() - 1, card)
        self._scroll_ai_bottom()

    def _append_ai_message(self, sender: str, reply: AssistantReply) -> None:
        card = QFrame()
        card.setProperty("aiBubble", "assistant")
        card.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Minimum)
        cl = QVBoxLayout(card)
        cl.setSizeConstraint(QVBoxLayout.SizeConstraint.SetMinAndMaxSize)
        cl.setContentsMargins(8, 7, 8, 7)
        cl.setSpacing(5)

        hdr = QLabel(sender)
        hdr.setProperty("bubbleSender", "assistant")
        hdr.setFont(QFont("Segoe UI", 8, QFont.Weight.Bold))
        cl.addWidget(hdr)

        body = QLabel(reply.text)
        body.setProperty("bubbleBody", True)
        body.setWordWrap(True)
        body.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        body.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Preferred)
        cl.addWidget(body)

        if reply.suggested_formula or reply.action_id:
            brow = QHBoxLayout()
            brow.setSpacing(6)
            if reply.suggested_formula:
                b_ap = QPushButton(tr(self._lang, "ai_apply"))
                b_ap.setProperty("excelPrimary", True)
                b_ap.setStyleSheet("padding: 4px 10px; font-size: 11px;")
                b_ap.clicked.connect(lambda _=False, f=reply.suggested_formula: self.insertFormulaRequested.emit(f, False))
                brow.addWidget(b_ap)
                if reply.can_fill_column:
                    b_fl = QPushButton(tr(self._lang, "ai_apply_fill"))
                    b_fl.setProperty("excelSecondary", True)
                    b_fl.setStyleSheet("padding: 4px 8px; font-size: 11px;")
                    b_fl.clicked.connect(lambda _=False, f=reply.suggested_formula: self.insertFormulaRequested.emit(f, True))
                    brow.addWidget(b_fl)
            if reply.action_id:
                b_act = QPushButton(tr(self._lang, "ai_exec"))
                b_act.setProperty("excelPrimary", True)
                b_act.setStyleSheet("padding: 4px 10px; font-size: 11px;")
                b_act.clicked.connect(lambda _=False, a=reply.action_id: self.batchActionRequested.emit(a))
                brow.addWidget(b_act)
            brow.addStretch()
            cl.addLayout(brow)

        self.ai_feed_lay.insertWidget(self.ai_feed_lay.count() - 1, card)
        self._scroll_ai_bottom()

    def _scroll_ai_bottom(self) -> None:
        sb = self.ai_scroll.verticalScrollBar()
        sb.setValue(sb.maximum())
        QTimer.singleShot(0, lambda: self.ai_scroll.verticalScrollBar().setValue(self.ai_scroll.verticalScrollBar().maximum()))

    # ------------------------------------------------------------------
    # TAB 3: FORMULA DISSECTOR & DEPENDENCY AUDIT
    # ------------------------------------------------------------------
    def _build_audit_tab(self) -> QWidget:
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        scroll.setFrameShape(QFrame.Shape.NoFrame)

        w = QWidget()
        lay = QVBoxLayout(w)
        lay.setContentsMargins(10, 8, 10, 12)
        lay.setSpacing(10)

        self.grp_audit_in = QGroupBox("Rumus yang Dibedah (Otomatis dari Sel Aktif / Tempel Manual)")
        il = QVBoxLayout(self.grp_audit_in)
        self.txt_dissect_input = QLineEdit()
        self.txt_dissect_input.setMinimumHeight(30)
        self.txt_dissect_input.setFont(QFont("Consolas", 10))
        self.txt_dissect_input.setPlaceholderText("=IF(C2>10, D2*0.9, D2)")
        self.txt_dissect_input.textChanged.connect(self._run_dissect)
        il.addWidget(self.txt_dissect_input)
        lay.addWidget(self.grp_audit_in)

        self.grp_audit_human = QGroupBox("Penjelasan Bahasa Manusia")
        hl = QVBoxLayout(self.grp_audit_human)
        self.txt_dissect_human = QTextEdit()
        self.txt_dissect_human.setReadOnly(True)
        self.txt_dissect_human.setMinimumHeight(76)
        self.txt_dissect_human.setMaximumHeight(110)
        hl.addWidget(self.txt_dissect_human)
        lay.addWidget(self.grp_audit_human)

        self.grp_audit_steps = QGroupBox("Bedah Langkah demi Langkah (Luar -> Dalam)")
        sl = QVBoxLayout(self.grp_audit_steps)
        self.tree_dissect = QTreeWidget()
        self.tree_dissect.setHeaderLabels(["Fungsi", "Arti & Argumen"])
        self.tree_dissect.setWordWrap(True)
        self.tree_dissect.setMinimumHeight(140)
        sl.addWidget(self.tree_dissect)
        lay.addWidget(self.grp_audit_steps)

        self.grp_audit_deps = QGroupBox("Ketergantungan Sel (Double-click untuk lompat)")
        dl = QVBoxLayout(self.grp_audit_deps)
        self.tree_deps = QTreeWidget()
        self.tree_deps.setHeaderLabels(["Relasi / Sel", "Label & Nilai"])
        self.tree_deps.itemDoubleClicked.connect(self._on_dep_double_clicked)
        self.tree_deps.setMinimumHeight(130)
        dl.addWidget(self.tree_deps)
        lay.addWidget(self.grp_audit_deps)

        self.grp_audit_code = QGroupBox("Konversi Kode (Python / JS / TS / SQL / C# / VBA)")
        cl = QVBoxLayout(self.grp_audit_code)
        self.cmb_dissect_lang = QComboBox()
        for code, lbl in [("all", "Semua Bahasa (Ringkas)")] + PROGRAM_LANGUAGES:
            self.cmb_dissect_lang.addItem(lbl, code)
        self.cmb_dissect_lang.currentIndexChanged.connect(lambda: self._run_dissect(use_model=True))
        cl.addWidget(self.cmb_dissect_lang)
        self.txt_dissect_code = QTextEdit()
        self.txt_dissect_code.setReadOnly(True)
        self.txt_dissect_code.setFont(QFont("Consolas", 9))
        self.txt_dissect_code.setMinimumHeight(120)
        cl.addWidget(self.txt_dissect_code)
        lay.addWidget(self.grp_audit_code)
        lay.addStretch()

        scroll.setWidget(w)
        return scroll

    # ------------------------------------------------------------------
    # TAB 4: BUSINESS RULES & EXPORT
    # ------------------------------------------------------------------
    def _build_rules_export_tab(self) -> QWidget:
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        scroll.setFrameShape(QFrame.Shape.NoFrame)

        w = QWidget()
        lay = QVBoxLayout(w)
        lay.setContentsMargins(10, 8, 10, 12)
        lay.setSpacing(10)

        self.grp_rules = QGroupBox("Pola Aturan Bisnis Unik (Klik untuk lompat ke sel)")
        rl = QVBoxLayout(self.grp_rules)
        self.list_rules = QListWidget()
        self.list_rules.setMinimumHeight(130)
        self.list_rules.setMaximumHeight(180)
        self.list_rules.itemClicked.connect(self._on_rule_clicked)
        rl.addWidget(self.list_rules)
        lay.addWidget(self.grp_rules)

        self.grp_exp = QGroupBox("Export Blueprint && Kode Multi-Bahasa")
        el = QVBoxLayout(self.grp_exp)
        brow = QHBoxLayout()
        self.cmb_export_fmt = QComboBox()
        self.cmb_export_fmt.addItem("Markdown Blueprint (.md)", "md")
        for code, lbl in PROGRAM_LANGUAGES:
            self.cmb_export_fmt.addItem(lbl, code)
        self.cmb_export_fmt.currentIndexChanged.connect(
            lambda: self.generate_export(self.cmb_export_fmt.currentData())
        )
        self.b_exp_cp = QPushButton("Salin")
        self.b_exp_cp.setProperty("excelSecondary", True)
        self.b_exp_cp.clicked.connect(lambda: QApplication.clipboard().setText(self.txt_export.toPlainText()))
        self.b_exp_sv = QPushButton("Simpan...")
        self.b_exp_sv.setProperty("excelPrimary", True)
        self.b_exp_sv.clicked.connect(self._save_export)
        brow.addWidget(self.cmb_export_fmt, 1)
        brow.addWidget(self.b_exp_cp)
        brow.addWidget(self.b_exp_sv)
        el.addLayout(brow)

        self.txt_export = QTextEdit()
        self.txt_export.setReadOnly(True)
        self.txt_export.setFont(QFont("Consolas", 9))
        self.txt_export.setMinimumHeight(240)
        el.addWidget(self.txt_export, 1)
        lay.addWidget(self.grp_exp, 1)

        scroll.setWidget(w)
        return scroll

    # ------------------------------------------------------------------
    # PUBLIC SYNC API
    # ------------------------------------------------------------------
    def apply_theme(self, theme_name: str) -> None:
        self._on_dark = is_dark_theme(resolve_theme_key(theme_name))
        for b in self._picker_buttons:
            b.setIcon(make_excel_icon("target", 14, on_dark=self._on_dark))

    def set_context(self, model, sheet: str, row: int, col: int) -> None:
        self._model = model
        self._sheet = sheet
        self._row = row
        self._col = col

        coord = f"{get_column_letter(col)}{row}"
        ci = model.cells.get((sheet, coord)) if model else None
        lbl_txt = f" - {ci.label}" if (ci and ci.label) else ""
        self.lbl_target_cell.setText(f"{tr(self._lang, 'active_cell')}: {sheet}!{coord}{lbl_txt}")

        self._refresh_suggestions()
        self._refresh_audit_for_cell(ci)

    def set_language(self, lang: str) -> None:
        self._lang = lang
        self.lbl_pane_title.setText(tr(lang, "pane_title"))
        self.tabs.setTabText(0, tr(lang, "tab_auto"))
        self.tabs.setTabText(1, tr(lang, "tab_ai"))
        self.tabs.setTabText(2, tr(lang, "tab_audit"))
        self.tabs.setTabText(3, tr(lang, "tab_export"))
        self.grp_batch.setTitle(tr(lang, "batch_group"))
        self.grp_goal.setTitle(tr(lang, "nlp_group"))
        self.grp_suggest.setTitle(tr(lang, "suggest_group"))
        self.grp_form.setTitle(tr(lang, "params_group"))
        self.btn_insert_cell.setText(tr(lang, "insert_cell_btn"))
        self.btn_fill_rows.setText(tr(lang, "fill_rows_btn"))
        self.txt_intent_search.setPlaceholderText(tr(lang, "intent_ph"))
        self.cmb_category.setItemText(0, tr(lang, "cat_all"))
        for ckey, cb in self._ex_chips:
            cb.setText(tr(lang, ckey))
        self.txt_ai_prompt.setPlaceholderText(tr(lang, "ai_ph"))
        self.btn_ai_send.setText(tr(lang, "ai_send"))
        self.btn_ai_clear.setText(tr(lang, "ai_clear"))
        self.btn_toggle_config.setText(tr(lang, "ai_done_btn" if self.ai_config_drawer.isVisible() else "ai_cfg_btn"))
        self.b_scan_ollama.setText(tr(lang, "ai_ollama_btn"))
        self.b_api_cfg.setText(tr(lang, "ai_api_btn"))
        self.b_edit_persona.setText(tr(lang, "ai_edit_btn"))
        self.grp_audit_in.setTitle(tr(lang, "audit_in_grp"))
        self.grp_audit_human.setTitle(tr(lang, "audit_human_grp"))
        self.grp_audit_steps.setTitle(tr(lang, "audit_steps_grp"))
        self.grp_audit_deps.setTitle(tr(lang, "audit_deps_grp"))
        self.grp_audit_code.setTitle(tr(lang, "audit_code_grp"))
        self.grp_rules.setTitle(tr(lang, "rules_grp"))
        self.grp_exp.setTitle(tr(lang, "export_grp"))
        self.b_exp_cp.setText(tr(lang, "btn_copy"))
        self.b_exp_sv.setText(tr(lang, "btn_save"))
        for key, b in self._batch_buttons:
            b.setText(tr(lang, key))
        if self._model:
            self.set_context(self._model, self._sheet, self._row, self._col)
            self._update_built_formula()

    def refresh_workbook_rules(self, model) -> None:
        self._model = model
        self.list_rules.clear()
        if not model:
            return
        for rule in model.rules:
            rng = f"{rule.coords[0]}..{rule.coords[-1]} ({len(rule.coords)} sel)" if len(rule.coords) > 1 else rule.coords[0]
            it = QListWidgetItem(f"[{rule.sheet}] {rng}  |  {rule.sample_formula}")
            it.setToolTip(rule.explanation_id)
            it.setData(Qt.ItemDataRole.UserRole, (rule.sheet, rule.coords[0]))
            self.list_rules.addItem(it)
        cur_fmt = self.cmb_export_fmt.currentData() or "md"
        self.generate_export(str(cur_fmt))

    def open_wizard_for_function(self, func_name: str = "") -> None:
        self.tabs.setCurrentIndex(0)
        if not func_name:
            self.txt_intent_search.setFocus()
            return
        fn = func_name.upper()
        if fn in FUNCTION_KB:
            self._load_builder_for_spec(FUNCTION_KB[fn])

    def open_ai_tab(self) -> None:
        self.tabs.setCurrentIndex(1)
        self.txt_ai_prompt.setFocus()

    def open_search_goal(self, query: str) -> None:
        self.tabs.setCurrentIndex(0)
        self.txt_intent_search.setText(query)
        self.txt_intent_search.setFocus()

    def open_audit_tab(self) -> None:
        self.tabs.setCurrentIndex(2)

    def open_rules_tab(self) -> None:
        self.tabs.setCurrentIndex(3)

    def receive_picked_range(self, sheet: str, ref_str: str) -> None:
        if self._active_pick_idx is None or self._active_pick_idx >= len(self._builder_inputs):
            return
        origin = getattr(self, "_pick_origin_sheet", None) or self._sheet
        prefix = ""
        if sheet != origin:
            prefix = f"'{sheet}'!" if re.search(r"[^A-Za-z0-9_]", sheet) else f"{sheet}!"
        self._builder_inputs[self._active_pick_idx].setText(f"{prefix}{ref_str}")

    def cancel_pick_mode(self) -> None:
        self._active_pick_idx = None
        self._pick_origin_sheet = None
        for btn in self._picker_buttons:
            btn.setChecked(False)
        self.pickModeChanged.emit(False)

    # ------------------------------------------------------------------
    # CONTEXT SUGGESTIONS RENDERING
    # ------------------------------------------------------------------
    def _refresh_suggestions(self) -> None:
        self._clear_layout(self.suggest_lay)

        if not self._model:
            return

        q = self.txt_intent_search.text().strip()
        if q:
            items = natural_goal_to_suggestions(q, self._model, self._sheet, self._row, self._col)[:4]
        else:
            items = suggest_formulas_for_cell(self._model, self._sheet, self._row, self._col)[:4]

        if not items:
            empty_lbl = QLabel(tr(self._lang, "suggest_empty"))
            empty_lbl.setObjectName("PaneMutedLabel")
            empty_lbl.setWordWrap(True)
            empty_lbl.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Minimum)
            self.suggest_lay.addWidget(empty_lbl)
            return

        for sug in items:
            self.suggest_lay.addWidget(self._make_suggestion_card(sug))

    def _make_suggestion_card(self, sug: AutoSuggestion) -> QFrame:
        card = QFrame()
        card.setProperty("suggestCard", True)
        card.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Minimum)
        cl = QVBoxLayout(card)
        cl.setContentsMargins(8, 7, 8, 7)
        cl.setSpacing(4)

        top = QHBoxLayout()
        t_lbl = QLabel(sug.title)
        t_lbl.setProperty("suggestTitle", True)
        t_lbl.setFont(QFont("Segoe UI", 9, QFont.Weight.Bold))
        t_lbl.setWordWrap(True)
        t_lbl.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Minimum)
        cat_lbl = QLabel(sug.category)
        cat_lbl.setProperty("suggestCat", True)
        top.addWidget(t_lbl, 1)
        top.addWidget(cat_lbl)
        cl.addLayout(top)

        sub = QLabel(f"{sug.subtitle}  ({sug.formula})")
        sub.setProperty("suggestSub", True)
        sub.setWordWrap(True)
        sub.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Minimum)
        cl.addWidget(sub)

        brow = QHBoxLayout()
        brow.setSpacing(6)
        btn_style_p = "padding: 4px 10px; font-size: 11px;"
        btn_style_s = "padding: 4px 8px; font-size: 11px;"
        if sug.is_fill_action:
            b_fill = QPushButton(tr(self._lang, "sug_apply_all"))
            b_fill.setProperty("excelPrimary", True)
            b_fill.setStyleSheet(btn_style_p)
            b_fill.clicked.connect(self.smartFillRequested.emit)
            brow.addWidget(b_fill)
        else:
            b_use = QPushButton(tr(self._lang, "sug_insert"))
            b_use.setProperty("excelPrimary", True)
            b_use.setStyleSheet(btn_style_p)
            b_use.clicked.connect(lambda _=False, f=sug.formula: self.insertFormulaRequested.emit(f, False))
            brow.addWidget(b_use)
            if sug.can_fill_column:
                b_all = QPushButton(tr(self._lang, "sug_fill_col"))
                b_all.setProperty("excelSecondary", True)
                b_all.setStyleSheet(btn_style_s)
                b_all.clicked.connect(lambda _=False, f=sug.formula: self.insertFormulaRequested.emit(f, True))
                brow.addWidget(b_all)
        brow.addStretch()
        cl.addLayout(brow)
        return card

    # ------------------------------------------------------------------
    # INTENT & FUNCTION BUILDER
    # ------------------------------------------------------------------
    def _on_search_changed(self, text: str) -> None:
        self._refresh_intent_list(text)
        self._refresh_suggestions()

    def _refresh_intent_list(self, query: str) -> None:
        self.list_intents.clear()
        cat = str(self.cmb_category.currentData() or "all") if hasattr(self, "cmb_category") else "all"
        q = query.strip().lower()
        added_funcs = set()

        for t in search_intents(query):
            if cat != "all" and t.category != cat:
                continue
            it = QListWidgetItem(f"[{t.category}] {t.title}")
            it.setData(Qt.ItemDataRole.UserRole, t.func_name)
            it.setToolTip(t.description)
            self.list_intents.addItem(it)
            added_funcs.add(t.func_name)

        for fn in sorted(FUNCTION_KB.keys()):
            spec = FUNCTION_KB[fn]
            sc = spec.category.lower()
            if cat != "all":
                if cat == "Rekap & Hitung":
                    if not sc.startswith(("matematika", "rekap", "statistik")):
                        continue
                elif not sc.startswith(cat.lower()[:4]):
                    continue
            hay = f"{spec.name} {spec.category} {spec.summary_id} {' '.join(spec.intent_keywords)}".lower()
            if not q or all(w in hay for w in q.split()):
                if fn in added_funcs and not q:
                    continue
                it = QListWidgetItem(f"fx {spec.name} - {spec.summary_id}")
                it.setData(Qt.ItemDataRole.UserRole, spec.name)
                it.setToolTip(f"[{spec.category}] {spec.summary_id}\nContoh: {spec.example}")
                self.list_intents.addItem(it)

    def _on_intent_selected(self, curr: Optional[QListWidgetItem], _prev) -> None:
        if not curr:
            return
        fn = curr.data(Qt.ItemDataRole.UserRole)
        if fn in FUNCTION_KB:
            self._load_builder_for_spec(FUNCTION_KB[fn])

    def _load_builder_for_spec(self, spec: FunctionSpec) -> None:
        self.cancel_pick_mode()
        self._current_spec = spec
        self.lbl_builder_title.setText(f"{spec.name} ({spec.category})")
        self.lbl_builder_desc.setText(f"{spec.summary_id}")

        self._clear_layout(self.form_layout)
        self._builder_inputs.clear()
        self._picker_buttons.clear()

        if not spec.args:
            self.form_layout.addRow(QLabel("Fungsi ini otomatis tanpa argumen."))
        else:
            for idx, arg in enumerate(spec.args):
                opt = " (Opsional)" if arg.optional else ""
                row_w = QWidget()
                rl = QHBoxLayout(row_w)
                rl.setContentsMargins(0, 0, 0, 0)
                rl.setSpacing(4)

                edit = QLineEdit()
                edit.setPlaceholderText(arg.hint)
                if arg.default_val:
                    edit.setText(arg.default_val)
                edit.textChanged.connect(self._update_built_formula)

                btn_pick = QToolButton()
                btn_pick.setProperty("pickerBtn", True)
                btn_pick.setIcon(make_excel_icon("target", 14, on_dark=self._on_dark))
                btn_pick.setIconSize(QSize(14, 14))
                btn_pick.setToolTip("Klik lalu pilih sel atau drag rentang langsung di tabel Excel")
                btn_pick.setCheckable(True)
                btn_pick.clicked.connect(lambda chk, i=idx: self._toggle_pick_arg(i, chk))

                rl.addWidget(edit, 1)
                rl.addWidget(btn_pick)
                self._builder_inputs.append(edit)
                self._picker_buttons.append(btn_pick)

                lbl_arg = QLabel(f"{arg.label_id}{opt}:")
                lbl_arg.setWordWrap(True)
                lbl_arg.setMaximumWidth(135)
                self.form_layout.addRow(lbl_arg, row_w)

        self._update_built_formula()

    def _toggle_pick_arg(self, idx: int, checked: bool) -> None:
        for i, b in enumerate(self._picker_buttons):
            if i != idx:
                b.setChecked(False)
        self._active_pick_idx = idx if checked else None
        self._pick_origin_sheet = self._sheet if checked else None
        self.pickModeChanged.emit(checked)

    def _update_built_formula(self) -> None:
        if not self._current_spec:
            return
        vals = [e.text() for e in self._builder_inputs]
        formula = build_formula_from_spec(self._current_spec, vals)
        self.txt_built_formula.setText(formula)
        try:
            ast = parse_formula(formula)
            self.lbl_built_explain.setText(f"{tr(self._lang, 'meaning_prefix')}: " + explain_ast_lang(ast, self._lang))
        except Exception:
            self.lbl_built_explain.setText("")

    def _apply_built_formula(self, fill_all: bool = False) -> None:
        self.cancel_pick_mode()
        formula = self.txt_built_formula.text().strip()
        if formula:
            self.insertFormulaRequested.emit(formula, fill_all)

    # ------------------------------------------------------------------
    # AUDIT & DISSECTOR
    # ------------------------------------------------------------------
    def _refresh_audit_for_cell(self, ci) -> None:
        self.tree_deps.clear()
        if not ci or ci.raw is None:
            self.txt_dissect_input.blockSignals(True)
            self.txt_dissect_input.setText("")
            self.txt_dissect_input.blockSignals(False)
            self.txt_dissect_human.setPlainText("(Sel kosong - pilih sel rumus atau buat rumus otomatis di Tab 'Otomatis')")
            self.tree_dissect.clear()
            self.txt_dissect_code.clear()
            return

        if ci.is_formula:
            self.txt_dissect_input.blockSignals(True)
            self.txt_dissect_input.setText(str(ci.raw))
            self.txt_dissect_input.blockSignals(False)
            self._run_dissect(use_model=True)
        else:
            self.txt_dissect_input.blockSignals(True)
            self.txt_dissect_input.setText("")
            self.txt_dissect_input.blockSignals(False)
            lbl = f" ({ci.label})" if ci.label else ""
            self.txt_dissect_human.setPlainText(f"Sel Input/Nilai Tetap{lbl}: {ci.raw!r}")
            self.tree_dissect.clear()
            self.txt_dissect_code.setPlainText(f"Nilai: {ci.raw!r}")

        if self._model:
            p_root = QTreeWidgetItem(["Sumber Data (Precedents)", f"{len(ci.precedents)} sel"])
            for psh, pcoord in sorted(ci.precedents):
                pci = self._model.cells.get((psh, pcoord))
                desc = f"{pci.label} = {pci.cached_value if pci.cached_value is not None else pci.raw}" if pci else "(kosong)"
                ch = QTreeWidgetItem([f"{psh}!{pcoord}", desc])
                ch.setData(0, Qt.ItemDataRole.UserRole, (psh, pcoord))
                p_root.addChild(ch)

            d_root = QTreeWidgetItem(["Dipakai Oleh (Dependents)", f"{len(ci.dependents)} sel"])
            for dsh, dcoord in sorted(ci.dependents):
                dci = self._model.cells.get((dsh, dcoord))
                desc = f"{dci.label} ({dci.raw})" if dci else ""
                ch = QTreeWidgetItem([f"{dsh}!{dcoord}", desc])
                ch.setData(0, Qt.ItemDataRole.UserRole, (dsh, dcoord))
                d_root.addChild(ch)

            self.tree_deps.addTopLevelItem(p_root)
            self.tree_deps.addTopLevelItem(d_root)
            p_root.setExpanded(True)
            d_root.setExpanded(True)

    def _run_dissect(self, *_args, use_model: bool = False) -> None:
        f = self.txt_dissect_input.text().strip()
        if not f:
            self.txt_dissect_human.clear()
            self.tree_dissect.clear()
            self.txt_dissect_code.clear()
            return
        try:
            resolver = (
                (lambda sh, r: self._model.resolve_ref_label(sh, r, self._sheet))
                if (use_model and self._model)
                else None
            )
            ast = parse_formula(f)
            self.txt_dissect_human.setPlainText(
                explain_ast_lang(ast, self._lang, resolver) if resolver else explain_ast_lang(ast, self._lang)
            )
            self.tree_dissect.clear()
            steps = dissect_formula(f, resolver) if resolver else dissect_formula(f)
            for st in steps:
                indent = "  " * int(st["depth"])
                it = QTreeWidgetItem([f"{indent}{st['function']}", f"{st['summary']}\n{st['arguments']}"])
                self.tree_dissect.addTopLevelItem(it)
            self.tree_dissect.resizeColumnToContents(0)

            sel_lang = self.cmb_dissect_lang.currentData() if hasattr(self, "cmb_dissect_lang") else "all"
            if sel_lang == "all":
                snippets = [f"[{lbl}]\n{transpile_formula(f, code)}" for code, lbl in PROGRAM_LANGUAGES]
                self.txt_dissect_code.setPlainText("\n\n".join(snippets))
            else:
                self.txt_dissect_code.setPlainText(transpile_formula(f, str(sel_lang)))
        except Exception as e:
            self.txt_dissect_human.setPlainText(f"Error: {e}")

    def _on_dep_double_clicked(self, item: QTreeWidgetItem) -> None:
        data = item.data(0, Qt.ItemDataRole.UserRole)
        if data:
            self.jumpToCellRequested.emit(data[0], data[1])

    def _on_rule_clicked(self, item: QListWidgetItem) -> None:
        data = item.data(Qt.ItemDataRole.UserRole)
        if data:
            self.jumpToCellRequested.emit(data[0], data[1])

    # ------------------------------------------------------------------
    # EXPORT
    # ------------------------------------------------------------------
    def generate_export(self, kind: str) -> None:
        if not self._model:
            return
        if kind == "py":
            kind = "python"
        if hasattr(self, "cmb_export_fmt"):
            self.cmb_export_fmt.blockSignals(True)
            idx = self.cmb_export_fmt.findData(kind)
            if idx >= 0:
                self.cmb_export_fmt.setCurrentIndex(idx)
            self.cmb_export_fmt.blockSignals(False)
        if kind == "md":
            self.txt_export.setPlainText(self._model.export_markdown())
        else:
            self.txt_export.setPlainText(export_workbook_code(self._model, kind))

    def _save_export(self) -> None:
        content = self.txt_export.toPlainText()
        if not content:
            return
        ext_map = {
            "md": "reverse_engineered.md",
            "python": "excel_model.py",
            "javascript": "excel_model.js",
            "typescript": "excel_model.ts",
            "sql": "excel_model.sql",
            "csharp": "ExcelModel.cs",
            "vba": "ExcelMacro.bas",
        }
        kind = self.cmb_export_fmt.currentData() if hasattr(self, "cmb_export_fmt") else "md"
        default_name = ext_map.get(kind, "export.txt")
        path, _ = QFileDialog.getSaveFileName(
            self, "Simpan Hasil Export", default_name,
            "All Supported (*.md *.py *.js *.ts *.sql *.cs *.bas *.txt)"
        )
        if path:
            try:
                with open(path, "w", encoding="utf-8") as f:
                    f.write(content)
            except OSError as exc:
                QMessageBox.warning(self, "Export Failed", str(exc))
