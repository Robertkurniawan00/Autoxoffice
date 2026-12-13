"""
AutoXword Right Inspector & AI Writing Assistant Dock:
- Writing AI Tab: Summary, Grammar Audit, Formal Rewrite, Draft Memo, multi-provider chat & Insert
- Page & Props Tab: Quick Margins/Orientation/Columns/Watermark + Readability Score + Open Comments
- Export Tab: Save .docx, Export PDF, HTML5, Markdown, RTF, Plain Text
"""

from __future__ import annotations
from typing import Any, Dict, List, Optional, Tuple

from PySide6.QtCore import QTimer, Qt, Signal
from PySide6.QtWidgets import (
    QComboBox, QFrame, QGridLayout, QHBoxLayout, QLabel, QLineEdit,
    QProgressBar, QPushButton, QScrollArea, QSizePolicy, QSpinBox, QTabWidget, QVBoxLayout, QWidget,
)

from engine.ai_assistant import AI_PERSONA_PRESETS, PROVIDER_INFO, DocActionSuggestion
from engine.doc_audit import compute_readability_score
from engine.doc_model import WordDocumentModel
from engine.i18n import tr


class WordAssistantPane(QWidget):
    """Right docked AI Writer, Document Properties & Export studio (1024x680 friendly)."""

    commandTriggered = Signal(str, dict)
    aiPromptSubmitted = Signal(str, str)  # prompt, skill
    applySuggestionRequested = Signal(object)
    openAiConfigRequested = Signal()

    def __init__(self, doc: WordDocumentModel, cfg: Dict[str, Any], lang: str = "en", parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setObjectName("AssistantPane")
        self.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)
        self.setMinimumWidth(245)
        self.setMaximumWidth(310)
        self.doc = doc
        self.cfg = cfg
        self.lang = lang
        self._last_suggestion: Optional[DocActionSuggestion] = None
        self._chat_history: List[Tuple[str, str]] = []

        root = QVBoxLayout(self)
        root.setContentsMargins(8, 8, 8, 8)
        root.setSpacing(6)

        hdr = QHBoxLayout()
        self.lbl_title = QLabel(tr(lang, "pane_title"))
        self.lbl_title.setStyleSheet("font-weight:700; font-size:10pt;")
        hdr.addWidget(self.lbl_title)
        hdr.addStretch(1)
        root.addLayout(hdr)

        self.tabs = QTabWidget()
        root.addWidget(self.tabs, 1)

        self._build_ai_tab()
        self._build_props_tab()
        self._build_export_tab()
        self.refresh_inspector()

    @staticmethod
    def _wrap_scroll(w: QWidget) -> QScrollArea:
        sc = QScrollArea()
        sc.setWidgetResizable(True)
        sc.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        sc.setFrameShape(QFrame.Shape.NoFrame)
        sc.setWidget(w)
        return sc

    def _build_ai_tab(self) -> None:
        w = QWidget()
        lay = QVBoxLayout(w)
        lay.setContentsMargins(8, 8, 8, 8)
        lay.setSpacing(6)

        # Compact config card (clean header matching AutoXsheet)
        cfg_bar = QFrame()
        cfg_bar.setObjectName("AiConfigSummaryBar")
        cbl = QVBoxLayout(cfg_bar)
        cbl.setContentsMargins(8, 6, 8, 6)
        cbl.setSpacing(5)

        row_top = QHBoxLayout()
        row_top.setSpacing(6)
        self.lbl_engine = QLabel()
        self.lbl_engine.setStyleSheet("font-size:8pt; font-weight:600;")
        self.lbl_engine.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Fixed)
        b_cfg = QPushButton("API...")
        b_cfg.setFixedWidth(54)
        b_cfg.clicked.connect(self.openAiConfigRequested.emit)
        row_top.addWidget(self.lbl_engine, 1)
        row_top.addWidget(b_cfg)
        cbl.addLayout(row_top)

        self.cmb_persona = QComboBox()
        self.cmb_persona.setSizeAdjustPolicy(QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon)
        self.cmb_persona.setMinimumContentsLength(10)
        for pid, plbl, _desc in AI_PERSONA_PRESETS:
            self.cmb_persona.addItem(f"Tone: {plbl}", pid)
        self.cmb_persona.currentIndexChanged.connect(self._on_persona_changed)
        cbl.addWidget(self.cmb_persona)
        lay.addWidget(cfg_bar, 0)

        # Compact 2x2 skill chips matching AutoXsheet
        q_wrap = QWidget()
        q_grid = QGridLayout(q_wrap)
        q_grid.setContentsMargins(0, 0, 0, 0)
        q_grid.setSpacing(4)
        skills = [
            ("Summarize", "summarize", "Summarize Document"),
            ("Audit Grammar", "grammar", "Audit & Fix Grammar"),
            ("Formal Rewrite", "formal", "Rewrite Selection Formally"),
            ("Draft Memo", "memo", "Draft Executive Memo"),
            ("Abstrak / Abstract", "abstract", "Draft Academic Abstract"),
            ("Matriks Pustaka", "literature", "Insert Literature Review Matrix"),
        ]
        for idx, (label, sk, full_prompt) in enumerate(skills):
            b = QPushButton(label)
            b.setStyleSheet("padding: 4px 6px; font-size: 8.5pt;")
            b.clicked.connect(lambda _=False, s=sk, fp=full_prompt: self._trigger_chip(fp, s))
            q_grid.addWidget(b, idx // 2, idx % 2)
        lay.addWidget(q_wrap, 0)

        # Clean Chat Bubble ScrollArea matching AutoXsheet
        self.ai_scroll = QScrollArea()
        self.ai_scroll.setWidgetResizable(True)
        self.ai_scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.ai_scroll.setFrameShape(QFrame.Shape.NoFrame)
        self.ai_feed_widget = QWidget()
        self.ai_feed_widget.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Preferred)
        self.ai_feed_lay = QVBoxLayout(self.ai_feed_widget)
        self.ai_feed_lay.setSizeConstraint(QVBoxLayout.SizeConstraint.SetMinAndMaxSize)
        self.ai_feed_lay.setContentsMargins(2, 4, 2, 4)
        self.ai_feed_lay.setSpacing(7)
        self.ai_feed_lay.addStretch()
        self.ai_scroll.setWidget(self.ai_feed_widget)
        lay.addWidget(self.ai_scroll, 1)

        self.btn_apply_ai = QPushButton(tr(self.lang, "apply_doc"))
        self.btn_apply_ai.setObjectName("wordPrimary")
        self.btn_apply_ai.setVisible(False)
        self.btn_apply_ai.clicked.connect(self._apply_last)
        lay.addWidget(self.btn_apply_ai)

        row_in = QHBoxLayout()
        row_in.setSpacing(5)
        self.ed_prompt = QLineEdit()
        self.ed_prompt.setPlaceholderText("Ask Word AI or describe section...")
        self.ed_prompt.returnPressed.connect(self._send)
        self.btn_send = QPushButton(tr(self.lang, "send"))
        self.btn_send.setObjectName("wordPrimary")
        self.btn_send.clicked.connect(self._send)
        row_in.addWidget(self.ed_prompt, 1)
        row_in.addWidget(self.btn_send)
        lay.addLayout(row_in)

        self.tabs.addTab(w, tr(self.lang, "tab_editor"))
        self.refresh_engine_banner()

    def _build_props_tab(self) -> None:
        w = QWidget()
        lay = QVBoxLayout(w)
        lay.setContentsMargins(6, 6, 6, 6)
        lay.setSpacing(6)

        self.lbl_stats = QLabel()
        self.lbl_stats.setWordWrap(True)
        lay.addWidget(self.lbl_stats)

        goal_row = QHBoxLayout()
        goal_row.addWidget(QLabel("Word Goal:"))
        self.spn_goal = QSpinBox()
        self.spn_goal.setRange(50, 50000)
        self.spn_goal.setSingleStep(100)
        self.spn_goal.setValue(int(self.cfg.get("word_goal") or 500))
        self.spn_goal.valueChanged.connect(lambda v: (self.cfg.__setitem__("word_goal", v), self.refresh_inspector()))
        goal_row.addWidget(self.spn_goal)
        lay.addLayout(goal_row)

        self.bar_goal = QProgressBar()
        self.bar_goal.setTextVisible(True)
        lay.addWidget(self.bar_goal)

        quick_cmds = [
            ("Skripsi 4-4-3-3 cm (A4)", "apply_thesis_4433"),
            ("Citation & BibTeX Studio...", "insert_citation"),
            ("Page Setup (Margins/Size)...", "open_page_setup"),
            ("Header && Footer / Page #...", "open_header_footer"),
            ("Set Watermark...", "open_watermark"),
            ("Insert / Refresh TOC", "insert_toc"),
            ("Manage Review Comments...", "open_comments"),
            ("Run Full Readability Audit...", "open_audit"),
        ]
        for label, cmd in quick_cmds:
            b = QPushButton(label)
            b.clicked.connect(lambda _=False, c=cmd: self.commandTriggered.emit(c, {}))
            lay.addWidget(b)
        lay.addStretch(1)
        self.tabs.addTab(self._wrap_scroll(w), tr(self.lang, "tab_props").replace("&", "&&"))

    def _build_export_tab(self) -> None:
        w = QWidget()
        lay = QVBoxLayout(w)
        lay.setContentsMargins(6, 6, 6, 6)
        lay.setSpacing(6)
        items = [
            ("Save Word Document (.docx)", "save_docx", True),
            ("Export Vector PDF (.pdf)", "export_pdf", False),
            ("Export Self-Contained HTML5 (.html)", "export_html", False),
            ("Export Markdown (.md)", "export_md", False),
            ("Export Rich Text (.rtf)", "export_rtf", False),
            ("Export Plain Text (.txt)", "export_txt", False),
        ]
        for label, cmd, prim in items:
            b = QPushButton(label)
            if prim:
                b.setObjectName("wordPrimary")
            b.clicked.connect(lambda _=False, c=cmd: self.commandTriggered.emit(c, {}))
            lay.addWidget(b)
        lay.addStretch(1)
        self.tabs.addTab(self._wrap_scroll(w), tr(self.lang, "tab_export"))

    def _on_persona_changed(self) -> None:
        self.cfg["ai_persona"] = str(self.cmb_persona.currentData() or "direct")

    def _trigger_chip(self, prompt_text: str, skill: str) -> None:
        self.append_user_message(prompt_text)
        self.aiPromptSubmitted.emit(prompt_text, skill)

    def _send(self) -> None:
        txt = self.ed_prompt.text().strip()
        if not txt:
            return
        self.ed_prompt.clear()
        self.append_user_message(txt)
        self.aiPromptSubmitted.emit(txt, "auto")

    def append_user_message(self, text: str) -> None:
        self._chat_history.append(("user", text))
        self._chat_history = self._chat_history[-12:]
        card = QFrame()
        card.setProperty("aiBubble", "user")
        card.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Minimum)
        cl = QVBoxLayout(card)
        cl.setSizeConstraint(QVBoxLayout.SizeConstraint.SetMinAndMaxSize)
        cl.setContentsMargins(8, 6, 8, 6)
        cl.setSpacing(2)
        hdr = QLabel("You")
        hdr.setProperty("bubbleSender", "user")
        body = QLabel(text)
        body.setProperty("bubbleBody", "true")
        body.setWordWrap(True)
        cl.addWidget(hdr)
        cl.addWidget(body)
        self.ai_feed_lay.insertWidget(self.ai_feed_lay.count() - 1, card)
        self._scroll_ai_bottom()

    def _apply_last(self) -> None:
        if self._last_suggestion is not None:
            self.applySuggestionRequested.emit(self._last_suggestion)

    def show_ai_reply(self, provider: str, text: str, action: Optional[DocActionSuggestion]) -> None:
        self._chat_history.append(("assistant", text))
        self._chat_history = self._chat_history[-12:]
        self._last_suggestion = action
        self.btn_apply_ai.setVisible(False)
        card = QFrame()
        card.setProperty("aiBubble", "assistant")
        card.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Minimum)
        cl = QVBoxLayout(card)
        cl.setSizeConstraint(QVBoxLayout.SizeConstraint.SetMinAndMaxSize)
        cl.setContentsMargins(8, 7, 8, 7)
        cl.setSpacing(5)
        hdr = QLabel(provider)
        hdr.setProperty("bubbleSender", "assistant")
        cl.addWidget(hdr)
        body = QLabel(text)
        body.setProperty("bubbleBody", "true")
        body.setWordWrap(True)
        body.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        cl.addWidget(body)
        if action and action.action_type != "none":
            b_act = QPushButton(action.label)
            b_act.setObjectName("wordPrimary")
            b_act.setStyleSheet("padding: 4px 10px; font-size: 8.5pt;")
            b_act.clicked.connect(lambda _=False, a=action: self.applySuggestionRequested.emit(a))
            cl.addWidget(b_act)
        self.ai_feed_lay.insertWidget(self.ai_feed_lay.count() - 1, card)
        self._scroll_ai_bottom()

    def _scroll_ai_bottom(self) -> None:
        sb = self.ai_scroll.verticalScrollBar()
        sb.setValue(sb.maximum())
        QTimer.singleShot(0, lambda: self.ai_scroll.verticalScrollBar().setValue(self.ai_scroll.verticalScrollBar().maximum()))

    def refresh_engine_banner(self) -> None:
        p = str(self.cfg.get("ai_provider") or "local")
        lbl = PROVIDER_INFO.get(p, {}).get("label", "Built-in Free AI")
        self.lbl_engine.setText(f"Engine: {lbl}")
        idx = self.cmb_persona.findData(str(self.cfg.get("ai_persona") or "direct"))
        if idx >= 0:
            self.cmb_persona.blockSignals(True)
            self.cmb_persona.setCurrentIndex(idx)
            self.cmb_persona.blockSignals(False)

    def refresh_inspector(self) -> None:
        st = self.doc.get_statistics()
        flesch = compute_readability_score(self.doc.plain_text())
        sec = self.doc.section
        self.lbl_stats.setText(
            f"Title: {self.doc.title}\n"
            f"Words: {st['words']} | Est. Pages: {st['pages']} | Read: ~{st['reading_minutes']} min\n"
            f"Readability (Flesch): {flesch} / 100\n"
            f"Page: {sec.page_size} • {sec.orientation.title()} • {sec.columns} col(s)\n"
            f"Watermark: {sec.watermark or 'None'}\n"
            f"Open Comments: {st['open_comments']} | Tracked: {st['tracked_changes']}"
        )
        goal = max(1, self.spn_goal.value() if hasattr(self, "spn_goal") else 500)
        if hasattr(self, "bar_goal"):
            self.bar_goal.setMaximum(goal)
            self.bar_goal.setValue(min(goal, st["words"]))
            pct = min(100, int(round(st["words"] / goal * 100)))
            self.bar_goal.setFormat(f"{st['words']} / {goal} words ({pct}%)")

    def set_language(self, lang: str) -> None:
        self.lang = lang
        self.lbl_title.setText(tr(lang, "pane_title"))
        self.tabs.setTabText(0, tr(lang, "tab_editor"))
        self.tabs.setTabText(1, tr(lang, "tab_props").replace("&", "&&"))
        self.tabs.setTabText(2, tr(lang, "tab_export"))
        self.btn_send.setText(tr(lang, "send"))
        if not self._last_suggestion:
            self.btn_apply_ai.setText(tr(lang, "apply_doc"))
