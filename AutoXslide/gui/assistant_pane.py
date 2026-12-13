"""
AutoXslide Right Collapsible Assistant, Designer, Properties & Export Dock Pane.
"""

from __future__ import annotations
from typing import Any, Dict, List, Optional, Tuple

from PySide6.QtCore import Qt, QTimer, Signal
from PySide6.QtGui import QColor
from PySide6.QtWidgets import (
    QCheckBox, QColorDialog, QComboBox, QDoubleSpinBox, QFrame, QGridLayout,
    QHBoxLayout, QLabel, QLineEdit, QListWidget, QListWidgetItem,
    QPushButton, QScrollArea, QSizePolicy, QTabWidget, QVBoxLayout, QWidget,
)

from engine.ai_assistant import (
    AI_PERSONA_PRESETS, PROVIDER_INFO, SLIDE_JOB_SKILLS, SlideActionSuggestion,
)
from engine.deck_model import ANIMATIONS, DeckModel, SLIDE_LAYOUTS, SlideElement
from engine.i18n import tr


class AssistantPane(QWidget):
    """Right-hand dock hosting Designer Quick Actions, Slide AI, Element Properties & Exports."""

    commandTriggered = Signal(str, dict)
    aiPromptSubmitted = Signal(str, str)
    applySuggestionRequested = Signal(object)
    propertyEdited = Signal(dict)
    elementSelectedFromPane = Signal(str)
    openAiConfigRequested = Signal()
    openPersonaRequested = Signal()

    def __init__(self, deck: DeckModel, cfg: Dict[str, Any], lang: str = "en", parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setObjectName("AssistantPane")
        self.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)
        self.deck = deck
        self.cfg = cfg
        self.lang = lang
        self._last_suggestion: Optional[SlideActionSuggestion] = None
        self._chat_history: List[Tuple[str, str]] = []
        self._syncing_props = False
        self.setMinimumWidth(250)
        self.setMaximumWidth(315)

        root = QVBoxLayout(self)
        root.setContentsMargins(8, 8, 8, 8)
        root.setSpacing(6)

        hdr = QHBoxLayout()
        self.lbl_title = QLabel(tr(lang, "pane_title"))
        self.lbl_title.setStyleSheet("font-weight:700; font-size:9.5pt;")
        self.lbl_slide_tag = QLabel("Slide 1")
        hdr.addWidget(self.lbl_title)
        hdr.addStretch(1)
        hdr.addWidget(self.lbl_slide_tag)
        root.addLayout(hdr)

        self.tabs = QTabWidget()
        root.addWidget(self.tabs, 1)

        self._build_designer_tab()
        self._build_ai_tab()
        self._build_props_tab()
        self._build_export_tab()

    def _wrap_scroll(self, inner: QWidget) -> QScrollArea:
        sc = QScrollArea()
        sc.setWidgetResizable(True)
        sc.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        sc.setFrameShape(QScrollArea.Shape.NoFrame)
        sc.setWidget(inner)
        return sc

    def _build_designer_tab(self) -> None:
        w = QWidget()
        lay = QVBoxLayout(w)
        lay.setContentsMargins(8, 8, 8, 8)
        lay.setSpacing(8)

        self.lbl_sug_title = QLabel(tr(self.lang, "sug_title"))
        self.lbl_sug_title.setStyleSheet("font-weight:700; font-size:9.5pt;")
        self.lbl_sug_sub = QLabel(tr(self.lang, "sug_subtitle"))
        self.lbl_sug_sub.setWordWrap(True)
        lay.addWidget(self.lbl_sug_title)
        lay.addWidget(self.lbl_sug_sub)

        self._qa_btns = []
        b_maker = QPushButton("AI Slide Maker (Unlimited)...")
        b_maker.setObjectName("slidePrimary")
        b_maker.clicked.connect(lambda: self.commandTriggered.emit("open_ai_slide_maker", {}))
        lay.addWidget(b_maker)
        quick_actions = [
            ("qa_new_kpi", "insert_kpi_slide", True),
            ("qa_new_chart", "insert_chart", False),
            ("qa_tidy_align", "align_element", False),
            ("qa_gen_notes", "auto_gen_notes", False),
            ("qa_audit_fix", "auto_audit_fix", False),
        ]
        for key, cmd, prim in quick_actions:
            b = QPushButton(tr(self.lang, key))
            if prim:
                b.setObjectName("slidePrimary")
            b.clicked.connect(lambda _=False, c=cmd: self.commandTriggered.emit(c, {"kind": "chart_bar", "mode": "center_h"}))
            lay.addWidget(b)
            self._qa_btns.append((b, key))

        lay.addWidget(QLabel("Quick Slide Layouts:"))
        grid = QGridLayout()
        grid.setSpacing(5)
        for idx, lt in enumerate(SLIDE_LAYOUTS):
            lb = QPushButton(lt.replace("_", " ").title())
            lb.clicked.connect(lambda _=False, l=lt: self.commandTriggered.emit("set_slide_layout", {"layout": l}))
            grid.addWidget(lb, idx // 2, idx % 2)
        lay.addLayout(grid)
        lay.addStretch(1)
        self.tabs.addTab(self._wrap_scroll(w), tr(self.lang, "tab_designer"))

    def _build_ai_tab(self) -> None:
        w = QWidget()
        lay = QVBoxLayout(w)
        lay.setContentsMargins(8, 8, 8, 8)
        lay.setSpacing(6)

        cfg_bar = QFrame()
        cfg_bar.setObjectName("AiConfigSummaryBar")
        cbl = QVBoxLayout(cfg_bar)
        cbl.setContentsMargins(8, 6, 8, 6)
        cbl.setSpacing(5)

        row_top = QHBoxLayout()
        self.lbl_engine = QLabel(tr(self.lang, "ai_ready"))
        self.lbl_engine.setStyleSheet("font-size:8pt; font-weight:600;")
        self.lbl_engine.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Fixed)
        self.btn_ai_cfg = QPushButton("API...")
        self.btn_ai_cfg.setFixedWidth(56)
        self.btn_ai_cfg.clicked.connect(self.openAiConfigRequested.emit)
        row_top.addWidget(self.lbl_engine, 1)
        row_top.addWidget(self.btn_ai_cfg)
        cbl.addLayout(row_top)

        self.cmb_skill = QComboBox()
        self.cmb_skill.setSizeAdjustPolicy(QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon)
        self.cmb_skill.setMinimumContentsLength(12)
        for sk in SLIDE_JOB_SKILLS:
            self.cmb_skill.addItem(sk["name"], sk["id"])
        cbl.addWidget(self.cmb_skill)

        row_pers = QHBoxLayout()
        self.cmb_persona = QComboBox()
        self.cmb_persona.setSizeAdjustPolicy(QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon)
        self.cmb_persona.setMinimumContentsLength(10)
        for pr in AI_PERSONA_PRESETS:
            self.cmb_persona.addItem(pr["name"], pr["id"])
        idx_p = self.cmb_persona.findData(str(self.cfg.get("ai_persona") or "direct"))
        if idx_p >= 0:
            self.cmb_persona.setCurrentIndex(idx_p)
        self.cmb_persona.currentIndexChanged.connect(
            lambda: self.cfg.__setitem__("ai_persona", self.cmb_persona.currentData())
        )
        self.btn_edit_persona = QPushButton("Persona...")
        self.btn_edit_persona.setFixedWidth(74)
        self.btn_edit_persona.clicked.connect(self.openPersonaRequested.emit)
        row_pers.addWidget(self.cmb_persona, 1)
        row_pers.addWidget(self.btn_edit_persona)
        cbl.addLayout(row_pers)
        lay.addWidget(cfg_bar, 0)

        self.ai_scroll = QScrollArea()
        self.ai_scroll.setWidgetResizable(True)
        self.ai_scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.ai_scroll.setFrameShape(QFrame.Shape.NoFrame)
        self.ai_feed_widget = QWidget()
        self.ai_feed_lay = QVBoxLayout(self.ai_feed_widget)
        self.ai_feed_lay.setSizeConstraint(QVBoxLayout.SizeConstraint.SetMinAndMaxSize)
        self.ai_feed_lay.setContentsMargins(2, 4, 2, 4)
        self.ai_feed_lay.setSpacing(7)
        self.ai_feed_lay.addStretch()
        self.ai_scroll.setWidget(self.ai_feed_widget)
        lay.addWidget(self.ai_scroll, 1)

        self.btn_apply_ai = QPushButton(tr(self.lang, "apply_action"))
        self.btn_apply_ai.setObjectName("slidePrimary")
        self.btn_apply_ai.setVisible(False)
        self.btn_apply_ai.clicked.connect(lambda: self.applySuggestionRequested.emit(self._last_suggestion))
        lay.addWidget(self.btn_apply_ai)

        chips_row = QGridLayout()
        chips_row.setSpacing(4)
        for c_idx, (chip_lbl, chip_prompt, chip_skill) in enumerate([
            ("Cards Grid", "Ubah slide ini jadi Card Grid modern", "visual_layout"),
            ("Timeline Flow", "Ubah slide ini jadi Timeline Flow", "visual_layout"),
            ("Beautify Deck", "Beautify seluruh deck agar aesthetic", "design_audit"),
            ("Q&A Prep", "Siapkan pertanyaan Q&A penguji", "speaker_coach"),
        ]):
            bc = QPushButton(chip_lbl)
            bc.setStyleSheet("padding: 3px 6px; font-size: 8pt;")
            bc.clicked.connect(lambda _=False, p=chip_prompt, s=chip_skill: self._trigger_chip(p, s))
            chips_row.addWidget(bc, c_idx // 2, c_idx % 2)
        lay.addLayout(chips_row)

        row_in = QHBoxLayout()
        self.ai_input = QLineEdit()
        self.ai_input.setPlaceholderText("Ask AI or describe slide...")
        self.ai_input.returnPressed.connect(self._send_ai)
        self.btn_send = QPushButton(tr(self.lang, "send"))
        self.btn_send.setObjectName("slidePrimary")
        self.btn_send.clicked.connect(self._send_ai)
        row_in.addWidget(self.ai_input, 1)
        row_in.addWidget(self.btn_send)
        lay.addLayout(row_in)

        self.tabs.addTab(w, tr(self.lang, "tab_ai"))

    def _build_props_tab(self) -> None:
        w = QWidget()
        lay = QVBoxLayout(w)
        lay.setContentsMargins(8, 8, 8, 8)
        lay.setSpacing(6)

        self.lbl_prop_kind = QLabel("No element selected — click an element on canvas.")
        self.lbl_prop_kind.setWordWrap(True)
        self.lbl_prop_kind.setStyleSheet("font-weight:700;")
        lay.addWidget(self.lbl_prop_kind)

        g = QGridLayout()
        self.spn_x = self._num_spin(0, 2400)
        self.spn_y = self._num_spin(0, 1800)
        self.spn_w = self._num_spin(4, 2400)
        self.spn_h = self._num_spin(4, 1800)
        self.spn_rot = self._num_spin(-360, 360)
        self.spn_fs = self._num_spin(8, 120)

        g.addWidget(QLabel("X (pt):"), 0, 0)
        g.addWidget(self.spn_x, 0, 1)
        g.addWidget(QLabel("Y (pt):"), 0, 2)
        g.addWidget(self.spn_y, 0, 3)
        g.addWidget(QLabel("W (pt):"), 1, 0)
        g.addWidget(self.spn_w, 1, 1)
        g.addWidget(QLabel("H (pt):"), 1, 2)
        g.addWidget(self.spn_h, 1, 3)
        g.addWidget(QLabel("Font:"), 2, 0)
        g.addWidget(self.spn_fs, 2, 1)
        g.addWidget(QLabel("Rotate:"), 2, 2)
        g.addWidget(self.spn_rot, 2, 3)
        lay.addLayout(g)

        for sp in (self.spn_x, self.spn_y, self.spn_w, self.spn_h, self.spn_rot, self.spn_fs):
            sp.valueChanged.connect(self._emit_props)

        row_col = QHBoxLayout()
        b_fill = QPushButton("Fill Color")
        b_border = QPushButton("Border Color")
        b_tcol = QPushButton("Text Color")
        b_fill.clicked.connect(lambda: self._pick_prop_color("fill_color"))
        b_border.clicked.connect(lambda: self._pick_prop_color("border_color"))
        b_tcol.clicked.connect(lambda: self._pick_prop_color("text_color"))
        row_col.addWidget(b_fill)
        row_col.addWidget(b_border)
        row_col.addWidget(b_tcol)
        lay.addLayout(row_col)

        row_fx = QHBoxLayout()
        self.chk_shadow = QCheckBox("Drop Shadow")
        self.chk_shadow.toggled.connect(self._emit_props)
        b_grad = QPushButton("Gradient End")
        b_grad.clicked.connect(lambda: self._pick_prop_color("gradient_end"))
        b_nograd = QPushButton("Solid")
        b_nograd.clicked.connect(lambda: self.propertyEdited.emit({"gradient_end": ""}))
        row_fx.addWidget(self.chk_shadow)
        row_fx.addWidget(b_grad)
        row_fx.addWidget(b_nograd)
        lay.addLayout(row_fx)

        row_op = QHBoxLayout()
        row_op.addWidget(QLabel("Opacity:"))
        self.spn_opacity = QDoubleSpinBox()
        self.spn_opacity.setRange(0.1, 1.0)
        self.spn_opacity.setSingleStep(0.1)
        self.spn_opacity.setValue(1.0)
        self.spn_opacity.setMaximumWidth(64)
        self.spn_opacity.valueChanged.connect(self._emit_props)
        row_op.addWidget(self.spn_opacity)
        self.cmb_dash = QComboBox()
        self.cmb_dash.addItem("Solid", "solid")
        self.cmb_dash.addItem("Dashed", "dash")
        self.cmb_dash.addItem("Dotted", "dot")
        self.cmb_dash.currentIndexChanged.connect(self._emit_props)
        row_op.addWidget(self.cmb_dash)
        b_eye_drop = QPushButton("Eyedropper")
        b_eye_drop.clicked.connect(lambda: self.commandTriggered.emit("start_eyedropper", {"target": "fill_color"}))
        row_op.addWidget(b_eye_drop, 1)
        lay.addLayout(row_op)

        row_flip = QHBoxLayout()
        self.chk_flip_h = QCheckBox("Flip H")
        self.chk_flip_v = QCheckBox("Flip V")
        self.chk_flip_h.toggled.connect(self._emit_props)
        self.chk_flip_v.toggled.connect(self._emit_props)
        self.ed_alt_text = QLineEdit()
        self.ed_alt_text.setPlaceholderText("Alt Text (Accessibility)...")
        self.ed_alt_text.editingFinished.connect(self._emit_props)
        row_flip.addWidget(self.chk_flip_h)
        row_flip.addWidget(self.chk_flip_v)
        row_flip.addWidget(self.ed_alt_text, 1)
        lay.addLayout(row_flip)

        self.cmb_el_anim = QComboBox()
        for a in ANIMATIONS:
            self.cmb_el_anim.addItem(f"Anim: {a.replace('_', ' ').title()}", a)
        self.cmb_el_anim.currentIndexChanged.connect(self._emit_props)
        lay.addWidget(self.cmb_el_anim)

        self.btn_edit_special = QPushButton("Edit Chart / Table Data...")
        self.btn_edit_special.setObjectName("slidePrimary")
        self.btn_edit_special.setVisible(False)
        self.btn_edit_special.clicked.connect(lambda: self.commandTriggered.emit("edit_selected_data", {}))
        lay.addWidget(self.btn_edit_special)

        lay.addWidget(QLabel("Selection Pane (Slide Objects):"))
        self.lst_objects = QListWidget()
        self.lst_objects.setMaximumHeight(130)
        self.lst_objects.itemClicked.connect(self._on_obj_list_clicked)
        lay.addWidget(self.lst_objects)

        row_obj_act = QHBoxLayout()
        b_vis = QPushButton("Show / Hide")
        b_lock = QPushButton("Lock / Unlock")
        b_vis.clicked.connect(lambda: self.commandTriggered.emit("toggle_element_visible", {}))
        b_lock.clicked.connect(lambda: self.commandTriggered.emit("toggle_element_locked", {}))
        row_obj_act.addWidget(b_vis)
        row_obj_act.addWidget(b_lock)
        lay.addLayout(row_obj_act)

        lay.addStretch(1)
        self.tabs.addTab(self._wrap_scroll(w), tr(self.lang, "tab_props"))

    def _num_spin(self, lo: int, hi: int) -> QDoubleSpinBox:
        sp = QDoubleSpinBox()
        sp.setRange(lo, hi)
        sp.setDecimals(1)
        sp.setMaximumWidth(82)
        return sp

    def _build_export_tab(self) -> None:
        w = QWidget()
        lay = QVBoxLayout(w)
        lay.setContentsMargins(8, 8, 8, 8)
        lay.setSpacing(8)
        lbl = QLabel("Export Presentation")
        lbl.setStyleSheet("font-weight:700; font-size:9.5pt;")
        lay.addWidget(lbl)
        items = [
            ("Save PowerPoint (.pptx)", "save_deck", True),
            ("Export Vector PDF (.pdf)", "export_pdf", False),
            ("Export Interactive HTML5 (.html)", "export_html", False),
            ("Export PNG Slide Images...", "export_pngs", False),
            ("Export Markdown Outline (.md)", "export_md", False),
        ]
        for label, cmd, prim in items:
            b = QPushButton(label)
            if prim:
                b.setObjectName("slidePrimary")
            b.clicked.connect(lambda _=False, c=cmd: self.commandTriggered.emit(c, {}))
            lay.addWidget(b)
        lay.addStretch(1)
        self.tabs.addTab(self._wrap_scroll(w), tr(self.lang, "tab_export"))

    def _trigger_chip(self, prompt_text: str, skill: str) -> None:
        self.append_user_message(prompt_text)
        self.aiPromptSubmitted.emit(prompt_text, skill)

    def _send_ai(self) -> None:
        q = self.ai_input.text().strip()
        if not q:
            return
        self.ai_input.clear()
        self.append_user_message(q)
        self.aiPromptSubmitted.emit(q, str(self.cmb_skill.currentData() or "auto"))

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

    def show_ai_reply(self, provider: str, text: str, action: Optional[SlideActionSuggestion]) -> None:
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
            b_act.setObjectName("slidePrimary")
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
        idx_p = self.cmb_persona.findData(str(self.cfg.get("ai_persona") or "direct"))
        if idx_p >= 0:
            self.cmb_persona.blockSignals(True)
            self.cmb_persona.setCurrentIndex(idx_p)
            self.cmb_persona.blockSignals(False)

    def sync_selection(self, slide_num: int, el: Optional[SlideElement]) -> None:
        self.lbl_slide_tag.setText(f"Slide {slide_num}")
        self._syncing_props = True
        self.lst_objects.clear()
        s = self.deck.active_slide
        if s is not None:
            for item_el in reversed(s.elements):
                vis_tag = "" if getattr(item_el, "visible", True) else "[Hidden] "
                lock_tag = "[Lock] " if getattr(item_el, "locked", False) else ""
                grp_tag = f"[{item_el.group_id[:6]}] " if getattr(item_el, "group_id", "") else ""
                preview = (item_el.text or item_el.kind).replace("\n", " ")[:22]
                li = QListWidgetItem(f"{vis_tag}{lock_tag}{grp_tag}{item_el.kind}: {preview}")
                li.setData(Qt.ItemDataRole.UserRole, item_el.id)
                self.lst_objects.addItem(li)
                if el is not None and item_el.id == el.id:
                    self.lst_objects.setCurrentItem(li)

        if el is None:
            self.lbl_prop_kind.setText("No element selected — click an element on canvas.")
            self.btn_edit_special.setVisible(False)
        else:
            lnk = f" | Link: {el.link_target}" if getattr(el, "link_target", "") else ""
            self.lbl_prop_kind.setText(f"Selected: {el.kind} ({el.id}){lnk}")
            self.spn_x.setValue(el.x)
            self.spn_y.setValue(el.y)
            self.spn_w.setValue(el.w)
            self.spn_h.setValue(el.h)
            self.spn_rot.setValue(el.rotation)
            self.spn_fs.setValue(el.font_size)
            self.chk_shadow.setChecked(bool(getattr(el, "shadow", False)))
            self.spn_opacity.setValue(float(getattr(el, "opacity", 1.0)))
            idx_d = self.cmb_dash.findData(getattr(el, "border_dash", "solid") or "solid")
            if idx_d >= 0:
                self.cmb_dash.setCurrentIndex(idx_d)
            self.chk_flip_h.setChecked(bool(getattr(el, "flip_h", False)))
            self.chk_flip_v.setChecked(bool(getattr(el, "flip_v", False)))
            self.ed_alt_text.setText(str(getattr(el, "alt_text", "") or ""))
            idx_a = self.cmb_el_anim.findData(el.animation)
            if idx_a >= 0:
                self.cmb_el_anim.setCurrentIndex(idx_a)
            self.btn_edit_special.setVisible(el.kind == "table" or el.kind.startswith("chart_"))
        self._syncing_props = False

    def _on_obj_list_clicked(self, item: QListWidgetItem) -> None:
        if not self._syncing_props:
            eid = item.data(Qt.ItemDataRole.UserRole)
            if eid:
                self.elementSelectedFromPane.emit(str(eid))

    def _emit_props(self) -> None:
        if self._syncing_props:
            return
        self.propertyEdited.emit({
            "x": self.spn_x.value(),
            "y": self.spn_y.value(),
            "w": self.spn_w.value(),
            "h": self.spn_h.value(),
            "rotation": self.spn_rot.value(),
            "font_size": self.spn_fs.value(),
            "shadow": self.chk_shadow.isChecked(),
            "opacity": self.spn_opacity.value(),
            "border_dash": self.cmb_dash.currentData() or "solid",
            "flip_h": self.chk_flip_h.isChecked(),
            "flip_v": self.chk_flip_v.isChecked(),
            "alt_text": self.ed_alt_text.text().strip(),
            "animation": self.cmb_el_anim.currentData(),
        })

    def _pick_prop_color(self, field: str) -> None:
        col = QColorDialog.getColor(QColor("#D24726"), self, "Select Color")
        if col.isValid():
            self.propertyEdited.emit({field: col.name().upper()})

    def set_language(self, lang: str) -> None:
        self.lang = lang
        self.lbl_title.setText(tr(lang, "pane_title"))
        self.lbl_sug_title.setText(tr(lang, "sug_title"))
        self.lbl_sug_sub.setText(tr(lang, "sug_subtitle"))
        for b, key in self._qa_btns:
            b.setText(tr(lang, key))
        self.tabs.setTabText(0, tr(lang, "tab_designer"))
        self.tabs.setTabText(1, tr(lang, "tab_ai"))
        self.tabs.setTabText(2, tr(lang, "tab_props"))
        self.tabs.setTabText(3, tr(lang, "tab_export"))
        self.btn_send.setText(tr(lang, "send"))
        if not self._last_suggestion:
            self.btn_apply_ai.setText(tr(lang, "apply_action"))
