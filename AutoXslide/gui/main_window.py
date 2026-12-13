"""
AutoXslide Main Application Window.
Connects Fluent PowerPoint Ribbon, Slide Thumbnail Sorter, Interactive Slide Canvas,
Grid Sorter, Speaker Notes, Assistant/AI/Inspector Dock, Presenter View, and File I/O.
"""

from __future__ import annotations
import base64
import os
import time
from typing import Any, Dict, Optional

from PySide6.QtCore import Qt, QTimer
from PySide6.QtGui import QColor, QGuiApplication, QKeySequence, QShortcut
from PySide6.QtWidgets import (
    QApplication, QColorDialog, QComboBox, QDialog, QFileDialog, QLineEdit, QMainWindow,
    QMessageBox, QPlainTextEdit, QSplitter, QStackedWidget, QTextEdit, QVBoxLayout, QWidget,
)

from engine.ai_assistant import (
    SlideActionSuggestion, apply_ai_suggestion, ask_presentation_assistant,
)
from engine.deck_audit import auto_fix_deck_issues
from engine.deck_model import (
    DeckModel, SlideElement, SlideItem, _new_id, create_sample_deck,
)
from engine.portable_config import (
    load_portable_config, push_recent_file, save_portable_config,
)
from engine.pptx_io import (
    export_markdown_outline, export_speaker_script_txt, import_csv_to_slide,
    open_any_deck_file, save_deck_json, save_pptx,
)
from engine.slide_renderer import (
    export_deck_html, export_deck_pdf, export_handout_pdf, export_slides_png,
)
from .assistant_pane import AssistantPane
from .notes_and_status import FileBackstageDialog, SlideStatusBar, SpeakerNotesBar
from .presenter_window import PresenterConsoleDialog, SlideShowWindow
from .slide_canvas import SlideStageContainer
from .slide_icons import make_app_window_icon, resolve_icon_pack, set_active_icon_pack
from .slide_ribbon import SlideRibbonBar, TopTitleBar
from .slide_sorter import NotesPageViewWidget, ReadingViewWidget, SlideGridSorterView, SlideThumbnailPane
from .slide_styles import apply_combo_theme, build_slide_palette, build_slide_qss
from .slide_tools import (
    AboutDialog, AiEngineDialog, AISlideMakerDialog, ChartEditorDialog, CustomSlideSizeDialog,
    DeckAuditDialog, DeckCompareDialog, FindReplaceDialog, HeaderFooterDialog,
    ImagePaletteDialog, InsertLinkDialog, McpHubDialog, OutlineDeckGeneratorDialog, PersonaEditorDialog,
    RecipeDialog, RehearsalTimingsDialog, ReplaceFontDialog, SectionManagerDialog, ShortcutsDialog,
    SlideCommentsDialog, SlideMasterDialog, SlideOptionsDialog, SymbolEquationDialog,
    TableEditorDialog, WordCountStatsDialog,
)


class SlideMainWindow(QMainWindow):
    """Main Desktop Presentation Studio Window."""

    def __init__(self):
        super().__init__()
        self.cfg: Dict[str, Any] = load_portable_config()
        self.lang: str = str(self.cfg.get("language") or "en")
        self.theme_id: str = str(self.cfg.get("theme") or "obsidian_pro")
        self.icon_pack_pref: str = str(self.cfg.get("icon_pack") or "auto")
        self.autosave_enabled: bool = bool(self.cfg.get("autosave", False))

        self.deck: DeckModel = create_sample_deck()
        self._clipboard_el: Optional[Dict[str, Any]] = None
        self._show_win: Optional[SlideShowWindow] = None
        self._loop_show: bool = False

        self.setWindowTitle("AutoXslide — Presentation & Automation Studio")
        self.setWindowIcon(make_app_window_icon())
        scr = QGuiApplication.primaryScreen()
        avail = scr.availableGeometry() if scr is not None else None
        if avail is not None:
            init_w = max(840, min(1140, avail.width() - 24))
            init_h = max(540, min(680, avail.height() - 28))
        else:
            init_w, init_h = 1120, 660
        self.resize(init_w, init_h)
        self.setMinimumSize(820, 520)

        central = QWidget()
        self.setCentralWidget(central)
        vroot = QVBoxLayout(central)
        vroot.setContentsMargins(0, 0, 0, 0)
        vroot.setSpacing(0)

        # Title + Ribbon
        self.title_bar = TopTitleBar(lang=self.lang, theme_id=self.theme_id)
        self.ribbon = SlideRibbonBar(lang=self.lang)
        self.title_bar.set_completer_commands(self.ribbon.command_catalog())
        vroot.addWidget(self.title_bar)
        vroot.addWidget(self.ribbon)

        # Center splitter (Left Thumbnail Sorter | Stage + Notes | Right Assistant)
        self.center_stack = QStackedWidget()
        vroot.addWidget(self.center_stack, 1)

        # Page 0: Normal Editor View
        normal_page = QWidget()
        nlay = QVBoxLayout(normal_page)
        nlay.setContentsMargins(0, 0, 0, 0)
        nlay.setSpacing(0)

        self.splitter = QSplitter(Qt.Orientation.Horizontal)
        self.sorter_pane = SlideThumbnailPane(self.deck)

        mid_col = QWidget()
        mlay = QVBoxLayout(mid_col)
        mlay.setContentsMargins(0, 0, 0, 0)
        mlay.setSpacing(0)
        self.stage = SlideStageContainer(self.deck)
        self.notes_bar = SpeakerNotesBar(lang=self.lang)
        self.notes_bar.setVisible(bool(self.cfg.get("show_notes", True)))
        mlay.addWidget(self.stage, 1)
        mlay.addWidget(self.notes_bar)

        self.assistant = AssistantPane(self.deck, self.cfg, lang=self.lang)
        self.splitter.addWidget(self.sorter_pane)
        self.splitter.addWidget(mid_col)
        self.splitter.addWidget(self.assistant)
        self.splitter.setStretchFactor(0, 0)
        self.splitter.setStretchFactor(1, 1)
        self.splitter.setStretchFactor(2, 0)
        self.splitter.setSizes([170, 580, 270])

        nlay.addWidget(self.splitter, 1)
        self.center_stack.addWidget(normal_page)

        # Page 1: Full Slide Sorter Grid View
        self.grid_sorter = SlideGridSorterView(self.deck)
        self.center_stack.addWidget(self.grid_sorter)

        # Page 2: Notes Page View
        self.notes_page_view = NotesPageViewWidget(self.deck)
        self.center_stack.addWidget(self.notes_page_view)

        # Page 3: Reading View
        self.reading_view = ReadingViewWidget(self.deck)
        self.center_stack.addWidget(self.reading_view)

        # Status Bar
        self.status_bar = SlideStatusBar(lang=self.lang)
        vroot.addWidget(self.status_bar)

        self._wire_signals()
        self._setup_shortcuts()
        self.apply_theme_and_icons(self.theme_id, self.icon_pack_pref, persist=False)
        self._refresh_all(refresh_thumbs=True)

        self._autosave_timer = QTimer(self)
        self._autosave_timer.setInterval(45000)
        self._autosave_timer.timeout.connect(self._on_autosave_tick)
        if self.autosave_enabled:
            self._autosave_timer.start()

    def _wire_signals(self) -> None:
        self.title_bar.commandTriggered.connect(self.execute_command)
        self.title_bar.searchSubmitted.connect(lambda q: (self.assistant.append_user_message(q), self._handle_ai_prompt(q, "auto")))
        self.title_bar.languageChanged.connect(self.set_language)
        self.title_bar.themeChanged.connect(lambda tid: self.apply_theme_and_icons(tid, self.icon_pack_pref, persist=True))
        self.title_bar.fullscreenToggled.connect(self.toggle_fullscreen)
        self.title_bar.assistantToggled.connect(lambda: self.assistant.setVisible(not self.assistant.isVisible()))

        self.ribbon.commandTriggered.connect(self.execute_command)
        self.ribbon.fileTabClicked.connect(self._open_file_backstage)

        self.sorter_pane.slideSelected.connect(self._select_slide)
        self.sorter_pane.slideActionRequested.connect(self._handle_slide_sorter_action)
        self.grid_sorter.slideSelected.connect(self._on_grid_slide_selected)
        self.grid_sorter.slideActivated.connect(self._activate_slide_from_grid)
        self.notes_page_view.backToNormal.connect(lambda: self.execute_command("set_view_mode", {"mode": "normal"}))
        self.notes_page_view.notesEdited.connect(self._on_notes_edited)
        self.reading_view.backToNormal.connect(lambda: self.execute_command("set_view_mode", {"mode": "normal"}))

        self.stage.canvas.selectionChanged.connect(self._on_canvas_selection)
        self.stage.canvas.deckMutated.connect(lambda _why: self._on_deck_mutated())
        self.stage.canvas.elementEditRequested.connect(self._edit_special_element)
        self.stage.canvas.colorSampled.connect(self._on_color_sampled)
        self.stage.zoomAutoUpdated.connect(self._sync_status_bar)

        self.notes_bar.notesEdited.connect(self._on_notes_edited)

        self.status_bar.viewModeSelected.connect(lambda m: self.execute_command("set_view_mode", {"mode": m}))
        self.status_bar.presentRequested.connect(lambda: self.execute_command("present_start", {}))
        self.status_bar.zoomChanged.connect(self._on_manual_zoom)
        self.status_bar.zoomFitRequested.connect(lambda: self.execute_command("zoom_fit", {}))

        self.assistant.commandTriggered.connect(self.execute_command)
        self.assistant.aiPromptSubmitted.connect(self._handle_ai_prompt)
        self.assistant.applySuggestionRequested.connect(self._apply_ai_action)
        self.assistant.propertyEdited.connect(self._on_property_edited)
        self.assistant.elementSelectedFromPane.connect(self._select_element_by_id)
        self.assistant.openAiConfigRequested.connect(self._open_ai_config)
        self.assistant.openPersonaRequested.connect(self._open_persona_editor)

    def _setup_shortcuts(self) -> None:
        QShortcut(QKeySequence("Ctrl+S"), self, lambda: self.execute_command("save_deck", {}))
        QShortcut(QKeySequence("Ctrl+Z"), self, lambda: self.execute_command("undo", {}))
        QShortcut(QKeySequence("Ctrl+Y"), self, lambda: self.execute_command("redo", {}))
        QShortcut(QKeySequence("Ctrl+M"), self, lambda: self.execute_command("new_slide", {}))
        QShortcut(QKeySequence("Ctrl+D"), self, lambda: self.execute_command("duplicate_element", {}))
        QShortcut(QKeySequence("Ctrl+G"), self, lambda: self.execute_command("group_selected", {}))
        QShortcut(QKeySequence("Ctrl+Shift+G"), self, lambda: self.execute_command("ungroup_selected", {}))
        QShortcut(QKeySequence("Ctrl+F"), self, lambda: self.execute_command("open_find_replace", {}))
        QShortcut(QKeySequence("Ctrl+H"), self, lambda: self.execute_command("open_find_replace", {}))
        QShortcut(QKeySequence("Ctrl+C"), self, self._shortcut_copy)
        QShortcut(QKeySequence("Ctrl+X"), self, self._shortcut_cut)
        QShortcut(QKeySequence("Ctrl+V"), self, self._shortcut_paste)
        QShortcut(QKeySequence("Ctrl+A"), self, self._shortcut_select_all)
        QShortcut(QKeySequence("F5"), self, lambda: self.execute_command("present_start", {}))
        QShortcut(QKeySequence("Shift+F5"), self, lambda: self.execute_command("present_current", {}))
        QShortcut(QKeySequence("F11"), self, self.toggle_fullscreen)

    def _focus_in_text_input(self) -> bool:
        fw = QApplication.focusWidget()
        return isinstance(fw, (QLineEdit, QTextEdit, QPlainTextEdit))

    def _shortcut_copy(self) -> None:
        if not self._focus_in_text_input():
            self.execute_command("copy_element", {})

    def _shortcut_cut(self) -> None:
        if not self._focus_in_text_input():
            self.execute_command("cut_element", {})

    def _shortcut_paste(self) -> None:
        if not self._focus_in_text_input():
            self.execute_command("paste_element", {})

    def _shortcut_select_all(self) -> None:
        if self._focus_in_text_input():
            return
        s = self.deck.active_slide
        if s is None:
            return
        self.stage.canvas.selected_ids = [
            e.id for e in s.elements if getattr(e, "visible", True) and e.role != "accent_bar"
        ]
        self.stage.canvas.update()
        self._on_canvas_selection(self.stage.canvas.selected_id)

    def closeEvent(self, event) -> None:
        self.stage.canvas._commit_inline_editor()
        if self.deck.is_dirty:
            ans = QMessageBox.question(
                self,
                "Unsaved Changes",
                f"Save changes to '{self.deck.title}' before closing?",
                QMessageBox.StandardButton.Save | QMessageBox.StandardButton.Discard | QMessageBox.StandardButton.Cancel,
                QMessageBox.StandardButton.Save,
            )
            if ans == QMessageBox.StandardButton.Cancel:
                event.ignore()
                return
            if ans == QMessageBox.StandardButton.Save:
                self.execute_command("save_deck", {})
                if self.deck.is_dirty:
                    event.ignore()
                    return
        super().closeEvent(event)

    def apply_theme_and_icons(self, theme_id: str, icon_pack: str = "auto", persist: bool = True) -> None:
        self.theme_id = theme_id
        self.icon_pack_pref = icon_pack
        resolved = resolve_icon_pack(icon_pack, theme_id)
        set_active_icon_pack(resolved)

        app = QApplication.instance()
        if app is not None:
            app.setPalette(build_slide_palette(theme_id))
            app.setStyleSheet(build_slide_qss(theme_id))

        self.title_bar.set_theme(theme_id)
        self.title_bar.refresh_icons()
        self.ribbon.refresh_icons()
        for cmb in self.findChildren(QComboBox):
            apply_combo_theme(cmb, theme_id)
        self.stage.apply_theme(theme_id)
        self.sorter_pane.apply_theme(theme_id)
        self.grid_sorter.apply_theme(theme_id)
        self.notes_page_view.apply_theme(theme_id)
        self.reading_view.apply_theme(theme_id)
        self.assistant.refresh_engine_banner()
        self._sync_status_bar()

        if persist:
            self.cfg["theme"] = theme_id
            self.cfg["icon_pack"] = icon_pack
            save_portable_config(self.cfg)

    def set_language(self, lang: str) -> None:
        if not lang or lang == self.lang:
            return
        self.lang = lang
        self.cfg["language"] = lang
        save_portable_config(self.cfg)
        self.title_bar.set_language(lang)
        self.ribbon.set_language(lang)
        self.notes_bar.set_language(lang)
        self.assistant.set_language(lang)
        self.status_bar.set_language(lang)
        self._sync_status_bar()

    def toggle_fullscreen(self) -> None:
        if self.isFullScreen():
            self.showNormal()
        else:
            self.showFullScreen()

    def _select_slide(self, idx: int) -> None:
        self.stage.canvas._commit_inline_editor()
        if 0 <= idx < len(self.deck.slides):
            self.deck.active_slide_idx = idx
            self.stage.canvas.selected_id = ""
            self.stage.canvas.update()
            self._refresh_all(refresh_thumbs=False)

    def _on_grid_slide_selected(self, idx: int) -> None:
        if 0 <= idx < len(self.deck.slides):
            s = self.deck.slides[idx]
            self.notes_bar.set_notes(s.notes)
            self._sync_status_bar()

    def _activate_slide_from_grid(self, idx: int) -> None:
        self.deck.active_slide_idx = max(0, min(idx, len(self.deck.slides) - 1))
        self.center_stack.setCurrentIndex(0)
        self.status_bar.btn_normal.setChecked(True)
        self._refresh_all(refresh_thumbs=True)

    def _handle_slide_sorter_action(self, action: str, idx: int) -> None:
        if action == "new":
            self.execute_command("new_slide", {})
        elif action == "duplicate":
            self.deck.duplicate_slide(idx)
            self._refresh_all(refresh_thumbs=True)
        elif action == "delete":
            if not self.deck.delete_slide(idx):
                QMessageBox.information(self, "Slide", "A presentation must contain at least one slide.")
            self._refresh_all(refresh_thumbs=True)
        elif action == "move_up":
            if self.deck.move_slide(idx, idx - 1):
                self._refresh_all(refresh_thumbs=True)
        elif action == "move_down":
            if self.deck.move_slide(idx, idx + 1):
                self._refresh_all(refresh_thumbs=True)
        elif action == "toggle_hide":
            if 0 <= idx < len(self.deck.slides):
                self.deck.push_undo()
                self.deck.slides[idx].hidden = not self.deck.slides[idx].hidden
                self.deck.is_dirty = True
                self._refresh_all(refresh_thumbs=True)

    def _on_deck_mutated(self) -> None:
        self._refresh_all(refresh_thumbs=True)

    def _on_notes_edited(self, text: str) -> None:
        s = self.deck.active_slide
        if s is not None:
            s.notes = text
            self.deck.is_dirty = True

    def _on_canvas_selection(self, el_id: str) -> None:
        s = self.deck.active_slide
        el = s.get_element(el_id) if (s and el_id) else None
        self.assistant.sync_selection(self.deck.active_slide_idx + 1, el)
        if el is not None:
            self.ribbon.spn_font_size.blockSignals(True)
            self.ribbon.spn_font_size.setValue(int(round(el.font_size)))
            self.ribbon.spn_font_size.blockSignals(False)
            self.ribbon.cmb_font_family.blockSignals(True)
            idx_ff = self.ribbon.cmb_font_family.findText(el.font_family or "Segoe UI", Qt.MatchFlag.MatchFixedString)
            if idx_ff >= 0:
                self.ribbon.cmb_font_family.setCurrentIndex(idx_ff)
            self.ribbon.cmb_font_family.blockSignals(False)
            self.ribbon.cmb_anim.blockSignals(True)
            idx_an = self.ribbon.cmb_anim.findData(el.animation or "none")
            if idx_an >= 0:
                self.ribbon.cmb_anim.setCurrentIndex(idx_an)
            self.ribbon.cmb_anim.blockSignals(False)

    def _select_element_by_id(self, el_id: str) -> None:
        self.stage.canvas.selected_id = el_id
        self.stage.canvas.update()
        self._on_canvas_selection(el_id)

    def _on_color_sampled(self, hex_color: str, target_field: str) -> None:
        s = self.deck.active_slide
        el = s.get_element(self.stage.canvas.selected_id) if (s and self.stage.canvas.selected_id) else None
        if el is None:
            return
        self.deck.push_undo()
        field = target_field if hasattr(el, target_field) else "fill_color"
        setattr(el, field, hex_color)
        self.deck.is_dirty = True
        self._refresh_all(refresh_thumbs=True)

    def _on_property_edited(self, patch: Dict[str, Any]) -> None:
        s = self.deck.active_slide
        el = s.get_element(self.stage.canvas.selected_id) if s else None
        if el is None:
            return
        now = time.monotonic()
        last_eid, last_idx, last_t = getattr(self, "_last_prop_undo", ("", -1, 0.0))
        if last_eid != el.id or last_idx != self.deck.active_slide_idx or (now - last_t) > 0.8:
            self.deck.push_undo()
        self._last_prop_undo = (el.id, self.deck.active_slide_idx, now)
        for k, v in patch.items():
            if hasattr(el, k):
                setattr(el, k, v)
        self.deck.is_dirty = True
        self.stage.canvas.update()
        self.sorter_pane.refresh()

    def _edit_special_element(self, el_id: str) -> None:
        s = self.deck.active_slide
        el = s.get_element(el_id) if s else None
        if el is None:
            return
        if el.kind.startswith("chart_"):
            self.deck.push_undo()
            dlg = ChartEditorDialog(el, self)
            if dlg.exec() == QDialog.DialogCode.Accepted:
                self.deck.is_dirty = True
                self._refresh_all(refresh_thumbs=True)
            elif self.deck._undo_stack:
                self.deck._undo_stack.pop()
        elif el.kind == "table":
            self.deck.push_undo()
            dlg = TableEditorDialog(el, self)
            if dlg.exec() == QDialog.DialogCode.Accepted:
                self.deck.is_dirty = True
                self._refresh_all(refresh_thumbs=True)
            elif self.deck._undo_stack:
                self.deck._undo_stack.pop()

    def _on_manual_zoom(self, pct: int) -> None:
        self.stage.canvas.set_zoom_pct(pct, fit=False)
        self._sync_status_bar()

    def _sync_status_bar(self, *_args) -> None:
        cur = self.deck.active_slide_idx + 1 if self.deck.slides else 0
        self.status_bar.update_status(
            cur=cur,
            total=len(self.deck.slides),
            aspect=self.deck.aspect,
            theme_name=self.deck.theme.name,
            zoom_pct=self.stage.canvas.zoom_pct,
        )

    def _refresh_all(self, refresh_thumbs: bool = True) -> None:
        dirty_mark = "*" if self.deck.is_dirty else ""
        self.title_bar.lbl_doc_title.setText(f"{self.deck.title}{dirty_mark} — AutoXslide")
        s = self.deck.active_slide
        self.notes_bar.set_notes(s.notes if s else "")
        if s is not None:
            idx_tr = self.ribbon.cmb_transition.findData(s.transition)
            if idx_tr >= 0:
                self.ribbon.cmb_transition.blockSignals(True)
                self.ribbon.cmb_transition.setCurrentIndex(idx_tr)
                self.ribbon.cmb_transition.blockSignals(False)
            self.ribbon.spn_auto_adv.blockSignals(True)
            self.ribbon.spn_auto_adv.setValue(float(s.auto_advance_sec or 0.0))
            self.ribbon.spn_auto_adv.blockSignals(False)
        if refresh_thumbs:
            self.sorter_pane.refresh()
            self.grid_sorter.refresh()
            if self.center_stack.currentIndex() == 2:
                self.notes_page_view.refresh()
            elif self.center_stack.currentIndex() == 3:
                self.reading_view.refresh()
        el = s.get_element(self.stage.canvas.selected_id) if (s and self.stage.canvas.selected_id) else None
        self.assistant.sync_selection(self.deck.active_slide_idx + 1, el)
        self.stage.canvas.update()
        self._sync_status_bar()

    def _on_autosave_tick(self) -> None:
        if not (self.autosave_enabled and self.deck.is_dirty and self.deck.file_path):
            return
        fp_l = self.deck.file_path.lower()
        try:
            if fp_l.endswith(".pptx"):
                save_pptx(self.deck, self.deck.file_path)
                self._refresh_all(refresh_thumbs=False)
            elif fp_l.endswith((".axslide", ".json")):
                save_deck_json(self.deck, self.deck.file_path)
                self._refresh_all(refresh_thumbs=False)
        except Exception:
            pass

    def _open_file_backstage(self) -> None:
        self.stage.canvas._commit_inline_editor()
        dlg = FileBackstageDialog(self.cfg.get("recent_files", []), self, deck=self.deck)
        dlg.actionChosen.connect(self._handle_backstage_action)
        dlg.exec()

    def _switch_deck(self, new_deck: DeckModel) -> None:
        self.stage.canvas._commit_inline_editor()
        self.stage.canvas.draw_mode = False
        self.ribbon.btn_draw_toggle.setChecked(False)
        self.ribbon.btn_hl_toggle.setChecked(False)
        self.deck = new_deck
        self.stage.canvas.set_deck(self.deck)
        self.sorter_pane.deck = self.deck
        self.grid_sorter.deck = self.deck
        self.notes_page_view.deck = self.deck
        self.reading_view.deck = self.deck
        self.assistant.deck = self.deck
        self.stage.canvas.update_fit_zoom(self.stage.viewport().width(), self.stage.viewport().height())
        self._refresh_all(refresh_thumbs=True)

    def _handle_backstage_action(self, action: str, params: Dict[str, Any]) -> None:
        if action == "update_metadata":
            self.deck.push_undo()
            if params.get("title"):
                self.deck.title = str(params["title"])
            if params.get("author"):
                self.deck.author = str(params["author"])
            self.deck.is_dirty = True
            self._refresh_all(refresh_thumbs=False)
            return
        if action == "new_template":
            t = str(params.get("template") or "sample")
            if t == "sample":
                d = create_sample_deck()
            elif t == "blank_4_3":
                d = DeckModel("New 4:3 Presentation", aspect="4:3", theme_id="corporate_coral")
                d.add_slide("title", title_text="Presentation Title")
            elif t == "kpi_starter":
                d = DeckModel("KPI Performance Review", aspect="16:9", theme_id="executive_navy")
                d.add_slide("title", title_text="Quarterly Business Review")
                d.add_slide("kpi_dashboard", title_text="Key Performance Indicators")
            elif t == "briefing":
                d = DeckModel("Executive Briefing", aspect="16:9", theme_id="warm_editorial")
                d.add_slide("title", title_text="Executive Briefing")
                d.add_slide("two_column", title_text="Situation & Recommendation")
                d.add_slide("comparison", title_text="Options Assessment")
            elif t == "tech_dark":
                d = DeckModel("Product & Architecture Keynote", aspect="16:9", theme_id="obsidian_tech")
                d.add_slide("title", title_text="Platform Architecture 2026")
                d.add_slide("title_content", title_text="System Design & Benchmarks")
            elif t == "pitch_deck":
                d = DeckModel("Startup Investor Pitch Deck", aspect="16:9", theme_id="executive_navy")
                d.add_slide("title", title_text="Investor Pitch — Growth Vision")
                d.add_slide("title_content", title_text="The Problem & Market Gap")
                d.add_slide("kpi_dashboard", title_text="Traction & Revenue Growth")
                d.add_slide("comparison", title_text="Competitive Advantage")
            elif t == "workshop":
                d = DeckModel("Interactive Workshop Deck", aspect="16:9", theme_id="emerald_strategy")
                d.add_slide("title", title_text="Training & Workshop Agenda")
                d.add_slide("section_header", title_text="Module 1: Core Concepts")
                ws = d.add_slide("blank", title_text="Workflow Process")
                d.add_smartart_diagram(len(d.slides) - 1, "process_3step")
                ws.title = "Workflow Process"
            else:
                d = DeckModel("Untitled Presentation", aspect=str(self.cfg.get("default_aspect") or "16:9"))
                d.add_slide("title", title_text="Presentation Title")
            self._switch_deck(d)
        elif action == "open_dialog":
            self._open_deck_via_dialog()
        elif action == "open_path":
            self.open_any_data_file(str(params.get("path") or ""))
        else:
            self.execute_command(action, params)

    def _open_deck_via_dialog(self) -> None:
        fp, _ = QFileDialog.getOpenFileName(
            self,
            "Open Presentation",
            "",
            "Presentations (*.pptx *.axslide *.json *.md);;PowerPoint (*.pptx);;Markdown Outline (*.md)",
        )
        if fp:
            self.open_any_data_file(fp)

    def open_any_data_file(self, file_path: str) -> None:
        try:
            new_deck = open_any_deck_file(file_path)
            self._switch_deck(new_deck)
            push_recent_file(self.cfg, file_path)
        except Exception as ex:
            QMessageBox.warning(self, "Open Error", f"Failed to open presentation:\n{ex}")

    def _handle_ai_prompt(self, prompt: str, skill_id: str) -> None:
        hist = getattr(self.assistant, "_chat_history", [])[:-1]
        reply = ask_presentation_assistant(
            self.deck, prompt, self.cfg, skill_id=skill_id, lang=self.lang, history=hist
        )
        self.assistant.show_ai_reply(reply.provider, reply.text, reply.action)
        self.assistant.setVisible(True)
        self.assistant.tabs.setCurrentIndex(1)

    def _apply_ai_action(self, sug: Optional[SlideActionSuggestion]) -> None:
        if not sug:
            return
        if sug.action_type == "open_ai_slide_maker":
            self.execute_command("open_ai_slide_maker", dict(sug.params))
            return
        msg = apply_ai_suggestion(self.deck, sug)
        self.assistant.show_ai_reply("Applied", msg, None)
        self._refresh_all(refresh_thumbs=True)

    def _open_ai_config(self) -> None:
        dlg = AiEngineDialog(self.cfg, self)
        if dlg.exec() == QDialog.DialogCode.Accepted:
            save_portable_config(self.cfg)
            self.assistant.refresh_engine_banner()

    def _open_persona_editor(self) -> None:
        dlg = PersonaEditorDialog(self.cfg, self)
        if dlg.exec() == QDialog.DialogCode.Accepted:
            save_portable_config(self.cfg)
            self.assistant.refresh_engine_banner()

    def execute_command(self, cmd: str, params: Dict[str, Any]) -> None:
        self.stage.canvas._commit_inline_editor()
        s = self.deck.active_slide
        idx = self.deck.active_slide_idx
        el = s.get_element(self.stage.canvas.selected_id) if (s and self.stage.canvas.selected_id) else None
        th = self.deck.theme

        if cmd == "toggle_autosave":
            self.autosave_enabled = bool(params.get("enabled", False))
            self.cfg["autosave"] = self.autosave_enabled
            save_portable_config(self.cfg)
            self.title_bar.set_language(self.lang)
            if self.autosave_enabled:
                self._autosave_timer.start()
            else:
                self._autosave_timer.stop()

        elif cmd == "save_deck":
            fp = self.deck.file_path or ""
            fp_l = fp.lower()
            if fp and fp_l.endswith((".pptx", ".axslide", ".json")):
                try:
                    if fp_l.endswith(".pptx"):
                        save_pptx(self.deck, fp)
                    else:
                        save_deck_json(self.deck, fp)
                    self._refresh_all(refresh_thumbs=False)
                except Exception as ex:
                    QMessageBox.warning(self, "Save Error", str(ex))
            else:
                self.execute_command("save_as", {})

        elif cmd == "save_as":
            fp, _ = QFileDialog.getSaveFileName(
                self, "Save Presentation", f"{self.deck.title}.pptx", "PowerPoint (*.pptx);;AutoXslide JSON (*.axslide)"
            )
            if fp:
                try:
                    if fp.lower().endswith(".axslide") or fp.lower().endswith(".json"):
                        save_deck_json(self.deck, fp)
                    else:
                        if not fp.lower().endswith(".pptx"):
                            fp += ".pptx"
                        save_pptx(self.deck, fp)
                    push_recent_file(self.cfg, fp)
                    self._refresh_all(refresh_thumbs=False)
                except Exception as ex:
                    QMessageBox.warning(self, "Save Error", str(ex))

        elif cmd == "export_pdf":
            fp, _ = QFileDialog.getSaveFileName(self, "Export PDF", f"{self.deck.title}.pdf", "PDF Document (*.pdf)")
            if fp:
                try:
                    export_deck_pdf(self.deck, fp)
                    QMessageBox.information(self, "Export PDF", f"Exported vector PDF:\n{fp}")
                except Exception as ex:
                    QMessageBox.warning(self, "Export PDF Error", str(ex))

        elif cmd == "export_handout_pdf":
            per_page = int(params.get("per_page") or 4)
            fp, _ = QFileDialog.getSaveFileName(self, "Export Handout PDF", f"{self.deck.title}_handouts.pdf", "PDF Document (*.pdf)")
            if fp:
                try:
                    export_handout_pdf(self.deck, fp, slides_per_page=per_page)
                    QMessageBox.information(self, "Export Handout PDF", f"Exported {per_page}-up printable handouts PDF:\n{fp}")
                except Exception as ex:
                    QMessageBox.warning(self, "Export Handout PDF Error", str(ex))

        elif cmd == "export_script_txt":
            fp, _ = QFileDialog.getSaveFileName(self, "Export Speaker Script", f"{self.deck.title}_script.txt", "Text File (*.txt)")
            if fp:
                try:
                    export_speaker_script_txt(self.deck, fp)
                    QMessageBox.information(self, "Export Speaker Script", f"Exported speaker script:\n{fp}")
                except Exception as ex:
                    QMessageBox.warning(self, "Export Script Error", str(ex))

        elif cmd == "export_html":
            fp, _ = QFileDialog.getSaveFileName(self, "Export HTML5 Slideshow", f"{self.deck.title}.html", "HTML5 File (*.html)")
            if fp:
                try:
                    export_deck_html(self.deck, fp)
                    QMessageBox.information(self, "Export HTML5", f"Exported self-contained HTML5 deck:\n{fp}")
                except Exception as ex:
                    QMessageBox.warning(self, "Export HTML5 Error", str(ex))

        elif cmd == "export_pngs":
            folder = QFileDialog.getExistingDirectory(self, "Select Output Folder for PNG Slides")
            if folder:
                try:
                    files = export_slides_png(self.deck, folder, width=1920)
                    QMessageBox.information(self, "Export PNG", f"Exported {len(files)} PNG slides to:\n{folder}")
                except Exception as ex:
                    QMessageBox.warning(self, "Export PNG Error", str(ex))

        elif cmd == "export_md":
            fp, _ = QFileDialog.getSaveFileName(self, "Export Markdown Outline", f"{self.deck.title}.md", "Markdown (*.md)")
            if fp:
                try:
                    export_markdown_outline(self.deck, fp)
                    QMessageBox.information(self, "Export Markdown", f"Exported outline:\n{fp}")
                except Exception as ex:
                    QMessageBox.warning(self, "Export Markdown Error", str(ex))

        elif cmd == "undo":
            if self.deck.undo():
                self.stage.canvas.selected_id = ""
                self._refresh_all(refresh_thumbs=True)

        elif cmd == "redo":
            if self.deck.redo():
                self.stage.canvas.selected_id = ""
                self._refresh_all(refresh_thumbs=True)

        elif cmd in ("new_slide", "new_slide_layout"):
            lt = str(params.get("layout") or "title_content")
            self.deck.add_slide(lt, insert_after=idx)
            self.stage.canvas.selected_id = ""
            self._refresh_all(refresh_thumbs=True)

        elif cmd == "reset_slide":
            if self.deck.reset_slide(idx):
                self.stage.canvas.draw_mode = False
                self.ribbon.btn_draw_toggle.setChecked(False)
                self.ribbon.btn_hl_toggle.setChecked(False)
                self.stage.canvas.selected_id = ""
                self._refresh_all(refresh_thumbs=True)

        elif cmd == "reuse_slides":
            fp, _ = QFileDialog.getOpenFileName(self, "Import Slides From Presentation", "", "Presentations (*.pptx *.axslide *.json *.md)")
            if fp:
                try:
                    src = open_any_deck_file(fp)
                    sx_scale = self.deck.slide_w / max(1.0, float(src.slide_w))
                    sy_scale = self.deck.slide_h / max(1.0, float(src.slide_h))
                    need_scale = abs(sx_scale - 1.0) > 0.02 or abs(sy_scale - 1.0) > 0.02
                    self.deck.push_undo()
                    for imp_s in src.slides:
                        cloned_s = SlideItem.from_dict(imp_s.to_dict())
                        cloned_s.id = _new_id("slide")
                        for cel in cloned_s.elements:
                            cel.id = _new_id("el")
                            if need_scale:
                                cel.x = round(cel.x * sx_scale, 1)
                                cel.y = round(cel.y * sy_scale, 1)
                                cel.w = round(cel.w * sx_scale, 1)
                                cel.h = round(cel.h * sy_scale, 1)
                        self.deck.slides.append(cloned_s)
                    self.deck.is_dirty = True
                    self._refresh_all(refresh_thumbs=True)
                    QMessageBox.information(self, "Reuse Slides", f"Imported {len(src.slides)} slide(s) from {os.path.basename(fp)}.")
                except Exception as ex:
                    QMessageBox.warning(self, "Reuse Slides Error", str(ex))

        elif cmd == "insert_kpi_slide":
            self.deck.add_slide("kpi_dashboard", insert_after=idx, title_text="KPI Performance Snapshot")
            self.stage.canvas.selected_id = ""
            self._refresh_all(refresh_thumbs=True)

        elif cmd == "duplicate_slide":
            self.deck.duplicate_slide(idx)
            self.stage.canvas.selected_id = ""
            self._refresh_all(refresh_thumbs=True)

        elif cmd == "delete_slide":
            if not self.deck.delete_slide(idx):
                QMessageBox.information(self, "Slide", "A presentation must contain at least one slide.")
            self.stage.canvas.selected_id = ""
            self._refresh_all(refresh_thumbs=True)

        elif cmd == "set_slide_layout" and s is not None:
            lt = str(params.get("layout") or "title_content")
            self.deck.push_undo()
            rebuilt = self.deck.build_slide_from_layout(lt, title_text=s.title, notes=s.notes)
            rebuilt.id = s.id
            rebuilt.hidden = s.hidden
            rebuilt.transition = s.transition
            rebuilt.transition_ms = s.transition_ms
            rebuilt.auto_advance_sec = s.auto_advance_sec
            rebuilt.section_name = s.section_name
            rebuilt.bg_color = s.bg_color
            self.deck.slides[idx] = rebuilt
            self.deck.is_dirty = True
            self.stage.canvas.selected_id = ""
            self._refresh_all(refresh_thumbs=True)

        elif cmd in ("copy_element", "cut_element") and el is not None:
            self._clipboard_el = el.to_dict()
            if cmd == "cut_element" and s is not None and not getattr(el, "locked", False):
                self.deck.push_undo()
                s.elements = [e for e in s.elements if e.id != el.id]
                self.stage.canvas.selected_id = ""
                self.deck.is_dirty = True
                self._refresh_all(refresh_thumbs=True)

        elif cmd == "paste_element" and s is not None and self._clipboard_el:
            self.deck.push_undo()
            pasted = SlideElement.from_dict(self._clipboard_el)
            pasted.id = _new_id("el")
            pasted.group_id = ""
            pasted.locked = False
            pasted.x += 22.0
            pasted.y += 22.0
            s.elements.append(pasted)
            self.stage.canvas.selected_id = pasted.id
            self.deck.is_dirty = True
            self._refresh_all(refresh_thumbs=True)

        elif cmd == "duplicate_element" and s is not None and el is not None:
            self.deck.push_undo()
            cloned = SlideElement.from_dict(el.to_dict())
            cloned.id = _new_id("el")
            cloned.group_id = ""
            cloned.locked = False
            cloned.x += 22.0
            cloned.y += 22.0
            s.elements.append(cloned)
            self.stage.canvas.selected_id = cloned.id
            self.deck.is_dirty = True
            self._refresh_all(refresh_thumbs=True)

        elif cmd == "toggle_format_painter":
            if el is not None:
                self.stage.canvas.format_painter_style = {
                    "font_family": el.font_family, "font_size": el.font_size,
                    "bold": el.bold, "italic": el.italic, "underline": el.underline,
                    "strike": el.strike, "text_color": el.text_color,
                    "fill_color": el.fill_color, "border_color": el.border_color,
                    "border_width": el.border_width, "align": el.align,
                }
            else:
                self.stage.canvas.format_painter_style = None

        elif cmd in ("insert_element", "insert_text") and s is not None:
            kind = "text" if cmd == "insert_text" else str(params.get("kind") or "text")
            self.deck.push_undo()
            new_el = SlideElement(
                kind=kind, x=140.0, y=150.0, w=280.0, h=110.0,
                text="Double-click to edit" if kind != "arrow_right" else "",
                font_family=th.font_body, font_size=16.0, text_color=th.text,
                fill_color="transparent" if kind == "text" else th.surface,
                border_color="transparent" if kind == "text" else th.primary,
                border_width=0.0 if kind == "text" else 1.5,
                align="center" if kind in ("kpi_card", "badge") else "left",
                valign="middle" if kind in ("kpi_card", "badge") else "top",
            )
            s.elements.append(new_el)
            self.stage.canvas.selected_id = new_el.id
            self.deck.is_dirty = True
            self._refresh_all(refresh_thumbs=True)

        elif cmd == "insert_table" and s is not None:
            rows_n = max(2, int(params.get("rows") or 3))
            cols_n = max(2, int(params.get("cols") or 4))
            tdata = [[f"Header {c + 1}" if r == 0 else f"Value {r}.{c + 1}" for c in range(cols_n)] for r in range(rows_n)]
            if rows_n == 3 and cols_n == 4 and "rows" not in params:
                tdata = [
                    ["Metric", "Q1", "Q2", "Q3"],
                    ["Revenue", "$1.2M", "$1.4M", "$1.7M"],
                    ["Operating Margin", "27%", "29%", "32%"],
                ]
            self.deck.push_undo()
            tbl = SlideElement(
                kind="table", x=100.0, y=130.0, w=540.0, h=min(360.0, 52.0 + rows_n * 42.0),
                fill_color=th.surface, border_color=th.primary, border_width=1.0, text_color=th.text,
                font_size=13.0, table_data=tdata,
            )
            s.elements.append(tbl)
            self.stage.canvas.selected_id = tbl.id
            self.deck.is_dirty = True
            self._refresh_all(refresh_thumbs=True)

        elif cmd == "insert_smartart" and s is not None:
            diag = str(params.get("diagram") or "process_3step")
            added = self.deck.add_smartart_diagram(idx, diag)
            if added:
                self.stage.canvas.selected_id = added[0].id
            self._refresh_all(refresh_thumbs=True)

        elif cmd == "insert_wordart" and s is not None:
            self.deck.push_undo()
            wa = SlideElement(
                kind="round_rect", x=120.0, y=170.0, w=680.0, h=96.0,
                text="EXECUTIVE HIGHLIGHT BANNER", font_family=th.font_heading, font_size=30.0, bold=True,
                text_color="#FFFFFF", fill_color=th.primary, border_color=th.accent, border_width=2.0,
                align="center", valign="middle", corner_radius=12.0,
            )
            s.elements.append(wa)
            self.stage.canvas.selected_id = wa.id
            self.deck.is_dirty = True
            self._refresh_all(refresh_thumbs=True)

        elif cmd == "open_header_footer":
            dlg = HeaderFooterDialog(self.deck, self)
            if dlg.exec() == QDialog.DialogCode.Accepted and dlg.applied:
                self._refresh_all(refresh_thumbs=True)

        elif cmd in (
            "insert_chart", "insert_chart_bar", "insert_chart_hbar",
            "insert_chart_stacked", "insert_chart_line", "insert_chart_area",
            "insert_chart_pie", "insert_chart_doughnut",
        ) and s is not None:
            ck = {
                "insert_chart_bar": "chart_bar",
                "insert_chart_hbar": "chart_hbar",
                "insert_chart_stacked": "chart_stacked",
                "insert_chart_line": "chart_line",
                "insert_chart_area": "chart_area",
                "insert_chart_pie": "chart_pie",
                "insert_chart_doughnut": "chart_doughnut",
            }.get(cmd, str(params.get("kind") or "chart_bar"))
            series_data = [{"name": "Actual", "values": [32, 48, 65, 84]}]
            if ck == "chart_stacked":
                series_data.append({"name": "Target", "values": [28, 36, 44, 52]})
            self.deck.push_undo()
            ch = SlideElement(
                kind=ck, x=90.0, y=125.0, w=540.0, h=290.0,
                fill_color=th.surface, border_color=th.border, border_width=1.0, corner_radius=10.0,
                text_color=th.text,
                chart_data={
                    "title": "Quarterly Metrics",
                    "categories": ["Q1", "Q2", "Q3", "Q4"],
                    "series": series_data,
                    "palette": list(th.chart_palette),
                    "text_color": th.text,
                },
            )
            s.elements.append(ch)
            self.stage.canvas.selected_id = ch.id
            self.deck.is_dirty = True
            self._refresh_all(refresh_thumbs=True)

        elif cmd == "insert_image" and s is not None:
            fp, _ = QFileDialog.getOpenFileName(self, "Insert Image", "", "Images (*.png *.jpg *.jpeg *.bmp *.gif)")
            if fp:
                try:
                    with open(fp, "rb") as f:
                        b64 = base64.b64encode(f.read()).decode("ascii")
                    ext = os.path.splitext(fp)[1].lstrip(".").lower() or "png"
                    self.deck.push_undo()
                    img_el = SlideElement(kind="image", x=140.0, y=120.0, w=320.0, h=220.0, image_b64=b64, image_ext=ext)
                    s.elements.append(img_el)
                    self.stage.canvas.selected_id = img_el.id
                    self.deck.is_dirty = True
                    self._refresh_all(refresh_thumbs=True)
                except Exception as ex:
                    QMessageBox.warning(self, "Insert Image Error", str(ex))

        elif cmd == "edit_selected_data" and el is not None:
            self._edit_special_element(el.id)

        elif cmd in ("toggle_bold", "toggle_italic", "toggle_underline", "toggle_strike") and el is not None:
            self.deck.push_undo()
            attr = {"toggle_bold": "bold", "toggle_italic": "italic", "toggle_underline": "underline", "toggle_strike": "strike"}[cmd]
            setattr(el, attr, not getattr(el, attr))
            self.deck.is_dirty = True
            self._refresh_all(refresh_thumbs=True)

        elif cmd == "step_font_size" and el is not None:
            self.deck.push_undo()
            el.font_size = max(8.0, min(96.0, float(el.font_size) + float(params.get("delta") or 2)))
            self.deck.is_dirty = True
            self._refresh_all(refresh_thumbs=True)

        elif cmd == "cycle_case" and el is not None and el.text:
            self.deck.push_undo()
            if el.text.isupper():
                el.text = el.text.lower()
            elif el.text.islower():
                el.text = el.text.title()
            else:
                el.text = el.text.upper()
            self.deck.is_dirty = True
            self._refresh_all(refresh_thumbs=True)

        elif cmd == "clear_formatting" and el is not None:
            self.deck.push_undo()
            el.bold = False
            el.italic = False
            el.underline = False
            el.strike = False
            el.font_size = 16.0
            el.text_color = th.text
            self.deck.is_dirty = True
            self._refresh_all(refresh_thumbs=True)

        elif cmd == "toggle_list" and el is not None:
            self.deck.push_undo()
            style = str(params.get("style") or "bullet")
            raw_lines = [ln for ln in el.text.splitlines()] if el.text else ["Item 1", "Item 2"]
            cleaned = [ln.lstrip("•-0123456789. ").strip() for ln in raw_lines]
            has_prefix = any(ln.lstrip().startswith(("•", "1.")) for ln in raw_lines)
            if has_prefix:
                el.text = "\n".join(cleaned)
            elif style == "number":
                el.text = "\n".join(f"{i + 1}. {ln}" for i, ln in enumerate(cleaned))
            else:
                el.text = "\n".join(f"• {ln}" for ln in cleaned)
            self.deck.is_dirty = True
            self._refresh_all(refresh_thumbs=True)

        elif cmd == "set_font_family" and el is not None:
            self.deck.push_undo()
            el.font_family = str(params.get("font_family") or "Segoe UI")
            self.deck.is_dirty = True
            self._refresh_all(refresh_thumbs=True)

        elif cmd == "set_font_size" and el is not None:
            self.deck.push_undo()
            el.font_size = float(params.get("font_size") or 18)
            self.deck.is_dirty = True
            self._refresh_all(refresh_thumbs=True)

        elif cmd == "set_align" and el is not None:
            self.deck.push_undo()
            el.align = str(params.get("align") or "left")
            self.deck.is_dirty = True
            self._refresh_all(refresh_thumbs=True)

        elif cmd == "set_valign" and el is not None:
            self.deck.push_undo()
            el.valign = str(params.get("valign") or "top")
            self.deck.is_dirty = True
            self._refresh_all(refresh_thumbs=True)

        elif cmd in ("pick_text_color", "pick_fill_color", "pick_border_color") and el is not None:
            init_c = el.text_color if cmd == "pick_text_color" else (el.fill_color if cmd == "pick_fill_color" else el.border_color)
            col = QColorDialog.getColor(QColor(init_c if init_c != "transparent" else "#D24726"), self, "Pick Color")
            if col.isValid():
                self.deck.push_undo()
                if cmd == "pick_text_color":
                    el.text_color = col.name().upper()
                elif cmd == "pick_fill_color":
                    el.fill_color = col.name().upper()
                else:
                    el.border_color = col.name().upper()
                    if el.border_width <= 0:
                        el.border_width = 1.5
                self.deck.is_dirty = True
                self._refresh_all(refresh_thumbs=True)

        elif cmd == "clear_fill_color" and el is not None:
            self.deck.push_undo()
            el.fill_color = "transparent"
            self.deck.is_dirty = True
            self._refresh_all(refresh_thumbs=True)

        elif cmd == "clear_border_color" and el is not None:
            self.deck.push_undo()
            el.border_color = "transparent"
            el.border_width = 0.0
            self.deck.is_dirty = True
            self._refresh_all(refresh_thumbs=True)

        elif cmd == "z_order" and el is not None:
            if self.deck.z_order_element(idx, el.id, str(params.get("action") or "front")):
                self._refresh_all(refresh_thumbs=True)

        elif cmd == "align_element":
            sel_ids = list(self.stage.canvas.selected_ids)
            if len(sel_ids) > 1:
                target_ids = sel_ids
            elif el is not None:
                target_ids = [el.id]
            else:
                target_ids = [e.id for e in s.elements if e.role != "accent_bar"] if s else []
            if self.deck.align_elements(idx, target_ids, str(params.get("mode") or "center_h")):
                self._refresh_all(refresh_thumbs=True)

        elif cmd == "distribute_elements":
            sel_ids = list(self.stage.canvas.selected_ids)
            if len(sel_ids) < 3 and s is not None:
                sel_ids = [e.id for e in s.elements if e.role != "accent_bar" and getattr(e, "visible", True)]
            if self.deck.distribute_elements(idx, sel_ids, str(params.get("axis") or "h")):
                self._refresh_all(refresh_thumbs=True)

        elif cmd == "group_selected":
            sel_ids = list(self.stage.canvas.selected_ids)
            if len(sel_ids) >= 2 and self.deck.group_elements(idx, sel_ids):
                self._refresh_all(refresh_thumbs=True)

        elif cmd == "ungroup_selected":
            sel_ids = list(self.stage.canvas.selected_ids)
            if sel_ids and self.deck.ungroup_elements(idx, sel_ids):
                self._refresh_all(refresh_thumbs=True)

        elif cmd == "open_selection_pane":
            self.assistant.setVisible(True)
            self.assistant.tabs.setCurrentIndex(2)

        elif cmd == "toggle_element_visible" and el is not None:
            self.deck.push_undo()
            el.visible = not getattr(el, "visible", True)
            self.deck.is_dirty = True
            self._refresh_all(refresh_thumbs=True)

        elif cmd == "toggle_element_locked" and el is not None:
            self.deck.push_undo()
            el.locked = not getattr(el, "locked", False)
            self.deck.is_dirty = True
            self._refresh_all(refresh_thumbs=False)

        elif cmd == "set_line_spacing" and el is not None:
            self.deck.push_undo()
            sp_val = params.get("spacing") if params.get("spacing") is not None else params.get("line_spacing")
            el.line_spacing = max(0.8, min(3.0, float(sp_val or 1.2)))
            self.deck.is_dirty = True
            self._refresh_all(refresh_thumbs=True)

        elif cmd in ("flip_element", "flip_h", "flip_v") and el is not None:
            self.deck.push_undo()
            ax = "h" if cmd == "flip_h" else ("v" if cmd == "flip_v" else str(params.get("axis") or "h"))
            if ax == "v":
                el.flip_v = not bool(getattr(el, "flip_v", False))
            else:
                el.flip_h = not bool(getattr(el, "flip_h", False))
            self.deck.is_dirty = True
            self._refresh_all(refresh_thumbs=True)

        elif cmd == "set_border_dash" and el is not None:
            self.deck.push_undo()
            el.border_dash = str(params.get("dash") or "solid")
            if el.border_width <= 0:
                el.border_width = 1.5
            if el.border_color == "transparent":
                el.border_color = th.primary
            self.deck.is_dirty = True
            self._refresh_all(refresh_thumbs=True)

        elif cmd == "step_indent" and el is not None:
            self.deck.push_undo()
            el.indent_level = max(0, min(5, int(getattr(el, "indent_level", 0)) + int(params.get("delta") or 1)))
            self.deck.is_dirty = True
            self._refresh_all(refresh_thumbs=True)

        elif cmd == "toggle_shadow" and el is not None:
            self.deck.push_undo()
            el.shadow = not getattr(el, "shadow", False)
            self.deck.is_dirty = True
            self._refresh_all(refresh_thumbs=True)

        elif cmd == "start_eyedropper":
            self.stage.canvas.eyedropper_target = str(params.get("target") or "fill_color")
            self.stage.canvas.setCursor(Qt.CursorShape.CrossCursor)

        elif cmd == "open_sections":
            dlg = SectionManagerDialog(self.deck, idx, self)
            dlg.exec()
            if dlg.applied:
                self._refresh_all(refresh_thumbs=True)

        elif cmd == "open_replace_fonts":
            dlg = ReplaceFontDialog(self.deck, self)
            dlg.exec()
            if dlg.count > 0:
                self._refresh_all(refresh_thumbs=True)

        elif cmd == "open_equation_symbols" and s is not None:
            dlg = SymbolEquationDialog(self)
            if dlg.exec() == QDialog.DialogCode.Accepted and dlg.chosen_text:
                self.deck.push_undo()
                if el is not None:
                    el.text = (el.text + "\n" if el.text else "") + dlg.chosen_text
                else:
                    eq_el = SlideElement(
                        kind="text", x=180.0, y=190.0, w=480.0, h=72.0,
                        text=dlg.chosen_text, font_family="Segoe UI", font_size=22.0,
                        text_color=th.text, align="center", valign="middle",
                    )
                    s.elements.append(eq_el)
                    self.stage.canvas.selected_id = eq_el.id
                self.deck.is_dirty = True
                self._refresh_all(refresh_thumbs=True)

        elif cmd == "open_insert_link":
            if el is None:
                QMessageBox.information(self, "Insert Action Link", "Select a shape or text element on the slide first.")
            else:
                dlg = InsertLinkDialog(self.deck, el, self)
                if dlg.exec() == QDialog.DialogCode.Accepted and dlg.applied:
                    self.deck.is_dirty = True
                    self._refresh_all(refresh_thumbs=False)

        elif cmd == "insert_summary_zoom":
            self.deck.add_summary_zoom_slide()
            self.stage.canvas.selected_id = ""
            self._refresh_all(refresh_thumbs=True)

        elif cmd == "open_custom_slide_size":
            dlg = CustomSlideSizeDialog(self.deck, self)
            if dlg.exec() == QDialog.DialogCode.Accepted and dlg.applied:
                self.stage.canvas.update_fit_zoom(self.stage.viewport().width(), self.stage.viewport().height())
                self._refresh_all(refresh_thumbs=True)

        elif cmd == "open_slide_master":
            dlg = SlideMasterDialog(self.deck, self)
            if dlg.exec() == QDialog.DialogCode.Accepted and dlg.applied:
                self._refresh_all(refresh_thumbs=True)

        elif cmd == "toggle_draw_mode":
            checked = bool(params.get("checked", False))
            mode = str(params.get("mode") or "pen")
            self.stage.canvas.draw_mode = checked
            if checked and mode == "highlighter":
                self.ribbon.btn_draw_toggle.setChecked(False)
                self.stage.canvas.draw_width = 12.0
                self.stage.canvas.draw_opacity = 0.42
                if self.stage.canvas.draw_color == "#EF4444":
                    self.stage.canvas.draw_color = "#FACC15"
            elif checked:
                self.ribbon.btn_hl_toggle.setChecked(False)
                self.stage.canvas.draw_width = 3.0
                self.stage.canvas.draw_opacity = 1.0

        elif cmd == "set_draw_preset":
            self.stage.canvas.draw_color = str(params.get("color") or "#EF4444")
            self.stage.canvas.draw_width = float(params.get("width") or 3.0)
            self.stage.canvas.draw_opacity = 1.0
            self.stage.canvas.draw_mode = True
            self.ribbon.btn_draw_toggle.setChecked(True)
            self.ribbon.btn_hl_toggle.setChecked(False)

        elif cmd == "pick_draw_color":
            col = QColorDialog.getColor(QColor(self.stage.canvas.draw_color), self, "Ink Pen Color")
            if col.isValid():
                self.stage.canvas.draw_color = col.name().upper()

        elif cmd == "clear_slide_ink" and s is not None and s.ink_strokes:
            self.deck.push_undo()
            s.ink_strokes.clear()
            self.deck.is_dirty = True
            self._refresh_all(refresh_thumbs=True)

        elif cmd == "apply_deck_theme":
            tid = str(params.get("theme_id") or "corporate_coral")
            self.deck.apply_theme(tid, recolor_slides=True)
            self._refresh_all(refresh_thumbs=True)

        elif cmd == "set_aspect":
            self.deck.set_aspect(str(params.get("aspect") or "16:9"))
            self.stage.canvas.update_fit_zoom(self.stage.viewport().width(), self.stage.viewport().height())
            self._refresh_all(refresh_thumbs=True)

        elif cmd == "pick_slide_bg" and s is not None:
            col = QColorDialog.getColor(QColor(s.bg_color), self, "Slide Background Color")
            if col.isValid():
                self.deck.push_undo()
                s.bg_color = col.name().upper()
                self.deck.is_dirty = True
                self._refresh_all(refresh_thumbs=True)

        elif cmd == "set_transition" and s is not None:
            self.deck.push_undo()
            s.transition = str(params.get("transition") or "none")
            self.deck.is_dirty = True
            self._refresh_all(refresh_thumbs=True)

        elif cmd == "apply_transition_all" and s is not None:
            self.deck.push_undo()
            for sl in self.deck.slides:
                sl.transition = s.transition
                sl.transition_ms = s.transition_ms
            self.deck.is_dirty = True
            self._refresh_all(refresh_thumbs=True)

        elif cmd == "set_auto_advance" and s is not None:
            self.deck.push_undo()
            s.auto_advance_sec = max(0.0, float(params.get("sec") or 0.0))
            self.deck.is_dirty = True

        elif cmd == "set_animation" and el is not None:
            self.deck.push_undo()
            el.animation = str(params.get("animation") or "none")
            self.deck.is_dirty = True
            self._refresh_all(refresh_thumbs=False)

        elif cmd in ("present_start", "present_current", "rehearse_timings"):
            start = 0 if cmd == "present_start" else idx
            reh = (cmd == "rehearse_timings")
            self._show_win = SlideShowWindow(
                self.deck, start_idx=start, loop_mode=self._loop_show, rehearse_mode=reh,
            )
            if reh:
                self._show_win.closed.connect(lambda: (self._refresh_all(refresh_thumbs=False), self.execute_command("open_rehearsal_report")))
            self._show_win.showFullScreen()

        elif cmd == "open_rehearsal_report":
            dlg = RehearsalTimingsDialog(self.deck, self)
            dlg.timingsReset.connect(lambda: self._refresh_all(refresh_thumbs=False))
            dlg.exec()

        elif cmd == "open_image_palette":
            img_el = el if (el is not None and el.kind == "image" and el.image_b64) else next(
                (e for e in (s.elements if s else []) if e.kind == "image" and e.image_b64), None
            )
            if img_el is None:
                QMessageBox.information(self, "Image Palette Extractor", "Select or insert an image on this slide first.")
            else:
                dlg = ImagePaletteDialog(img_el.image_b64, self)
                def _apply_pal(bg_hx: str, acc_hx: str) -> None:
                    if s is not None:
                        self.deck.push_undo()
                        s.bg_color = bg_hx
                        for e in s.elements:
                            if e.role == "accent_bar":
                                e.fill_color = acc_hx
                        self.deck.is_dirty = True
                        self._refresh_all(refresh_thumbs=True)
                dlg.paletteApplied.connect(_apply_pal)
                dlg.exec()

        elif cmd == "toggle_loop_show":
            self._loop_show = bool(params.get("checked", False))

        elif cmd == "open_presenter_view":
            dlg = PresenterConsoleDialog(self.deck, start_idx=idx, parent=self)
            dlg.exec()

        elif cmd == "toggle_hide_slide":
            self._handle_slide_sorter_action("toggle_hide", idx)

        elif cmd == "open_deck_audit":
            dlg = DeckAuditDialog(self.deck, self)
            dlg.exec()
            if dlg.fixed_any:
                self._refresh_all(refresh_thumbs=True)

        elif cmd == "open_word_count":
            WordCountStatsDialog(self.deck, self).exec()

        elif cmd == "open_comments" and s is not None:
            dlg = SlideCommentsDialog(self.deck, idx, self)
            dlg.exec()
            if dlg.mutated:
                self._refresh_all(refresh_thumbs=True)

        elif cmd == "open_compare_decks":
            DeckCompareDialog(self.deck, self).exec()

        elif cmd == "auto_audit_fix":
            fixed = auto_fix_deck_issues(self.deck)
            QMessageBox.information(self, "Quality Audit", f"Auto-fixed {fixed} contrast/font/notes issue(s).")
            self._refresh_all(refresh_thumbs=True)

        elif cmd == "auto_gen_notes" and s is not None:
            self.deck.push_undo()
            s.notes = f"Slide {idx + 1} ({s.title}): introduce core message, highlight metrics, and transition cleanly."
            self.deck.is_dirty = True
            self._refresh_all(refresh_thumbs=False)

        elif cmd == "open_find_replace":
            dlg = FindReplaceDialog(self.deck, self)
            dlg.exec()
            if dlg.replaced > 0:
                self._refresh_all(refresh_thumbs=True)

        elif cmd in ("set_view_mode", "set_view_mode_notes", "set_view_mode_reading"):
            if cmd == "set_view_mode_notes":
                mode = "notes_page"
            elif cmd == "set_view_mode_reading":
                mode = "reading"
            else:
                mode = str(params.get("mode") or "normal")
            if mode == "sorter":
                self.grid_sorter.refresh()
                self.center_stack.setCurrentIndex(1)
                self.status_bar.btn_sorter.setChecked(True)
            elif mode == "notes_page":
                self.notes_page_view.refresh()
                self.center_stack.setCurrentIndex(2)
                self.status_bar.btn_notes_view.setChecked(True)
            elif mode == "reading":
                self.reading_view.refresh()
                self.center_stack.setCurrentIndex(3)
            else:
                self.center_stack.setCurrentIndex(0)
                self.status_bar.btn_normal.setChecked(True)

        elif cmd == "toggle_grid":
            self.stage.canvas.show_grid = not self.stage.canvas.show_grid
            self.cfg["show_grid"] = self.stage.canvas.show_grid
            save_portable_config(self.cfg)
            self.stage.canvas.update()

        elif cmd == "toggle_rulers":
            self.stage.canvas.show_rulers = not self.stage.canvas.show_rulers
            self.stage.canvas.update()

        elif cmd == "zoom_step":
            self.stage.canvas.set_zoom_pct(self.stage.canvas.zoom_pct + int(params.get("delta") or 15), fit=False)
            self._sync_status_bar()

        elif cmd == "open_ai_slide_maker":
            dlg = AISlideMakerDialog(
                self.cfg,
                theme_id=self.deck.theme_id,
                lang=self.lang,
                preset_topic=str(params.get("topic") or ""),
                preset_style=str(params.get("style") or "executive"),
                parent=self,
            )
            if dlg.exec() == QDialog.DialogCode.Accepted and dlg.generated_deck is not None:
                save_portable_config(self.cfg)
                self.assistant.refresh_engine_banner()
                self._switch_deck(dlg.generated_deck)
                if dlg.generation_report:
                    self.assistant.show_ai_reply("AI Slide Maker", dlg.generation_report, None)

        elif cmd == "open_outline_generator":
            dlg = OutlineDeckGeneratorDialog(self.deck.theme_id, self)
            if dlg.exec() == QDialog.DialogCode.Accepted and dlg.generated_deck is not None:
                self._switch_deck(dlg.generated_deck)

        elif cmd in ("import_csv_table", "import_csv_chart") and s is not None:
            fp, _ = QFileDialog.getOpenFileName(self, "Import CSV Data to Slide", "", "CSV Files (*.csv)")
            if fp:
                try:
                    added = import_csv_to_slide(self.deck, idx, fp, as_chart=(cmd == "import_csv_chart"))
                    self.stage.canvas.selected_id = added.id
                    self._refresh_all(refresh_thumbs=True)
                except Exception as ex:
                    QMessageBox.warning(self, "CSV Import Error", str(ex))

        elif cmd == "open_shortcuts":
            ShortcutsDialog(self).exec()

        elif cmd == "toggle_notes":
            vis = not self.notes_bar.isVisible()
            self.notes_bar.setVisible(vis)
            self.cfg["show_notes"] = vis
            save_portable_config(self.cfg)

        elif cmd == "zoom_fit":
            self.stage.canvas.fit_mode = True
            self.stage.canvas.update_fit_zoom(self.stage.viewport().width(), self.stage.viewport().height())
            self._sync_status_bar()

        elif cmd == "open_recipes":
            dlg = RecipeDialog(self.deck, self)
            dlg.exec()
            if dlg.mutated:
                self._refresh_all(refresh_thumbs=True)

        elif cmd == "open_mcp_hub":
            McpHubDialog(self.deck, self.cfg, self).exec()

        elif cmd == "open_options":
            dlg = SlideOptionsDialog(self.cfg, self)
            if dlg.exec() == QDialog.DialogCode.Accepted:
                save_portable_config(self.cfg)
                self.notes_bar.setVisible(bool(self.cfg.get("show_notes", True)))
                self.stage.canvas.show_grid = bool(self.cfg.get("show_grid", False))
                self.apply_theme_and_icons(str(self.cfg["theme"]), str(self.cfg["icon_pack"]), persist=False)
                self.set_language(str(self.cfg["language"]))

        elif cmd == "open_about":
            AboutDialog(self).exec()
