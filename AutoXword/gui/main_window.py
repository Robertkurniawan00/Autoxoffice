"""
AutoXword Main Application Window.
Connects Word 2024 Fluent Ribbon, Left Navigation Pane, Interactive Paper Sheet + Ruler,
Read Mode View, Bottom Status Bar, and Right AI Writing & Document Inspector Dock.
"""

from __future__ import annotations
import base64
from datetime import datetime
import html as _html
import os
import re
from typing import Any, Dict

from PySide6.QtCore import Qt, QTimer
from PySide6.QtGui import QGuiApplication, QKeySequence, QShortcut
from PySide6.QtWidgets import (
    QApplication, QColorDialog, QComboBox, QDialog, QFileDialog, QInputDialog, QMainWindow,
    QMessageBox, QSplitter, QStackedWidget, QVBoxLayout, QWidget,
)

from engine.ai_assistant import DocActionSuggestion, apply_ai_suggestion, ask_document_assistant
from engine.doc_model import (
    WordDocumentModel, create_document_from_template, create_sample_document, extract_body_inner_html,
)


def _safe_base_name(title: str) -> str:
    return re.sub(r'[<>:"/\\|?*]+', "_", (title or "Untitled")).strip(" .") or "Untitled"
from engine.docx_io import (
    export_document_pdf, export_html5_document, export_markdown, export_plain_text,
    export_rtf, open_any_document_file, save_axword_json, save_docx,
)
from engine.portable_config import load_portable_config, push_recent_file, save_portable_config
from engine.visual_assets import (
    render_chart_png_b64, render_shape_png_b64, render_smartart_png_b64,
)
from .assistant_pane import WordAssistantPane
from .nav_and_status import NavigationPaneWidget, WordStatusBar
from .word_editor import ReadModeWidget, WordStageContainer
from .word_icons import make_app_window_icon, resolve_icon_pack, set_active_icon_pack
from .word_ribbon import TopTitleBar, WordRibbonBar
from .word_styles import apply_combo_theme, build_word_palette, build_word_qss
from .word_tools import (
    AboutDialog, AccessibilityDialog, AiEngineDialog, AuditDialog, BatchDocxConverterDialog, ChartInsertDialog,
    CitationManagerDialog, ClauseSnippetDialog, CommentsTrackDialog, CrossReferenceDialog, DocumentCompareDialog,
    EquationSymbolDialog, FileBackstageDialog, FindReplaceDialog, HeaderFooterDialog, HyperlinkDialog,
    MailMergeDialog, McpHubDialog, OptionsDialog, OutlineDocGeneratorDialog,
    PageSetupDialog, RecipeDialog, ShortcutsDialog, SignatureSketchDialog,
    SpellCheckDialog, TableInsertDialog, ThesaurusDialog, WatermarkDialog,
    WordCountDialog,
)


class WordMainWindow(QMainWindow):
    """Main Microsoft Word 2024 Desktop & Document Automation Studio Window."""

    def __init__(self):
        super().__init__()
        self.cfg: Dict[str, Any] = load_portable_config()
        self.lang: str = str(self.cfg.get("language") or "en")
        self.theme_id: str = str(self.cfg.get("theme") or "obsidian_pro")
        self.icon_pack_pref: str = str(self.cfg.get("icon_pack") or "auto")
        self.autosave_enabled: bool = bool(self.cfg.get("autosave", False))

        self.doc: WordDocumentModel = create_sample_document()
        self._focus_mode: bool = False
        self._pre_focus_assistant: bool = True

        self.setWindowTitle("AutoXword — Document & Automation Studio")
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

        self.title_bar = TopTitleBar(lang=self.lang, theme_id=self.theme_id)
        self.ribbon = WordRibbonBar(lang=self.lang)
        self.title_bar.set_completer_commands(self.ribbon.command_catalog())
        vroot.addWidget(self.title_bar)
        vroot.addWidget(self.ribbon)

        self.center_stack = QStackedWidget()
        vroot.addWidget(self.center_stack, 1)

        # Page 0: Print / Web Editor + Nav + AI Dock
        edit_page = QWidget()
        elay = QVBoxLayout(edit_page)
        elay.setContentsMargins(0, 0, 0, 0)
        elay.setSpacing(0)

        self.splitter = QSplitter(Qt.Orientation.Horizontal)
        self.nav_pane = NavigationPaneWidget(self.doc, lang=self.lang)
        self.nav_pane.setVisible(bool(self.cfg.get("show_nav", True)))
        self.stage = WordStageContainer(self.doc)
        self.stage.ruler.setVisible(bool(self.cfg.get("show_ruler", True)))
        self.assistant = WordAssistantPane(self.doc, self.cfg, lang=self.lang)

        self.splitter.addWidget(self.nav_pane)
        self.splitter.addWidget(self.stage)
        self.splitter.addWidget(self.assistant)
        self.splitter.setStretchFactor(0, 0)
        self.splitter.setStretchFactor(1, 1)
        self.splitter.setStretchFactor(2, 0)
        self.splitter.setSizes([175, 580, 265])

        elay.addWidget(self.splitter, 1)
        self.center_stack.addWidget(edit_page)

        # Page 1: Read Mode
        self.read_mode = ReadModeWidget(self.doc)
        self.center_stack.addWidget(self.read_mode)

        # Bottom Status Bar
        self.status_bar = WordStatusBar(lang=self.lang)
        vroot.addWidget(self.status_bar)

        self._wire_signals()
        self._setup_shortcuts()
        self.apply_theme_and_icons(self.theme_id, self.icon_pack_pref, persist=False)
        self._refresh_ui(reload_editor=False)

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

        self.nav_pane.headingClicked.connect(self.stage.scroll_to_heading_text)
        self.nav_pane.quickFindSubmitted.connect(self._quick_find_in_editor)

        self.stage.contentEdited.connect(lambda: self._refresh_ui(reload_editor=False))
        self.stage.cursorStateChanged.connect(self._sync_cursor_format_widgets)
        self.read_mode.backToEdit.connect(lambda: self.execute_command("set_view_print", {}))

        self.status_bar.viewModeSelected.connect(self._on_status_view_selected)
        self.status_bar.wordCountClicked.connect(lambda: self.execute_command("open_word_count", {}))
        self.status_bar.trackClicked.connect(lambda: self.execute_command("toggle_track_changes", {"checked": not self.doc.track_changes_enabled}))
        self.status_bar.zoomChanged.connect(lambda z: (self.stage.set_zoom_pct(z), self._refresh_ui(reload_editor=False)))
        self.status_bar.zoomFitRequested.connect(lambda: self.execute_command("zoom_fit", {}))

        self.assistant.commandTriggered.connect(self.execute_command)
        self.assistant.aiPromptSubmitted.connect(self._handle_ai_prompt)
        self.assistant.applySuggestionRequested.connect(self._apply_ai_action)
        self.assistant.openAiConfigRequested.connect(self._open_ai_config)

    def _setup_shortcuts(self) -> None:
        QShortcut(QKeySequence("Ctrl+S"), self, lambda: self.execute_command("save_docx", {}))
        QShortcut(QKeySequence("Ctrl+Z"), self, lambda: self.execute_command("undo", {}))
        QShortcut(QKeySequence("Ctrl+Y"), self, lambda: self.execute_command("redo", {}))
        QShortcut(QKeySequence("Ctrl+F"), self, lambda: self.execute_command("open_find_replace", {}))
        QShortcut(QKeySequence("Ctrl+H"), self, lambda: self.execute_command("open_find_replace", {}))
        QShortcut(QKeySequence("Ctrl+K"), self, lambda: self.execute_command("open_hyperlink", {}))
        QShortcut(QKeySequence("Ctrl+B"), self, lambda: self.execute_command("toggle_bold", {}))
        QShortcut(QKeySequence("Ctrl+I"), self, lambda: self.execute_command("toggle_italic", {}))
        QShortcut(QKeySequence("Ctrl+U"), self, lambda: self.execute_command("toggle_underline", {}))
        QShortcut(QKeySequence("Ctrl+Return"), self, lambda: self.execute_command("insert_page_break", {}))
        QShortcut(QKeySequence("Ctrl+Shift+P"), self, lambda: self.execute_command("toggle_formatting_marks", {}))
        QShortcut(QKeySequence("F11"), self, self.toggle_fullscreen)
        QShortcut(QKeySequence("Escape"), self, self._exit_focus_if_active)

    def closeEvent(self, event) -> None:
        self.stage.flush_to_model()
        if self.doc.is_dirty:
            ans = QMessageBox.question(
                self,
                "Unsaved Changes",
                f"Save changes to '{self.doc.title}' before closing?",
                QMessageBox.StandardButton.Save | QMessageBox.StandardButton.Discard | QMessageBox.StandardButton.Cancel,
                QMessageBox.StandardButton.Save,
            )
            if ans == QMessageBox.StandardButton.Cancel:
                event.ignore()
                return
            if ans == QMessageBox.StandardButton.Save:
                self.execute_command("save_docx", {})
                if self.doc.is_dirty:
                    event.ignore()
                    return
        super().closeEvent(event)

    def _exit_focus_if_active(self) -> None:
        if self._focus_mode:
            self.execute_command("toggle_focus_mode", {})

    def apply_theme_and_icons(self, theme_id: str, icon_pack: str = "auto", persist: bool = True) -> None:
        self.theme_id = theme_id
        self.icon_pack_pref = icon_pack
        resolved = resolve_icon_pack(icon_pack, theme_id)
        set_active_icon_pack(resolved)

        app = QApplication.instance()
        if app is not None:
            app.setPalette(build_word_palette(theme_id))
            app.setStyleSheet(build_word_qss(theme_id))

        self.title_bar.set_theme(theme_id)
        self.title_bar.refresh_icons()
        self.ribbon.set_theme(theme_id)
        self.ribbon.refresh_icons()
        for cmb in self.findChildren(QComboBox):
            apply_combo_theme(cmb, theme_id)
        self.stage.apply_theme(theme_id)
        self.read_mode.apply_theme(theme_id)
        self.assistant.refresh_engine_banner()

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
        self.nav_pane.set_language(lang)
        self.assistant.set_language(lang)
        self.status_bar.set_language(lang)

    def toggle_fullscreen(self) -> None:
        if self.isFullScreen():
            self.showNormal()
        else:
            self.showFullScreen()

    def _refresh_ui(self, reload_editor: bool = False) -> None:
        if reload_editor:
            self.stage.load_from_model()
        else:
            self.stage.sync_page_geometry()
        dirty = "*" if self.doc.is_dirty else ""
        self.title_bar.lbl_doc_title.setText(f"{self.doc.title}{dirty} — AutoXword")
        self.nav_pane.refresh()
        self.assistant.refresh_inspector()
        st = self.doc.get_statistics()
        self.status_bar.update_status(
            words=st["words"],
            pages=st["pages"],
            track_on=self.doc.track_changes_enabled,
            zoom_pct=self.stage.zoom_pct,
            read_only=self.doc.read_only_protected,
        )

    def _sync_cursor_format_widgets(self) -> None:
        cf = self.stage.editor.textCursor().charFormat()
        ps = int(round(cf.fontPointSize() or 11))
        if ps >= 8:
            self.ribbon.spn_size.blockSignals(True)
            self.ribbon.spn_size.setValue(min(72, ps))
            self.ribbon.spn_size.blockSignals(False)
        fams = cf.fontFamilies()
        fam = fams[0] if fams else cf.font().family()
        if fam:
            idx_f = self.ribbon.cmb_font.findText(fam, Qt.MatchFlag.MatchFixedString)
            if idx_f >= 0:
                self.ribbon.cmb_font.blockSignals(True)
                self.ribbon.cmb_font.setCurrentIndex(idx_f)
                self.ribbon.cmb_font.blockSignals(False)

    def _quick_find_in_editor(self, query: str) -> None:
        if query and not self.stage.editor.find(query):
            cur = self.stage.editor.textCursor()
            cur.movePosition(cur.MoveOperation.Start)
            self.stage.editor.setTextCursor(cur)
            self.stage.editor.find(query)

    def _on_status_view_selected(self, mode: str) -> None:
        if mode == "read":
            self.execute_command("set_view_read", {})
        elif mode == "web":
            self.execute_command("set_view_web", {})
        else:
            self.execute_command("set_view_print", {})

    def _on_autosave_tick(self) -> None:
        if not (self.autosave_enabled and self.doc.is_dirty and self.doc.file_path):
            return
        fp_l = self.doc.file_path.lower()
        try:
            self.stage.flush_to_model()
            if fp_l.endswith(".docx"):
                save_docx(self.doc, self.doc.file_path)
                self._refresh_ui(reload_editor=False)
            elif fp_l.endswith((".axword", ".json")):
                save_axword_json(self.doc, self.doc.file_path)
                self._refresh_ui(reload_editor=False)
        except Exception:
            pass

    def _switch_document(self, new_doc: WordDocumentModel) -> None:
        self.doc = new_doc
        self.stage.doc = self.doc
        self.nav_pane.doc = self.doc
        self.assistant.doc = self.doc
        self.read_mode.doc = self.doc
        for btn, state_val in (
            (self.ribbon.btn_track_toggle, self.doc.track_changes_enabled),
            (self.ribbon.btn_protect_toggle, self.doc.read_only_protected),
            (self.ribbon.btn_line_nums, self.doc.section.line_numbers),
        ):
            btn.blockSignals(True)
            btn.setChecked(bool(state_val))
            btn.blockSignals(False)
        self._refresh_ui(reload_editor=True)

    def open_any_data_file(self, path: str) -> None:
        try:
            d = open_any_document_file(path)
            push_recent_file(self.cfg, path)
            self._switch_document(d)
        except Exception as ex:
            QMessageBox.warning(self, "Open Document Error", str(ex))

    def _open_file_backstage(self) -> None:
        self.stage.flush_to_model()
        dlg = FileBackstageDialog(self.cfg.get("recent_files", []), self.doc, self)
        dlg.actionChosen.connect(self._handle_backstage)
        dlg.exec()

    def _handle_backstage(self, cmd: str, params: Dict[str, Any]) -> None:
        if cmd == "update_metadata":
            self.doc.push_undo()
            if params.get("title"):
                self.doc.title = str(params["title"])
            if params.get("author"):
                self.doc.author = str(params["author"])
            self.doc.is_dirty = True
            self._refresh_ui(reload_editor=False)
        elif cmd == "new_blank":
            self._switch_document(create_document_from_template("blank"))
        elif cmd == "new_skripsi":
            self._switch_document(create_document_from_template("skripsi_id"))
        elif cmd == "new_thesis_en":
            self._switch_document(create_document_from_template("thesis_en"))
        elif cmd == "new_internship":
            self._switch_document(create_document_from_template("internship_report"))
        elif cmd == "new_ieee":
            self._switch_document(create_document_from_template("journal_ieee"))
        elif cmd == "new_report":
            self._switch_document(create_sample_document())
        elif cmd == "new_letter":
            self._switch_document(create_document_from_template("business_letter"))
        elif cmd == "new_academic":
            self._switch_document(create_document_from_template("academic_apa"))
        elif cmd == "new_resume":
            self._switch_document(create_document_from_template("resume_cv"))
        elif cmd == "open_recent" and params.get("path"):
            self.open_any_data_file(str(params["path"]))
        elif cmd == "open_file":
            fp, _ = QFileDialog.getOpenFileName(
                self, "Open Document", "", "Documents (*.docx *.axword *.md *.html *.txt)"
            )
            if fp:
                self.open_any_data_file(fp)
        elif cmd in ("save_docx", "save_docx_as", "save_axword", "export_pdf", "export_html", "export_md", "export_rtf", "export_txt"):
            self.execute_command(cmd, params)

    def _handle_ai_prompt(self, prompt: str, skill: str) -> None:
        self.stage.flush_to_model()
        sel = self.stage.editor.textCursor().selectedText()
        hist = getattr(self.assistant, "_chat_history", [])[:-1]
        prov, reply, action = ask_document_assistant(
            self.doc, self.cfg, prompt, sel, skill, lang=self.lang, history=hist
        )
        self.assistant.show_ai_reply(prov, reply, action)
        self.assistant.setVisible(True)
        self.assistant.tabs.setCurrentIndex(0)

    def _apply_ai_action(self, suggestion: DocActionSuggestion) -> None:
        self.stage.flush_to_model()
        msg = apply_ai_suggestion(self.doc, suggestion)
        self._refresh_ui(reload_editor=True)
        self.assistant.show_ai_reply("Applied", msg, None)

    def _open_ai_config(self) -> None:
        dlg = AiEngineDialog(self.cfg, self)
        if dlg.exec() == QDialog.DialogCode.Accepted:
            save_portable_config(self.cfg)
            self.assistant.refresh_engine_banner()

    def execute_command(self, cmd: str, params: Dict[str, Any]) -> None:
        self.stage.flush_to_model()
        ed = self.stage.editor

        if cmd == "toggle_autosave":
            self.autosave_enabled = bool(params.get("checked", False))
            self.cfg["autosave"] = self.autosave_enabled
            save_portable_config(self.cfg)
            self.title_bar.set_autosave_checked(self.autosave_enabled)
            if self.autosave_enabled:
                self._autosave_timer.start()
            else:
                self._autosave_timer.stop()

        elif cmd in ("save_docx", "save_docx_as"):
            base_nm = _safe_base_name(self.doc.title)
            fp_cur = self.doc.file_path or ""
            if cmd == "save_docx" and fp_cur.lower().endswith((".axword", ".json")):
                try:
                    save_axword_json(self.doc, fp_cur)
                    push_recent_file(self.cfg, fp_cur)
                    self._refresh_ui(reload_editor=False)
                except Exception as ex:
                    QMessageBox.warning(self, "Save Error", str(ex))
            else:
                fp = fp_cur if (cmd == "save_docx" and fp_cur.lower().endswith(".docx")) else ""
                if not fp:
                    fp, _ = QFileDialog.getSaveFileName(self, "Save Word Document (.docx)", f"{base_nm}.docx", "Word Document (*.docx)")
                if fp:
                    try:
                        save_docx(self.doc, fp)
                        push_recent_file(self.cfg, fp)
                        self._refresh_ui(reload_editor=False)
                    except Exception as ex:
                        QMessageBox.warning(self, "Save Error", str(ex))

        elif cmd == "save_axword":
            fp, _ = QFileDialog.getSaveFileName(self, "Save AutoXword (.axword)", f"{_safe_base_name(self.doc.title)}.axword", "AutoXword (*.axword)")
            if fp:
                save_axword_json(self.doc, fp)
                self._refresh_ui(reload_editor=False)

        elif cmd == "export_pdf":
            fp, _ = QFileDialog.getSaveFileName(self, "Export PDF", f"{_safe_base_name(self.doc.title)}.pdf", "PDF Document (*.pdf)")
            if fp:
                try:
                    export_document_pdf(self.doc, fp)
                    QMessageBox.information(self, "Export PDF", f"Exported Vector PDF:\n{fp}")
                except Exception as ex:
                    QMessageBox.warning(self, "Export PDF Error", str(ex))

        elif cmd == "export_html":
            fp, _ = QFileDialog.getSaveFileName(self, "Export HTML5", f"{_safe_base_name(self.doc.title)}.html", "HTML5 File (*.html)")
            if fp:
                export_html5_document(self.doc, fp)
                QMessageBox.information(self, "Export HTML5", f"Exported HTML5:\n{fp}")

        elif cmd == "export_md":
            fp, _ = QFileDialog.getSaveFileName(self, "Export Markdown", f"{_safe_base_name(self.doc.title)}.md", "Markdown (*.md)")
            if fp:
                export_markdown(self.doc, fp)
                QMessageBox.information(self, "Export Markdown", f"Exported Markdown:\n{fp}")

        elif cmd == "export_rtf":
            fp, _ = QFileDialog.getSaveFileName(self, "Export Rich Text (.rtf)", f"{_safe_base_name(self.doc.title)}.rtf", "Rich Text (*.rtf)")
            if fp:
                export_rtf(self.doc, fp)
                QMessageBox.information(self, "Export RTF", f"Exported RTF:\n{fp}")

        elif cmd == "export_txt":
            fp, _ = QFileDialog.getSaveFileName(self, "Export Plain Text", f"{_safe_base_name(self.doc.title)}.txt", "Text File (*.txt)")
            if fp:
                export_plain_text(self.doc, fp)
                QMessageBox.information(self, "Export Text", f"Exported TXT:\n{fp}")

        elif cmd == "undo":
            if ed.document().isUndoAvailable():
                ed.undo()
                self.doc.body_html = ed.toHtml()
                self.doc.is_dirty = True
                self._refresh_ui(reload_editor=False)
            elif self.doc.undo():
                self._refresh_ui(reload_editor=True)

        elif cmd == "redo":
            if ed.document().isRedoAvailable():
                ed.redo()
                self.doc.body_html = ed.toHtml()
                self.doc.is_dirty = True
                self._refresh_ui(reload_editor=False)
            elif self.doc.redo():
                self._refresh_ui(reload_editor=True)

        elif cmd == "cut_doc":
            ed.cut()
        elif cmd == "copy_doc":
            ed.copy()
        elif cmd == "paste_doc":
            ed.paste()
        elif cmd == "paste_plain":
            txt = QApplication.clipboard().text()
            if txt:
                ed.textCursor().insertText(txt)
        elif cmd == "select_all_doc":
            ed.selectAll()
        elif cmd == "toggle_format_painter":
            ed.format_painter_char_fmt = ed.textCursor().charFormat()
            ed.viewport().setCursor(Qt.CursorShape.CrossCursor)

        elif cmd in ("toggle_bold", "toggle_italic", "toggle_underline", "toggle_strike", "toggle_subscript", "toggle_superscript"):
            self.doc.push_undo()
            key = cmd.replace("toggle_", "toggle_")
            map_k = {
                "toggle_bold": "toggle_bold", "toggle_italic": "toggle_italic",
                "toggle_underline": "toggle_underline", "toggle_strike": "toggle_strike",
                "toggle_subscript": "toggle_sub", "toggle_superscript": "toggle_super",
            }[key]
            self.stage.apply_char_format(**{map_k: True})

        elif cmd == "set_font_family":
            self.stage.apply_char_format(font_family=str(params.get("font_family") or "Calibri"))

        elif cmd == "set_font_size":
            self.stage.apply_char_format(font_size=float(params.get("font_size") or 11))

        elif cmd == "step_font_size":
            cur_sz = float(ed.textCursor().charFormat().fontPointSize() or 11)
            self.stage.apply_char_format(font_size=max(8.0, min(72.0, cur_sz + float(params.get("delta") or 2))))

        elif cmd == "cycle_case":
            cur = ed.textCursor()
            if cur.hasSelection():
                s_txt = cur.selectedText()
                md = str(params.get("mode") or "cycle")
                if md == "lower":
                    out = s_txt.lower()
                elif md == "upper":
                    out = s_txt.upper()
                elif md == "title":
                    out = s_txt.title()
                elif md == "sentence":
                    out = s_txt[:1].upper() + s_txt[1:].lower()
                elif md == "toggle":
                    out = s_txt.swapcase()
                else:
                    out = s_txt.lower() if s_txt.isupper() else (s_txt.title() if s_txt.islower() else s_txt.upper())
                cur.insertText(out)

        elif cmd == "clear_formatting":
            self.stage.clear_selection_formatting()

        elif cmd == "pick_text_color":
            col = QColorDialog.getColor(parent=self, title="Font Color")
            if col.isValid():
                self.stage.apply_char_format(color=col.name().upper())

        elif cmd == "pick_highlight_color":
            col = QColorDialog.getColor(parent=self, title="Text Highlight Color")
            if col.isValid():
                self.stage.apply_char_format(highlight=col.name().upper())

        elif cmd == "toggle_bullets":
            self.stage.apply_list(ordered=False)
        elif cmd == "toggle_numbering":
            self.stage.apply_list(ordered=True)
        elif cmd == "step_indent":
            self.stage.step_indent(int(params.get("delta") or 1))
        elif cmd == "set_align":
            self.stage.apply_paragraph_align(str(params.get("align") or "left"))
        elif cmd == "set_line_spacing":
            self.stage.apply_line_spacing(float(params.get("spacing") or 1.15))
        elif cmd == "set_space_after":
            self.stage.apply_space_after(float(params.get("pts") or 0.0))
        elif cmd == "pick_paragraph_shading":
            col = QColorDialog.getColor(parent=self, title="Paragraph Shading Color")
            if col.isValid():
                self.stage.apply_paragraph_shading(col.name().upper())
        elif cmd == "sort_paragraphs":
            self.doc.push_undo()
            self.stage.sort_selected_paragraphs(bool(params.get("desc", False)))
        elif cmd == "toggle_formatting_marks":
            on = bool(params.get("checked", not self.ribbon.btn_pilcrow.isChecked()))
            self.ribbon.btn_pilcrow.blockSignals(True)
            self.ribbon.btn_pilcrow.setChecked(on)
            self.ribbon.btn_pilcrow.blockSignals(False)
            ed.set_formatting_marks(on)
        elif cmd == "apply_style":
            self.stage.apply_named_style(str(params.get("style") or "normal"))

        elif cmd == "pick_page_color":
            col = QColorDialog.getColor(parent=self, title="Page Background Color")
            if col.isValid():
                self.doc.push_undo()
                self.doc.section.page_color = col.name().upper()
                self.doc.is_dirty = True
                self._refresh_ui(reload_editor=False)

        elif cmd == "open_find_replace":
            dlg = FindReplaceDialog(self.doc, self)
            dlg.exec()
            if dlg.replaced > 0:
                self._refresh_ui(reload_editor=True)

        elif cmd == "open_word_count":
            WordCountDialog(self.doc, self).exec()

        elif cmd == "insert_cover_page":
            self.doc.push_undo()
            cov_style = str(params.get("style") or "executive")
            hc = self.doc.doc_theme.heading_color
            if cov_style == "academic":
                cov = (
                    f'<div style="text-align:center; padding:42px 24px;">'
                    f'<h1 style="font-family:Georgia; color:{hc};">{_html.escape(self.doc.title)}</h1>'
                    f'<p style="font-family:Georgia;">Prepared by {_html.escape(self.doc.author)}</p>'
                    f'<p style="font-family:Georgia; color:#64748B;">{datetime.now().strftime("%B %d, %Y")}</p>'
                    '</div><hr/>'
                )
            elif cov_style == "minimal":
                cov = (
                    f'<div style="padding:28px 16px; border-left:5px solid {hc};">'
                    f'<h1 style="color:{hc};">{_html.escape(self.doc.title)}</h1>'
                    f'<p>{_html.escape(self.doc.author)} • {datetime.now().strftime("%Y-%m-%d")}</p>'
                    '</div><hr/>'
                )
            else:
                cov = (
                    f'<div style="padding:36px 24px; border-bottom:4px solid {hc}; margin-bottom:24px;">'
                    f'<h1 style="color:{hc};">{_html.escape(self.doc.title)}</h1>'
                    f'<p><b>Author:</b> {_html.escape(self.doc.author)} • {datetime.now().strftime("%B %d, %Y")}</p>'
                    '</div><hr/>'
                )
            self.doc.body_html = cov + "\n" + extract_body_inner_html(self.doc.body_html)
            self.doc.is_dirty = True
            self._refresh_ui(reload_editor=True)

        elif cmd == "insert_blank_page":
            self.stage.insert_html_at_cursor('<hr/><div style="page-break-after:always;"></div><h2 style="color:#185ABD;">New Section</h2><p></p>')

        elif cmd == "insert_page_break":
            self.stage.insert_html_at_cursor('<hr/><div style="page-break-after:always;"></div><p></p>')

        elif cmd == "open_insert_table":
            dlg = TableInsertDialog(self)
            if dlg.exec() == QDialog.DialogCode.Accepted:
                self.stage.insert_table_at_cursor(dlg.spn_rows.value(), dlg.spn_cols.value())

        elif cmd == "insert_quick_table":
            preset = str(params.get("preset") or "kpi")
            hc = self.doc.doc_theme.heading_color
            if preset == "budget":
                tbl = (
                    '<table border="1" cellspacing="0" cellpadding="6" width="100%">'
                    f'<tr style="background:{hc}; color:#FFFFFF;"><th>Line Item</th><th>Allocated</th><th>Actual</th><th>Variance</th></tr>'
                    '<tr><td>Cloud Infrastructure</td><td>$45,000</td><td>$41,200</td><td>+$3,800</td></tr>'
                    '<tr><td>Licensing &amp; Tools</td><td>$18,000</td><td>$17,500</td><td>+$500</td></tr></table>'
                )
            else:
                tbl = (
                    '<table border="1" cellspacing="0" cellpadding="6" width="100%">'
                    f'<tr style="background:{hc}; color:#FFFFFF;"><th>Metric</th><th>Target</th><th>Actual</th><th>Status</th></tr>'
                    '<tr><td>Net Retention</td><td>115%</td><td>118.2%</td><td>On Track</td></tr>'
                    '<tr><td>Cycle Time</td><td>5.0d</td><td>4.5d</td><td>Exceeded</td></tr></table>'
                )
            self.stage.insert_html_at_cursor(tbl + "<p></p>")

        elif cmd == "table_action":
            if not self.stage.table_edit_action(str(params.get("op") or "add_row")):
                QMessageBox.information(self, "Table Tools", "Place your text cursor inside a document table first.")

        elif cmd == "insert_shape":
            sk = str(params.get("kind") or "card")
            b64 = render_shape_png_b64(sk, "Strategic Milestone" if sk != "badge" else "APPROVED", self.doc.doc_theme.heading_color)
            self.stage.insert_html_at_cursor(f'<p><img alt="{sk} shape" src="data:image/png;base64,{b64}" width="260"/></p>')

        elif cmd == "insert_smartart":
            sk = str(params.get("kind") or "process_3")
            b64 = render_smartart_png_b64(sk, self.doc.doc_theme.heading_color)
            self.stage.insert_html_at_cursor(f'<p><img alt="SmartArt {sk}" src="data:image/png;base64,{b64}" width="460"/></p>')

        elif cmd == "open_chart_insert":
            dlg = ChartInsertDialog(self)
            if dlg.exec() == QDialog.DialogCode.Accepted:
                b64 = render_chart_png_b64(dlg.chart_kind, dlg.chart_title, dlg.labels, dlg.values)
                self.stage.insert_html_at_cursor(
                    f'<p><img alt="{_html.escape(dlg.chart_title)}" src="data:image/png;base64,{b64}" width="460"/></p>'
                )

        elif cmd == "open_cross_ref":
            dlg = CrossReferenceDialog(self.doc, self)
            if dlg.exec() == QDialog.DialogCode.Accepted and dlg.ref_text:
                ed.textCursor().insertText(f" [See: {dlg.ref_text}] ")

        elif cmd == "apply_drop_cap":
            if not self.stage.apply_drop_cap_to_current_paragraph():
                QMessageBox.information(self, "Drop Cap", "Place cursor on a paragraph with at least 2 characters.")

        elif cmd == "insert_quick_signoff":
            hc = self.doc.doc_theme.heading_color
            self.stage.insert_html_at_cursor(
                f'<h3 style="color:{hc};">Approval &amp; Sign-Off</h3>'
                '<table border="1" cellspacing="0" cellpadding="6" width="100%">'
                f'<tr style="background:{hc}; color:#FFFFFF;"><th>Role</th><th>Name</th><th>Signature &amp; Date</th></tr>'
                '<tr><td>Author</td><td>____________________</td><td>____ / ____ / 2026</td></tr>'
                '<tr><td>Approver</td><td>____________________</td><td>____ / ____ / 2026</td></tr></table><p></p>'
            )

        elif cmd == "open_clause_library":
            dlg = ClauseSnippetDialog(self)
            dlg.snippetSelected.connect(lambda snippet_html: self.stage.insert_html_at_cursor(snippet_html))
            dlg.exec()

        elif cmd == "open_batch_convert":
            BatchDocxConverterDialog(self).exec()

        elif cmd == "insert_image":
            fp, _ = QFileDialog.getOpenFileName(self, "Insert Picture", "", "Images (*.png *.jpg *.jpeg *.bmp *.gif)")
            if fp:
                try:
                    with open(fp, "rb") as f:
                        b64 = base64.b64encode(f.read()).decode("ascii")
                    ext = os.path.splitext(fp)[1].lstrip(".").lower() or "png"
                    self.stage.insert_html_at_cursor(f'<p><img alt="{_html.escape(os.path.basename(fp))}" src="data:image/{ext};base64,{b64}" width="420"/></p>')
                except Exception as ex:
                    QMessageBox.warning(self, "Picture Error", str(ex))

        elif cmd == "insert_callout":
            th = self.doc.doc_theme
            self.stage.insert_html_at_cursor(
                f'<div style="background:#EFF6FF; border-left:4px solid {th.heading_color}; padding:10px 14px; margin:8px 0;">'
                f'<p><b>Key Highlight:</b> Summarize important callout details here.</p></div>'
            )

        elif cmd == "insert_hr":
            self.stage.insert_html_at_cursor("<hr/><p></p>")

        elif cmd == "open_hyperlink":
            sel = ed.textCursor().selectedText()
            dlg = HyperlinkDialog(sel, self)
            if dlg.exec() == QDialog.DialogCode.Accepted:
                url = dlg.ed_url.text().strip()
                txt = dlg.ed_text.text().strip() or url
                self.stage.insert_html_at_cursor(f'<a href="{_html.escape(url)}">{_html.escape(txt)}</a> ')

        elif cmd == "insert_bookmark":
            name, ok = QInputDialog.getText(self, "Insert Bookmark", "Bookmark name:")
            if ok and name.strip():
                bm = name.strip()
                self.doc.bookmarks.append(bm)
                self.stage.insert_html_at_cursor(f'<a name="{_html.escape(bm)}">[{_html.escape(bm)}]</a> ')
                self._refresh_ui(reload_editor=False)

        elif cmd == "open_header_footer":
            dlg = HeaderFooterDialog(self.doc, self)
            if dlg.exec() == QDialog.DialogCode.Accepted and dlg.applied:
                self._refresh_ui(reload_editor=False)

        elif cmd == "toggle_page_numbers":
            self.doc.push_undo()
            self.doc.section.show_page_numbers = not self.doc.section.show_page_numbers
            self.doc.is_dirty = True
            self._refresh_ui(reload_editor=False)

        elif cmd == "open_equation_symbols":
            dlg = EquationSymbolDialog(self)
            if dlg.exec() == QDialog.DialogCode.Accepted and dlg.chosen_text:
                ed.textCursor().insertText(dlg.chosen_text)

        elif cmd == "insert_datetime":
            ed.textCursor().insertText(datetime.now().strftime("%B %d, %Y %H:%M"))

        elif cmd == "open_signature_sketch":
            dlg = SignatureSketchDialog(self)
            if dlg.exec() == QDialog.DialogCode.Accepted and dlg.png_b64:
                self.stage.insert_html_at_cursor(
                    f'<p><img src="data:image/png;base64,{dlg.png_b64}" width="260"/></p>'
                )

        elif cmd == "apply_doc_theme":
            self.doc.apply_theme(str(params.get("theme_id") or "office_blue"))
            self._refresh_ui(reload_editor=True)

        elif cmd == "open_watermark":
            dlg = WatermarkDialog(self.doc, self)
            if dlg.exec() == QDialog.DialogCode.Accepted and dlg.applied:
                self._refresh_ui(reload_editor=False)

        elif cmd == "open_page_setup":
            dlg = PageSetupDialog(self.doc, self)
            if dlg.exec() == QDialog.DialogCode.Accepted and dlg.applied:
                self._refresh_ui(reload_editor=False)

        elif cmd == "toggle_orientation":
            self.doc.push_undo()
            self.doc.section.orientation = "landscape" if self.doc.section.orientation == "portrait" else "portrait"
            self.doc.is_dirty = True
            self._refresh_ui(reload_editor=False)

        elif cmd == "set_page_size":
            self.doc.push_undo()
            self.doc.section.page_size = str(params.get("size") or "A4")
            self.doc.is_dirty = True
            self._refresh_ui(reload_editor=False)

        elif cmd == "set_columns":
            self.doc.push_undo()
            self.doc.section.columns = max(1, min(3, int(params.get("columns") or 1)))
            self.doc.is_dirty = True
            self._refresh_ui(reload_editor=False)

        elif cmd == "set_page_border":
            self.doc.push_undo()
            self.doc.section.page_border = str(params.get("border") or "thin")
            self.doc.is_dirty = True
            self._refresh_ui(reload_editor=False)

        elif cmd in ("set_margins_preset", "apply_thesis_4433"):
            self.doc.push_undo()
            pr = "thesis_4433" if cmd == "apply_thesis_4433" else str(params.get("preset") or "normal")
            m_map = {
                "normal": (25.4, 25.4, 25.4, 25.4),
                "narrow": (12.7, 12.7, 12.7, 12.7),
                "moderate": (25.4, 25.4, 19.1, 19.1),
                "wide": (25.4, 25.4, 50.8, 50.8),
                "thesis_4433": (40.0, 30.0, 40.0, 30.0),
            }
            mt, mb, ml, mr = m_map.get(pr, m_map["normal"])
            self.doc.section.margin_top_mm = mt
            self.doc.section.margin_bottom_mm = mb
            self.doc.section.margin_left_mm = ml
            self.doc.section.margin_right_mm = mr
            if pr == "thesis_4433":
                self.doc.section.page_size = "A4"
                self.doc.section.line_spacing = 1.5
                self.doc.section.different_first_page = True
                self.doc.section.show_page_numbers = True
            self.doc.is_dirty = True
            self._refresh_ui(reload_editor=False)

        elif cmd == "toggle_line_numbers":
            self.doc.push_undo()
            self.doc.section.line_numbers = bool(params.get("checked", not self.doc.section.line_numbers))
            self.ribbon.btn_line_nums.setChecked(self.doc.section.line_numbers)
            self.doc.is_dirty = True
            self._refresh_ui(reload_editor=False)

        elif cmd == "insert_toc":
            self.doc.push_undo()
            self.doc.upsert_toc_into_body()
            self.doc.is_dirty = True
            self._refresh_ui(reload_editor=True)

        elif cmd == "insert_footnote":
            txt, ok = QInputDialog.getText(self, "Insert Footnote", "Footnote citation/note:")
            if ok and txt.strip():
                self.doc.push_undo()
                self.doc.footnotes.append(txt.strip())
                n = len(self.doc.footnotes)
                self.stage.insert_html_at_cursor(f"<sup>[{n}]</sup>")
                self._refresh_ui(reload_editor=False)

        elif cmd == "insert_endnote":
            txt, ok = QInputDialog.getText(self, "Insert Endnote", "Endnote note:")
            if ok and txt.strip():
                self.doc.push_undo()
                self.doc.endnotes.append(txt.strip())
                n = len(self.doc.endnotes)
                self.stage.insert_html_at_cursor(f"<sup>[e{n}]</sup>")
                self._refresh_ui(reload_editor=False)

        elif cmd == "render_notes_block":
            self.doc.push_undo()
            self.doc.body_html = extract_body_inner_html(self.doc.body_html) + "\n<hr/>\n" + self.doc.generate_endnotes_html()
            self.doc.is_dirty = True
            self._refresh_ui(reload_editor=True)

        elif cmd == "insert_citation":
            dlg = CitationManagerDialog(self.doc, self)
            dlg.exec()
            if dlg.in_text_html:
                self.stage.insert_html_at_cursor(dlg.in_text_html + " ")
            elif dlg.inserted_bib:
                self._refresh_ui(reload_editor=True)
            elif dlg.mutated:
                self._refresh_ui(reload_editor=False)

        elif cmd == "insert_bibliography":
            self.doc.push_undo()
            if params.get("style"):
                self.doc.citation_style = str(params["style"])
            self.doc.body_html = extract_body_inner_html(self.doc.body_html) + "\n" + self.doc.generate_bibliography_html()
            self.doc.is_dirty = True
            self._refresh_ui(reload_editor=True)

        elif cmd == "insert_caption":
            txt, ok = QInputDialog.getText(self, "Insert Figure/Table Caption", "Caption title:")
            if ok and txt.strip():
                self.doc.push_undo()
                cap = f"Figure {len(self.doc.captions) + 1}: {txt.strip()}"
                self.doc.captions.append(cap)
                self.stage.insert_html_at_cursor(f"<p><i>{_html.escape(cap)}</i></p>")
                self._refresh_ui(reload_editor=False)

        elif cmd == "insert_tof":
            self.doc.push_undo()
            self.doc.body_html = extract_body_inner_html(self.doc.body_html) + "\n" + self.doc.generate_table_of_figures_html()
            self.doc.is_dirty = True
            self._refresh_ui(reload_editor=True)

        elif cmd == "mark_index_term":
            sel = ed.textCursor().selectedText().strip()
            term, ok = QInputDialog.getText(self, "Mark Index Entry", "Index keyword:", text=sel)
            if ok and term.strip():
                self.doc.index_terms.append(term.strip())
                self.doc.is_dirty = True

        elif cmd == "insert_index":
            self.doc.push_undo()
            self.doc.body_html = extract_body_inner_html(self.doc.body_html) + "\n" + self.doc.generate_index_html()
            self.doc.is_dirty = True
            self._refresh_ui(reload_editor=True)

        elif cmd == "open_mail_merge":
            MailMergeDialog(self.doc, self).exec()
            self._refresh_ui(reload_editor=False)

        elif cmd == "insert_merge_field":
            fld = str(params.get("field") or "").strip()
            if not fld:
                fld, ok = QInputDialog.getText(self, "Insert Merge Field", "CSV column name (e.g. FirstName):")
                if not ok:
                    fld = ""
            if fld.strip():
                ed.textCursor().insertText(f"{{{{{fld.strip()}}}}}")

        elif cmd == "open_spell_check":
            dlg = SpellCheckDialog(self.doc, self)
            dlg.exec()
            if dlg.fixed_count > 0:
                self._refresh_ui(reload_editor=True)

        elif cmd == "open_thesaurus":
            sel = ed.textCursor().selectedText().strip()
            dlg = ThesaurusDialog(self.doc, sel or "important", self)
            if dlg.exec() == QDialog.DialogCode.Accepted and dlg.chosen_synonym:
                ed.textCursor().insertText(dlg.chosen_synonym)

        elif cmd == "open_accessibility":
            AccessibilityDialog(self.doc, self).exec()

        elif cmd == "translate_selection":
            sel = ed.textCursor().selectedText().strip() or self.doc.plain_text()[:400]
            self._handle_ai_prompt(f"Translate concisely between English and Indonesian: {sel}", "auto")

        elif cmd == "open_audit":
            dlg = AuditDialog(self.doc, self)
            dlg.exec()
            if dlg.fixed_any:
                self._refresh_ui(reload_editor=True)

        elif cmd == "open_compare_docs":
            DocumentCompareDialog(self.doc, self).exec()

        elif cmd == "open_comments":
            dlg = CommentsTrackDialog(self.doc, self)
            dlg.exec()
            if dlg.mutated:
                self._refresh_ui(reload_editor=False)

        elif cmd == "toggle_track_changes":
            self.doc.track_changes_enabled = bool(params.get("checked", not self.doc.track_changes_enabled))
            self.ribbon.btn_track_toggle.setChecked(self.doc.track_changes_enabled)
            self._refresh_ui(reload_editor=False)

        elif cmd == "toggle_protect":
            self.doc.read_only_protected = bool(params.get("checked", not self.doc.read_only_protected))
            self.ribbon.btn_protect_toggle.setChecked(self.doc.read_only_protected)
            ed.setReadOnly(self.doc.read_only_protected)
            self._refresh_ui(reload_editor=False)

        elif cmd == "set_view_print":
            self.stage.web_layout_mode = False
            self.center_stack.setCurrentIndex(0)
            self.status_bar.btn_print.setChecked(True)
            self.status_bar.btn_read.setChecked(False)
            self.status_bar.btn_web.setChecked(False)
            self.stage.sync_page_geometry()

        elif cmd == "set_view_read":
            self.read_mode.refresh()
            self.center_stack.setCurrentIndex(1)
            self.status_bar.btn_read.setChecked(True)
            self.status_bar.btn_print.setChecked(False)
            self.status_bar.btn_web.setChecked(False)

        elif cmd == "set_view_web":
            self.stage.web_layout_mode = True
            self.center_stack.setCurrentIndex(0)
            self.status_bar.btn_web.setChecked(True)
            self.status_bar.btn_print.setChecked(False)
            self.status_bar.btn_read.setChecked(False)
            self.stage.sync_page_geometry()

        elif cmd == "toggle_dark_paper":
            self.stage.dark_canvas_mode = not self.stage.dark_canvas_mode
            self.stage.sync_page_geometry()

        elif cmd == "toggle_focus_mode":
            if not self._focus_mode:
                self._pre_focus_assistant = self.assistant.isVisible()
                self._focus_mode = True
                self.ribbon.setVisible(False)
                self.nav_pane.setVisible(False)
                self.assistant.setVisible(False)
            else:
                self._focus_mode = False
                self.ribbon.setVisible(True)
                self.nav_pane.setVisible(bool(self.cfg.get("show_nav", True)))
                self.assistant.setVisible(self._pre_focus_assistant)

        elif cmd == "toggle_gridlines":
            ed.show_gridlines = not ed.show_gridlines
            ed.viewport().update()

        elif cmd == "toggle_ruler":
            vis = not self.stage.ruler.isVisible()
            self.stage.ruler.setVisible(vis)
            self.cfg["show_ruler"] = vis
            save_portable_config(self.cfg)

        elif cmd == "toggle_nav":
            vis = not self.nav_pane.isVisible()
            self.nav_pane.setVisible(vis)
            self.cfg["show_nav"] = vis
            save_portable_config(self.cfg)

        elif cmd == "zoom_step":
            self.stage.set_zoom_pct(self.stage.zoom_pct + int(params.get("delta") or 15))
            self._refresh_ui(reload_editor=False)

        elif cmd == "zoom_fit":
            self.stage.fit_width()
            self._refresh_ui(reload_editor=False)

        elif cmd == "zoom_reset":
            self.stage.set_zoom_pct(100)
            self._refresh_ui(reload_editor=False)

        elif cmd == "open_outline_gen":
            dlg = OutlineDocGeneratorDialog(self)
            if dlg.exec() == QDialog.DialogCode.Accepted and dlg.generated_doc is not None:
                self._switch_document(dlg.generated_doc)

        elif cmd == "open_recipes":
            dlg = RecipeDialog(self.doc, self)
            dlg.exec()
            if dlg.mutated:
                self._refresh_ui(reload_editor=True)

        elif cmd == "open_mcp_hub":
            McpHubDialog(self.doc, self.cfg, self).exec()

        elif cmd == "open_shortcuts":
            ShortcutsDialog(self).exec()

        elif cmd == "open_options":
            dlg = OptionsDialog(self.cfg, self)
            if dlg.exec() == QDialog.DialogCode.Accepted:
                save_portable_config(self.cfg)
                self.stage.ruler.setVisible(bool(self.cfg.get("show_ruler", True)))
                self.nav_pane.setVisible(bool(self.cfg.get("show_nav", True)))
                self.apply_theme_and_icons(str(self.cfg["theme"]), str(self.cfg["icon_pack"]), persist=False)
                self.set_language(str(self.cfg["language"]))

        elif cmd == "open_about":
            AboutDialog(self).exec()
