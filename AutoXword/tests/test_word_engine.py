"""
Comprehensive Unit & GUI Test Suite for AutoXword (Word 2024 Desktop & Document Automation Studio):
- DocumentModel, templates, statistics, TOC generation, Undo/Redo
- Pure-Python OOXML .docx round-trip + generic Word .docx parsing + Vector PDF / HTML5 / MD / RTF / TXT exports
- Readability Audit (Flesch) & Auto-Fix + Mail Merge CSV/PDF + Recipes & Find/Replace + Diff Compare
- AI Writing Assistant & MCP JSON-RPC 2.0 Server dispatch
- PySide6 GUI 1024x680 windowed bounds, 5 Themes x Dark/Light SVG contrast, 4 Languages, 20 Dialogs fit & Zero Dead Commands
"""

from __future__ import annotations
import os
import re
import tempfile
import unittest
import zipfile

from engine.ai_assistant import _ensure_http_url, apply_ai_suggestion, ask_document_assistant
from engine.doc_audit import (
    audit_accessibility, audit_document, auto_fix_document_issues,
    check_spelling_and_grammar, compute_readability_score, lookup_synonyms,
)
from engine.doc_model import (
    WordDocumentModel, create_document_from_template, create_sample_document,
)
from engine.docx_io import (
    export_document_pdf, export_html5_document, export_markdown, export_plain_text,
    export_rtf, load_docx, open_any_document_file, save_axword_json, save_docx,
)
from engine.mail_merge import extract_merge_fields, load_recipients_csv, render_merged_html, run_mail_merge_batch
from engine.mcp_server import handle_mcp_request
from engine.recipe_engine import (
    BUILTIN_RECIPES, compare_documents_diff, find_replace_in_document, run_recipe,
)
from engine.visual_assets import render_chart_png_b64, render_shape_png_b64, render_smartart_png_b64


class TestWordDocumentAndOoxml(unittest.TestCase):
    def test_sample_templates_toc_and_undo_redo(self) -> None:
        doc = create_sample_document()
        st = doc.get_statistics()
        self.assertGreater(st["words"], 60)
        self.assertGreaterEqual(st["headings"], 3)
        toc = doc.generate_toc_html()
        self.assertIn("Executive Summary", toc)

        old_title = doc.title
        doc.push_undo()
        doc.title = "Updated Board Memo"
        self.assertTrue(doc.undo())
        self.assertEqual(doc.title, old_title)
        self.assertTrue(doc.redo())
        self.assertEqual(doc.title, "Updated Board Memo")

        for tpl in ("blank", "business_letter", "academic_apa", "resume_cv"):
            t_doc = create_document_from_template(tpl)
            self.assertIsInstance(t_doc, WordDocumentModel)

    def test_docx_ooxml_roundtrip_generic_fallback_and_multi_exports(self) -> None:
        doc = create_sample_document()
        doc.section.watermark = "CONFIDENTIAL"
        doc.section.columns = 2
        doc.section.orientation = "landscape"

        with tempfile.TemporaryDirectory() as td:
            docx_p = os.path.join(td, "report.docx")
            save_docx(doc, docx_p)
            self.assertGreater(os.path.getsize(docx_p), 2500)

            with zipfile.ZipFile(docx_p, "r") as z:
                names = set(z.namelist())
                for req in ("[Content_Types].xml", "_rels/.rels", "word/document.xml", "word/header1.xml", "word/footer1.xml", "word/comments.xml"):
                    self.assertIn(req, names)

            reloaded = load_docx(docx_p)
            self.assertEqual(reloaded.section.watermark, "CONFIDENTIAL")
            self.assertEqual(reloaded.section.columns, 2)
            self.assertEqual(len(reloaded.comments), len(doc.comments))

            # Strip axword_meta.json to test generic external Word .docx loader path
            ext_docx = os.path.join(td, "external_word.docx")
            with zipfile.ZipFile(docx_p, "r") as zin, zipfile.ZipFile(ext_docx, "w") as zout:
                for item in zin.infolist():
                    if item.filename != "word/axword_meta.json":
                        zout.writestr(item, zin.read(item.filename))
            generic_doc = open_any_document_file(ext_docx)
            self.assertIn("Executive Summary", generic_doc.plain_text())
            self.assertEqual(generic_doc.section.orientation, "landscape")
            self.assertEqual(len(generic_doc.comments), 1)

            pdf_p = os.path.join(td, "out.pdf")
            html_p = os.path.join(td, "out.html")
            md_p = os.path.join(td, "out.md")
            rtf_p = os.path.join(td, "out.rtf")
            txt_p = os.path.join(td, "out.txt")
            ax_p = os.path.join(td, "out.axword")
            export_document_pdf(doc, pdf_p)
            export_html5_document(doc, html_p)
            export_markdown(doc, md_p)
            export_rtf(doc, rtf_p)
            export_plain_text(doc, txt_p)
            save_axword_json(doc, ax_p)
            for out_f in (pdf_p, html_p, md_p, rtf_p, txt_p, ax_p):
                self.assertGreater(os.path.getsize(out_f), 120)
            md_loaded = open_any_document_file(md_p)
            self.assertGreater(len(md_loaded.extract_headings()), 0)


class TestAuditMailMergeRecipesAiMcp(unittest.TestCase):
    def test_audit_autofix_find_replace_and_compare(self) -> None:
        doc = WordDocumentModel("Spacing Test")
        doc.body_html = "<p>Hello   world with  double spaces.</p>"
        flesch = compute_readability_score(doc.plain_text())
        self.assertGreaterEqual(flesch, 0.0)
        issues = audit_document(doc)
        self.assertTrue(any(i.category == "Structure" for i in issues))
        fixed = auto_fix_document_issues(doc)
        self.assertGreaterEqual(fixed, 2)

        cnt = find_replace_in_document(doc, "world", "enterprise")
        self.assertEqual(cnt, 1)
        self.assertIn("enterprise", doc.plain_text())

        other = WordDocumentModel("Other")
        other.body_html = "<p>Completely different line</p>"
        diff = compare_documents_diff(doc, other)
        self.assertTrue(any(ln.startswith("+") or ln.startswith("-") for ln in diff))

        res = run_recipe(doc, BUILTIN_RECIPES[2])
        self.assertIn("CONFIDENTIAL", res)
        self.assertEqual(doc.section.watermark, "CONFIDENTIAL")

    def test_mail_merge_batch_generation(self) -> None:
        doc = WordDocumentModel("Contract Offer")
        doc.body_html = "<p>Dear {{FirstName}}, welcome to {{Company}} at {{Salary}}.</p>"
        fields = extract_merge_fields(doc.body_html)
        self.assertEqual(fields, ["FirstName", "Company", "Salary"])

        with tempfile.TemporaryDirectory() as td:
            csv_p = os.path.join(td, "recipients.csv")
            with open(csv_p, "w", encoding="utf-8", newline="") as f:
                f.write("FirstName,Company,Salary\nAlice,Acme Corp,$120k\nBob,Nova Ltd,$140k\n")
            hdrs, rows = load_recipients_csv(csv_p)
            self.assertEqual(hdrs, ["FirstName", "Company", "Salary"])
            self.assertEqual(len(rows), 2)
            preview = render_merged_html(doc.body_html, rows[0])
            self.assertIn("Alice", preview)
            doc.mail_merge_headers = hdrs
            doc.mail_merge_rows = rows
            out_dir = os.path.join(td, "merged")
            written_docx = run_mail_merge_batch(doc, out_dir, fmt="docx")
            self.assertEqual(len(written_docx), 2)
            written_pdf = run_mail_merge_batch(doc, out_dir, fmt="combined_pdf")
            self.assertEqual(len(written_pdf), 1)
            self.assertGreater(os.path.getsize(written_pdf[0]), 1500)

    def test_ai_assistant_and_mcp_dispatch(self) -> None:
        with self.assertRaises(ValueError):
            _ensure_http_url("file:///etc/passwd")
        doc = create_sample_document()
        prov, reply, sug = ask_document_assistant(doc, {"ai_provider": "local"}, "Summarize key points", "", "summarize")
        self.assertIn("Executive Summary", reply)
        self.assertIsNotNone(sug)
        applied = apply_ai_suggestion(doc, sug)
        self.assertIn("Inserted", applied)

        # Verify greetings, meta queries, and general questions do not produce weird TOC dumps or action buttons
        for g_q in ("hi", "halo", "help"):
            p_g, r_g, s_g = ask_document_assistant(doc, {"ai_provider": "local", "language": "id"}, g_q, "", "auto")
            self.assertIsNone(s_g)
            self.assertNotIn("Table of Contents", r_g)
        _, r_dt, s_dt = ask_document_assistant(doc, {"ai_provider": "local", "language": "id"}, "hari ini hari apa?", "", "auto")
        self.assertIsNone(s_dt)
        self.assertIn("Hari ini:", r_dt)
        _, r_gen, s_gen = ask_document_assistant(doc, {"ai_provider": "local", "language": "id"}, "siapa presiden indonesia?", "", "auto")
        self.assertIsNone(s_gen)
        self.assertIn("API", r_gen)

        init_res = handle_mcp_request(doc, {"jsonrpc": "2.0", "id": 1, "method": "initialize", "params": {}})
        self.assertEqual(init_res["result"]["serverInfo"]["name"], "AutoXword-MCP")
        add_res = handle_mcp_request(doc, {
            "jsonrpc": "2.0", "id": 2, "method": "tools/call",
            "params": {"name": "insert_section", "arguments": {"heading": "MCP Appendix", "body": "Added cleanly."}},
        })
        self.assertNotIn("error", add_res)
        self.assertIn("MCP Appendix", doc.plain_text())


class TestWordGuiWindowedAndThemes(unittest.TestCase):
    def test_mainwindow_fit_contrast_dialogs_and_zero_dead_commands(self) -> None:
        os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
        from PySide6.QtWidgets import QApplication
        from gui.main_window import WordMainWindow
        from gui.word_icons import ICON_THEME_ORDER, get_svg_icon
        from gui.word_styles import THEME_ORDER
        from gui.word_tools import (
            AboutDialog, AccessibilityDialog, AiEngineDialog, AuditDialog, ChartInsertDialog,
            CommentsTrackDialog, CrossReferenceDialog, DocumentCompareDialog, EquationSymbolDialog,
            FileBackstageDialog, FindReplaceDialog, HeaderFooterDialog, HyperlinkDialog,
            MailMergeDialog, McpHubDialog, OptionsDialog, OutlineDocGeneratorDialog,
            PageSetupDialog, RecipeDialog, ShortcutsDialog, SignatureSketchDialog,
            SpellCheckDialog, TableInsertDialog, ThesaurusDialog, WatermarkDialog,
            WordCountDialog,
        )

        app = QApplication.instance() or QApplication([])
        win = WordMainWindow()
        win.resize(1024, 680)
        app.processEvents()
        self.assertLessEqual(win.minimumSizeHint().width(), 1024)

        from PySide6.QtGui import QPalette
        from gui.word_styles import _ThemedComboDelegate

        def _lum(c):
            return 0.299 * c.red() + 0.587 * c.green() + 0.114 * c.blue()

        for tid in THEME_ORDER:
            for ip in ICON_THEME_ORDER[:2]:
                win.apply_theme_and_icons(tid, ip, persist=False)
            # Dropdown popup must have explicit high-contrast text vs popup background
            qss = app.styleSheet() or win.styleSheet()
            self.assertIn("QComboBox QAbstractItemView", qss)
            for cmb in (win.title_bar.cmb_lang, win.title_bar.cmb_theme, win.ribbon.cmb_font):
                self.assertIsInstance(cmb.itemDelegate(), _ThemedComboDelegate)
                self.assertEqual(cmb.itemDelegate().theme_id, tid)
                vw = cmb.view()
                self.assertIsNotNone(vw)
                bg = vw.palette().color(QPalette.ColorRole.Base)
                fg = vw.palette().color(QPalette.ColorRole.Text)
                self.assertGreaterEqual(abs(_lum(bg) - _lum(fg)), 120.0, f"Low popup contrast in {tid}")

        # Verify dark/light icon pack resolution does not stick on cached wrong contrast
        win.apply_theme_and_icons("obsidian_pro", "auto", persist=False)
        img_dark = get_svg_icon("align_left", size=24).pixmap(24, 24).toImage()
        bright_px = [img_dark.pixelColor(x, y).lightness() for x in range(24) for y in range(24) if img_dark.pixelColor(x, y).alpha() > 100]
        self.assertTrue(bright_px and max(bright_px) >= 180)

        win.apply_theme_and_icons("word_blue", "auto", persist=False)
        img_light = get_svg_icon("align_left", size=24).pixmap(24, 24).toImage()
        dark_px = [img_light.pixelColor(x, y).lightness() for x in range(24) for y in range(24) if img_light.pixelColor(x, y).alpha() > 100]
        self.assertTrue(dark_px and min(dark_px) <= 90)

        for lang in ("id", "en", "zh", "fr"):
            win.set_language(lang)

        # Verify view modes, Focus mode, Page Borders, Pilcrow marks & Enhanced Visuals
        win.execute_command("set_view_read", {})
        self.assertEqual(win.center_stack.currentIndex(), 1)
        win.execute_command("set_view_print", {})
        self.assertEqual(win.center_stack.currentIndex(), 0)
        win.execute_command("toggle_formatting_marks", {"checked": True})
        self.assertTrue(win.ribbon.btn_pilcrow.isChecked())
        win.execute_command("toggle_focus_mode", {})
        self.assertTrue(win.ribbon.isHidden())
        win.execute_command("toggle_focus_mode", {})
        self.assertFalse(win.ribbon.isHidden())
        win.execute_command("set_page_border", {"border": "double"})
        self.assertEqual(win.doc.section.page_border, "double")

        # Verify all 26 dialogs fit comfortably within 1024x680
        dialogs = [
            FileBackstageDialog([], win.doc, win),
            TableInsertDialog(win),
            PageSetupDialog(win.doc, win),
            WatermarkDialog(win.doc, win),
            HeaderFooterDialog(win.doc, win),
            HyperlinkDialog("Link", win),
            EquationSymbolDialog(win),
            SignatureSketchDialog(win),
            ChartInsertDialog(win),
            SpellCheckDialog(win.doc, win),
            ThesaurusDialog(win.doc, "important", win),
            CrossReferenceDialog(win.doc, win),
            AccessibilityDialog(win.doc, win),
            MailMergeDialog(win.doc, win),
            CommentsTrackDialog(win.doc, win),
            AuditDialog(win.doc, win),
            DocumentCompareDialog(win.doc, win),
            FindReplaceDialog(win.doc, win),
            WordCountDialog(win.doc, win),
            OutlineDocGeneratorDialog(win),
            RecipeDialog(win.doc, win),
            McpHubDialog(win.doc, win.cfg, win),
            AiEngineDialog(win.cfg, win),
            OptionsDialog(win.cfg, win),
            ShortcutsDialog(win),
            AboutDialog(win),
        ]
        for dlg in dialogs:
            hint = dlg.minimumSizeHint()
            self.assertLessEqual(hint.width(), 1024, f"{type(dlg).__name__} min width {hint.width()} > 1024")
            self.assertLessEqual(hint.height(), 680, f"{type(dlg).__name__} min height {hint.height()} > 680")
            dlg.close()

        win.doc.is_dirty = False
        win.close()
        cfg_p = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "portable_config.json")
        if os.path.exists(cfg_p):
            os.remove(cfg_p)

        # Zero dead commands check across Ribbon + AssistantPane vs MainWindow
        root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        with open(os.path.join(root, "gui", "word_ribbon.py"), encoding="utf-8") as f:
            rib_src = f.read()
        with open(os.path.join(root, "gui", "assistant_pane.py"), encoding="utf-8") as f:
            ast_src = f.read()
        with open(os.path.join(root, "gui", "main_window.py"), encoding="utf-8") as f:
            mw_src = f.read()

        src_all = rib_src + "\n" + ast_src
        emitted = set(re.findall(r'commandTriggered\.emit\("([a-z0-9_]+)"', src_all))
        emitted |= set(re.findall(r'\("[^"]+",\s*"([a-z0-9_]+)",\s*\{', rib_src))
        emitted |= set(re.findall(r'_rbtn\("[^"]*",\s*"[^"]+",\s*"([a-z0-9_]+)"', rib_src))
        emitted |= set(re.findall(r'_sbtn\("[^"]+",\s*"[^"]+",\s*"([a-z0-9_]+)"', rib_src))
        emitted |= set(re.findall(r'_qbtn\("[^"]+",\s*"[^"]+",\s*"([a-z0-9_]+)"', rib_src))
        emitted |= set(re.findall(r'\("[^"]+",\s*"([a-z0-9_]+)",\s*(?:True|False)\)', ast_src))
        m_qc = re.search(r"quick_cmds\s*=\s*\[(.*?)\]", ast_src, re.S)
        if m_qc:
            emitted |= set(re.findall(r'\("[^"]+",\s*"([a-z0-9_]+)"\)', m_qc.group(1)))

        handled = set(re.findall(r'cmd\s*==\s*"([a-z0-9_]+)"', mw_src))
        for m in re.findall(r'cmd\s+in\s*\(([^)]+)\)', mw_src):
            handled |= set(re.findall(r'"([a-z0-9_]+)"', m))
        missing = sorted(c for c in emitted if c not in handled)
        self.assertEqual(missing, [], f"Dead commands found: {missing}")

    def test_word_2024_proofing_references_charts_smartart_and_borders(self) -> None:
        doc = create_sample_document()
        doc.section.page_border = "double"
        doc.section.line_numbers = True
        doc.section.page_size = "A5"
        doc.endnotes.append("Supplemental methodology note.")
        doc.captions.append("Figure 1: Q4 Revenue Chart")
        doc.index_terms.extend(["Revenue", "Retention", "Executive Margin"])

        bib = doc.generate_bibliography_html()
        notes = doc.generate_endnotes_html()
        tof = doc.generate_table_of_figures_html()
        idx_html = doc.generate_index_html()
        self.assertIn("References", bib)
        self.assertIn("Endnotes", notes)
        self.assertIn("Figure 1", tof)
        self.assertIn("Retention", idx_html)

        # Proofing, Thesaurus, Accessibility
        findings = check_spelling_and_grammar("We recieve teh seperate report the the team.")
        self.assertGreaterEqual(len(findings), 3)
        syns = lookup_synonyms("important")
        self.assertIn("critical", syns)
        doc.body_html += '<img src="data:image/png;base64,AA=="/>'
        acc = audit_accessibility(doc)
        self.assertTrue(any(i.category == "Accessibility" for i in acc))

        # Vector Charts, SmartArt & Shapes PNG generation
        self.assertGreater(len(render_chart_png_b64("bar", "Sales", ["Q1", "Q2"], [10, 20])), 500)
        self.assertGreater(len(render_chart_png_b64("line", "Trend", ["Q1", "Q2"], [10, 20])), 500)
        self.assertGreater(len(render_chart_png_b64("pie", "Mix", ["A", "B"], [40, 60])), 500)
        self.assertGreater(len(render_smartart_png_b64("pyramid")), 500)
        self.assertGreater(len(render_smartart_png_b64("matrix")), 500)
        self.assertGreater(len(render_shape_png_b64("arrow", "Next")), 200)

        with tempfile.TemporaryDirectory() as td:
            p_docx = os.path.join(td, "word2024_full.docx")
            p_pdf = os.path.join(td, "word2024_full.pdf")
            save_docx(doc, p_docx)
            export_document_pdf(doc, p_pdf)
            with zipfile.ZipFile(p_docx, "r") as z:
                dxml = z.read("word/document.xml").decode("utf-8")
                self.assertIn("w:pgBorders", dxml)
                self.assertIn("w:lnNumType", dxml)
            self.assertGreater(os.path.getsize(p_pdf), 1500)

    def test_ooxml_numbering_footnotes_core_and_enhanced_fixes(self) -> None:
        from engine.doc_audit import COMMON_MISSPELLINGS, THESAURUS_MAP
        from engine.doc_model import extract_body_inner_html

        self.assertGreaterEqual(len(COMMON_MISSPELLINGS), 150)
        self.assertGreaterEqual(len(THESAURUS_MAP), 80)

        doc = WordDocumentModel("OOXML Deep Test", author="Dr. Jane Doe")
        doc.footnotes.append("Primary benchmark methodology.")
        doc.endnotes.append("Extended appendix data table.")
        doc.section.margin_top_mm = 8.0
        doc.section.margin_bottom_mm = 8.0
        doc.section.margin_left_mm = 8.0
        doc.section.margin_right_mm = 8.0
        doc.section.different_first_page = True
        doc.section.header_text = "CONFIDENTIAL HEADER"
        doc.section.footer_text = "Internal Only"
        doc.section.page_color = "#F8FAFC"
        doc.body_html = (
            '<!DOCTYPE HTML><html><head><style>p { color: #111; }</style></head><body>'
            '<h1 style="color:#185ABD;">Section One</h1>'
            '<p>Visit <a href="https://example.com">Portal</a> and review H<sub>2</sub>O<sup>2</sup>.<br/>Next line.</p>'
            '<ul><li>Alpha bullet</li><li>Beta bullet</li></ul>'
            '<ol><li>First step</li><li>Second step</li></ol>'
            '<p style="margin-left:36px;">Quoted executive insight.</p>'
            '<table border="1"><tr><th>Col A</th><th>Col B</th></tr><tr><td>Val 1<br/>Line 2</td><td>Val 2</td></tr></table>'
            '</body></html>'
        )

        # Extract body inner cleanly + upsert TOC twice without duplicating
        doc.upsert_toc_into_body()
        doc.upsert_toc_into_body()
        self.assertEqual(doc.body_html.count("<!--AUTOXWORD_TOC_START-->"), 1)

        # Find/replace ignores <style>, treats backslashes safely, and hits both TOC + Heading
        n_rep = find_replace_in_document(doc, "Section One", r"Section \1 Updated")
        self.assertEqual(n_rep, 2)
        self.assertIn(r"Section \1 Updated", doc.plain_text())

        # Theme recolor updates inline headings cleanly
        doc.apply_theme("emerald_corp")
        self.assertIn("#065F46", doc.body_html)

        with tempfile.TemporaryDirectory() as td:
            p_docx = os.path.join(td, "rich_ooxml.docx")
            p_pdf = os.path.join(td, "narrow_margins.pdf")
            save_docx(doc, p_docx)
            with zipfile.ZipFile(p_docx, "r") as z:
                names = set(z.namelist())
                for req in ("docProps/core.xml", "word/numbering.xml", "word/footnotes.xml", "word/endnotes.xml"):
                    self.assertIn(req, names)
                ftr = z.read("word/footer1.xml").decode("utf-8")
                self.assertIn('w:instr="PAGE"', ftr)
                dxml = z.read("word/document.xml").decode("utf-8")
                self.assertIn("w:numPr", dxml)
                self.assertIn("w:titlePg", dxml)

            # Strip axword_meta.json and reload via generic OOXML parser
            ext_p = os.path.join(td, "generic_ooxml.docx")
            with zipfile.ZipFile(p_docx, "r") as zin, zipfile.ZipFile(ext_p, "w") as zout:
                for item in zin.infolist():
                    if item.filename != "word/axword_meta.json":
                        zout.writestr(item, zin.read(item.filename))
            gen = load_docx(ext_p)
            self.assertEqual(gen.title, "OOXML Deep Test")
            self.assertEqual(gen.author, "Dr. Jane Doe")
            self.assertTrue(gen.section.different_first_page)
            self.assertEqual(len(gen.footnotes), 1)
            self.assertEqual(len(gen.endnotes), 1)
            self.assertIn("<ul>", gen.body_html)
            self.assertIn("<ol>", gen.body_html)
            self.assertIn("https://example.com", gen.body_html)

            export_document_pdf(doc, p_pdf)
            self.assertGreater(os.path.getsize(p_pdf), 1500)

        # New MCP tools + prompts/get
        thm_res = handle_mcp_request(doc, {
            "jsonrpc": "2.0", "id": 10, "method": "tools/call",
            "params": {"name": "apply_style_theme", "arguments": {"theme_id": "nordic_clean"}},
        })
        self.assertNotIn("error", thm_res)
        prm_res = handle_mcp_request(doc, {
            "jsonrpc": "2.0", "id": 11, "method": "prompts/get",
            "params": {"name": "executive_memo"},
        })
        self.assertIn("messages", prm_res["result"])
        self.assertNotIn("<body>", extract_body_inner_html(doc.body_html).lower())

        # Focus mode assistant visibility preservation & fit_width
        os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
        from PySide6.QtWidgets import QApplication
        from gui.main_window import WordMainWindow
        QApplication.instance() or QApplication([])
        w = WordMainWindow()
        w.assistant.setVisible(False)
        w.execute_command("toggle_focus_mode", {})
        w.execute_command("toggle_focus_mode", {})
        self.assertFalse(w.assistant.isVisible())
        w.execute_command("zoom_fit", {})
        self.assertGreaterEqual(w.stage.zoom_pct, 60)
        w.doc.is_dirty = False
        w.close()

    def test_ultra_advanced_snippets_diff_batch_and_word_goal(self) -> None:
        from gui.word_tools import BatchDocxConverterDialog, ClauseSnippetDialog, DocumentCompareDialog
        from gui.main_window import WordMainWindow

        os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
        from PySide6.QtWidgets import QApplication
        QApplication.instance() or QApplication([])

        w = WordMainWindow()
        w.assistant.spn_goal.setValue(400)
        w.assistant.refresh_inspector()
        self.assertIn("/ 400 words", w.assistant.bar_goal.format())

        # Clause Snippet Library + Batch Converter + Color-coded Compare Diff UI smoke
        snip_dlg = ClauseSnippetDialog(w)
        inserted = []
        snip_dlg.snippetSelected.connect(inserted.append)
        snip_dlg._insert()
        self.assertEqual(len(inserted), 1)
        self.assertIn("PENGESAHAN SKRIPSI", inserted[0])

        cmp_dlg = DocumentCompareDialog(w.doc, w)
        cmp_dlg.close()
        bat_dlg = BatchDocxConverterDialog(w)
        with tempfile.TemporaryDirectory() as td:
            src = os.path.join(td, "in")
            dst = os.path.join(td, "out")
            os.makedirs(src, exist_ok=True)
            with open(os.path.join(src, "memo.txt"), "w", encoding="utf-8") as f:
                f.write("Hello Batch AutoXword\nSecond line here.")
            bat_dlg.ed_in.setText(src)
            bat_dlg.ed_out.setText(dst)
            idx_md = bat_dlg.cmb_fmt.findData("md")
            bat_dlg.cmb_fmt.setCurrentIndex(idx_md)
            bat_dlg._run()
            self.assertTrue(os.path.exists(os.path.join(dst, "memo.md")))
        bat_dlg.close()
        w.doc.is_dirty = False
        w.close()

    def test_academic_skripsi_citations_bibtex_audit_and_ai_copilot(self) -> None:
        from engine.doc_model import create_document_from_template, format_citation_entry, parse_bibtex_entries
        from engine.doc_audit import audit_academic_readiness, auto_fix_academic_style
        from engine.recipe_engine import BUILTIN_RECIPES, run_recipe
        from gui.main_window import WordMainWindow
        from gui.word_tools import CitationManagerDialog

        # 1. Indonesian Skripsi 4-4-3-3 & Academic Templates
        skripsi = create_document_from_template("skripsi_id")
        self.assertEqual(skripsi.section.margin_left_mm, 40.0)
        self.assertEqual(skripsi.section.margin_top_mm, 40.0)
        self.assertEqual(skripsi.section.margin_right_mm, 30.0)
        self.assertEqual(skripsi.section.margin_bottom_mm, 30.0)
        self.assertEqual(skripsi.section.line_spacing, 1.5)
        self.assertTrue(skripsi.section.different_first_page)
        self.assertIn("BAB I PENDAHULUAN", skripsi.plain_text())

        for tpl_id in ("thesis_en", "internship_report", "journal_ieee"):
            tdoc = create_document_from_template(tpl_id)
            self.assertGreater(tdoc.get_statistics()["words"], 30)
        self.assertEqual(create_document_from_template("journal_ieee").section.columns, 2)

        # 2. BibTeX Parsing & Multi-Style Formatting (APA, IEEE, MLA, Chicago, Harvard)
        raw_bib = """
        @article{santoso2025,
          author={Santoso, B. and Wijaya, R.},
          title={Automated Academic Writing Compliance},
          journal={Journal of Informatics},
          volume={14(2)},
          pages={45-58},
          year={2025},
          doi={10.1234/ji.2025.01}
        }
        """
        parsed = parse_bibtex_entries(raw_bib)
        self.assertEqual(len(parsed), 1)
        for st in ("APA", "IEEE", "MLA", "Chicago", "Harvard"):
            in_txt, bib = format_citation_entry(parsed[0], style=st, index_num=1)
            self.assertTrue(in_txt)
            self.assertIn("2025", bib)
        bib_html = skripsi.generate_bibliography_html()
        self.assertIn("Daftar Pustaka", bib_html)

        # 3. Academic Informality Audit & Auto-Fix + Citation Check
        skripsi.body_html = "<p>Hal ini yg tdk sesuai utk metode [9] penelitian.</p>"
        issues = audit_academic_readiness(skripsi)
        self.assertTrue(any(i.category == "Academic Tone" for i in issues))
        self.assertTrue(any(i.category == "Citations" for i in issues))
        fixed = auto_fix_academic_style(skripsi)
        self.assertGreaterEqual(fixed, 3)
        pt = skripsi.plain_text()
        self.assertIn("yang", pt)
        self.assertIn("tidak", pt)
        self.assertIn("untuk", pt)

        # 4. Thesis AI Copilot (Abstract, Literature Matrix) & 4-4-3-3 Recipe
        _p1, rep_abs, sug_abs = ask_document_assistant(skripsi, {"ai_provider": "local", "language": "id"}, "Buatkan abstrak skripsi", "", "abstract")
        self.assertIsNotNone(sug_abs)
        self.assertIn("ABSTRAK", sug_abs.payload)
        _p2, _rm, sug_mat = ask_document_assistant(skripsi, {"ai_provider": "local", "language": "id"}, "Insert matrix", "", "literature")
        self.assertIsNotNone(sug_mat)
        self.assertIn("Matriks Penelitian Terdahulu", sug_mat.payload)

        thesis_rec = next(r for r in BUILTIN_RECIPES if r.id == "thesis_format_4433")
        d_raw = WordDocumentModel("Draft")
        d_raw.body_html = "<p>Draft yg perlu dirapikan.</p>"
        run_recipe(d_raw, thesis_rec)
        self.assertEqual(d_raw.section.margin_left_mm, 40.0)
        self.assertEqual(d_raw.section.line_spacing, 1.5)

        # 5. CitationManagerDialog & Backstage Thesis Integration
        os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
        from PySide6.QtWidgets import QApplication
        QApplication.instance() or QApplication([])
        w = WordMainWindow()
        w._handle_backstage("new_skripsi", {})
        self.assertIn("BAB I", w.doc.plain_text())
        cm = CitationManagerDialog(w.doc, w)
        cm.ed_author.setText("Pratama, A.")
        cm.ed_year.setText("2026")
        cm.ed_title.setText("Evaluasi Algoritma Teks")
        cm.ed_source.setText("Jurnal Teknologi Informasi")
        cm._add_and_insert()
        self.assertIn("Pratama", cm.in_text_html)
        self.assertTrue(any("Pratama, A." in c for c in w.doc.citations))
        w.doc.is_dirty = False
        w.close()

    def test_ai_providers_history_and_unified_icon(self) -> None:
        from engine.ai_assistant import PROVIDER_INFO, ask_document_assistant
        from gui.word_icons import make_app_window_icon

        self.assertIn("lmstudio", PROVIDER_INFO)
        self.assertIn("llamacpp", PROVIDER_INFO)
        doc = WordDocumentModel("Thesis Draft")
        doc.body_html = "<h1>Pendahuluan</h1><p>Optimasi sistem inferensi lokal berbasis CPU dan GPU.</p>"
        prov, reply, _sug = ask_document_assistant(
            doc, {"ai_provider": "local", "language": "id"}, "ringkas dokumen",
            history=[("user", "halo"), ("assistant", "halo")],
        )
        self.assertTrue(bool(prov))
        self.assertIn("Pendahuluan", reply)

        os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
        from PySide6.QtWidgets import QApplication
        QApplication.instance() or QApplication([])
        ico = make_app_window_icon()
        self.assertFalse(ico.pixmap(64, 64).isNull())


if __name__ == "__main__":
    unittest.main()
