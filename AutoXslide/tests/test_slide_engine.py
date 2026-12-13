"""
Comprehensive Test Suite for AutoXslide Presentation Studio:
- DeckModel layout generation, theme recoloring, undo/redo, alignment & z-order
- Pure-Python OOXML .pptx round-trip (shapes, tables, charts, embedded images, speaker notes)
- Multi-format export (.axslide JSON, .md Markdown, Vector .pdf, HTML5 player, PNG batch)
- Readability Audit & Auto-Fix + Automation Recipes + Find & Replace
- AI Assistant (Offline slide skills + Custom query + Persona + URL validation)
- MCP JSON-RPC Server dispatch + HTTP/Client guards
- PySide6 GUI 1024x680 windowed bounds, 5 ThemePacks, 5 IconPacks, 4 Languages & Dialog fit check
"""

from __future__ import annotations
import base64
import os
import tempfile
import unittest
import zipfile

from engine.ai_assistant import _ensure_http_url, apply_ai_suggestion, ask_presentation_assistant
from engine.deck_audit import audit_deck, auto_fix_deck_issues
from engine.deck_model import (
    DECK_THEMES, DeckModel, SlideElement, build_deck_from_outline_text, create_sample_deck,
)
from engine.mcp_client import McpServerEntry, test_mcp_server
from engine.mcp_server import handle_mcp_request
from engine.pptx_io import (
    export_markdown_outline, export_speaker_script_txt, import_csv_to_slide,
    import_markdown_outline, load_pptx, open_any_deck_file, save_deck_json, save_pptx,
)
from engine.recipe_engine import BUILTIN_RECIPES, find_replace_in_deck, run_recipe
from engine.slide_renderer import export_deck_html, export_deck_pdf, export_handout_pdf, export_slides_png


_SAMPLE_1X1_PNG = (
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII="
)


class TestDeckAndOoxml(unittest.TestCase):
    def test_sample_deck_and_undo_redo(self) -> None:
        deck = create_sample_deck()
        self.assertEqual(len(deck.slides), 5)
        self.assertEqual(deck.aspect, "16:9")

        deck.add_slide("two_column", insert_after=0, title_text="Added Two Col")
        self.assertEqual(len(deck.slides), 6)
        self.assertTrue(deck.undo())
        self.assertEqual(len(deck.slides), 5)
        self.assertTrue(deck.redo())
        self.assertEqual(len(deck.slides), 6)

    def test_aspect_ratio_and_theme_recolor(self) -> None:
        deck = create_sample_deck()
        deck.set_aspect("4:3")
        self.assertEqual((deck.slide_w, deck.slide_h), (720.0, 540.0))
        deck.apply_theme("obsidian_tech")
        self.assertEqual(deck.theme_id, "obsidian_tech")
        self.assertEqual(deck.slides[1].bg_color, DECK_THEMES["obsidian_tech"].bg)

    def test_pptx_roundtrip_all_elements(self) -> None:
        deck = create_sample_deck()
        # Add an embedded PNG image element to verify p:pic + ppt/media round-trip
        deck.slides[1].elements.append(SlideElement(
            kind="image", x=100.0, y=100.0, w=80.0, h=80.0,
            image_b64=_SAMPLE_1X1_PNG, image_ext="png",
        ))
        with tempfile.TemporaryDirectory() as td:
            out_pptx = os.path.join(td, "roundtrip.pptx")
            save_pptx(deck, out_pptx)
            self.assertTrue(os.path.exists(out_pptx))
            with zipfile.ZipFile(out_pptx, "r") as zf:
                names = set(zf.namelist())
                self.assertIn("ppt/presentation.xml", names)
                self.assertIn("ppt/slides/slide1.xml", names)
                self.assertIn("ppt/charts/chart1.xml", names)
                self.assertIn("ppt/notesSlides/notesSlide1.xml", names)
                self.assertTrue(any(n.startswith("ppt/media/image") for n in names))

            loaded = load_pptx(out_pptx)
            self.assertEqual(len(loaded.slides), 5)
            self.assertIn("28.4% YoY", loaded.slides[0].notes)
            kinds_s3 = {el.kind for el in loaded.slides[2].elements}
            self.assertIn("chart_pie", kinds_s3)
            self.assertIn("table", kinds_s3)
            imgs_s2 = [el for el in loaded.slides[1].elements if el.kind == "image"]
            self.assertEqual(len(imgs_s2), 1)
            self.assertEqual(base64.b64decode(imgs_s2[0].image_b64), base64.b64decode(_SAMPLE_1X1_PNG))

    def test_json_markdown_and_render_exports(self) -> None:
        deck = create_sample_deck()
        with tempfile.TemporaryDirectory() as td:
            jpath = os.path.join(td, "deck.axslide")
            mpath = os.path.join(td, "outline.md")
            hpath = os.path.join(td, "deck.html")
            ppath = os.path.join(td, "deck.pdf")
            png_dir = os.path.join(td, "pngs")

            save_deck_json(deck, jpath)
            reopened = open_any_deck_file(jpath)
            self.assertEqual(len(reopened.slides), len(deck.slides))

            export_markdown_outline(deck, mpath)
            md_deck = import_markdown_outline(mpath)
            self.assertEqual(len(md_deck.slides), len(deck.slides))

            export_deck_html(deck, hpath)
            with open(hpath, "r", encoding="utf-8") as f:
                html = f.read()
            self.assertIn("AutoXslide HTML5 Player", html)
            self.assertNotIn("https://cdn.", html)

            export_deck_pdf(deck, ppath)
            self.assertGreater(os.path.getsize(ppath), 2000)

            pngs = export_slides_png(deck, png_dir, width=640)
            self.assertEqual(len(pngs), len(deck.slides))
            for fp in pngs:
                self.assertGreater(os.path.getsize(fp), 500)


class TestAuditRecipesAiMcp(unittest.TestCase):
    def test_audit_and_autofix(self) -> None:
        deck = DeckModel("Audit Test", aspect="16:9", theme_id="corporate_coral")
        s = deck.add_slide("blank", title_text="Bad Slide")
        s.elements.append(SlideElement(
            kind="text", x=-40.0, y=50.0, w=200.0, h=40.0,
            text="Low contrast tiny", font_size=7.0,
            text_color="#FFFFFF", fill_color="#FFFFFF",
        ))
        findings = audit_deck(deck)
        codes = {f.code for f in findings}
        self.assertIn("OUT_OF_BOUNDS", codes)
        self.assertIn("TINY_FONT", codes)
        self.assertIn("LOW_CONTRAST", codes)
        self.assertIn("NO_NOTES", codes)

        fixed = auto_fix_deck_issues(deck)
        self.assertGreaterEqual(fixed, 4)
        after_codes = {f.code for f in audit_deck(deck)}
        self.assertNotIn("TINY_FONT", after_codes)
        self.assertNotIn("LOW_CONTRAST", after_codes)
        self.assertNotIn("NO_NOTES", after_codes)

    def test_recipes_and_find_replace(self) -> None:
        deck = create_sample_deck()
        for rec in BUILTIN_RECIPES:
            msg = run_recipe(deck, rec)
            self.assertTrue(bool(msg))
        self.assertEqual(len(deck.slides), 6)  # Agenda inserted
        hits = find_replace_in_deck(deck, "APAC", "Asia-Pacific")
        self.assertGreater(hits, 0)

    def test_ai_assistant_and_url_security(self) -> None:
        deck = create_sample_deck()
        cfg = {"ai_provider": "local", "ai_persona": "direct"}
        r_date = ask_presentation_assistant(deck, "hari ini hari apa?", cfg)
        self.assertIn("20", r_date.text)

        # Greetings, help, and non-slide general questions must not force random slide dumps or actions
        for g_q in ("hi", "halo", "help"):
            r_g = ask_presentation_assistant(deck, g_q, cfg, lang="id")
            self.assertIsNone(r_g.action)
        r_gen = ask_presentation_assistant(deck, "siapa presiden amerika?", cfg, lang="id")
        self.assertIsNone(r_gen.action)
        self.assertIn("API", r_gen.text)

        r_kpi = ask_presentation_assistant(deck, "buatkan slide kpi dashboard", cfg, skill_id="visual_layout")
        self.assertIsNotNone(r_kpi.action)
        self.assertEqual(r_kpi.action.action_type, "add_slide")
        apply_ai_suggestion(deck, r_kpi.action)
        self.assertEqual(len(deck.slides), 6)

        with self.assertRaises(ValueError):
            _ensure_http_url("file:///etc/passwd")
        with self.assertRaises(ValueError):
            test_mcp_server(McpServerEntry("bad", "http", "ftp://127.0.0.1:9999"))

    def test_mcp_server_dispatch(self) -> None:
        deck = create_sample_deck()
        init = handle_mcp_request(deck, {"jsonrpc": "2.0", "id": 1, "method": "initialize", "params": {}})
        self.assertEqual(init["result"]["serverInfo"]["name"], "AutoXslide-MCP")

        add_res = handle_mcp_request(deck, {
            "jsonrpc": "2.0", "id": 2, "method": "tools/call",
            "params": {"name": "add_slide", "arguments": {"title": "MCP Added Slide", "layout": "comparison"}},
        })
        self.assertFalse(add_res["result"]["isError"])
        self.assertEqual(len(deck.slides), 6)

        bad_uri = handle_mcp_request(deck, {
            "jsonrpc": "2.0", "id": 3, "method": "resources/read",
            "params": {"uri": "autoxslide://invalid"},
        })
        self.assertIn("error", bad_uri)


class TestGuiWindowedAndThemes(unittest.TestCase):
    def test_mainwindow_windowed_fit_and_hot_switching(self) -> None:
        os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
        from PySide6.QtWidgets import QApplication
        from gui.main_window import SlideMainWindow
        from gui.notes_and_status import FileBackstageDialog
        from gui.presenter_window import PresenterConsoleDialog
        from gui.slide_icons import ICON_THEME_ORDER, get_svg_icon
        from gui.slide_styles import THEME_ORDER
        from gui.slide_tools import (
            AboutDialog, AiEngineDialog, CustomSlideSizeDialog, DeckAuditDialog,
            DeckCompareDialog, HeaderFooterDialog, InsertLinkDialog, McpHubDialog,
            OutlineDeckGeneratorDialog, PersonaEditorDialog, ReplaceFontDialog,
            SectionManagerDialog, ShortcutsDialog, SlideCommentsDialog,
            SlideMasterDialog, SlideOptionsDialog, SymbolEquationDialog,
            WordCountStatsDialog,
        )

        app = QApplication.instance() or QApplication([])
        win = SlideMainWindow()
        win.resize(1024, 680)
        app.processEvents()
        self.assertLessEqual(win.minimumSizeHint().width(), 1024)

        from PySide6.QtGui import QColor, QPalette
        from gui.slide_styles import _ThemedComboDelegate, get_theme_tokens

        def _lum(c):
            return 0.299 * c.red() + 0.587 * c.green() + 0.114 * c.blue()

        for tid in THEME_ORDER:
            for ip in ICON_THEME_ORDER[:2]:
                win.apply_theme_and_icons(tid, ip, persist=False)
            qss_txt = app.styleSheet() or win.styleSheet()
            self.assertIn("QComboBox QAbstractItemView", qss_txt)
            self.assertIn("QComboBox#TitleCombo QAbstractItemView", qss_txt)
            t_lum = _lum(QColor(get_theme_tokens(tid)["title_bg"]))
            for btn_name, btn in (("undo", win.title_bar.btn_undo), ("redo", win.title_bar.btn_redo)):
                ic_img = btn.icon().pixmap(16, 16).toImage()
                px_lums = [_lum(ic_img.pixelColor(x, y)) for x in range(16) for y in range(16) if ic_img.pixelColor(x, y).alpha() > 100]
                self.assertTrue(px_lums, f"Empty {btn_name} icon on {tid}")
                avg_lum = sum(px_lums) / len(px_lums)
                self.assertGreaterEqual(abs(avg_lum - t_lum), 100.0, f"Invisible {btn_name} on header in {tid}")
            for cmb in (win.title_bar.cmb_lang, win.title_bar.cmb_theme):
                self.assertIsInstance(cmb.itemDelegate(), _ThemedComboDelegate)
                vw = cmb.view()
                self.assertGreaterEqual(
                    abs(_lum(vw.palette().color(QPalette.ColorRole.Base)) - _lum(vw.palette().color(QPalette.ColorRole.Text))),
                    120.0,
                )
        for lang in ("id", "en", "zh", "fr"):
            win.set_language(lang)
        cfg_p = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "portable_config.json")
        if os.path.exists(cfg_p):
            os.remove(cfg_p)

        # Verify icon pack dark/light contrast resolution does not get stuck on cached Fluent dark ink
        win.apply_theme_and_icons("obsidian_pro", "auto", persist=False)
        img_dark = get_svg_icon("undo", size=24).pixmap(24, 24).toImage()
        bright_px = [
            img_dark.pixelColor(x, y).lightness()
            for x in range(24) for y in range(24)
            if img_dark.pixelColor(x, y).alpha() > 100
        ]
        self.assertTrue(bright_px and max(bright_px) >= 180, "Obsidian icons must use bright ink")

        win.apply_theme_and_icons("coral_modern", "auto", persist=False)
        img_light = get_svg_icon("undo", size=24).pixmap(24, 24).toImage()
        dark_px = [
            img_light.pixelColor(x, y).lightness()
            for x in range(24) for y in range(24)
            if img_light.pixelColor(x, y).alpha() > 100
        ]
        self.assertTrue(dark_px and min(dark_px) <= 90, "Fluent light icons must use dark ink")

        # Verify SmartArt, Header/Footer, Comments, Format Painter, Outline & View Modes
        win.execute_command("insert_smartart", {"diagram": "pyramid_hierarchy"})
        win.execute_command("set_view_mode", {"mode": "notes_page"})
        self.assertEqual(win.center_stack.currentIndex(), 2)
        win.execute_command("set_view_mode", {"mode": "reading"})
        self.assertEqual(win.center_stack.currentIndex(), 3)
        win.execute_command("set_view_mode", {"mode": "normal"})
        self.assertEqual(win.center_stack.currentIndex(), 0)

        # Verify all major dialogs fit cleanly inside 1024x680
        sample_el = win.deck.active_slide.elements[0]
        dialogs = [
            FileBackstageDialog([], win, deck=win.deck),
            SlideOptionsDialog(win.cfg, win),
            DeckAuditDialog(win.deck, win),
            McpHubDialog(win.deck, win.cfg, win),
            AiEngineDialog(win.cfg, win),
            PersonaEditorDialog(win.cfg, win),
            AboutDialog(win),
            PresenterConsoleDialog(win.deck, 0, win),
            HeaderFooterDialog(win.deck, win),
            SlideCommentsDialog(win.deck, 0, win),
            DeckCompareDialog(win.deck, win),
            OutlineDeckGeneratorDialog(win.deck.theme_id, win),
            WordCountStatsDialog(win.deck, win),
            ShortcutsDialog(win),
            SlideMasterDialog(win.deck, win),
            InsertLinkDialog(win.deck, sample_el, win),
            SymbolEquationDialog(win),
            CustomSlideSizeDialog(win.deck, win),
            ReplaceFontDialog(win.deck, win),
            SectionManagerDialog(win.deck, 0, win),
        ]
        for dlg in dialogs:
            hint = dlg.minimumSizeHint()
            self.assertLessEqual(hint.width(), 1024, f"{type(dlg).__name__} min width {hint.width()} > 1024")
            self.assertLessEqual(hint.height(), 680, f"{type(dlg).__name__} min height {hint.height()} > 680")
            dlg.close()

        win.deck.is_dirty = False
        win.close()

    def test_1_to_1_features_smartart_csv_outline_handout_and_zero_dead_commands(self) -> None:
        import re
        deck = create_sample_deck()
        # SmartArt + Reset + Header/Footer + Stats + Compare + Outline + CSV + Handout + Script
        for diag in ("process_3step", "pyramid_hierarchy", "cycle_matrix", "timeline_4"):
            added = deck.add_smartart_diagram(0, diag)
            self.assertGreaterEqual(len(added), 3)
        self.assertTrue(deck.apply_header_footer(True, "Confidential", True, True) >= 4)
        st = deck.get_deck_statistics()
        self.assertEqual(st["slides"], 5)
        self.assertTrue(deck.reset_slide(1))

        out_deck = build_deck_from_outline_text("# Intro\n- Point A\n\n# Plan\n- Point B\n- Point C")
        self.assertEqual(len(out_deck.slides), 2)
        diffs = deck.compare_decks(out_deck)
        self.assertEqual(len(diffs), 5)

        with tempfile.TemporaryDirectory() as td:
            csv_p = os.path.join(td, "sales.csv")
            with open(csv_p, "w", encoding="utf-8") as f:
                f.write("Quarter,Revenue,Cost\nQ1,120,70\nQ2,160,90\n")
            tbl_el = import_csv_to_slide(deck, 0, csv_p, as_chart=False)
            self.assertEqual(tbl_el.kind, "table")
            ch_el = import_csv_to_slide(deck, 0, csv_p, as_chart=True)
            self.assertEqual(ch_el.kind, "chart_bar")

            hand_pdf = os.path.join(td, "handouts.pdf")
            script_txt = os.path.join(td, "script.txt")
            export_handout_pdf(deck, hand_pdf)
            export_speaker_script_txt(deck, script_txt)
            self.assertGreater(os.path.getsize(hand_pdf), 1500)
            self.assertGreater(os.path.getsize(script_txt), 50)

        # Ensure zero dead commands in SlideRibbonBar & AssistantPane
        root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        with open(os.path.join(root, "gui", "slide_ribbon.py"), encoding="utf-8") as f:
            rib_src = f.read()
        with open(os.path.join(root, "gui", "assistant_pane.py"), encoding="utf-8") as f:
            ast_src = f.read()
        with open(os.path.join(root, "gui", "main_window.py"), encoding="utf-8") as f:
            mw_src = f.read()
        emitted = set(re.findall(r'commandTriggered\.emit\("([a-z0-9_]+)"', rib_src + "\n" + ast_src))
        emitted |= set(re.findall(r'\("[^"]+",\s*"([a-z0-9_]+)",\s*\{', rib_src))
        emitted |= set(re.findall(r'\("[^"]+",\s*"([a-z0-9_]+)",\s*(?:True|False)\)', ast_src))
        emitted |= set(re.findall(r'_rbtn\("[^"]+",\s*"[^"]+",\s*"([a-z0-9_]+)"', rib_src))
        handled = set(re.findall(r'cmd\s*==\s*"([a-z0-9_]+)"', mw_src))
        for m in re.findall(r'cmd\s+in\s*\(([^)]+)\)', mw_src):
            handled |= set(re.findall(r'"([a-z0-9_]+)"', m))
        missing = sorted(c for c in emitted if c not in handled)
        self.assertEqual(missing, [], f"Dead commands found in ribbon/assistant: {missing}")

    def test_powerpoint_2024_shapes_grouping_master_sections_and_roundtrip(self) -> None:
        deck = DeckModel("PP2024 Pro Deck")
        s = deck.add_slide("title_content", title_text="Main Slide")
        s.section_name = "Executive Intro"
        new_shapes = ["pentagon", "hexagon", "star_5", "chevron", "plus_cross", "cloud", "heart"]
        ids = []
        for idx, k in enumerate(new_shapes):
            el = SlideElement(
                kind=k, x=60.0 + idx * 110.0, y=140.0, w=80.0, h=80.0,
                text=k, font_family="Calibri", fill_color="#E11D48",
                gradient_end="#FB923C", shadow=True, indent_level=1,
                link_target=f"slide:{min(2, idx + 1)}",
                visible=(idx != 6), locked=(idx == 5),
            )
            s.elements.append(el)
            ids.append(el.id)

        # Group / distribute / ungroup
        gid = deck.group_elements(0, ids[:3])
        self.assertTrue(bool(gid))
        self.assertEqual(len({s.get_element(eid).group_id for eid in ids[:3]}), 1)
        self.assertTrue(deck.distribute_elements(0, ids[:4], axis="h"))
        self.assertTrue(deck.ungroup_elements(0, ids[:2]))
        self.assertEqual(s.get_element(ids[0]).group_id, "")

        # Font replace, custom slide size, master config, summary zoom
        n_rep = deck.replace_font_in_deck("Calibri", "Georgia")
        self.assertGreaterEqual(n_rep, 7)
        deck.set_custom_slide_size(842.0, 595.0)
        self.assertAlmostEqual(deck.slide_w, 842.0)
        deck.apply_master_config({
            "accent_pos": "bottom", "header_badge": "BOARD CONF",
            "font_heading": "Georgia", "font_body": "Inter",
        })
        deck.add_slide("title_content", title_text="Growth Metrics")
        deck.slides[-1].section_name = "Financials"
        zoom_slide = deck.add_summary_zoom_slide()
        self.assertEqual(zoom_slide.title, "Executive Summary Zoom")
        self.assertGreaterEqual(len(deck.slides), 3)

        # Round-trip OOXML .pptx save + load
        with tempfile.TemporaryDirectory() as td:
            pptx_p = os.path.join(td, "pp2024_roundtrip.pptx")
            save_pptx(deck, pptx_p)
            loaded = load_pptx(pptx_p)
            self.assertAlmostEqual(loaded.slide_w, 842.0, delta=1.5)
            self.assertEqual(loaded.master_config.get("header_badge"), "BOARD CONF")
            sec_slides = [sl for sl in loaded.slides if sl.section_name == "Executive Intro"]
            self.assertEqual(len(sec_slides), 1)
            el0 = [e for e in sec_slides[0].elements if e.kind == "pentagon"][0]
            self.assertEqual(el0.font_family, "Georgia")
            self.assertTrue(el0.shadow)
            self.assertEqual(el0.gradient_end, "#FB923C")
            self.assertEqual(el0.link_target, "slide:1")
            el_cloud = [e for e in sec_slides[0].elements if e.kind == "cloud"][0]
            self.assertTrue(el_cloud.locked)
            el_heart = [e for e in sec_slides[0].elements if e.kind == "heart"][0]
            self.assertFalse(el_heart.visible)

    def test_new_shapes_charts_flip_dash_audit_and_fixes(self) -> None:
        from gui.slide_canvas import SlideCanvasWidget
        from gui.presenter_window import PresenterConsoleDialog

        deck = DeckModel("Enhanced OOXML Deck")
        deck.set_custom_slide_size(540.0, 720.0)  # Portrait
        s0 = deck.add_slide("title", title_text="Portrait Cover")
        s1 = deck.add_slide("title_content", title_text="Data & Flows")
        s1.section_name = "Analytics"
        s2 = deck.add_slide("title_content", title_text="Hidden Slide")
        s2.hidden = True

        # Undo/redo preserves custom slide size & master_config
        deck.apply_master_config({"accent_pos": "bottom", "header_badge": "EXEC", "font_heading": "Arial", "font_body": "Inter"})
        deck.add_slide("blank", title_text="Temp")
        self.assertTrue(deck.undo())
        self.assertAlmostEqual(deck.slide_w, 540.0)
        self.assertAlmostEqual(deck.slide_h, 720.0)
        self.assertEqual(deck.master_config.get("header_badge"), "EXEC")

        # Agenda numbering starts at 1. and summary zoom shifts links
        agenda_rec = next(r for r in BUILTIN_RECIPES if r["id"] == "add_agenda_slide")
        run_recipe(deck, agenda_rec)
        agenda = deck.slides[1]
        agenda_texts = "\n".join(el.text for el in agenda.elements)
        self.assertIn("1. Data & Flows", agenda_texts)

        zoom_sl = deck.add_summary_zoom_slide()
        zoom_targets = [el.link_target for el in zoom_sl.elements if el.link_target]
        self.assertTrue(all(t != "slide:2" or deck.slides[1].title == "Executive Summary Zoom" for t in zoom_targets))
        self.assertTrue(any(t.startswith("slide:") and int(t.split(":")[1]) >= 2 for t in zoom_targets))

        # 6 new shapes + 4 new charts + flip/dash/alt_text/spacing
        target_sl = next(sl for sl in deck.slides if sl.title == "Data & Flows")
        for i, k in enumerate(["trapezoid", "parallelogram", "cylinder", "callout_round", "brace_left", "brace_right"]):
            target_sl.elements.append(SlideElement(
                kind=k, x=40.0 + (i % 3) * 150.0, y=100.0 + (i // 3) * 90.0, w=120.0, h=70.0,
                text=k, border_dash="dash" if i % 2 == 0 else "dot", border_width=1.5,
                flip_h=(i == 0), flip_v=(i == 1), line_spacing=1.5,
            ))
        for i, ck in enumerate(["chart_hbar", "chart_stacked", "chart_area", "chart_doughnut"]):
            target_sl.elements.append(SlideElement(
                kind=ck, x=40.0, y=300.0 + i * 95.0, w=220.0, h=85.0,
                chart_data={
                    "title": ck, "categories": ["A", "B", "C"],
                    "series": [{"name": "S1", "values": [-10, 25, 40]}, {"name": "S2", "values": [5, 15, 20]}],
                },
            ))
        target_sl.elements.append(SlideElement(
            kind="image", x=300.0, y=300.0, w=120.0, h=90.0,
            image_b64=_SAMPLE_1X1_PNG, image_ext="png", alt_text="",
        ))

        findings = audit_deck(deck)
        self.assertTrue(any(f.code == "MISSING_ALT_TEXT" for f in findings))

        # New MCP tools validation
        bad_del = handle_mcp_request(deck, {"jsonrpc": "2.0", "id": 10, "method": "tools/call", "params": {"name": "delete_slide", "arguments": {"slide_number": 0}}})
        self.assertTrue(bad_del["result"]["isError"])
        lst_res = handle_mcp_request(deck, {"jsonrpc": "2.0", "id": 11, "method": "tools/call", "params": {"name": "deck_summary", "arguments": {}}})
        self.assertFalse(lst_res["result"]["isError"])

        with tempfile.TemporaryDirectory() as td:
            px = os.path.join(td, "enhanced.pptx")
            pdf_p = os.path.join(td, "portrait.pdf")
            hand_p = os.path.join(td, "handout6.pdf")
            save_pptx(deck, px)
            loaded = load_pptx(px)
            loaded_kinds = {el.kind for sl in loaded.slides for el in sl.elements}
            for req in ("trapezoid", "parallelogram", "cylinder", "callout_round", "brace_left", "brace_right", "chart_hbar", "chart_stacked", "chart_area", "chart_doughnut"):
                self.assertIn(req, loaded_kinds)
            trap = [el for sl in loaded.slides for el in sl.elements if el.kind == "trapezoid"][0]
            self.assertTrue(trap.flip_h)
            self.assertEqual(trap.border_dash, "dash")

            export_deck_pdf(deck, pdf_p)
            export_handout_pdf(deck, hand_p, slides_per_page=6)
            self.assertGreater(os.path.getsize(pdf_p), 2000)
            self.assertGreater(os.path.getsize(hand_p), 1500)

        # GUI Presenter visible index + canvas signal sanity
        os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
        from PySide6.QtWidgets import QApplication
        QApplication.instance() or QApplication([])
        pres = PresenterConsoleDialog(deck, start_idx=0)
        self.assertNotIn(len(deck.slides) - 1, pres.visible_indices)
        pres.close()
        canvas = SlideCanvasWidget(deck)
        captured = []
        canvas.colorSampled.connect(lambda hx, fld: captured.append((hx, fld)))
        canvas.colorSampled.emit("#123456", "border_color")
        self.assertEqual(captured, [("#123456", "border_color")])

    def test_ultra_advanced_media_dedup_chart_labels_palette_rotation(self) -> None:
        from PySide6.QtGui import QImage, QPainter
        from engine.deck_model import DeckModel, SlideElement
        from engine.pptx_io import load_pptx, save_pptx
        from engine.slide_renderer import render_slide_to_painter
        from gui.slide_canvas import SlideCanvasWidget
        from gui.slide_tools import RehearsalTimingsDialog, extract_image_palette

        os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
        from PySide6.QtWidgets import QApplication
        QApplication.instance() or QApplication([])

        img_pm = QImage(16, 16, QImage.Format.Format_RGBA8888)
        img_pm.fill(0xFF1E88E5)
        from PySide6.QtCore import QBuffer, QIODevice
        buf = QBuffer()
        buf.open(QIODevice.OpenModeFlag.WriteOnly)
        img_pm.save(buf, "PNG")
        b64_png = __import__("base64").b64encode(bytes(buf.data())).decode("ascii")

        deck = DeckModel("Ultra Slide Test")
        s1 = deck.add_slide(layout="title")
        s1.title = "Slide 1"
        s1.rehearsed_sec = 12.5
        s2 = deck.add_slide(layout="title_content")
        s2.title = "Slide 2"
        s2.rehearsed_sec = 18.5
        s1.elements.append(SlideElement(kind="image", x=40, y=40, w=120, h=120, image_b64=b64_png, image_ext="png"))
        s2.elements.append(SlideElement(kind="image", x=40, y=40, w=120, h=120, image_b64=b64_png, image_ext="png"))
        ch = SlideElement(
            kind="chart_bar", x=200, y=120, w=420, h=260,
            chart_data={
                "title": "Forecast",
                "categories": ["Q1", "Q2", "Q3"],
                "series": [{"name": "Rev", "values": [10, 25, 40]}],
                "show_labels": True,
                "show_trendline": True,
            },
        )
        s1.elements.append(ch)

        # Render chart with labels & trendline + extract image palette
        canvas_img = QImage(480, 270, QImage.Format.Format_ARGB32)
        p = QPainter(canvas_img)
        render_slide_to_painter(p, deck, s1, canvas_img.rect())
        p.end()
        pal = extract_image_palette(b64_png)
        self.assertGreaterEqual(len(pal), 1)

        with tempfile.TemporaryDirectory() as td:
            out_pptx = os.path.join(td, "ultra.pptx")
            save_pptx(deck, out_pptx)
            with zipfile.ZipFile(out_pptx, "r") as z:
                media = [n for n in z.namelist() if n.startswith("ppt/media/image")]
                # Identical image across 2 slides must deduplicate to 1 media file
                self.assertEqual(len(media), 1)
                cxml = z.read("ppt/charts/chart1.xml").decode("utf-8")
                self.assertIn("c:dLbls", cxml)
                self.assertIn("c:trendline", cxml)

            reloaded = load_pptx(out_pptx)
            rel_ch = next(e for e in reloaded.slides[0].elements if e.kind == "chart_bar")
            self.assertTrue(rel_ch.chart_data.get("show_labels"))
            self.assertTrue(rel_ch.chart_data.get("show_trendline"))

        c_wid = SlideCanvasWidget(deck)
        hrects = c_wid._handle_rects_pt(ch)
        self.assertIn("rot", hrects)
        dlg = RehearsalTimingsDialog(deck)
        dlg.close()

    def test_unlimited_ai_slide_maker_grounded_docx_and_dialog(self) -> None:
        from engine.ai_assistant import (
            PROVIDER_INFO, ask_presentation_assistant, extract_source_text_from_file, generate_ai_slide_deck,
        )
        from gui.main_window import SlideMainWindow
        from gui.slide_tools import AISlideMakerDialog

        # Unlimited local providers must require zero API keys
        for pid in ("local", "ollama", "lmstudio", "llamacpp"):
            self.assertFalse(PROVIDER_INFO[pid]["needs_key"])

        # 1. Grounded topic-only Skripsi defense blueprint (zero hallucinated numbers)
        dk_skripsi, rep1 = generate_ai_slide_deck(
            topic="Sistem Deteksi Anomali Teks",
            deck_style="skripsi_sidang",
            slide_count=6,
            theme_id="executive_navy",
            lang="id",
            cfg={"ai_provider": "local"},
        )
        self.assertEqual(len(dk_skripsi.slides), 6)
        self.assertIn("Unlimited", rep1)
        self.assertIn("Latar Belakang", dk_skripsi.slides[1].title)

        # 2. Source-grounded deck with real extracted metrics -> produces real chart_bar with ONLY source numbers
        src = (
            "# Evaluasi Model Skripsi\n"
            "Pengujian dataset mahasiswa semester akhir menggunakan tiga metrik utama.\n"
            "Accuracy: 94.2\nPrecision: 91.5\nRecall: 92.8\n"
            "# Kesimpulan Implementasi\n"
            "Model berjalan efisien tanpa dependensi API berbayar.\n"
        )
        dk_src, rep2 = generate_ai_slide_deck(
            topic="Hasil Pengujian Skripsi",
            source_text=src,
            slide_count=4,
            cfg={"ai_provider": "local"},
        )
        self.assertGreaterEqual(len(dk_src.slides), 3)
        charts = [el for sl in dk_src.slides for el in sl.elements if el.kind == "chart_bar"]
        self.assertEqual(len(charts), 1)
        self.assertEqual(charts[0].chart_data["categories"], ["Accuracy", "Precision", "Recall"])
        self.assertEqual(charts[0].chart_data["series"][0]["values"], [94.2, 91.5, 92.8])

        # 3. Extract .docx paragraphs cleanly without external libraries
        with tempfile.TemporaryDirectory() as td:
            docx_p = os.path.join(td, "bab1.docx")
            xml_body = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>'
                '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>BAB I PENDAHULUAN</w:t></w:r></w:p>'
                '<w:p><w:r><w:t>Penelitian membahas otomasi presentasi akademik.</w:t></w:r></w:p>'
                '</w:body></w:document>'
            )
            with zipfile.ZipFile(docx_p, "w") as zf:
                zf.writestr("word/document.xml", xml_body)
            ext_txt = extract_source_text_from_file(docx_p)
            self.assertIn("# BAB I PENDAHULUAN", ext_txt)
            self.assertIn("otomasi presentasi akademik", ext_txt)

        # 4. Offline router -> open_ai_slide_maker + AISlideMakerDialog UI smoke
        rep_chat = ask_presentation_assistant(dk_skripsi, "buatkan presentasi skripsi NLP", {"ai_provider": "local"})
        self.assertIsNotNone(rep_chat.action)
        self.assertEqual(rep_chat.action.action_type, "open_ai_slide_maker")

        os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
        from PySide6.QtWidgets import QApplication
        QApplication.instance() or QApplication([])
        w = SlideMainWindow()
        dlg = AISlideMakerDialog(w.cfg, theme_id=w.deck.theme_id, lang="id", parent=w)
        self.assertLessEqual(dlg.width(), 1024)
        self.assertLessEqual(dlg.height(), 680)
        dlg.ed_topic.setText("Presentasi Tugas Akhir AI")
        dlg._preview_plan()
        self.assertTrue(dlg.lbl_plan.isVisibleTo(dlg) or bool(dlg.lbl_plan.text().strip()))
        dlg._generate()
        self.assertIsNotNone(dlg.generated_deck)
        self.assertEqual(len(dlg.generated_deck.slides), 6)
        w.deck.is_dirty = False
        w.close()

    def test_aesthetic_ai_layouts_tables_restyles_and_unified_logo(self) -> None:
        from engine.ai_assistant import apply_ai_suggestion, ask_presentation_assistant, generate_ai_slide_deck
        from gui.slide_icons import make_app_window_icon

        md_src = (
            "# Perbandingan Metode\n"
            "| Model | Latency_ms | Accuracy |\n"
            "| --- | --- | --- |\n"
            "| Baseline | 145 | 88.2 |\n"
            "| Quant-4 | 48 | 93.4 |\n"
            "# Tahap Pelaksanaan\n"
            "- Tahap 1: Persiapan corpus bersih\n"
            "- Tahap 2: Kalibrasi bobot\n"
            "- Tahap 3: Audit akurasi akhir\n"
        )
        dk, _ = generate_ai_slide_deck(topic="Benchmark Sistem", source_text=md_src, slide_count=4, cfg={"ai_provider": "local"})
        self.assertTrue(any(el.kind == "table" for sl in dk.slides for el in sl.elements))
        self.assertTrue(any(el.kind == "arrow_right" for sl in dk.slides for el in sl.elements))

        # Test interactive restyles & Q&A prep with history
        dk.active_slide_idx = 2
        rep_cards = ask_presentation_assistant(dk, "ubah jadi card grid", {"ai_provider": "local"}, history=[("user", "halo")])
        self.assertIsNotNone(rep_cards.action)
        self.assertEqual(rep_cards.action.action_type, "restyle_cards")
        apply_ai_suggestion(dk, rep_cards.action)
        self.assertEqual(dk.active_slide.layout, "card_grid")

        rep_tl = ask_presentation_assistant(dk, "ubah jadi timeline flow", {"ai_provider": "local"})
        self.assertEqual(rep_tl.action.action_type, "restyle_timeline")
        apply_ai_suggestion(dk, rep_tl.action)
        self.assertEqual(dk.active_slide.layout, "timeline_flow")

        rep_beau = ask_presentation_assistant(dk, "beautify semua slide", {"ai_provider": "local"})
        self.assertEqual(rep_beau.action.action_type, "beautify_deck")
        apply_ai_suggestion(dk, rep_beau.action)

        rep_qa = ask_presentation_assistant(dk, "siapkan tanya jawab penguji", {"ai_provider": "local"}, history=[("user", "siapkan sidang")])
        self.assertEqual(rep_qa.action.action_type, "update_notes")

        os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
        from PySide6.QtWidgets import QApplication
        QApplication.instance() or QApplication([])
        ico = make_app_window_icon()
        self.assertFalse(ico.pixmap(64, 64).isNull())


if __name__ == "__main__":
    unittest.main()
