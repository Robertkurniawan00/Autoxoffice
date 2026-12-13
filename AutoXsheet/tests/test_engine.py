import os
import sys
import tempfile
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(__file__)))

from engine.formula_parser import parse_formula, extract_references
from engine.formula_kb import explain_ast_id, dissect_formula, transpile_to_python, transpile_to_js, FUNCTION_KB
from engine.intent_builder import search_intents, build_formula_from_spec
from engine.workbook_analyzer import (
    ConditionalRule, WorkbookModel, create_sample_workbook, create_template_workbook
)
from engine.auto_formula import (
    auto_agg_formula, detect_table_fill_range, natural_goal_to_suggestions,
    shift_formula_references, suggest_formulas_for_cell, wrap_with_iferror
)
from engine.i18n import explain_ast_lang, tr
from engine.code_transpiler import export_workbook_code, transpile_formula
from engine.whatif_engine import goal_seek, sensitivity_table_1d
from engine.data_engine import (
    auto_create_pivot_sheet, export_sheet_csv, export_sheet_html,
    export_workbook_json, find_cells, import_csv_to_sheet,
    remove_duplicate_rows, replace_in_cells, trim_clean_sheet
)
from engine.portable_config import load_portable_config
from engine.ai_assistant import ask_local_assistant


class TestExcelReverseEngineer(unittest.TestCase):
    def test_nested_formula_parse_and_explain(self):
        f = '=IF(AND(C2>10, D2="VIP"), INDEX(\'Harga Master\'!C2:C10, MATCH(B2, \'Harga Master\'!A2:A10, 0)), E2)'
        ast = parse_formula(f)
        cells, ranges = extract_references(ast, "Penjualan")
        self.assertIn(("Penjualan", "C2"), cells)
        self.assertIn(("Penjualan", "D2"), cells)
        self.assertIn(("Penjualan", "B2"), cells)
        self.assertIn(("Harga Master", "C2:C10"), ranges)
        self.assertIn(("Harga Master", "A2:A10"), ranges)

        expl = explain_ast_id(ast)
        self.assertIn("JIKA", expl)
        self.assertIn("SEMUA syarat terpenuhi", expl)

        steps = dissect_formula(f)
        fns = [s["function"] for s in steps]
        self.assertEqual(fns, ["IF", "AND", "INDEX", "MATCH"])

    def test_multilingual_i18n_and_ast(self):
        ast = parse_formula('=IF(A2>10, B2*0.9, B2)')
        self.assertIn("IF", explain_ast_lang(ast, "en"))
        self.assertIn("如果", explain_ast_lang(ast, "zh"))
        self.assertIn("SI", explain_ast_lang(ast, "fr"))
        self.assertIn("JIKA", explain_ast_lang(ast, "id"))
        self.assertEqual(tr("fr", "file"), "Fichier")
        self.assertEqual(tr("zh", "home"), "开始")

    def test_transpilers_all_6_languages(self):
        f = '=IF(C2>100, D2*0.9, D2)'
        self.assertEqual(transpile_to_python(f), '((cell_d2 * 0.9) if (cell_c2 > 100) else cell_d2)')
        self.assertEqual(transpile_to_js(f), '((cell_c2 > 100) ? (cell_d2 * 0.9) : cell_d2)')
        self.assertIn("?", transpile_formula(f, "typescript"))
        self.assertIn("CASE WHEN", transpile_formula(f, "sql"))
        self.assertIn("?", transpile_formula(f, "csharp"))
        self.assertIn("IIf(", transpile_formula(f, "vba"))

        wb = WorkbookModel.create_blank()
        wb.set_cell("Sheet1", "A1", "Qty")
        wb.set_cell("Sheet1", "B1", "Total")
        wb.set_cell("Sheet1", "A2", 5)
        wb.set_cell("Sheet1", "B2", "=A2*1000")
        for lang in ("python", "javascript", "typescript", "sql", "csharp", "vba"):
            code = export_workbook_code(wb, lang)
            self.assertTrue(len(code) > 20)

    def test_intent_search_and_builder(self):
        hits = search_intents("ambil data tabel lain")
        self.assertTrue(len(hits) > 0)
        self.assertEqual(hits[0].func_name, "XLOOKUP")
        formula = build_formula_from_spec(FUNCTION_KB["XLOOKUP"], ["A2", "Master!A2:A50", "Master!C2:C50", '"Kosong"'])
        self.assertEqual(formula, '=XLOOKUP(A2, Master!A2:A50, Master!C2:C50, "Kosong")')

    def test_workbook_model_evaluation_and_exports(self):
        with tempfile.TemporaryDirectory() as td:
            xlsx = os.path.join(td, "sample.xlsx")
            create_sample_workbook(xlsx)
            model = WorkbookModel(xlsx)
            stats = model.get_summary_stats()
            self.assertEqual(model.sheets, ["Penjualan", "Ringkasan"])
            self.assertGreater(stats["input"], 0)
            self.assertGreater(stats["output"], 0)
            self.assertGreater(stats["rules"], 0)
            self.assertEqual(stats["circular"], 0)
            self.assertIn("Qty", model.explain_cell("Penjualan", "F2"))
            self.assertIn("Ringkasan Struktur", model.export_markdown())
            self.assertIn("def calculate_model", model.export_python_script())

            self.assertEqual(model.cells[("Penjualan", "F2")].cached_value, 36000000)
            self.assertEqual(model.cells[("Penjualan", "G2")].cached_value, 3600000)
            self.assertEqual(model.cells[("Penjualan", "H2")].cached_value, 32400000)
            self.assertEqual(model.cells[("Penjualan", "H7")].cached_value, 68900000)
            self.assertEqual(model.cells[("Ringkasan", "B2")].cached_value, 68900000)
            self.assertEqual(model.cells[("Ringkasan", "B5")].cached_value, "Tercapai")

    def test_whatif_pivot_data_cleaning_and_io(self):
        with tempfile.TemporaryDirectory() as td:
            xlsx = os.path.join(td, "sample.xlsx")
            create_sample_workbook(xlsx)
            wb = WorkbookModel(xlsx)

            # Goal Seek: change C2 (Qty Laptop) so H2 = 54,000,000 (price 12M, VIP 10% disc -> 10.8M/unit -> Qty=5)
            gs = goal_seek(wb, "Penjualan", "H2", 54000000.0, "Penjualan", "C2")
            self.assertTrue(gs.converged)
            self.assertAlmostEqual(gs.found_input, 5.0, places=3)

            # 1D Sensitivity Table
            sens = sensitivity_table_1d(wb, "Penjualan", "C2", [1, 2, 10], [("Penjualan", "H2")])
            self.assertEqual(len(sens), 3)
            self.assertEqual(sens[0][1][0], 10800000)

            # Auto Pivot
            piv = auto_create_pivot_sheet(wb, "Penjualan", 5, 8, "SUM")
            self.assertIn(piv, wb.sheets)
            self.assertEqual(wb.cells[(piv, "A2")].raw, "VIP")
            self.assertEqual(wb.cells[(piv, "B2")].cached_value, 48150000)

            # Find & Replace
            hits = find_cells(wb, "Laptop", "Penjualan")
            self.assertEqual(hits, [("Penjualan", "B2")])
            self.assertEqual(replace_in_cells(wb, "Laptop Pro", "Laptop Ultra", "Penjualan"), 1)
            self.assertEqual(wb.cells[("Penjualan", "B2")].raw, "Laptop Ultra")

            # Trim & Remove Duplicates
            wb.set_cell("Penjualan", "B2", "  Laptop   Ultra  ")
            self.assertEqual(trim_clean_sheet(wb, "Penjualan"), 1)
            self.assertEqual(wb.cells[("Penjualan", "B2")].raw, "Laptop Ultra")

            wb.set_cell("Penjualan", "A6", "P01")
            self.assertEqual(remove_duplicate_rows(wb, "Penjualan", 1), 1)

            # CSV / JSON / HTML I/O
            csv_p = os.path.join(td, "out.csv")
            json_p = os.path.join(td, "out.json")
            html_p = os.path.join(td, "out.html")
            export_sheet_csv(wb, "Penjualan", csv_p)
            export_workbook_json(wb, json_p)
            export_sheet_html(wb, "Penjualan", html_p)
            self.assertTrue(os.path.exists(csv_p))
            self.assertTrue(os.path.exists(json_p))
            self.assertTrue(os.path.exists(html_p))
            imp_sh = import_csv_to_sheet(wb, csv_p, "CSV_Imported")
            self.assertIn(imp_sh, wb.sheets)

    def test_live_editing_recalc_fill_undo_and_save(self):
        wb = WorkbookModel.create_blank()
        wb.set_cell("Sheet1", "A1", "Item")
        wb.set_cell("Sheet1", "B1", "Qty")
        wb.set_cell("Sheet1", "C1", "Harga")
        wb.set_cell("Sheet1", "D1", "Total")
        wb.set_cell("Sheet1", "A2", "Buku")
        wb.set_cell("Sheet1", "B2", "4")
        wb.set_cell("Sheet1", "C2", "25000")
        wb.set_cell("Sheet1", "A3", "Pena")
        wb.set_cell("Sheet1", "B3", "10")
        wb.set_cell("Sheet1", "C3", "5000")

        sugs = suggest_formulas_for_cell(wb, "Sheet1", 2, 4)
        self.assertTrue(any(s.formula == "=B2*C2" for s in sugs))

        snap = wb.snapshot()
        wb.set_cell("Sheet1", "D2", "=B2*C2")
        self.assertEqual(wb.cells[("Sheet1", "D2")].cached_value, 100000)

        start_r, end_r = detect_table_fill_range(wb, "Sheet1", 2, 4)
        self.assertEqual((start_r, end_r), (2, 3))
        filled = wb.fill_formula_down("Sheet1", start_r, end_r, 4)
        self.assertEqual(filled, 1)
        self.assertEqual(wb.cells[("Sheet1", "D3")].raw, "=B3*C3")
        self.assertEqual(wb.cells[("Sheet1", "D3")].cached_value, 50000)

        autosum = auto_agg_formula(wb, "Sheet1", 4, 4, "SUM")
        self.assertEqual(autosum, "=SUM(D2:D3)")
        wb.set_cell("Sheet1", "D4", autosum)
        self.assertEqual(wb.cells[("Sheet1", "D4")].cached_value, 150000)

        with tempfile.TemporaryDirectory() as td:
            out_path = os.path.join(td, "saved.xlsx")
            wb.save_workbook(out_path)
            reloaded = WorkbookModel(out_path)
            self.assertEqual(reloaded.cells[("Sheet1", "D4")].cached_value, 150000)

        wb.restore_snapshot(snap)
        self.assertNotIn(("Sheet1", "D2"), wb.cells)

    def test_nlp_synthesis_and_batch_table_automation(self):
        with tempfile.TemporaryDirectory() as td:
            xlsx = os.path.join(td, "sample.xlsx")
            create_sample_workbook(xlsx)
            wb = WorkbookModel(xlsx)

            s_mul = natural_goal_to_suggestions("kalikan qty dan harga", wb, "Penjualan", 2, 6)
            self.assertTrue(any(s.formula == "=C2*D2" for s in s_mul))

            s_if = natural_goal_to_suggestions("jika tier vip diskon 10%", wb, "Penjualan", 2, 7)
            self.assertTrue(any('=IF(E2="VIP"' in s.formula for s in s_if))

            s_sumif = natural_goal_to_suggestions("jumlahkan subtotal jika tier vip", wb, "Penjualan", 9, 8)
            self.assertTrue(any(s.formula.startswith("=SUMIF(") and '"VIP"' in s.formula for s in s_sumif))

            protected = wb.protect_all_formulas("Penjualan")
            self.assertGreater(protected, 0)
            self.assertTrue(str(wb.cells[("Penjualan", "F2")].raw).startswith("=IFERROR("))

        loan_wb = create_template_workbook("loan")
        self.assertEqual(loan_wb.sheets, ["Simulasi_Kredit"])
        self.assertGreater(loan_wb.cells[("Simulasi_Kredit", "E2")].cached_value, 0)

    def test_shift_and_iferror_helpers(self):
        shifted = shift_formula_references('=IF(E2="VIP", $F$1*C2, C2)', 3, 0)
        self.assertEqual(shifted, '=IF(E5="VIP", $F$1*C5, C5)')
        wrapped = wrap_with_iferror("=A2/B2", "0")
        self.assertEqual(wrapped, "=IFERROR(A2/B2, 0)")
        self.assertEqual(wrap_with_iferror(wrapped, "0"), wrapped)

    def test_portable_config(self):
        cfg = load_portable_config()
        self.assertIn("language", cfg)

    def test_free_ai_assistant(self):
        with tempfile.TemporaryDirectory() as td:
            xlsx = os.path.join(td, "sample.xlsx")
            create_sample_workbook(xlsx)
            wb = WorkbookModel(xlsx)

            r_sum = ask_local_assistant("summarize this sheet", wb, "Penjualan", 2, 6, "en")
            self.assertIn("Penjualan", r_sum.text)
            self.assertIn("Subtotal", r_sum.text)

            r_err = ask_local_assistant("find errors", wb, "Penjualan", 2, 6, "en")
            self.assertIn("No formula errors", r_err.text)

            r_expl = ask_local_assistant("explain G2", wb, "Penjualan", 2, 7, "en")
            self.assertIn("G2", r_expl.text)
            self.assertIn("3600000", r_expl.text)

            r_form = ask_local_assistant("if tier vip 10% discount", wb, "Penjualan", 2, 7, "en")
            self.assertIsNotNone(r_form.suggested_formula)
            self.assertIn("IF(", r_form.suggested_formula)

            r_act = ask_local_assistant("add total row", wb, "Penjualan", 2, 7, "en")
            self.assertEqual(r_act.action_id, "auto_total_row")

    def test_gui_offscreen_smoke(self):
        os.environ["QT_QPA_PLATFORM"] = "offscreen"
        from PySide6.QtCore import Qt
        from PySide6.QtWidgets import QApplication
        from gui.main_window import MainWindow
        from gui.excel_tools import (
            AutoPivotDialog, FindReplaceDialog, GoalSeekDialog, QuickChartDialog, SensitivityDialog
        )

        app = QApplication.instance() or QApplication([])
        with tempfile.TemporaryDirectory() as td:
            sample_p = create_sample_workbook(os.path.join(td, "sample.xlsx"))
            win = MainWindow()
            win._load_workbook(sample_p)
            win.show()
            win._jump_to_sheet_coord("Penjualan", "G2")
        win._on_ribbon_command("trace_precedents", None)
        self.assertIsNotNone(win.grid.trace_origin)
        win._on_ribbon_command("border_mode", "all")
        win._on_ribbon_command("set_language", "fr")
        self.assertEqual(win._lang, "fr")
        win._on_ribbon_command("set_language", "zh")
        self.assertEqual(win._lang, "zh")
        win._on_ribbon_command("set_language", "en")
        self.assertEqual(win._lang, "en")
        win._on_ribbon_command("set_language", "id")

        win._toggle_fullscreen(True)
        self.assertTrue(bool(win.windowState() & Qt.WindowState.WindowFullScreen) or win.ribbon.btn_fullscreen.isChecked())
        win._toggle_fullscreen(False)
        self.assertFalse(win.ribbon.btn_fullscreen.isChecked())

        # Test AI Assistant tab prompt execution
        win._on_ribbon_command("open_ai_assistant", None)
        self.assertEqual(win.task_pane.tabs.currentIndex(), 1)
        win.task_pane._send_ai_prompt("summarize this sheet")
        self.assertGreater(win.task_pane.ai_feed_lay.count(), 1)

        # Instantiate every tool dialog to ensure zero runtime errors
        for dlg in (
            FindReplaceDialog(win.model, "Penjualan", win),
            GoalSeekDialog(win.model, "Penjualan", "H2", win),
            SensitivityDialog(win.model, "Penjualan", win),
            AutoPivotDialog(win.model, "Penjualan", win),
            QuickChartDialog(win.model, "Penjualan", win),
        ):
            dlg.close()

        # Test fonts, strike, align_v, conditional formatting, dropdown validation in GUI
        self.assertGreater(win.ribbon.cmb_font.count(), 20)
        win._jump_to_sheet_coord("Penjualan", "G2")
        win._on_ribbon_command("strike", True)
        self.assertTrue(win.model.cells[("Penjualan", "G2")].style.strike)
        win._on_ribbon_command("align_v", "top")
        self.assertEqual(win.model.cells[("Penjualan", "G2")].style.v_align, "top")
        win._on_ribbon_command("cond_format", "databar")
        self.assertEqual(len(win.model.conditional_rules), 1)
        win._on_ribbon_command("cond_format", "clear")
        self.assertEqual(len(win.model.conditional_rules), 0)

        win.model.set_dropdown_validation("Penjualan", ["J2"], ["VIP", "Regular"])
        win._populate_grid(preserve_cursor=True)
        from gui.excel_grid import ROLE_DROPDOWN
        self.assertEqual(win.grid.item(1, 9).data(ROLE_DROPDOWN), ["VIP", "Regular"])

        win._on_ribbon_command("load_template", "loan")
        self.assertEqual(win.current_sheet, "Simulasi_Kredit")
        win.close()

    def test_excel_2024_dynamic_arrays_and_spilling(self):
        m = WorkbookModel()
        m.sheets = ["Data"]
        for r, (cat, val) in enumerate(
            [("B", 20), ("A", 50), ("B", 10), ("C", 90)], start=1
        ):
            m.set_cell("Data", f"A{r}", cat)
            m.set_cell("Data", f"B{r}", val)

        m.set_cell("Data", "D1", "=SORT(UNIQUE(A1:A4))")
        self.assertEqual(m.cells[("Data", "D1")].cached_value, "A")
        self.assertEqual(m.cells[("Data", "D2")].cached_value, "B")
        self.assertEqual(m.cells[("Data", "D3")].cached_value, "C")
        self.assertEqual(m.cells[("Data", "D3")].spill_parent, ("Data", "D1"))

        # Test SEQUENCE & FILTER
        m.set_cell("Data", "F1", "=SEQUENCE(3,1,10,5)")
        self.assertEqual(m.cells[("Data", "F1")].cached_value, 10)
        self.assertEqual(m.cells[("Data", "F2")].cached_value, 15)
        self.assertEqual(m.cells[("Data", "F3")].cached_value, 20)

        m.set_cell("Data", "H1", '=FILTER(B1:B4, A1:A4="B")')
        self.assertEqual(m.cells[("Data", "H1")].cached_value, 20)
        self.assertEqual(m.cells[("Data", "H2")].cached_value, 10)

        # Obstruct spill range -> #SPILL!
        m.set_cell("Data", "K2", "BLOCKER")
        m.set_cell("Data", "K1", "=SEQUENCE(3)")
        self.assertEqual(m.cells[("Data", "K1")].cached_value, "#SPILL!")

    def test_excel_2024_modern_functions(self):
        m = WorkbookModel()
        m.sheets = ["Test"]
        m.set_cell("Test", "A1", "VIP")
        m.set_cell("Test", "A2", "Regular")
        m.set_cell("Test", "A3", "VIP")
        m.set_cell("Test", "B1", 100)
        m.set_cell("Test", "B2", 200)
        m.set_cell("Test", "B3", 300)
        m.set_cell("Test", "C1", "INV-2026-0099")

        m.set_cell("Test", "D1", '=LET(x, 10, y, x * 3, y + 5)')
        self.assertEqual(m.cells[("Test", "D1")].cached_value, 35)

        m.set_cell("Test", "D2", '=TEXTBEFORE(C1, "-")')
        self.assertEqual(m.cells[("Test", "D2")].cached_value, "INV")
        m.set_cell("Test", "D3", '=TEXTAFTER(C1, "-", 2)')
        self.assertEqual(m.cells[("Test", "D3")].cached_value, "0099")

        m.set_cell("Test", "D4", '=REGEXTEST(C1, "^INV-\\d{4}-\\d+$")')
        self.assertTrue(m.cells[("Test", "D4")].cached_value)
        m.set_cell("Test", "D5", '=REGEXEXTRACT(C1, "\\d{4}")')
        self.assertEqual(m.cells[("Test", "D5")].cached_value, "2026")
        m.set_cell("Test", "D6", '=REGEXREPLACE(C1, "\\d+", "X")')
        self.assertEqual(m.cells[("Test", "D6")].cached_value, "INV-X-X")

        m.set_cell("Test", "D7", '=MAXIFS(B1:B3, A1:A3, "VIP")')
        self.assertEqual(m.cells[("Test", "D7")].cached_value, 300)
        m.set_cell("Test", "D8", '=MINIFS(B1:B3, A1:A3, "VIP")')
        self.assertEqual(m.cells[("Test", "D8")].cached_value, 100)
        m.set_cell("Test", "D9", '=ROUND(STDEV.S(B1:B3), 2)')
        self.assertEqual(m.cells[("Test", "D9")].cached_value, 100.0)
        m.set_cell("Test", "D10", '=TEXTSPLIT("A,B,C", ",")')
        self.assertEqual(m.cells[("Test", "D10")].cached_value, "A")
        self.assertEqual(m.cells[("Test", "E10")].cached_value, "B")
        self.assertEqual(m.cells[("Test", "F10")].cached_value, "C")

    def test_conditional_formatting_databar_and_dropdown_save_load(self):
        with tempfile.TemporaryDirectory() as td:
            sample_path = create_sample_workbook(os.path.join(td, "sample.xlsx"))
            m = WorkbookModel(sample_path)
            m.add_conditional_rule(ConditionalRule("Penjualan", "G2:G5", "databar", bar_color="#63BE7B"))
            bg, fg, bar = m.eval_conditional_style("Penjualan", "G2")
            self.assertIsNotNone(bar)
            self.assertGreater(bar[0], 0.0)
            self.assertLessEqual(bar[0], 1.0)

            m.set_cell_style("Penjualan", "A1", strike=True)
            m.set_dropdown_validation("Penjualan", ["E2", "E3"], ["VIP", "Regular", "Gold"])

            out_path = os.path.join(td, "test_2024.xlsx")
            m.save_workbook(out_path)
            m2 = WorkbookModel(out_path)
            self.assertTrue(m2.cells[("Penjualan", "A1")].style.strike)
            self.assertEqual(m2.data_validations.get(("Penjualan", "E2")), ["VIP", "Regular", "Gold"])

    def test_defined_names_comments_sparklines_protection_and_tools(self):
        with tempfile.TemporaryDirectory() as td:
            sample_path = create_sample_workbook(os.path.join(td, "sample.xlsx"))
            m = WorkbookModel(sample_path)

            # Defined Names
            m.set_defined_name("TaxRate", "0.11")
            m.set_cell("Penjualan", "J2", "=1000*TaxRate")
            self.assertEqual(m.cells[("Penjualan", "J2")].cached_value, 110)

            # Color scale & duplicate conditional rules
            m.add_conditional_rule(ConditionalRule("Penjualan", "C2:C5", "colorscale"))
            bg_cs, _, _ = m.eval_conditional_style("Penjualan", "C2")
            self.assertIsNotNone(bg_cs)
            m.add_conditional_rule(ConditionalRule("Penjualan", "E2:E5", "duplicate"))
            bg_dup, _, _ = m.eval_conditional_style("Penjualan", "E2")  # VIP appears twice
            self.assertEqual(bg_dup, "#FFC7CE")

            # Sparklines
            m.set_sparkline("Penjualan", "I2", "C2:D2", kind="line")
            self.assertEqual(len(m.eval_sparkline_series(m.sparklines[("Penjualan", "I2")])), 2)

            # Text to Columns
            m.set_cell("Penjualan", "K2", "Alpha,Beta,Gamma")
            self.assertEqual(m.split_text_to_columns("Penjualan", 11, ","), 1)
            self.assertEqual(m.cells[("Penjualan", "M2")].raw, "Gamma")

            # AutoFilter
            hidden = m.apply_column_filter("Penjualan", 5, {"VIP"})
            self.assertIn(3, hidden)  # Row 3 is Regular
            self.assertNotIn(2, hidden)  # Row 2 is VIP
            m.clear_filters("Penjualan")

            # Comments, Stats & Sheet Protection save/load roundtrip
            m.set_comment("Penjualan", "A1", "Verified Header")
            m.protected_sheets.add("Penjualan")
            stats = m.get_workbook_statistics()
            self.assertGreater(stats["formulas"], 0)
            self.assertEqual(stats["comments"], 1)
            self.assertGreater(len(m.run_accessibility_audit("Penjualan")), 0)

            out_xlsx = os.path.join(td, "full_features.xlsx")
            m.save_workbook(out_xlsx)
            m2 = WorkbookModel(out_xlsx)
            self.assertIn("Penjualan", m2.protected_sheets)
            self.assertEqual(m2.comments.get(("Penjualan", "A1")), "Verified Header")
            self.assertIn("TaxRate", m2.defined_names)

    def test_10_tab_ribbon_themes_and_new_dialogs(self):
        os.environ["QT_QPA_PLATFORM"] = "offscreen"
        from PySide6.QtWidgets import QApplication
        from gui.main_window import MainWindow
        from gui.excel_tools import (
            AutoFilterDialog, FunctionHelpDialog, NameManagerDialog,
            TextToColumnsDialog, WatchWindowDialog, WorkbookStatsDialog
        )

        app = QApplication.instance() or QApplication([])
        win = MainWindow()
        self.assertEqual(win.ribbon.ribbon_stack.count(), 10)
        win._on_ribbon_command("set_theme", "light_office")
        self.assertEqual(win._theme, "emerald_modern")
        win._on_ribbon_command("set_theme", "dark_office")
        self.assertEqual(win._theme, "obsidian_pro")
        for tp in ("slate_minimal", "midnight_nord", "warm_paper", "obsidian_pro"):
            win._on_ribbon_command("set_theme", tp)
            self.assertEqual(win._theme, tp)

        win._on_ribbon_command("draw_tool", "pen_blue")
        self.assertEqual(win.grid.draw_tool, "pen_blue")
        win._on_ribbon_command("draw_tool", "select")

        with tempfile.TemporaryDirectory() as td:
            win._load_workbook(create_sample_workbook(os.path.join(td, "sample.xlsx")))
            for dlg in (
                WatchWindowDialog(win.model, win),
                NameManagerDialog(win.model, "Penjualan", "A1:B2", win),
                TextToColumnsDialog(win.model, "Penjualan", 2, win),
                AutoFilterDialog(win.model, "Penjualan", 5, win),
                WorkbookStatsDialog(win.model.get_workbook_statistics(), win),
                FunctionHelpDialog(win),
            ):
                dlg.close()
        win.close()

    def test_formula_edit_reedit_new_sheet_and_ai_greetings(self):
        os.environ["QT_QPA_PLATFORM"] = "offscreen"
        from PySide6.QtCore import Qt
        from PySide6.QtTest import QTest
        from PySide6.QtWidgets import QAbstractItemView, QApplication, QLineEdit
        from gui.main_window import MainWindow

        app = QApplication.instance() or QApplication([])
        w = MainWindow()
        w._new_blank_workbook()
        w.model.set_cell("Sheet1", "A1", "1")
        w.model.set_cell("Sheet1", "B1", "2")
        w._sync_entire_ui()

        idx = w.grid.model().index(0, 2)
        w.grid.setCurrentIndex(idx)
        w.grid.edit(idx, QAbstractItemView.EditTrigger.EditKeyPressed, None)
        ed = w.grid.viewport().findChild(QLineEdit)
        ed.setText("=A1*B1")
        QTest.keyClick(ed, Qt.Key.Key_Return)
        app.processEvents()
        self.assertEqual(w.grid.item(0, 2).text(), "2")

        # Re-edit C1 and press Enter without modifying -> must still show evaluated "2"
        idx2 = w.grid.model().index(0, 2)
        w.grid.setCurrentIndex(idx2)
        w.grid.edit(idx2, QAbstractItemView.EditTrigger.EditKeyPressed, None)
        ed2 = w.grid.viewport().findChild(QLineEdit)
        self.assertEqual(ed2.text(), "=A1*B1")
        QTest.keyClick(ed2, Qt.Key.Key_Return)
        app.processEvents()
        self.assertEqual(w.grid.item(0, 2).text(), "2")

        # Repeated New Sheet clicks must not distort window width
        orig_w = w.width()
        for _ in range(15):
            w._add_sheet()
        app.processEvents()
        self.assertEqual(len(w.model.sheets), 16)
        self.assertEqual(w.width(), orig_w)

        # AI Assistant greetings must not trigger random formulas
        hi_reply = ask_local_assistant("hi", w.model, "Sheet1", 1, 1, "id")
        self.assertIsNone(hi_reply.suggested_formula)
        self.assertIn("Local Free AI", hi_reply.text)
        w.close()

    def test_pro_skills_models_audit_profiler_and_dead_commands(self):
        import ast
        from engine.i18n import UI_STRINGS
        from engine.pro_skills import (
            apply_pro_table_theme, apply_wall_street_color_coding,
            audit_workbook_pro, auto_fix_workbook_issues,
            create_pro_financial_template, profile_sheet_data
        )

        # 1. Financial models math & balance verification
        dcf = create_pro_financial_template("dcf")
        self.assertGreater(dcf.cells[("DCF_Valuation", "D18")].cached_value, 0)
        res_fix = auto_fix_workbook_issues(dcf, "DCF_Valuation")
        self.assertGreaterEqual(audit_workbook_pro(dcf, "DCF_Valuation")["quality_score"], 90)
        self.assertGreater(res_fix["wrapped_iferror"], 0)

        st3 = create_pro_financial_template("three_statement")
        for col in ("B", "C", "D", "E"):
            self.assertEqual(st3.cells[("3_Statement_Model", f"{col}30")].cached_value, "BALANCED")

        cmp = create_pro_financial_template("comps")
        self.assertGreater(cmp.cells[("Trading_Comps", "K8")].cached_value, 0)

        # 2. Profiler & Table Themes & Wall Street Colors
        prof = profile_sheet_data(cmp, "Trading_Comps")
        self.assertEqual(prof["col_count"], 12)
        apply_pro_table_theme(cmp, "Trading_Comps", "saas")
        self.assertEqual(cmp.cells[("Trading_Comps", "A1")].style.bg_color, "#312E81")
        cnt_ws = apply_wall_street_color_coding(cmp, "Trading_Comps")
        self.assertGreater(cnt_ws, 10)
        self.assertEqual(cmp.cells[("Trading_Comps", "D2")].style.fg_color, "#0000FF")
        self.assertEqual(cmp.cells[("Trading_Comps", "F2")].style.fg_color, "#000000")

        # 3. i18n parity across all 4 languages
        base_keys = set(UI_STRINGS["id"].keys())
        for lang, d in UI_STRINGS.items():
            self.assertEqual(set(d.keys()), base_keys, f"i18n mismatch in {lang}")

        # 4. Dead-command audit across Ribbon vs MainWindow (AST verified)
        root_dir = os.path.dirname(os.path.dirname(__file__))
        with open(os.path.join(root_dir, "gui", "excel_ribbon.py"), encoding="utf-8") as f:
            rib_src = f.read()
        with open(os.path.join(root_dir, "gui", "main_window.py"), encoding="utf-8") as f:
            mw_src = f.read()
        rib_tree = ast.parse(rib_src)
        rib_cmds = set()
        for node in ast.walk(rib_tree):
            if isinstance(node, ast.Call) and isinstance(node.func, ast.Attribute) and node.func.attr == "_emit":
                if node.args and isinstance(node.args[0], ast.Constant) and isinstance(node.args[0].value, str):
                    rib_cmds.add(node.args[0].value)
            if isinstance(node, ast.Tuple) and len(node.elts) == 3:
                if isinstance(node.elts[1], ast.Constant) and isinstance(node.elts[1].value, str) and node.elts[1].value:
                    if isinstance(node.elts[0], ast.Constant) and node.elts[0].value != "---":
                        v = node.elts[1].value
                        if "_" in v or v in ("save", "undo", "redo", "open", "new", "clear", "sort", "autosum"):
                            rib_cmds.add(v)
        mw_cmds = set(
            __import__("re").findall(r'cmd\s*==\s*"([a-z0-9_]+)"', mw_src)
        ) | {"bold", "italic", "underline", "strike", "wrap_text", "font_inc", "font_dec"}
        self.assertEqual(rib_cmds - mw_cmds, set())

        # 5. New Audit & Data Profile dialogs GUI smoke
        os.environ["QT_QPA_PLATFORM"] = "offscreen"
        from PySide6.QtWidgets import QApplication
        from gui.excel_tools import DataProfileDialog, WorkbookAuditDialog
        app = QApplication.instance() or QApplication([])
        d1 = WorkbookAuditDialog(dcf, "DCF_Valuation")
        d2 = DataProfileDialog(cmp, "Trading_Comps")
        d1.close()
        d2.close()

    def test_home_ribbon_menus_tab_arrow_and_live_recalc(self):
        os.environ["QT_QPA_PLATFORM"] = "offscreen"
        from PySide6.QtCore import Qt
        from PySide6.QtTest import QTest
        from PySide6.QtWidgets import QApplication
        from gui.main_window import MainWindow

        app = QApplication.instance() or QApplication([])
        w = MainWindow()
        w.show()
        w._on_ribbon_command("new", None)
        app.processEvents()

        # Enter 1 (Right), 2 (Tab), =A1*B1 (Tab), =A1*B1 (Tab), =C1-D1 (Mouse Click)
        w.grid.setFocus()
        w.grid.setCurrentCell(0, 0)
        QTest.keyClicks(w.grid, "1")
        QTest.keyClick(app.focusWidget(), Qt.Key.Key_Right)
        app.processEvents()
        self.assertEqual((w.grid.currentRow(), w.grid.currentColumn()), (0, 1))

        QTest.keyClicks(w.grid, "2")
        QTest.keyClick(app.focusWidget(), Qt.Key.Key_Tab)
        app.processEvents()
        self.assertEqual((w.grid.currentRow(), w.grid.currentColumn()), (0, 2))

        QTest.keyClick(w.grid, Qt.Key.Key_Equal)
        ed_c = app.focusWidget()
        QTest.keyClicks(ed_c, "A1*B1")
        QTest.keyClick(ed_c, Qt.Key.Key_Tab)
        app.processEvents()
        self.assertEqual(w.grid.item(0, 2).text(), "2")

        QTest.keyClick(w.grid, Qt.Key.Key_Equal)
        ed_d = app.focusWidget()
        QTest.keyClicks(ed_d, "A1*B1")
        QTest.keyClick(ed_d, Qt.Key.Key_Tab)
        app.processEvents()
        self.assertEqual(w.grid.item(0, 3).text(), "2")

        QTest.keyClick(w.grid, Qt.Key.Key_Equal)
        ed_e = app.focusWidget()
        QTest.keyClicks(ed_e, "C1-D1")
        rect_f10 = w.grid.visualRect(w.grid.model().index(9, 5))
        QTest.mouseClick(w.grid.viewport(), Qt.MouseButton.LeftButton, pos=rect_f10.center())
        app.processEvents()
        self.assertEqual([w.grid.item(0, c).text() for c in range(5)], ["1", "2", "2", "2", "0"])

        # Edit A1 -> dependent C1, D1, E1 immediately display recalculated results
        w.grid.setCurrentCell(0, 0)
        QTest.keyClicks(w.grid, "5")
        QTest.keyClick(app.focusWidget(), Qt.Key.Key_Return)
        app.processEvents()
        self.assertEqual([w.grid.item(0, c).text() for c in range(5)], ["5", "2", "10", "10", "0"])

        # New Home commands: copy + paste_values, select_formulas, merge/unmerge, clear_formats, fit_row_height
        w.grid.setCurrentCell(0, 2)
        w._on_ribbon_command("copy", None)
        w.grid.setCurrentCell(1, 2)
        w._on_ribbon_command("paste_values", None)
        app.processEvents()
        self.assertEqual(w.model.cells[("Sheet1", "C2")].raw, 10)
        self.assertFalse(w.model.cells[("Sheet1", "C2")].is_formula)

        w._on_ribbon_command("select_formulas", None)
        self.assertGreaterEqual(len(w.grid.selectedItems()), 3)

        w._on_ribbon_command("clear_formats", None)
        w._on_ribbon_command("fit_row_height", None)
        w._on_ribbon_command("set_theme", "emerald_modern")
        w._on_ribbon_command("set_theme", "obsidian_pro")
        w.close()

    def test_fluent_hidpi_icons_backstage_without_account_and_options(self):
        os.environ["QT_QPA_PLATFORM"] = "offscreen"
        from PySide6.QtWidgets import QApplication
        from gui.excel_icons import ICON_THEMES, make_excel_icon
        from gui.excel_tools import ExcelOptionsDialog
        from gui.main_window import MainWindow
        from gui.sheet_and_status import FileBackstageDialog

        app = QApplication.instance() or QApplication([])
        for kind in (
            "save", "undo", "redo", "open", "new_doc", "textfn", "mathfn",
            "calc_now", "calc_opt", "trace_prec", "trace_dep", "sort_za",
            "home_icon", "info_icon", "settings", "cancel_x", "check_mark",
        ):
            ic = make_excel_icon(kind, 24, on_dark=True)
            pm = ic.pixmap(24, 24)
            self.assertFalse(pm.isNull(), f"Icon {kind} failed to render")

        w = MainWindow()
        bs = FileBackstageDialog("Book1.xlsx", [], w, theme_name="obsidian_pro", stats={"sheets": 1, "cells": 5, "formulas": 2, "errors": 0})
        nav_texts = [b.text().strip().lower() for b in bs._nav_buttons.values()]
        self.assertIn("home", nav_texts)
        self.assertIn("options", nav_texts)
        self.assertNotIn("account", nav_texts)
        self.assertNotIn("sign in", nav_texts)
        bs.close()

        opts_dlg = ExcelOptionsDialog({"theme": "obsidian_pro", "icon_pack": "auto", "enter_direction": "down", "language": "id"}, w)
        self.assertEqual(opts_dlg.cmb_theme.count(), 5)
        self.assertEqual(opts_dlg.cmb_icon_pack.count(), 6)
        self.assertEqual(len(ICON_THEMES), 5)
        w._on_ribbon_command("set_icon_pack", "multicolor")
        w._on_ribbon_command("set_icon_pack", "auto")
        self.assertEqual(opts_dlg.cat_list.count(), 9)
        opts_dlg.cmb_enter_dir.setCurrentIndex(1)  # Right
        captured = []
        opts_dlg.optionsApplied.connect(captured.append)
        opts_dlg._on_ok()
        self.assertEqual(captured[0]["enter_direction"], "right")
        w._apply_excel_options(captured[0])
        self.assertEqual(w.grid.enter_direction, "right")
        w.close()

    def test_office_data_workflows_templates_and_multi_format_io(self):
        import json
        import tempfile
        from engine.data_engine import (
            consolidate_sheets, export_workbook_sqlite, import_csv_to_sheet,
            import_json_to_sheet, import_sqlite_to_workbook, lookup_merge_sheets,
            reconcile_two_sheets, split_sheet_by_column, standardize_office_column
        )
        from engine.workbook_analyzer import WorkbookModel, create_template_workbook

        with tempfile.TemporaryDirectory() as tmp:
            # 1. Semicolon Indonesian CSV & JSON & SQLite roundtrip
            csv_path = os.path.join(tmp, "kantor_id.csv")
            with open(csv_path, "w", encoding="utf-8-sig") as f:
                f.write("Cabang;Nama;Nominal;Tanggal\nJakarta;budi santoso;Rp 1.500.000,-;6 Des 2026\nSurabaya;siti aminah;(250.000);01/12/2026\n")
            wb = WorkbookModel.create_blank()
            sh_csv = import_csv_to_sheet(wb, csv_path)
            self.assertEqual(wb.cells[(sh_csv, "A2")].raw, "Jakarta")
            self.assertEqual(wb.cells[(sh_csv, "B2")].raw, "budi santoso")

            # Clean & Standardize every office column type
            self.assertEqual(standardize_office_column(wb, sh_csv, 2, "proper"), 2)
            self.assertEqual(wb.cells[(sh_csv, "B2")].raw, "Budi Santoso")
            self.assertEqual(standardize_office_column(wb, sh_csv, 3, "currency_to_num"), 2)
            self.assertEqual(wb.cells[(sh_csv, "C2")].raw, 1500000)
            self.assertEqual(wb.cells[(sh_csv, "C3")].raw, -250000)
            self.assertEqual(standardize_office_column(wb, sh_csv, 4, "normalize_date"), 2)
            self.assertEqual(wb.cells[(sh_csv, "D2")].raw, "2026-12-06")
            self.assertEqual(wb.cells[(sh_csv, "D3")].raw, "2026-12-01")

            json_path = os.path.join(tmp, "master.json")
            with open(json_path, "w", encoding="utf-8") as f:
                json.dump([{"Cabang": "Jakarta", "PIC": "Andi"}, {"Cabang": "Surabaya", "PIC": "Rina"}], f)
            sh_json = import_json_to_sheet(wb, json_path)
            self.assertEqual(wb.cells[(sh_json, "B2")].raw, "Andi")

            # 2. XLOOKUP Merge across sheets
            cnt_m = lookup_merge_sheets(wb, sh_csv, 1, sh_json, 1, [2])
            self.assertEqual(cnt_m, 2)
            self.assertEqual(wb.cells[(sh_csv, "E2")].cached_value, "Andi")
            self.assertEqual(wb.cells[(sh_csv, "E3")].cached_value, "Rina")

            # 3. Reconcile 2 sheets (Invoice vs Bank)
            wb.add_sheet("Invoices")
            wb.add_sheet("Bank")
            for c, h in enumerate(["InvNo", "Amount"], 1):
                wb.set_cell("Invoices", f"{'AB'[c-1]}1", h)
                wb.set_cell("Bank", f"{'AB'[c-1]}1", h)
            wb.set_cell("Invoices", "A2", "INV-1"); wb.set_cell("Invoices", "B2", 1000000)
            wb.set_cell("Invoices", "A3", "INV-2"); wb.set_cell("Invoices", "B3", 500000)
            wb.set_cell("Invoices", "A4", "INV-3"); wb.set_cell("Invoices", "B4", 300000)
            wb.set_cell("Bank", "A2", "INV-1"); wb.set_cell("Bank", "B2", 1000000)
            wb.set_cell("Bank", "A3", "INV-2"); wb.set_cell("Bank", "B3", 450000)
            wb.set_cell("Bank", "A4", "INV-4"); wb.set_cell("Bank", "B4", 200000)
            rec_sh = reconcile_two_sheets(wb, "Invoices", 1, 2, "Bank", 1, 2)
            self.assertEqual(wb.cells[(rec_sh, "E2")].cached_value, "MATCH")
            self.assertEqual(wb.cells[(rec_sh, "E3")].cached_value, "DIFF")
            self.assertEqual(wb.cells[(rec_sh, "E4")].cached_value, "ONLY_IN_A")
            self.assertEqual(wb.cells[(rec_sh, "E5")].cached_value, "ONLY_IN_B")

            # 4. Split by Column & Consolidate Sheets
            splits = split_sheet_by_column(wb, sh_csv, 1)
            self.assertEqual(len(splits), 2)
            cons = consolidate_sheets(wb, splits, "Gabungan")
            self.assertGreaterEqual(wb.sheet_dims[cons][0], 3)

            # 5. SQLite export + import roundtrip
            db_path = os.path.join(tmp, "office_data.db")
            t_cnt = export_workbook_sqlite(wb, db_path)
            self.assertGreaterEqual(t_cnt, 3)
            wb2 = WorkbookModel.create_blank()
            imp_sh = import_sqlite_to_workbook(wb2, db_path)
            self.assertGreaterEqual(len(imp_sh), 3)

        # 6. Everyday Office Templates
        for tpl_key, sh_name, check_coord, exp_type in [
            ("cashbook", "Arus_Kas_Harian", "F6", (int, float)),
            ("inventory", "Kartu_Stok", "H2", str),
            ("ar_aging", "Aging_Piutang", "F2", str),
        ]:
            m_tpl = create_template_workbook(tpl_key)
            val = m_tpl.cells[(sh_name, check_coord)].cached_value
            self.assertIsInstance(val, exp_type)

        # 7. Office Data GUI Dialogs smoke
        os.environ["QT_QPA_PLATFORM"] = "offscreen"
        from PySide6.QtWidgets import QApplication
        from gui.excel_tools import CleanStandardizeDialog, LookupMergeDialog, ReconcileSheetsDialog
        app = QApplication.instance() or QApplication([])
        d_m = LookupMergeDialog(wb, sh_csv)
        d_r = ReconcileSheetsDialog(wb, "Invoices")
        d_c = CleanStandardizeDialog(wb, sh_csv, 2)
        d_m.close(); d_r.close(); d_c.close()

    def test_parser_and_reference_edge_cases(self):
        from engine.formula_parser import parse_formula
        from engine.auto_formula import shift_formula_references
        with self.assertRaises(ValueError):
            parse_formula("=1+2)")
        with self.assertRaises(ValueError):
            parse_formula("=SUM(A1,")
        ast_dual = parse_formula("=SUM(Sheet1!A1:Sheet1!B2)")
        self.assertIsNotNone(ast_dual)
        shifted = shift_formula_references('=LOG10(A2)+ATAN2(B2,C2)+DAYS360(D2,E2)+TAXRATE1+"A1"', 1, 0)
        self.assertEqual(shifted, '=LOG10(A3)+ATAN2(B3,C3)+DAYS360(D3,E3)+TAXRATE1+"A1"')
        oob = shift_formula_references("=A1+B5", -2, 0)
        self.assertIn("#REF!", oob)

    def test_formula_evaluator_semantics_and_dates(self):
        wb = WorkbookModel.create_blank()
        wb.set_cell("Sheet1", "A1", "=DATE(2024, 13, 35)")
        wb.set_cell("Sheet1", "A2", '=TEXT(A1, "yyyy-mm-dd")')
        wb.set_cell("Sheet1", "A3", "=WEEKDAY(DATE(2024, 1, 1), 2)")  # 2024-01-01 is Monday -> 1
        wb.set_cell("Sheet1", "A4", '=DATEDIF(DATE(2023, 1, 20), DATE(2024, 3, 5), "YM")')
        wb.set_cell("Sheet1", "B1", 10)
        wb.set_cell("Sheet1", "B2", 20)
        wb.set_cell("Sheet1", "B3", 30)
        wb.set_cell("Sheet1", "C1", "=MATCH(25, B1:B3, 1)")
        wb.set_cell("Sheet1", "C2", '=INDIRECT("B" & 3)')
        wb.set_cell("Sheet1", "C3", "=OFFSET(B1, 1, 0)")
        wb.set_cell("Sheet1", "D1", 100)
        wb.set_cell("Sheet1", "D2", 200)
        wb.set_cell("Sheet1", "C4", "=IRR(D1:D2)")
        wb.set_cell("Sheet1", "C5", '=1+"1,23"')
        self.assertEqual(wb.cells[("Sheet1", "A2")].cached_value, "2025-02-04")
        self.assertEqual(wb.cells[("Sheet1", "A3")].cached_value, 1)
        self.assertEqual(wb.cells[("Sheet1", "A4")].cached_value, 1)
        self.assertEqual(wb.cells[("Sheet1", "C1")].cached_value, 2)
        self.assertEqual(wb.cells[("Sheet1", "C2")].cached_value, 30)
        self.assertEqual(wb.cells[("Sheet1", "C3")].cached_value, 20)
        self.assertEqual(wb.cells[("Sheet1", "C4")].cached_value, "#NUM!")
        self.assertEqual(wb.cells[("Sheet1", "C5")].cached_value, "#VALUE!")

    def test_workbook_structural_edits_save_and_whatif(self):
        import tempfile
        from engine.whatif_engine import goal_seek
        from engine.workbook_analyzer import ConditionalRule
        wb = WorkbookModel.create_blank()
        wb.add_sheet("Data")
        wb.set_cell("Data", "A1", 10)
        wb.set_cell("Data", "A2", 20)
        wb.set_cell("Sheet1", "B1", "=Data!A1+Data!A2")
        wb.set_defined_name("MyVal", "Data!A1")
        self.assertTrue(wb.rename_sheet("Data", "Raw Data"))
        self.assertEqual(wb.cells[("Sheet1", "B1")].raw, "='Raw Data'!A1+'Raw Data'!A2")
        self.assertEqual(wb.cells[("Sheet1", "B1")].cached_value, 30)
        self.assertIn("Raw Data", wb.defined_names["MyVal"])

        wb.insert_row("Raw Data", 2)
        self.assertEqual(wb.cells[("Raw Data", "A3")].raw, 20)
        self.assertIn("'Raw Data'!A3", str(wb.cells[("Sheet1", "B1")].raw))
        wb.move_sheet("Raw Data", -1)
        self.assertEqual(wb.sheets[0], "Raw Data")

        wb.row_heights[("Raw Data", 1)] = 28.5
        wb.autofilter_ranges["Raw Data"] = "A1:A3"
        wb.hidden_rows["Raw Data"] = {3}
        wb.page_setup["Raw Data"] = {"orientation": "landscape", "margins": "wide"}
        wb.add_conditional_rule(ConditionalRule("Raw Data", "A1:A3", "databar", bar_color="#107C41"))
        with tempfile.TemporaryDirectory() as tmp:
            p = os.path.join(tmp, "roundtrip.xlsx")
            wb.save_workbook(p)
            wb.auto_recalc = False
            gs = goal_seek(wb, "Sheet1", "B1", 100.0, "Raw Data", "A1")
            self.assertTrue(gs.converged)
            self.assertFalse(wb.is_dirty)  # goal_seek restores snapshot cleanly

            wb2 = WorkbookModel(p)
            self.assertAlmostEqual(wb2.row_heights.get(("Raw Data", 1), 0.0), 28.5)
            self.assertEqual(wb2.autofilter_ranges.get("Raw Data"), "A1:A3")
            self.assertIn(3, wb2.hidden_rows.get("Raw Data", set()))
            self.assertEqual(wb2.page_setup.get("Raw Data", {}).get("orientation"), "landscape")
            self.assertTrue(any(r.op == "databar" for r in wb2.conditional_rules))

        self.assertTrue(wb.delete_sheet("Raw Data"))
        self.assertEqual(wb.cells[("Sheet1", "B1")].cached_value, "#REF!")

    def test_data_ai_auditor_and_transpiler_accuracy(self):
        import json
        import tempfile
        from engine.ai_assistant import ask_local_assistant
        from engine.code_transpiler import export_workbook_code
        from engine.data_engine import auto_create_pivot_sheet, export_workbook_json, import_csv_to_sheet
        from engine.formula_kb import FUNCTION_KB, transpile_to_python
        from engine.intent_builder import build_formula_from_spec
        from engine.pro_skills import audit_workbook_pro

        wb = WorkbookModel.create_blank()
        wb.set_cell("Sheet1", "A1", "Category")
        wb.set_cell("Sheet1", "B1", "Amount")
        wb.set_cell("Sheet1", "C1", "Label")
        wb.set_cell("Sheet1", "A2", "A"); wb.set_cell("Sheet1", "B2", 100); wb.set_cell("Sheet1", "C2", '"A/B"')
        wb.set_cell("Sheet1", "A3", "A"); wb.set_cell("Sheet1", "B3", 200); wb.set_cell("Sheet1", "C3", '=IF(TRUE,"ok","no")')
        pv = auto_create_pivot_sheet(wb, "Sheet1", 1, 2, "COUNT")
        self.assertNotIn("Rp", wb.cells[(pv, "B2")].style.number_format)
        rep = audit_workbook_pro(wb, "Sheet1")
        self.assertFalse(any(i["coord"] == "C2" and i["category"] == "Risky Formula" for i in rep["issues"]))

        with tempfile.TemporaryDirectory() as tmp:
            jp = os.path.join(tmp, "out.json")
            export_workbook_json(wb, jp)
            with open(jp, encoding="utf-8") as jf:
                data = json.load(jf)
            self.assertEqual(len(data["Sheet1"]), 2)
            self.assertEqual(data["Sheet1"][0]["Category"], "A")

            cp = os.path.join(tmp, "inj.csv")
            with open(cp, "w", encoding="utf-8") as f:
                f.write("Name\n=1+1\n")
            sh_csv = import_csv_to_sheet(wb, cp)
            self.assertEqual(wb.cells[(sh_csv, "A2")].raw, "=1+1")
            self.assertFalse(wb.cells[(sh_csv, "A2")].is_formula)

        ans_iferr = ask_local_assistant("tolong lindungi semua rumus dari error", wb, "Sheet1", 2, 2)
        self.assertEqual(ans_iferr.action_id, "protect_all_iferror")
        ans_unk = ask_local_assistant("siapa penemu lampu pijar?", wb, "Sheet1", 2, 2, lang="id")
        self.assertIsNone(ans_unk.action_id)
        self.assertIsNone(ans_unk.suggested_formula)
        self.assertIn("belum cocok", ans_unk.text)

        js_code = export_workbook_code(wb, "javascript")
        self.assertNotIn("None", js_code)
        self.assertNotIn("True", js_code)
        self.assertEqual(
            build_formula_from_spec(FUNCTION_KB["SUMIFS"], ["B:B", "A:A", '"VIP"', "", '"OK"']),
            '=SUMIFS(B:B, A:A, "VIP", , "OK")',
        )
        py_r = transpile_to_python('=RIGHT("abc", 0)')
        self.assertEqual(eval(py_r), "")

    def test_gui_fixes_offscreen(self):
        os.environ["QT_QPA_PLATFORM"] = "offscreen"
        from PySide6.QtWidgets import QApplication
        from gui.excel_tools import AutoFilterDialog, GoalSeekDialog
        from gui.main_window import MainWindow
        from gui.sheet_and_status import FileBackstageDialog

        app = QApplication.instance() or QApplication([])
        w = MainWindow()
        w._new_blank_workbook()
        w.model.set_cell("Sheet1", "A1", 10)
        w.model.set_cell("Sheet1", "A2", 20)
        w.model.set_cell("Sheet1", "A3", 30)
        w._sync_entire_ui()

        # Overlapping cut + paste (A1:A3 cut -> paste at A2)
        w.grid.setCurrentCell(0, 0)
        w.grid.selectRow(0)
        from PySide6.QtWidgets import QTableWidgetSelectionRange
        w.grid.clearSelection()
        w.grid.setRangeSelected(QTableWidgetSelectionRange(0, 0, 2, 0), True)
        w._copy_selection(is_cut=True)
        w.grid.clearSelection()
        w._active_row, w._active_col = 2, 1
        w.grid.setCurrentCell(1, 0)
        w._paste_at_active("all")
        self.assertIsNone(w.model.cells.get(("Sheet1", "A1")))
        self.assertEqual(w.model.cells[("Sheet1", "A2")].raw, 10)
        self.assertEqual(w.model.cells[("Sheet1", "A3")].raw, 20)
        self.assertEqual(w.model.cells[("Sheet1", "A4")].raw, 30)

        # Protected sheet blocks formula bar & paste/clear
        w._on_ribbon_command("protect_sheet", True)
        w._active_row, w._active_col = 2, 1
        w._on_formula_bar_commit("999")
        w._on_ribbon_command("clear", None)
        self.assertEqual(w.model.cells[("Sheet1", "A2")].raw, 10)
        w._on_ribbon_command("protect_sheet", False)

        # Options dialog flags wired to live grid & model
        w._apply_excel_options({
            "theme": "obsidian_pro", "error_checking": False,
            "auto_coerce_numbers": False, "live_explain": False,
        })
        self.assertFalse(w.grid.show_error_indicators)
        self.assertFalse(w.model.auto_coerce_numbers)
        self.assertFalse(w.formula_bar.lbl_human_pill.isVisible())

        # FileBackstageDialog shows total_cells correctly & AutoFilterDialog reflects hidden rows
        bs = FileBackstageDialog("Book1.xlsx", [], w, stats=w.model.get_workbook_statistics())
        self.assertEqual(bs._nav_buttons["print"].text().strip(), "Print / Export PDF")
        bs.close()

        w.model.set_cell("Sheet1", "B1", "Cat")
        w.model.set_cell("Sheet1", "B2", "Keep")
        w.model.set_cell("Sheet1", "B3", "HideMe")
        w.model.apply_column_filter("Sheet1", 2, {"Keep"})
        afd = AutoFilterDialog(w.model, "Sheet1", 2, w)
        states = {afd.lst.item(i).text(): afd.lst.item(i).checkState() for i in range(afd.lst.count())}
        from PySide6.QtCore import Qt
        self.assertEqual(states["Keep"], Qt.CheckState.Checked)
        self.assertEqual(states["HideMe"], Qt.CheckState.Unchecked)
        afd.close()

        gsd = GoalSeekDialog(w.model, "Sheet1", "A2", w)
        gsd._last_result = ("Sheet1", "A2", 5.0)
        gsd.b_apply.setEnabled(True)
        gsd.txt_desired.setText("10")
        gsd.txt_change_cell.setText("A2")  # non-formula target fails to converge
        gsd._solve()
        self.assertFalse(gsd.b_apply.isEnabled())
        self.assertIsNone(gsd._last_result)
        gsd.close()
        w.close()

    def test_wave1_subtotal_aggregate_financial_and_wrap(self):
        wb = WorkbookModel.create_blank()
        wb.set_cell("Sheet1", "A1", "Val")
        wb.set_cell("Sheet1", "A2", 100)
        wb.set_cell("Sheet1", "A3", 200)
        wb.set_cell("Sheet1", "A4", 300)
        wb.set_cell("Sheet1", "A5", "=1/0")
        wb.set_cell("Sheet1", "B1", "=SUBTOTAL(9, A2:A4)")
        wb.set_cell("Sheet1", "B2", "=AGGREGATE(9, 7, A2:A5)")
        self.assertEqual(wb.cells[("Sheet1", "B1")].cached_value, 600)
        self.assertEqual(wb.cells[("Sheet1", "B2")].cached_value, 600)
        wb.hidden_rows["Sheet1"] = {3}
        wb.recalculate(only_missing=False)
        self.assertEqual(wb.cells[("Sheet1", "B1")].cached_value, 400)
        self.assertEqual(wb.cells[("Sheet1", "B2")].cached_value, 400)

        wb.set_cell("Sheet1", "C1", "=DATE(2024,1,1)"); wb.set_cell("Sheet1", "D1", -1000)
        wb.set_cell("Sheet1", "C2", "=DATE(2024,7,1)"); wb.set_cell("Sheet1", "D2", 600)
        wb.set_cell("Sheet1", "C3", "=DATE(2025,1,1)"); wb.set_cell("Sheet1", "D3", 600)
        wb.set_cell("Sheet1", "E1", "=XIRR(D1:D3, C1:C3)")
        wb.set_cell("Sheet1", "E2", "=XNPV(E1, D1:D3, C1:C3)")
        self.assertAlmostEqual(wb.cells[("Sheet1", "E1")].cached_value, 0.2735, places=2)
        self.assertAlmostEqual(wb.cells[("Sheet1", "E2")].cached_value, 0.0, places=3)

        wb.set_cell("Sheet1", "F1", "=PMT(0.01, 12, 12000)")
        wb.set_cell("Sheet1", "F2", "=IPMT(0.01, 1, 12, 12000)+PPMT(0.01, 1, 12, 12000)")
        wb.set_cell("Sheet1", "F3", "=NPER(0.01, F1, 12000)")
        wb.set_cell("Sheet1", "F4", "=RATE(12, F1, 12000)")
        self.assertAlmostEqual(wb.cells[("Sheet1", "F1")].cached_value, wb.cells[("Sheet1", "F2")].cached_value, places=6)
        self.assertAlmostEqual(wb.cells[("Sheet1", "F3")].cached_value, 12.0, places=4)
        self.assertAlmostEqual(wb.cells[("Sheet1", "F4")].cached_value, 0.01, places=5)

        wb.set_cell("Sheet1", "H1", '=WRAPROWS(SEQUENCE(5), 2, "-")')
        self.assertEqual(wb.cells[("Sheet1", "H1")].cached_value, 1)
        self.assertEqual(wb.cells[("Sheet1", "I1")].cached_value, 2)
        self.assertEqual(wb.cells[("Sheet1", "I3")].cached_value, "-")

    def test_wave1_unpivot_combine_folder_diff_fuzzy_and_2d_table(self):
        import tempfile
        from engine.data_engine import (
            combine_folder_files, compare_sheets_diff, lookup_merge_sheets, unpivot_sheet
        )
        from engine.recipe_engine import run_recipe
        from engine.whatif_engine import sensitivity_table_2d

        wb = WorkbookModel.create_blank()
        wb.set_cell("Sheet1", "A1", "Product")
        wb.set_cell("Sheet1", "B1", "Jan")
        wb.set_cell("Sheet1", "C1", "Feb")
        wb.set_cell("Sheet1", "A2", "Laptop"); wb.set_cell("Sheet1", "B2", 5); wb.set_cell("Sheet1", "C2", 8)
        unp = unpivot_sheet(wb, "Sheet1", [1], "Month", "Units")
        self.assertEqual(wb.cells[(unp, "B2")].raw, "Jan")
        self.assertEqual(wb.cells[(unp, "C3")].raw, 8)

        wb.add_sheet("S_Left")
        wb.set_cell("S_Left", "A1", "Vendor"); wb.set_cell("S_Left", "A2", "PT Maju Jaya")
        wb.add_sheet("S_Right")
        wb.set_cell("S_Right", "A1", "Vendor"); wb.set_cell("S_Right", "B1", "Tier")
        wb.set_cell("S_Right", "A2", "PT. Maju Jaya Tbk"); wb.set_cell("S_Right", "B2", "Gold")
        cnt = lookup_merge_sheets(wb, "S_Left", 1, "S_Right", 1, [2], fuzzy_threshold=0.70)
        self.assertEqual(cnt, 1)
        self.assertEqual(wb.cells[("S_Left", "B2")].raw, "Gold")

        wb.add_sheet("V2")
        wb.set_cell("V2", "A1", "Product"); wb.set_cell("V2", "B1", "Jan"); wb.set_cell("V2", "C1", "Feb")
        wb.set_cell("V2", "A2", "Laptop"); wb.set_cell("V2", "B2", 9); wb.set_cell("V2", "C2", 8)
        diff_sh, stats = compare_sheets_diff(wb, "Sheet1", "V2")
        self.assertEqual(stats["modified"], 1)
        self.assertEqual(wb.cells[(diff_sh, "A2")].raw, "B2")

        with tempfile.TemporaryDirectory() as tmp:
            with open(os.path.join(tmp, "a.csv"), "w", encoding="utf-8") as f:
                f.write("City,Rev\nJakarta,100\n")
            wb_x = WorkbookModel.create_blank()
            wb_x.set_cell("Sheet1", "A1", "City"); wb_x.set_cell("Sheet1", "B1", "Rev")
            wb_x.set_cell("Sheet1", "A2", "Bandung"); wb_x.set_cell("Sheet1", "B2", 250)
            wb_x.save_workbook(os.path.join(tmp, "b.xlsx"))
            comb_sh, f_cnt = combine_folder_files(wb, tmp)
            self.assertEqual(f_cnt, 2)
            self.assertEqual(wb.cells[(comb_sh, "A2")].raw, "a.csv")
            self.assertEqual(wb.cells[(comb_sh, "C3")].raw, 250)

        wb.add_sheet("Model2D")
        wb.set_cell("Model2D", "A1", 2); wb.set_cell("Model2D", "B1", 10); wb.set_cell("Model2D", "C1", "=A1*B1")
        wb.is_dirty = False
        mat = sensitivity_table_2d(wb, "Model2D", "A1", [3, 4], "Model2D", "B1", [10, 20], "Model2D", "C1")
        self.assertEqual(mat, [[30, 60], [40, 80]])
        self.assertFalse(wb.is_dirty)

        wb.set_cell("Model2D", "A2", "  budi   santoso ")
        logs = run_recipe(wb, "Model2D", [{"op": "trim_clean", "params": {}}])
        self.assertEqual(len(logs), 1)
        self.assertEqual(wb.cells[("Model2D", "A2")].raw, "budi santoso")

    def test_wave1_dynamic_dv_and_gui_tools(self):
        import tempfile
        os.environ["QT_QPA_PLATFORM"] = "offscreen"
        from PySide6.QtWidgets import QApplication, QTableWidgetSelectionRange
        from gui.excel_tools import AutomationRecipeDialog, SensitivityDialog, SheetDiffDialog, UnpivotDialog
        from gui.main_window import MainWindow

        app = QApplication.instance() or QApplication([])
        wb = WorkbookModel.create_blank()
        wb.set_cell("Sheet1", "A1", "Category")
        wb.set_cell("Sheet1", "A2", "Red")
        wb.set_cell("Sheet1", "A3", "Blue")
        wb.set_dynamic_dropdown_validation("Sheet1", ["B2"], "=OFFSET($A$2, 0, 0, COUNTA($A:$A)-1, 1)")
        self.assertEqual(wb.data_validations[("Sheet1", "B2")], ["Red", "Blue"])
        wb.set_cell("Sheet1", "A4", "Green")
        self.assertEqual(wb.data_validations[("Sheet1", "B2")], ["Red", "Blue", "Green"])
        with tempfile.TemporaryDirectory() as tmp:
            p = os.path.join(tmp, "dyn_dv.xlsx")
            wb.save_workbook(p)
            wb2 = WorkbookModel(p)
            self.assertIn("=OFFSET", wb2.data_validation_formulas[("Sheet1", "B2")])
            self.assertEqual(wb2.data_validations[("Sheet1", "B2")], ["Red", "Blue", "Green"])

        w = MainWindow()
        w._new_blank_workbook()
        w.model.set_cell("Sheet1", "A1", 10)
        w.model.set_cell("Sheet1", "B1", 20)
        w.model.set_cell("Sheet1", "C1", "=A1+B1")
        w.model.set_cell("Sheet1", "A2", "Keep")
        w.model.set_cell("Sheet1", "A4", "Row4")
        w._sync_entire_ui()

        # Convert selected formula to static value
        w._active_row, w._active_col = 1, 3
        w.grid.clearSelection()
        w.grid.setCurrentCell(0, 2)
        w._on_ribbon_command("convert_to_values", None)
        self.assertFalse(w.model.cells[("Sheet1", "C1")].is_formula)
        self.assertEqual(w.model.cells[("Sheet1", "C1")].raw, 30)

        # Fill blanks in selection (A2:A3 -> A3 becomes "Keep")
        w.grid.clearSelection()
        w.grid.setRangeSelected(QTableWidgetSelectionRange(1, 0, 2, 0), True)
        w._on_ribbon_command("fill_blanks_sel", None)
        self.assertEqual(w.model.cells[("Sheet1", "A3")].raw, "Keep")

        # Paste Transpose (A1:B1 -> D2:D3)
        w.grid.clearSelection()
        w.grid.setRangeSelected(QTableWidgetSelectionRange(0, 0, 0, 1), True)
        w._copy_selection(is_cut=False)
        w.grid.clearSelection()
        w._active_row, w._active_col = 2, 4
        w.grid.setCurrentCell(1, 3)
        w._on_ribbon_command("paste_transpose", None)
        self.assertEqual(w.model.cells[("Sheet1", "D2")].raw, 10)
        self.assertEqual(w.model.cells[("Sheet1", "D3")].raw, 20)

        # Dialog smoke checks
        d_sens = SensitivityDialog(w.model, "Sheet1", w)
        d_sens._run_2d()
        d_unp = UnpivotDialog(w.model, "Sheet1", w)
        d_diff = SheetDiffDialog(w.model, "Sheet1", w)
        d_rec = AutomationRecipeDialog(w.model, "Sheet1", 1, w)
        d_sens.close(); d_unp.close(); d_diff.close(); d_rec.close()
        w.close()

    def test_light_mode_contrast_and_styled_backgrounds(self):
        os.environ["QT_QPA_PLATFORM"] = "offscreen"
        from PySide6.QtCore import Qt
        from PySide6.QtWidgets import QApplication
        from gui.main_window import MainWindow

        app = QApplication.instance() or QApplication([])
        w = MainWindow()
        w._on_ribbon_command("set_theme", "emerald_modern")
        w.show()
        app.processEvents()

        # Custom QWidget containers must have WA_StyledBackground=True so light-mode QSS paints
        self.assertTrue(w.status_bar.testAttribute(Qt.WidgetAttribute.WA_StyledBackground))
        self.assertTrue(w.sheet_bar.testAttribute(Qt.WidgetAttribute.WA_StyledBackground))
        self.assertTrue(w.formula_bar.testAttribute(Qt.WidgetAttribute.WA_StyledBackground))
        self.assertTrue(w.task_pane.testAttribute(Qt.WidgetAttribute.WA_StyledBackground))

        # Status bar in emerald_modern renders #064E3B deep emerald (6, 78, 59)
        px = w.status_bar.grab().toImage().pixelColor(4, 4)
        self.assertEqual((px.red(), px.green(), px.blue()), (6, 78, 59))
        # Language dropdown popup in light/minimal themes paints crisp dark text pixels (not white-on-white)
        for th in ("emerald_modern", "slate_minimal", "obsidian_pro"):
            w._on_ribbon_command("set_theme", th)
            app.processEvents()
            w.ribbon.cmb_lang.showPopup()
            app.processEvents()
            p_img = w.ribbon.cmb_lang.view().grab().toImage()
            has_contrast = any(
                (p_img.pixelColor(x, y).red() > 160 if th == "obsidian_pro" else p_img.pixelColor(x, y).red() < 120)
                for x in range(0, p_img.width(), 2)
                for y in range(0, p_img.height(), 2)
            )
            w.ribbon.cmb_lang.hidePopup()
            self.assertTrue(has_contrast, f"Low contrast popup text in {th}")
        # Collapsible AI config drawer starts compactly hidden & opens cleanly on click
        w.task_pane.tabs.setCurrentIndex(1)
        app.processEvents()
        self.assertFalse(w.task_pane.ai_config_drawer.isVisible())
        w.task_pane.btn_toggle_config.click()
        app.processEvents()
        self.assertTrue(w.task_pane.ai_config_drawer.isVisible())
        w.task_pane.btn_toggle_config.click()
        app.processEvents()
        self.assertFalse(w.task_pane.ai_config_drawer.isVisible())
        w.close()

    def test_multi_provider_ai_gemini_deepseek_copilot(self):
        import io
        import json
        from unittest.mock import patch
        from engine.ai_assistant import ask_ai_provider, fetch_provider_models

        wb = WorkbookModel.create_blank()
        wb.set_cell("Sheet1", "A1", "Qty")
        wb.set_cell("Sheet1", "B1", "Harga")
        wb.set_cell("Sheet1", "A2", 3)
        wb.set_cell("Sheet1", "B2", 50000)

        # Missing keys give clear non-crashing instruction
        for prov in ("gemini", "deepseek", "copilot", "openai"):
            r_nokey = ask_ai_provider(prov, "hitung total", wb, "Sheet1", 2, 3, api_key="")
            self.assertIn("belum diatur", r_nokey.text)

        class _FakeResp(io.BytesIO):
            def __enter__(self):
                return self
            def __exit__(self, *args):
                return False

        captured_reqs = []

        def fake_urlopen(req, timeout=20.0):
            captured_reqs.append((req.full_url, dict(req.header_items())))
            if req.full_url.endswith("/models"):
                if "generativelanguage.googleapis.com" in req.full_url:
                    body = {"models": [{"name": "models/gemini-2.5-flash", "supportedGenerationMethods": ["generateContent"]}]}
                else:
                    body = {"data": [{"id": "kimi-k2-0711-preview"}, {"id": "glm-4-flash"}]}
            elif "generativelanguage.googleapis.com" in req.full_url:
                body = {"candidates": [{"content": {"parts": [{"text": "Kalikan A2*B2\nFORMULA: =A2*B2"}]}}]}
            else:
                body = {"choices": [{"message": {"content": "Total adalah A2*B2\nFORMULA: =A2*B2"}}]}
            return _FakeResp(json.dumps(body).encode("utf-8"))

        with patch("urllib.request.urlopen", side_effect=fake_urlopen):
            mods_g, st_g = fetch_provider_models("gemini", api_key="gm-key")
            mods_k, st_k = fetch_provider_models("kimi", api_key="km-key")
            self.assertEqual(mods_g, ["gemini-2.5-flash"])
            self.assertIn("kimi-k2-0711-preview", mods_k)

            rg = ask_ai_provider("gemini", "kalikan", wb, "Sheet1", 2, 3, model_name="gemini-2.5-flash", api_key="gm-key")
            rd = ask_ai_provider("deepseek", "kalikan", wb, "Sheet1", 2, 3, model_name="deepseek-chat", api_key="ds-key")
            rc = ask_ai_provider("copilot", "kalikan", wb, "Sheet1", 2, 3, model_name="openai/gpt-4o", api_key="gh-tok")
            ro = ask_ai_provider("openai", "kalikan", wb, "Sheet1", 2, 3, model_name="gpt-4o-mini", api_key="oa-key")
            rk = ask_ai_provider("kimi", "kalikan", wb, "Sheet1", 2, 3, model_name="moonshot-v1-8k", api_key="km-key")
            rz = ask_ai_provider("zhipu", "kalikan", wb, "Sheet1", 2, 3, model_name="glm-4-flash", api_key="zp-key")
            rq = ask_ai_provider("groq", "kalikan", wb, "Sheet1", 2, 3, model_name="llama-3.3-70b-versatile", api_key="gq-key")
            rr = ask_ai_provider("openrouter", "kalikan", wb, "Sheet1", 2, 3, model_name="openrouter/free", api_key="or-key")

        for rep in (rg, rd, rc, ro, rk, rz, rq, rr):
            self.assertEqual(rep.suggested_formula, "=A2*B2")
            self.assertTrue(rep.can_fill_column)
        self.assertIn("https://api.moonshot.ai/v1/chat/completions", [u for u, _ in captured_reqs])
        self.assertIn("https://open.bigmodel.cn/api/paas/v4/chat/completions", [u for u, _ in captured_reqs])
        self.assertIn("https://api.groq.com/openai/v1/chat/completions", [u for u, _ in captured_reqs])
        self.assertIn("https://openrouter.ai/api/v1/chat/completions", [u for u, _ in captured_reqs])

    def test_wave2_features_and_freeze_at_cursor(self):
        import tempfile
        os.environ["QT_QPA_PLATFORM"] = "offscreen"
        from unittest.mock import patch
        from PySide6.QtWidgets import QApplication, QTableWidgetSelectionRange
        from gui.main_window import MainWindow

        wb = WorkbookModel.create_blank()
        wb.set_cell("Sheet1", "A1", "=WORKDAY(DATE(2024,1,5), 1)")  # Fri Jan 5 + 1 workday -> Mon Jan 8
        wb.set_cell("Sheet1", "A2", "=DAYS(DATE(2024,1,10), DATE(2024,1,1))")
        wb.set_cell("Sheet1", "A3", "=ISOWEEKNUM(DATE(2024,1,8))")
        wb.set_cell("Sheet1", "A4", "=SLN(12000, 2000, 5)")
        wb.set_cell("Sheet1", "A5", '=EXACT("Abc", "abc")')
        wb.set_cell("Sheet1", "A6", "hello\x07world")
        wb.set_cell("Sheet1", "A7", "=CLEAN(A6)")
        self.assertEqual(wb.cells[("Sheet1", "A1")].cached_value.day, 8)
        self.assertEqual(wb.cells[("Sheet1", "A2")].cached_value, 9)
        self.assertEqual(wb.cells[("Sheet1", "A3")].cached_value, 2)
        self.assertEqual(wb.cells[("Sheet1", "A4")].cached_value, 2000)
        self.assertIs(wb.cells[("Sheet1", "A5")].cached_value, False)
        self.assertEqual(wb.cells[("Sheet1", "A7")].cached_value, "helloworld")

        app = QApplication.instance() or QApplication([])
        w = MainWindow()
        w._new_blank_workbook()
        w.model.add_sheet("Second")
        w.model.set_cell("Sheet1", "A1", "abc")
        w.model.set_cell("Sheet1", "B1", 5000)
        w.model.set_cell("Second", "A1", "OK")
        w._sync_entire_ui()

        # Freeze Panes at Active Cell (C4 -> freeze_row=3, freeze_col=2) without crash
        w._active_row, w._active_col = 4, 3
        w._on_ribbon_command("freeze_mode", "at_cursor")
        self.assertEqual(w.model.freeze_panes.get("Sheet1"), "C4")
        self.assertEqual((w.grid.freeze_row, w.grid.freeze_col), (3, 2))

        # Transform selection: uppercase + scale /1000
        w.grid.clearSelection()
        w.grid.setRangeSelected(QTableWidgetSelectionRange(0, 0, 0, 1), True)
        w._on_ribbon_command("transform_sel", "upper")
        w._on_ribbon_command("transform_sel", "div1000")
        self.assertEqual(w.model.cells[("Sheet1", "A1")].raw, "ABC")
        self.assertEqual(w.model.cells[("Sheet1", "B1")].raw, 5.0)

        # Batch Export All Sheets PDF
        with tempfile.TemporaryDirectory() as tmp:
            pdf_path = os.path.join(tmp, "all_sheets.pdf")
            with patch("gui.main_window.QFileDialog.getSaveFileName", return_value=(pdf_path, "PDF File (*.pdf)")):
                w._on_ribbon_command("export_pdf_all", None)
            self.assertTrue(os.path.exists(pdf_path) and os.path.getsize(pdf_path) > 500)
        w.close()

    def test_autoxsheet_spss_eviews_smartpls_amos_montecarlo(self):
        from engine.stats_engine import (
            amos_cfa_fit, eviews_adf_unit_root, eviews_exp_smoothing, eviews_ols,
            run_monte_carlo_simulation, smartpls_sem, spss_chi_square,
            spss_correlation_matrix, spss_descriptives, spss_oneway_anova,
            spss_reliability_cronbach, spss_ttest_independent, spss_ttest_paired,
        )
        from engine.workbook_analyzer import WorkbookModel

        # SPSS Descriptives, t-Tests, ANOVA, Correlation, Cronbach, Chi-Square
        desc = spss_descriptives({"X": [10, 12, 14, 16, 18]})
        self.assertEqual(desc[0]["n"], 5)
        self.assertAlmostEqual(desc[0]["mean"], 14.0, places=6)
        self.assertAlmostEqual(desc[0]["median"], 14.0, places=6)

        ind = spss_ttest_independent([10, 12, 11, 13, 14], [20, 22, 21, 23, 24])
        self.assertLess(ind["p_student"], 0.001)
        self.assertAlmostEqual(ind["mean_diff"], -10.0, places=6)

        paired = spss_ttest_paired([10, 12, 14, 16], [8, 10, 11, 13])
        self.assertLess(paired["p_value"], 0.01)

        aov = spss_oneway_anova([[10, 11, 12], [20, 21, 22], [30, 31, 32]])
        self.assertGreater(aov["f_stat"], 100.0)
        self.assertLess(aov["p_value"], 0.001)
        self.assertGreater(aov["eta_squared"], 0.95)

        rel = spss_reliability_cronbach(
            [[5, 5, 4], [4, 4, 4], [3, 3, 2], [2, 2, 1], [1, 1, 1], [5, 4, 5]],
            ["Q1", "Q2", "Q3"],
        )
        self.assertGreater(rel["cronbach_alpha"], 0.90)

        chi = spss_chi_square([[30, 10], [10, 30]])
        self.assertAlmostEqual(chi["chi2"], 20.0, places=4)
        self.assertLess(chi["p_value"], 0.001)

        corr = spss_correlation_matrix([[1, 2], [2, 4], [3, 6], [4, 8], [5, 10]], ["A", "B"])
        self.assertAlmostEqual(corr["r"][0][1], 1.0, places=4)

        # EViews OLS + Diagnostics + ADF Unit Root + Exponential Smoothing
        rows_ols = [[1, 2, 5.1], [2, 1, 7.4], [3, 4, 10.1], [4, 3, 13.6], [5, 2, 17.0], [6, 5, 18.6], [7, 4, 22.0], [8, 6, 24.1]]
        ols = eviews_ols(rows_ols, 2, [0, 1], ["X1", "X2", "Y"])
        self.assertGreater(ols["r_squared"], 0.95)
        self.assertAlmostEqual(ols["coefficients"][1]["coef"], 3.0, delta=0.35)
        self.assertTrue(0.0 <= ols["durbin_watson"] <= 4.0)
        self.assertTrue(0.0 <= ols["jarque_bera_p"] <= 1.0)

        stationary_series = [10.0, 9.2, 10.5, 9.4, 10.3, 9.5, 10.4, 9.3, 10.2, 9.6, 10.1, 9.4]
        adf = eviews_adf_unit_root(stationary_series, lags=1)
        self.assertTrue(adf["stationary_at_5pct"])
        es = eviews_exp_smoothing(stationary_series, alpha=0.3, steps=3)
        self.assertEqual(len(es["forecasts"]), 3)

        # SmartPLS (PLS-SEM) & AMOS (CB-SEM CFA)
        import random
        rng = random.Random(7)
        sem_rows = []
        for _ in range(30):
            f1 = rng.gauss(0, 1)
            f2 = 0.75 * f1 + rng.gauss(0, 0.5)
            sem_rows.append([
                f1 + rng.gauss(0, 0.25), f1 + rng.gauss(0, 0.25), f1 + rng.gauss(0, 0.25),
                f2 + rng.gauss(0, 0.25), f2 + rng.gauss(0, 0.25), f2 + rng.gauss(0, 0.25),
            ])
        mm = {"X": ["X1", "X2", "X3"], "Y": ["Y1", "Y2", "Y3"]}
        sem_cols = ["X1", "X2", "X3", "Y1", "Y2", "Y3"]
        pls = smartpls_sem(sem_rows, sem_cols, mm, [("X", "Y")], bootstrap_runs=60, seed=42)
        self.assertGreater(pls["r_squared"]["Y"], 0.45)
        self.assertLess(pls["paths"][0]["p_value"], 0.01)
        self.assertIsNotNone(pls["htmt"]["X"]["Y"])
        self.assertGreater(pls["construct_quality"][0]["ave"], 0.70)

        amos = amos_cfa_fit(sem_rows, sem_cols, mm, [("X", "Y")])
        self.assertGreater(amos["cfi"], 0.85)
        self.assertGreater(amos["gfi"], 0.75)

        # Monte Carlo Simulation over Workbook Formula
        wb = WorkbookModel.create_blank()
        wb.set_cell("Sheet1", "A1", 100)
        wb.set_cell("Sheet1", "B1", 50)
        wb.set_cell("Sheet1", "C1", "=A1-B1")
        mc = run_monte_carlo_simulation(
            wb, "Sheet1", "C1",
            [{"coord": "A1", "dist": "normal", "p1": 100.0, "p2": 10.0},
             {"coord": "B1", "dist": "uniform", "p1": 40.0, "p2": 60.0}],
            n_runs=250, seed=9,
        )
        self.assertAlmostEqual(mc["mean"], 50.0, delta=4.0)
        self.assertLess(mc["p5"], mc["median"])
        self.assertLess(mc["median"], mc["p95"])

    def test_sql_rest_fuzzy_mcp_ai_skills_and_rebrand(self):
        from PySide6.QtWidgets import QApplication
        from engine.ai_assistant import ask_ai_provider, fetch_provider_models, ask_local_assistant
        from engine.data_engine import (
            combine_columns_to_target, find_fuzzy_duplicates,
            import_rest_api_to_sheet, regex_extract_column, run_sql_on_workbook,
            sort_workbook_sheets,
        )
        from engine.mcp_client import mcp_call_tool, mcp_list_tools
        from engine.mcp_server import AutoXsheetMCPServer
        from engine.workbook_analyzer import WorkbookModel
        from gui.excel_tools import McpHubDialog, MonteCarloDialog, SqlRestConnectorDialog, StatsStudioDialog
        from gui.main_window import MainWindow

        wb = WorkbookModel.create_blank()
        wb.set_cell("Sheet1", "A1", "Category"); wb.set_cell("Sheet1", "B1", "CodeText"); wb.set_cell("Sheet1", "C1", "Amount")
        wb.set_cell("Sheet1", "A2", "Alpha");    wb.set_cell("Sheet1", "B2", "ID-101");   wb.set_cell("Sheet1", "C2", 120)
        wb.set_cell("Sheet1", "A3", "alpha ");   wb.set_cell("Sheet1", "B3", "ID-202");   wb.set_cell("Sheet1", "C3", 180)
        wb.set_cell("Sheet1", "A4", "Beta");     wb.set_cell("Sheet1", "B4", "ID-303");   wb.set_cell("Sheet1", "C4", 300)

        # Combine columns (=TEXTJOIN) & Regex Extract (=REGEXEXTRACT)
        d_col, cnt_comb = combine_columns_to_target(wb, "Sheet1", [1, 2], separator="-", header_name="Key")
        self.assertEqual(cnt_comb, 3)
        self.assertEqual(wb.cells[("Sheet1", f"{chr(64+d_col)}4")].cached_value, "Beta-ID-303")
        r_col, cnt_reg = regex_extract_column(wb, "Sheet1", 2, r"\d+", header_name="NumID")
        self.assertEqual(cnt_reg, 3)
        self.assertEqual(wb.cells[("Sheet1", f"{chr(64+r_col)}2")].cached_value, "101")

        # SQL over live workbook sheets
        sql_sh, cols, n_rows = run_sql_on_workbook(
            wb, 'SELECT Category, Amount FROM "Sheet1" WHERE Amount >= 150 ORDER BY Amount DESC'
        )
        self.assertEqual(n_rows, 2)
        self.assertEqual(wb.cells[(sql_sh, "A2")].raw, "Beta")

        # REST / JSON payload flattening import
        web_sh = import_rest_api_to_sheet(
            wb,
            json_text='{"data": [{"id": 1, "meta": {"region": "ID"}}, {"id": 2, "meta": {"region": "SG"}}]}',
            sheet_name="API_Test",
        )
        self.assertIn("meta.region", [wb.col_headers.get((web_sh, c)) for c in range(1, 5)])

        # Fuzzy near-duplicates & Sort sheets
        matches = find_fuzzy_duplicates(wb, "Sheet1", 1, threshold=0.80, mark_only=True)
        self.assertGreaterEqual(len(matches), 1)
        sorted_tabs = sort_workbook_sheets(wb)
        self.assertEqual(sorted_tabs, sorted(sorted_tabs, key=str.lower))

        # AI Skills + /mcp command
        rep_spss = ask_local_assistant("SPSS deskriptif", wb, "Sheet1", 2, 3, lang="id")
        self.assertIn("SPSS Descriptives", rep_spss.text)
        rep_mcp = ask_ai_provider("local", "/mcp call evaluate_formula {\"formula\": \"=SUM(10, 20)\"}", wb, "Sheet1", 1, 1)
        self.assertIn("30", rep_mcp.text)

        # MCP Server (Enhanced) & Client
        srv = AutoXsheetMCPServer(model=wb)
        init_r = srv.handle_request({"jsonrpc": "2.0", "id": 1, "method": "initialize", "params": {}})
        self.assertEqual(init_r["result"]["serverInfo"]["name"], "AutoXsheet MCP")
        tools = mcp_list_tools({"transport": "builtin"}, builtin_model=wb)
        self.assertTrue(any(t["name"] == "run_spss_eviews" for t in tools))
        sql_mcp = mcp_call_tool({"transport": "builtin"}, "run_sql_query", {"sql": 'SELECT COUNT(*) AS cnt FROM "Sheet1"'}, builtin_model=wb)
        self.assertFalse(sql_mcp.get("isError"))

        # Rebrand + Regression formula functions (SLOPE/INTERCEPT/RSQ/FORECAST.LINEAR) + Status Bar + MCP Monte Carlo
        wb_reg = WorkbookModel.create_blank()
        for r_i, (xv, yv) in enumerate([(1, 5), (2, 8), (3, 11), (4, 14)], 1):
            wb_reg.set_cell("Sheet1", f"A{r_i}", xv, recalc=False)
            wb_reg.set_cell("Sheet1", f"B{r_i}", yv, recalc=False)
        wb_reg.set_cell("Sheet1", "C1", "=SLOPE(B1:B4, A1:A4)", recalc=False)
        wb_reg.set_cell("Sheet1", "C2", "=INTERCEPT(B1:B4, A1:A4)", recalc=False)
        wb_reg.set_cell("Sheet1", "C3", "=RSQ(B1:B4, A1:A4)", recalc=False)
        wb_reg.set_cell("Sheet1", "C4", "=FORECAST.LINEAR(5, B1:B4, A1:A4)", recalc=False)
        wb_reg.set_cell("Sheet1", "C5", "=A1*10+B1", recalc=False)
        wb_reg.recalculate(only_missing=False)
        self.assertAlmostEqual(wb_reg.cells[("Sheet1", "C1")].cached_value, 3.0, places=6)
        self.assertAlmostEqual(wb_reg.cells[("Sheet1", "C2")].cached_value, 2.0, places=6)
        self.assertAlmostEqual(wb_reg.cells[("Sheet1", "C3")].cached_value, 1.0, places=6)
        self.assertAlmostEqual(wb_reg.cells[("Sheet1", "C4")].cached_value, 17.0, places=6)
        mc_mcp = mcp_call_tool(
            {"transport": "builtin"}, "run_monte_carlo",
            {"sheet": "Sheet1", "target_coord": "C5", "inputs": [{"coord": "A1", "dist": "normal", "p1": 1.0, "p2": 0.2}], "n_runs": 100},
            builtin_model=wb_reg,
        )
        self.assertFalse(mc_mcp.get("isError"))

        from gui.excel_tools import ExcelOptionsDialog, FunctionHelpDialog
        from engine.recipe_engine import get_recipes_path
        self.assertTrue(get_recipes_path().endswith("autoxsheet_recipes.json"))

        app = QApplication.instance() or QApplication([])
        w = MainWindow()
        self.assertIn("AutoXsheet", w.windowTitle())
        # Infinite auto-expanding rows (>60) & cols (>Z) + live real-time Formula Bar <-> Cell sync
        self.assertGreaterEqual(w.grid.rowCount(), 200)
        self.assertGreaterEqual(w.grid.columnCount(), 52)
        w._on_name_box_jump("BZ260")
        self.assertGreaterEqual(w.grid.rowCount(), 260)
        self.assertGreaterEqual(w.grid.columnCount(), 78)
        self.assertEqual((w._active_row, w._active_col), (260, 78))

        w.formula_bar.txt_formula.setText("halo_live")
        w.formula_bar.formulaLiveEdited.emit("halo_live")
        self.assertEqual(w.grid.item(259, 77).text(), "halo_live")
        w.formula_bar.cancelClicked.emit()
        self.assertEqual(w.grid.item(259, 77).text(), "")
        w.grid.cellLiveEdited.emit(260, 78, "ketik_langsung")
        self.assertEqual(w.formula_bar.txt_formula.text(), "ketik_langsung")
        self.assertEqual(ExcelOptionsDialog({}, w).windowTitle(), "AutoXsheet Options")
        self.assertEqual(FunctionHelpDialog(w).windowTitle(), "AutoXsheet Function Dictionary")
        mcp_dlg = McpHubDialog(wb, w)
        self.assertEqual(mcp_dlg.windowTitle(), "AutoXsheet MCP")
        from gui.excel_styles import build_excel_qss
        self.assertEqual(w.ribbon.cmb_lang.objectName(), "TitleLangCombo")
        self.assertEqual(w.ribbon.cmb_lang.styleSheet(), "")
        self.assertIn("#TitleLangCombo QAbstractItemView", build_excel_qss("emerald_modern"))
        w.status_bar.set_aggregates(3, 3, 30.0, 10.0, min_val=5.0, max_val=15.0, sd_val=5.0)
        self.assertIn("SD: 5.00", w.status_bar.lbl_aggregates.text())
        for dlg in (
            StatsStudioDialog(wb, "Sheet1", 1, w),
            SqlRestConnectorDialog(wb, "Sheet1", w),
            MonteCarloDialog(wb, "Sheet1", "C1", w),
            mcp_dlg,
        ):
            dlg.show()
            app.processEvents()
            dlg.close()

        # Ribbon height, zero clipped group labels, non-ellipsized Home buttons & crisp Fluent icon rendering
        from PySide6.QtWidgets import QScrollArea, QToolButton, QLabel
        from gui.excel_icons import make_excel_icon
        self.assertGreaterEqual(w.ribbon.ribbon_stack.height(), 120)
        for ic_kind in ("excel_logo", "paste", "painter", "cond_fmt", "table_ins", "cell_styles", "clear_all", "autosum", "fx", "sort_az", "dec_increase", "textfn"):
            for dark_flag in (False, True):
                pm = make_excel_icon(ic_kind, 24, on_dark=dark_flag).pixmap(24, 24)
                self.assertFalse(pm.isNull(), f"Icon {ic_kind} is null")
                self.assertTrue(pm.toImage().hasAlphaChannel())
        w.resize(1280, 720)
        w.show()
        app.processEvents()
        for tab_idx in range(w.ribbon.ribbon_stack.count()):
            w.ribbon.ribbon_stack.setCurrentIndex(tab_idx)
            app.processEvents()
            sa = w.ribbon.ribbon_stack.widget(tab_idx)
            inner = sa.widget() if isinstance(sa, QScrollArea) else sa
            vp_h = sa.viewport().height() if isinstance(sa, QScrollArea) else w.ribbon.ribbon_stack.height()
            for lbl in inner.findChildren(QLabel):
                if lbl.property("ribbonGroupLabel"):
                    bottom = lbl.mapTo(inner, lbl.rect().bottomLeft()).y()
                    self.assertLessEqual(bottom, vp_h + 1, f"Tab {tab_idx} group label '{lbl.text()}' clipped")
            if tab_idx == 0:
                checked_texts = {}
                for b in inner.findChildren(QToolButton):
                    if b.text() in ("A+", "A-", "Conditional\nFormatting", "Format as\nTable"):
                        checked_texts[b.text()] = b.width()
                self.assertGreaterEqual(checked_texts.get("A+", 0), 30)
                self.assertGreaterEqual(checked_texts.get("A-", 0), 30)
                self.assertGreaterEqual(checked_texts.get("Conditional\nFormatting", 0), 80)
                self.assertGreaterEqual(checked_texts.get("Format as\nTable", 0), 75)

        # Markdown clipboard copy + AboutLicensesDialog + case-insensitive recent_files dedup
        w._copy_selection_as_markdown()
        md_clip = QApplication.clipboard().text()
        self.assertIn("|", md_clip)
        self.assertIn("---", md_clip)
        from gui.excel_tools import AboutLicensesDialog
        about_dlg = AboutLicensesDialog(w)
        from PySide6.QtWidgets import QTextEdit
        about_txt = about_dlg.findChild(QTextEdit).toPlainText()
        self.assertNotIn("Core Engines:", about_txt)
        self.assertIn("LGPLv3", about_txt)
        about_dlg.show()
        app.processEvents()
        about_dlg.close()

        from engine.portable_config import push_recent_file
        import tempfile
        with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as tf:
            tmp_xlsx = tf.name
        try:
            cfg_test = {"recent_files": [tmp_xlsx.lower(), tmp_xlsx.upper()]}
            import engine.portable_config as pcfg
            orig_cfg = pcfg.load_portable_config()
            deduped = push_recent_file(dict(cfg_test), tmp_xlsx)
            self.assertEqual(len(deduped), 1)
            pcfg.save_portable_config(orig_cfg)
        finally:
            if os.path.exists(tmp_xlsx):
                os.unlink(tmp_xlsx)

        # Windowed fit-to-screen geometry & AI prompt bar visibility + AI custom queries & Persona
        w.resize(960, 580)
        w.task_pane.open_ai_tab()
        app.processEvents()
        prompt_bottom = w.task_pane.txt_ai_prompt.mapTo(w, w.task_pane.txt_ai_prompt.rect().bottomLeft()).y()
        status_bottom = w.status_bar.mapTo(w, w.status_bar.rect().bottomLeft()).y()
        self.assertLessEqual(prompt_bottom, w.height(), "AI prompt input clipped below window bottom")
        self.assertLessEqual(status_bottom, w.height(), "Status bar clipped below window bottom")

        from PySide6.QtCore import QPoint
        from PySide6.QtWidgets import QComboBox, QLineEdit, QPushButton, QWidget
        ai_tab = w.task_pane.tabs.widget(1)
        ai_ctrls = [
            c for c in ai_tab.findChildren(QWidget)
            if isinstance(c, (QComboBox, QPushButton, QLabel, QLineEdit))
            and c.isVisible() and c.parent() != w.task_pane.ai_feed_widget
        ]
        for i, ci in enumerate(ai_ctrls):
            ri = ci.rect().translated(ci.mapTo(ai_tab, QPoint(0, 0)))
            for cj in ai_ctrls[i + 1:]:
                if not ci.isAncestorOf(cj) and not cj.isAncestorOf(ci):
                    rj = cj.rect().translated(cj.mapTo(ai_tab, QPoint(0, 0)))
                    self.assertTrue(ri.intersected(rj).isEmpty(), f"AI tab overlap: {ci} vs {cj}")

        from engine.ai_assistant import AI_PERSONAS, _build_ai_prompts, ask_ai_provider
        self.assertEqual(AI_PERSONAS[0]["id"], "direct")
        self.assertEqual(w.task_pane.cmb_ai_persona.itemData(0), "direct")

        rep_day = ask_ai_provider("local", "hari ini hari apa", wb, "Sheet1", 1, 1, lang="id")
        self.assertNotIn("DATEDIF", rep_day.text)
        self.assertIn("Hari ini:", rep_day.text)

        rep_mod = ask_ai_provider("gemini", "apa model ai kami", wb, "Sheet1", 1, 1, model_name="gemini-2.5-flash", lang="id", persona_id="direct")
        self.assertIn("gemini-2.5-flash", rep_mod.text)

        rep_gen = ask_ai_provider("local", "siapakah artis indonesia terbaik", wb, "Sheet1", 1, 1, lang="id")
        self.assertNotIn("Target Cell", rep_gen.text)
        self.assertIn("offline", rep_gen.text.lower())

        sys_p, _ = _build_ai_prompts("test", wb, "Sheet1", 1, 1, "id", persona_id="custom", custom_persona="Jawab maksimal 2 kalimat.")
        self.assertIn("Jawab maksimal 2 kalimat.", sys_p)

        from gui.excel_tools import RuleBuilderDialog
        rb_wb = WorkbookModel.create_blank()
        rb_wb.set_cell("Sheet1", "A1", "Tier")
        rb_wb.set_cell("Sheet1", "B1", "Diskon")
        rb_wb.set_cell("Sheet1", "A2", "VIP")
        rb_wb.set_cell("Sheet1", "A3", "Regular")
        rb_dlg = RuleBuilderDialog(rb_wb, "Sheet1", w)
        rb_dlg._rule_rows[0][3].setText("VIP")
        rb_dlg._rule_rows[0][4].setText("0.15")
        rb_dlg.txt_else.setText("0")
        rb_dlg.cmb_target.setCurrentIndex(1)
        rb_dlg._on_apply()
        self.assertIn("IF(", str(rb_wb.cells[("Sheet1", "B2")].raw))
        self.assertEqual(float(rb_wb.cells[("Sheet1", "B2")].cached_value), 0.15)
        self.assertEqual(float(rb_wb.cells[("Sheet1", "B3")].cached_value), 0.0)

        from engine.accounting_engine import (
            auto_balance_journal_voucher, compute_ar_aging, compute_bep,
            compute_financial_statements, compute_indonesian_tax,
            compute_payroll_ter, create_enterprise_sample_workbook, validate_journal_sheet,
        )
        from gui.excel_tools import AccountingBizDialog
        ent_wb = create_enterprise_sample_workbook()
        self.assertIn("Jurnal_Umum", ent_wb.sheets)
        issues_j = validate_journal_sheet(ent_wb, "Jurnal_Umum")
        self.assertEqual(len(issues_j), 1)
        self.assertEqual(issues_j[0]["no_bukti"], "JU-007")
        self.assertTrue(auto_balance_journal_voucher(ent_wb, "Jurnal_Umum", "JU-007"))
        self.assertEqual(validate_journal_sheet(ent_wb, "Jurnal_Umum"), [])
        fin = compute_financial_statements(ent_wb, "Jurnal_Umum")
        self.assertTrue(fin["balanced"])
        self.assertEqual(fin["trial_balance"][0]["nama"], "Kas & Bank")
        self.assertGreater(fin["laba_bersih"], 0)
        from datetime import date
        aging = compute_ar_aging(ent_wb, "Piutang_AR", ref_date=date(2026, 12, 7))
        self.assertGreater(aging["total_ar"], 0)
        self.assertGreater(aging["buckets"][">90 Hari"], 0)
        tax = compute_indonesian_tax(50_000_000, "12_lain", True)
        self.assertEqual(tax["ppn"], 5_500_000)
        self.assertEqual(tax["pph23"], 1_000_000)
        pay = compute_payroll_ter(ent_wb, "Payroll_Karyawan")
        self.assertGreaterEqual(len(pay), 5)
        bep = compute_bep(45_000_000, 120_000, 270_000)
        self.assertEqual(bep["bep_units"], 300)
        ab_dlg = AccountingBizDialog(ent_wb, "Jurnal_Umum", w)
        self.assertEqual(ab_dlg.tabs.count(), 5)
        ab_dlg.close()
        rep_fin = ask_ai_provider("local", "buat laporan keuangan dan neraca saldo", ent_wb, "Jurnal_Umum", 1, 1, lang="id")
        self.assertEqual(rep_fin.action_id, "open_accounting_studio")

        # 1. Core vs Optional Plugins (AddInManagerDialog + sync_addins + Payroll tab 4)
        from gui.excel_tools import AddInManagerDialog
        ab_pay = AccountingBizDialog(ent_wb, "Jurnal_Umum", w, initial_tab=4)
        self.assertEqual(ab_pay.tabs.currentIndex(), 4)
        ab_pay.close()

        saved_packs: list[list[str]] = []
        aim = AddInManagerDialog(["accounting", "statistics"], w)
        aim.addinsUpdated.connect(saved_packs.append)
        aim._checks["statistics"].setChecked(False)
        aim._apply()
        self.assertEqual(saved_packs, [["accounting"]])

        w.ribbon.sync_addins(["accounting"])
        self.assertFalse(w.ribbon._plugins_grp.isHidden())
        self.assertFalse(w.ribbon._addin_buttons["accounting"][0].isHidden())
        self.assertTrue(w.ribbon._addin_buttons["statistics"][0].isHidden())
        self.assertTrue(w.ribbon._addin_buttons["hr_payroll"][0].isHidden())

        w.ribbon.sync_addins([])
        self.assertTrue(w.ribbon._plugins_grp.isHidden())
        self.assertTrue(w.ribbon._plugins_sep.isHidden())
        w.ribbon.sync_addins(["accounting", "statistics", "hr_payroll", "connectors"])
        self.assertFalse(w.ribbon._plugins_grp.isHidden())

        # 2. Full-page multi-language translation check (fr)
        from engine.i18n import UI_STRINGS
        w._apply_language("fr")
        self.assertEqual(w.ribbon.btn_collapse.text(), UI_STRINGS["fr"]["collapse_rib"])
        self.assertEqual(w.formula_bar.txt_formula.placeholderText(), UI_STRINGS["fr"]["formula_ph"])
        self.assertEqual(w.sheet_bar.lbl_sheet_hint.text(), UI_STRINGS["fr"]["sheet_hint"])
        self.assertFalse(hasattr(w.ribbon, "btn_zero_badge"))
        self.assertFalse(hasattr(w.status_bar, "lbl_auto_hint"))
        self.assertEqual(w.status_bar.btn_v_norm.text(), UI_STRINGS["fr"]["view_normal"])
        self.assertEqual(w.task_pane.tabs.tabText(0), UI_STRINGS["fr"]["tab_auto"])
        self.assertEqual(w.task_pane.tabs.tabText(3), UI_STRINGS["fr"]["tab_export"])
        self.assertEqual(w.task_pane.grp_exp.title(), UI_STRINGS["fr"]["export_grp"])
        grp_texts = {lbl.text() for _, lbl in w.ribbon._i18n_groups}
        self.assertIn(UI_STRINGS["fr"]["grp_clipboard"], grp_texts)
        self.assertIn(UI_STRINGS["fr"]["grp_core"], grp_texts)
        self.assertIn(UI_STRINGS["fr"]["grp_addins"], grp_texts)
        w._apply_language("id")

        # 3. Live ThemePack + Icon ThemePack switching stability (no crash / glitch)
        from PySide6.QtWidgets import QApplication
        for th_key in ("emerald_modern", "obsidian_pro", "nordic_slate", "cobalt_finance"):
            for ip_key in ("fluent_2024", "obsidian_neon", "monochrome_ink", "auto"):
                w._config["icon_pack"] = ip_key
                w._schedule_theme_apply(th_key)
                QApplication.processEvents()

        # 4. Clear Filter & Clear Sparks ribbon button size precision parity
        from PySide6.QtCore import Qt
        from PySide6.QtWidgets import QToolButton
        btn_clrf = next(b for b in w.ribbon.findChildren(QToolButton) if b.text() == "Clear\nFilter")
        btn_sort_az = next(b for b in w.ribbon.findChildren(QToolButton) if b.text() == "Sort A->Z")
        btn_clsp = next(b for b in w.ribbon.findChildren(QToolButton) if b.text() == "Clear\nSparks")
        self.assertEqual(btn_clrf.minimumHeight(), btn_sort_az.minimumHeight())
        self.assertEqual(btn_clrf.toolButtonStyle(), Qt.ToolButtonStyle.ToolButtonTextUnderIcon)
        self.assertEqual(btn_clsp.minimumHeight(), btn_sort_az.minimumHeight())

        # 5. International Standard (IFRS) + 43 Country Accounting & Tax Engine + UI Selector
        from engine.accounting_engine import (
            compute_standard_payroll, compute_standard_tax, export_journal_csv, list_accounting_standards,
        )
        self.assertEqual(len(list_accounting_standards(include_intl=False)), 43)
        self.assertEqual(list_accounting_standards(include_intl=True)[0]["code"], "INTL")
        tax_intl = compute_standard_tax(10_000.0, "INTL", "std", apply_wht=True)
        self.assertEqual(tax_intl["currency"], "USD")
        self.assertEqual(tax_intl["tax"], 1500.0)
        tax_jp = compute_standard_tax(1_000_000.0, "JP", "std", apply_wht=False)
        self.assertEqual(tax_jp["currency"], "JPY")
        self.assertEqual(tax_jp["tax"], 100_000.0)
        pay_gb = compute_standard_payroll(ent_wb, "Payroll_Karyawan", country_code="GB")
        self.assertGreater(len(pay_gb), 0)
        with tempfile.TemporaryDirectory() as td_csv:
            p_ifrs = os.path.join(td_csv, "ifrs.csv")
            cnt_csv = export_journal_csv(ent_wb, "Jurnal_Umum", p_ifrs, country_code="US")
            self.assertGreater(cnt_csv, 0)
            with open(p_ifrs, encoding="utf-8") as cf:
                csv_txt = cf.read()
            hdr_line = csv_txt.splitlines()[0].strip()
            self.assertIn("US GAAP", csv_txt)
            self.assertTrue(hdr_line.startswith("DATE,VOUCHER_NO,"))

        ab_intl = AccountingBizDialog(ent_wb, "Jurnal_Umum", w, country_code="INTL")
        self.assertEqual(ab_intl.cmb_country.count(), 44)  # INTL + 43 countries
        self.assertEqual(ab_intl._country_code(), "INTL")
        picked_std: list[str] = []
        ab_intl.countryStandardChanged.connect(picked_std.append)
        idx_de = ab_intl.cmb_country.findData("DE")
        ab_intl.cmb_country.setCurrentIndex(idx_de)
        self.assertEqual(picked_std, ["DE"])
        self.assertIn("EUR", ab_intl.lbl_tax_out.text())
        self.assertIn("DATEV", ab_intl.b_exp_csv.text())
        ab_intl.close()

        # 6. Pre-launch security, recipe, re-entrancy, and windowed dialog sizing audit checks
        with self.assertRaises(ValueError):
            run_sql_on_workbook(ent_wb, "ATTACH DATABASE 'evil.db' AS x")
        with self.assertRaises(ValueError):
            run_sql_on_workbook(ent_wb, "SELECT 1; DROP TABLE Jurnal_Umum")
        with self.assertRaises(ValueError):
            import_rest_api_to_sheet(ent_wb, url="http://169.254.169.254/latest/meta-data/")
        with self.assertRaises(ValueError):
            import_rest_api_to_sheet(ent_wb, url="file:///C:/Windows/System32/drivers/etc/hosts")

        from engine.mcp_client import _http_jsonrpc
        with self.assertRaises(ValueError):
            _http_jsonrpc("file:///tmp/x", {"jsonrpc": "2.0", "id": 1, "method": "ping"})

        # Non-materialized MCP SQL must NOT mark model dirty or mutate sheets
        clean_wb = WorkbookModel.create_blank()
        clean_wb.set_cell("Sheet1", "A1", "Item")
        clean_wb.set_cell("Sheet1", "B1", "Qty")
        clean_wb.set_cell("Sheet1", "A2", "Pen")
        clean_wb.set_cell("Sheet1", "B2", 5)
        clean_wb.is_dirty = False
        sql_clean = mcp_call_tool({"transport": "builtin"}, "run_sql_query", {"sql": 'SELECT Item FROM "Sheet1"'}, builtin_model=clean_wb)
        self.assertFalse(sql_clean.get("isError"))
        self.assertFalse(clean_wb.is_dirty)

        # Recipe find_replace argument order fix
        from engine.recipe_engine import run_recipe
        rec_wb = WorkbookModel.create_blank()
        rec_wb.set_cell("Sheet1", "A1", "Note")
        rec_wb.set_cell("Sheet1", "A2", "OLD_TAG")
        run_recipe(rec_wb, "Sheet1", [{"op": "find_replace", "params": {"find": "OLD_TAG", "replace": "NEW_TAG"}}])
        self.assertEqual(rec_wb.cells[("Sheet1", "A2")].raw, "NEW_TAG")

        # Category filter in EN/FR/ZH must NOT collapse to 0 items
        for lang_k in ("en", "fr", "zh", "id"):
            w._apply_language(lang_k)
            w.task_pane.cmb_category.setCurrentIndex(0)
            self.assertGreater(w.task_pane.list_intents.count(), 20, f"Empty category list in {lang_k}")
        w._apply_language("id")

        # Windowed 1024x680 dialog minimum width & contrast checks
        from gui.excel_tools import (
            CleanStandardizeDialog, ExcelOptionsDialog, McpHubDialog, ReconcileSheetsDialog, StatsStudioDialog, WorkbookAuditDialog
        )
        from gui.sheet_and_status import FileBackstageDialog
        for d in (
            AccountingBizDialog(ent_wb, "Jurnal_Umum", w),
            WorkbookAuditDialog(ent_wb, "Jurnal_Umum", w),
            McpHubDialog(ent_wb, w),
            StatsStudioDialog(ent_wb, "Jurnal_Umum", 1, w),
            ReconcileSheetsDialog(ent_wb, "Jurnal_Umum", w),
            CleanStandardizeDialog(ent_wb, "Jurnal_Umum", 1, w),
            ExcelOptionsDialog({"theme": "obsidian_pro", "icon_pack": "fluent_2024"}, w),
            FileBackstageDialog("sample_model.xlsx", [], w, "obsidian_pro"),
        ):
            self.assertLessEqual(d.minimumSizeHint().width(), 1024, f"{d.__class__.__name__} minWidth too wide: {d.minimumSizeHint().width()}")
            d.close()

        from gui.excel_styles import build_excel_qss
        qss_nord = build_excel_qss("midnight_nord")
        self.assertIn("color: #0B1215;", qss_nord)
        w.close()

    def test_ultra_advanced_lambda_arrays_pivot2d_flashfill_solver_validation(self):
        from engine.data_engine import auto_create_pivot_sheet, flash_fill_column
        from engine.mcp_server import AutoXsheetMCPServer
        from engine.whatif_engine import run_scenario_comparison, solve_constrained_model
        from engine.workbook_analyzer import WorkbookModel

        wb = WorkbookModel.create_blank()
        sh = wb.sheets[0]

        # 1. LAMBDA, ISOMITTED, MAP, REDUCE, SCAN, BYROW, BYCOL, MAKEARRAY, GROUPBY, PIVOTBY, SORTBY, TRANSPOSE, EXPAND
        wb.set_cell(sh, "A1", "Cat")
        wb.set_cell(sh, "B1", "Region")
        wb.set_cell(sh, "C1", "Amt")
        wb.set_cell(sh, "D1", "Tax")
        data = [("A", "East", 10, 1), ("B", "East", 20, 2), ("A", "West", 30, 3), ("B", "West", 40, 4)]
        for i, (cat, reg, amt, tx) in enumerate(data, start=2):
            wb.set_cell(sh, f"A{i}", cat)
            wb.set_cell(sh, f"B{i}", reg)
            wb.set_cell(sh, f"C{i}", amt)
            wb.set_cell(sh, f"D{i}", tx)

        wb.set_cell(sh, "F1", "=LAMBDA(x, y, x + IF(ISOMITTED(y), 5, y))(10)")
        wb.set_cell(sh, "F2", "=LET(dbl, LAMBDA(k, k*2), dbl(21))")
        wb.set_defined_name("TRIPLE", "=LAMBDA(n, n*3)")
        wb.set_cell(sh, "F3", "=TRIPLE(7)")
        wb.set_cell(sh, "F4", "=REDUCE(0, C2:C5, LAMBDA(a, b, a+b))")
        wb.set_cell(sh, "G1", "=MAP(C2:C5, LAMBDA(v, v*2))")
        wb.set_cell(sh, "H1", "=SCAN(0, C2:C5, LAMBDA(a, b, a+b))")
        wb.set_cell(sh, "I1", "=BYROW(C2:D5, LAMBDA(r, SUM(r)))")
        wb.set_cell(sh, "J1", "=MAKEARRAY(2, 2, LAMBDA(r, c, r*10+c))")
        wb.set_cell(sh, "L1", "=SORTBY(A2:C5, C2:C5, -1)")
        wb.set_cell(sh, "O1", "=TRANSPOSE(A1:B2)")
        wb.set_cell(sh, "Q1", '=GROUPBY(A2:A5, C2:C5, "SUM")')
        wb.set_cell(sh, "S1", '=PIVOTBY(A2:A5, B2:B5, C2:C5, "SUM")')
        wb.set_cell(sh, "X1", "=RANDBETWEEN(10, 20)")
        wb.set_cell(sh, "Y1", "=RANDARRAY(2, 2, 1, 5, TRUE)")
        wb.set_cell(sh, "Z1", "=EXPAND(C2:C3, 3, 2, 9)")

        self.assertEqual(wb.cells[(sh, "F1")].cached_value, 15)
        self.assertEqual(wb.cells[(sh, "F2")].cached_value, 42)
        self.assertEqual(wb.cells[(sh, "F3")].cached_value, 21)
        self.assertEqual(wb.cells[(sh, "F4")].cached_value, 100)
        self.assertEqual(wb.cells[(sh, "G2")].cached_value, 40)
        self.assertEqual(wb.cells[(sh, "H4")].cached_value, 100)
        self.assertEqual(wb.cells[(sh, "I1")].cached_value, 11)
        self.assertEqual(wb.cells[(sh, "J2")].cached_value, 21)
        self.assertEqual(wb.cells[(sh, "L1")].cached_value, "B")
        self.assertEqual(wb.cells[(sh, "O2")].cached_value, "Region")
        self.assertEqual(wb.cells[(sh, "R1")].cached_value, 40)  # A SUM = 10+30
        self.assertEqual(wb.cells[(sh, "V2")].cached_value, 40)  # A Total across East+West
        self.assertTrue(10 <= wb.cells[(sh, "X1")].cached_value <= 20)
        self.assertEqual(wb.cells[(sh, "AA3")].cached_value, 9)

        # 2. Precedents/Dependents graph + Multi-column intersection filter + Strict Data Validation
        self.assertIn("C2", wb.get_precedents(sh, "F4"))
        self.assertIn("F4", wb.get_dependents(sh, "C2"))

        wb.apply_column_filter(sh, 1, {"A"})
        wb.apply_column_filter(sh, 2, {"West"})
        self.assertEqual(wb.hidden_rows[sh], {2, 3, 5})
        wb.clear_filters(sh)
        self.assertNotIn(sh, wb.hidden_rows)

        wb.set_validation_rule(sh, ["C2"], {"type": "whole", "operator": "between", "formula1": "1", "formula2": "50"})
        self.assertFalse(wb.validate_cell_value(sh, "C2", "99")[0])
        self.assertTrue(wb.validate_cell_value(sh, "C2", "25")[0])

        # 3. 2D Cross-Tab Matrix Pivot + Flash Fill
        piv = auto_create_pivot_sheet(wb, sh, 1, 3, "SUM", col_field=2)
        self.assertEqual(wb.cells[(piv, "A2")].cached_value, "A")
        self.assertEqual(wb.cells[(piv, "D2")].cached_value, 40)  # Grand total for Cat A

        ff_wb = WorkbookModel.create_blank()
        fsh = ff_wb.sheets[0]
        ff_wb.set_cell(fsh, "A1", "Name")
        ff_wb.set_cell(fsh, "B1", "Initials")
        for r, nm in enumerate(["Alice Smith", "Bob Jones", "Carol White"], 2):
            ff_wb.set_cell(fsh, f"A{r}", nm)
        ff_wb.set_cell(fsh, "B2", "AS")
        filled, _desc = flash_fill_column(ff_wb, fsh, 2)
        self.assertEqual(filled, 2)
        self.assertEqual(ff_wb.cells[(fsh, "B3")].raw, "BJ")
        self.assertEqual(ff_wb.cells[(fsh, "B4")].raw, "CW")

        # 4. Constrained Solver & Scenario Manager + MCP chi_square
        swb = WorkbookModel.create_blank()
        ssh = swb.sheets[0]
        swb.set_cell(ssh, "A1", "Qty")
        swb.set_cell(ssh, "B1", 10)
        swb.set_cell(ssh, "C1", "=B1*5")
        sol = solve_constrained_model(
            swb, ssh, "C1", "max",
            [{"sheet": ssh, "coord": "B1", "low": 0, "high": 50}],
            [{"sheet": ssh, "coord": "C1", "op": "<=", "rhs": 120}],
        )
        self.assertTrue(sol.feasible)
        self.assertAlmostEqual(sol.objective_value, 120.0, delta=0.5)
        sc_sh, _ = run_scenario_comparison(
            swb,
            [{"name": "Low", "inputs": {(ssh, "B1"): 4}}, {"name": "High", "inputs": {(ssh, "B1"): 20}}],
            [(ssh, "C1")],
        )
        self.assertEqual(swb.cells[(sc_sh, "B2")].cached_value, 20)
        self.assertEqual(swb.cells[(sc_sh, "C2")].cached_value, 100)

        chi_wb = WorkbookModel.create_blank()
        chi_wb.set_cell("Sheet1", "A1", "G1"); chi_wb.set_cell("Sheet1", "B1", "G2")
        chi_wb.set_cell("Sheet1", "A2", 30); chi_wb.set_cell("Sheet1", "B2", 10)
        chi_wb.set_cell("Sheet1", "A3", 10); chi_wb.set_cell("Sheet1", "B3", 30)
        chi_srv = AutoXsheetMCPServer(model=chi_wb)
        chi_rpc = chi_srv.handle_request({
            "jsonrpc": "2.0", "id": 99, "method": "tools/call",
            "params": {"name": "run_spss_eviews", "arguments": {"analysis": "chi_square", "sheet": "Sheet1"}},
        })
        self.assertIn("20.0", chi_rpc["result"]["content"][0]["text"])

        # 5. Offscreen GUI smoke for EvaluateFormulaDialog, DataValidationDialog, SolverAndScenarioDialog
        os.environ["QT_QPA_PLATFORM"] = "offscreen"
        from PySide6.QtWidgets import QApplication
        from gui.excel_tools import DataValidationDialog, EvaluateFormulaDialog, SolverAndScenarioDialog
        QApplication.instance() or QApplication([])
        for d in (
            DataValidationDialog(wb, sh, ["C2"]),
            EvaluateFormulaDialog(wb, sh, "F4"),
            SolverAndScenarioDialog(swb, ssh, "C1"),
        ):
            d.close()


if __name__ == "__main__":
    unittest.main()
