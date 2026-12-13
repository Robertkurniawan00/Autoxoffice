"""
Multilingual Internationalization & Plain-Language Formula Translator.
Supports:
- Indonesian ('id')
- English ('en')
- Chinese Simplified ('zh')
- French ('fr')
Zero emojis.
"""

from __future__ import annotations
from typing import Callable, Dict, Optional
from .formula_parser import ASTNode, BinaryOpNode, FuncCallNode, LiteralNode, RefNode, UnaryOpNode

SUPPORTED_LANGUAGES = [
    ("id", "ID - Indonesia"),
    ("en", "EN - English"),
    ("zh", "ZH - 简体中文"),
    ("fr", "FR - Français"),
]

UI_STRINGS: Dict[str, Dict[str, str]] = {
    "id": {
        "file": "File",
        "home": "Home",
        "insert": "Insert",
        "draw": "Draw",
        "page_layout": "Page Layout",
        "formulas": "Formulas",
        "data": "Data",
        "review": "Review",
        "view": "View",
        "help": "Help",
        "automate": "Automate",
        "search_ph": "Cari perintah atau ketik tujuan rumus...",
        "auto_off": "AutoSave: Off",
        "auto_on": "AutoSave: On",
        "collapse_rib": "Ringkas ^",
        "expand_rib": "Tampilkan v",
        "panel_toggle": "Asisten",
        "fullscreen": "Layar Penuh (F11)",
        "pane_title": "Asisten Rumus & AI",
        "active_cell": "Sel Aktif",
        "tab_auto": "Otomatis",
        "tab_ai": "AI Assistant",
        "tab_audit": "Bedah Sel",
        "tab_export": "Export",
        "ready": "Siap",
        "sheet_hint": "Klik kanan tab sheet untuk Ganti Nama / Hapus",
        "view_normal": "Normal",
        "view_audit": "Audit",
        "view_formulas": "Rumus",
        "formula_ph": "Nilai sel atau klik fx / Panel Asisten untuk rumus otomatis...",
        "formula_empty": "Sel kosong - pilih saran rumus otomatis di kanan atau klik fx",
        "meaning_prefix": "Arti",
        "input_label": "Input/Teks",
        "insert_cell_btn": "Sisipkan ke Sel Aktif",
        "fill_rows_btn": "+ Isi Semua Baris",
        "batch_group": "Automasi Tabel 1-Klik",
        "nlp_group": "Ketik Keinginan Anda (Bahasa Sehari-hari)",
        "suggest_group": "Saran Rumus Otomatis untuk Sel Ini",
        "suggest_empty": "Belum ada pola tabel otomatis di sekitar sel ini. Ketik tujuan di bawah atau tanya AI Assistant.",
        "params_group": "Isi Parameter (Klik Pick lalu klik sel di sheet)",
        "btn_total_row": "+ Baris Total",
        "btn_anti_err": "Anti-Error",
        "btn_tidy": "Rapikan",
        "intent_ph": "Contoh: 'kalikan qty dan harga', 'jika vip diskon 10%'...",
        "cat_all": "Semua",
        "chip_ex_1": "kalikan qty && harga",
        "chip_ex_2": "jika vip diskon 10%",
        "chip_ex_3": "total jika vip",
        "ai_cfg_btn": "Atur",
        "ai_done_btn": "Selesai",
        "ai_ollama_btn": "Ollama",
        "ai_api_btn": "Atur API...",
        "ai_edit_btn": "Edit...",
        "ai_clear": "Clear",
        "ai_ph": "Tanya AI gratis (misal: 'ringkas sheet ini', 'jika tier vip diskon 10%', 'cek error')...",
        "ai_send": "Kirim",
        "ai_apply": "Terapkan Rumus",
        "ai_apply_fill": "+ Isi Kolom",
        "ai_exec": "Jalankan Aksi",
        "audit_in_grp": "Rumus yang Dibedah (Otomatis dari Sel Aktif / Tempel Manual)",
        "audit_human_grp": "Penjelasan Bahasa Manusia",
        "audit_steps_grp": "Bedah Langkah demi Langkah (Luar -> Dalam)",
        "audit_deps_grp": "Ketergantungan Sel (Double-click untuk lompat)",
        "audit_code_grp": "Konversi Kode (Python / JS / TS / SQL / C# / VBA)",
        "rules_grp": "Pola Aturan Bisnis Unik (Klik untuk lompat ke sel)",
        "export_grp": "Export Blueprint && Kode Multi-Bahasa",
        "btn_copy": "Salin",
        "btn_save": "Simpan...",
        "sug_apply_all": "Terapkan ke Semua Baris",
        "sug_insert": "Sisipkan",
        "sug_fill_col": "+ Isi Baris Tabel",
        "grp_clipboard": "Papan Klip",
        "grp_font": "Huruf",
        "grp_alignment": "Perataan",
        "grp_number": "Angka",
        "grp_styles": "Gaya Tabel",
        "grp_cells": "Sel",
        "grp_editing": "Penyuntingan",
        "grp_core": "Core Tabel",
        "grp_plugins": "Plugin & Add-in Opsional",
        "grp_addins": "Add-ins & AI",
    },
    "en": {
        "file": "File",
        "home": "Home",
        "insert": "Insert",
        "draw": "Draw",
        "page_layout": "Page Layout",
        "formulas": "Formulas",
        "data": "Data",
        "review": "Review",
        "view": "View",
        "help": "Help",
        "automate": "Automate",
        "search_ph": "Search commands or describe a formula goal...",
        "auto_off": "AutoSave: Off",
        "auto_on": "AutoSave: On",
        "collapse_rib": "Collapse ^",
        "expand_rib": "Show v",
        "panel_toggle": "Assistant",
        "fullscreen": "Full Screen (F11)",
        "pane_title": "Formula & AI Assistant",
        "active_cell": "Active Cell",
        "tab_auto": "Automate",
        "tab_ai": "AI Assistant",
        "tab_audit": "Inspect",
        "tab_export": "Export",
        "ready": "Ready",
        "sheet_hint": "Right-click sheet tab to Rename / Delete",
        "view_normal": "Normal",
        "view_audit": "Audit",
        "view_formulas": "Formulas",
        "formula_ph": "Cell value or click fx / Assistant Panel for zero-memorization formula...",
        "formula_empty": "Empty cell - pick a 1-click suggestion on the right or click fx",
        "meaning_prefix": "Meaning",
        "input_label": "Input/Text",
        "insert_cell_btn": "Insert into Active Cell",
        "fill_rows_btn": "+ Fill All Rows",
        "batch_group": "1-Click Table Automation",
        "nlp_group": "Describe Your Goal (Plain Language)",
        "suggest_group": "Smart Formula Suggestions for This Cell",
        "suggest_empty": "No automatic table pattern around this cell yet. Type a goal below or ask AI Assistant.",
        "params_group": "Parameters (Click Pick then select cells on grid)",
        "btn_total_row": "+ Total Row",
        "btn_anti_err": "Anti-Error",
        "btn_tidy": "Format Table",
        "intent_ph": "Example: 'multiply qty and price', 'if vip 10% discount'...",
        "cat_all": "All",
        "chip_ex_1": "multiply qty * price",
        "chip_ex_2": "if vip 10% discount",
        "chip_ex_3": "sum total if vip",
        "ai_cfg_btn": "Setup",
        "ai_done_btn": "Done",
        "ai_ollama_btn": "Ollama",
        "ai_api_btn": "API Keys...",
        "ai_edit_btn": "Edit...",
        "ai_clear": "Clear",
        "ai_ph": "Ask free AI (e.g. 'summarize this sheet', 'if tier vip 10% discount', 'find errors')...",
        "ai_send": "Send",
        "ai_apply": "Apply Formula",
        "ai_apply_fill": "+ Fill Column",
        "ai_exec": "Run Action",
        "audit_in_grp": "Formula to Inspect (Auto from Active Cell / Paste Manual)",
        "audit_human_grp": "Plain-Language Formula Explanation",
        "audit_steps_grp": "Step-by-Step Breakdown (Outer -> Inner)",
        "audit_deps_grp": "Cell Dependencies (Double-click to jump)",
        "audit_code_grp": "Code Transpiler (Python / JS / TS / SQL / C# / VBA)",
        "rules_grp": "Detected Business Rules (Click to jump to cell)",
        "export_grp": "Export Blueprint && Multi-Language Code",
        "btn_copy": "Copy",
        "btn_save": "Save...",
        "sug_apply_all": "Apply to All Rows",
        "sug_insert": "Insert",
        "sug_fill_col": "+ Fill Column",
        "grp_clipboard": "Clipboard",
        "grp_font": "Font",
        "grp_alignment": "Alignment",
        "grp_number": "Number",
        "grp_styles": "Styles",
        "grp_cells": "Cells",
        "grp_editing": "Editing",
        "grp_core": "Core Table",
        "grp_plugins": "Optional Plugins & Add-ins",
        "grp_addins": "Add-ins & AI",
    },
    "zh": {
        "file": "文件",
        "home": "开始",
        "insert": "插入",
        "draw": "绘图",
        "page_layout": "页面布局",
        "formulas": "公式",
        "data": "数据",
        "review": "审阅",
        "view": "视图",
        "help": "帮助",
        "automate": "自动化",
        "search_ph": "搜索功能或输入公式需求...",
        "auto_off": "自动保存: 关",
        "auto_on": "自动保存: 开",
        "collapse_rib": "收起 ^",
        "expand_rib": "展开 v",
        "panel_toggle": "智能助手",
        "fullscreen": "全屏模式 (F11)",
        "pane_title": "公式与 AI 助手",
        "active_cell": "当前单元格",
        "tab_auto": "自动公式",
        "tab_ai": "AI 助手",
        "tab_audit": "公式解析",
        "tab_export": "代码导出",
        "ready": "就绪",
        "sheet_hint": "右键点击工作表标签可重命名 / 删除",
        "view_normal": "普通",
        "view_audit": "审计",
        "view_formulas": "公式",
        "formula_ph": "输入值或点击 fx / 右侧助手自动生成公式...",
        "formula_empty": "空单元格 - 在右侧选择一键公式建议或点击 fx",
        "meaning_prefix": "含义",
        "input_label": "输入/文本",
        "insert_cell_btn": "插入当前单元格",
        "fill_rows_btn": "+ 填充整列",
        "batch_group": "一键表格自动化",
        "nlp_group": "用自然语言描述需求",
        "suggest_group": "当前单元格智能公式推荐",
        "suggest_empty": "当前单元格周围暂无自动模式，可在下方输入需求或询问 AI 助手。",
        "params_group": "填写参数（点击选区按钮直接在表格选择）",
        "btn_total_row": "+ 汇总行",
        "btn_anti_err": "防错保护",
        "btn_tidy": "一键美化",
        "intent_ph": "例如：'数量乘以单价'、'VIP 折扣 10%'...",
        "cat_all": "全部",
        "chip_ex_1": "数量 * 单价",
        "chip_ex_2": "VIP 折扣 10%",
        "chip_ex_3": "按 VIP 求和",
        "ai_cfg_btn": "设置",
        "ai_done_btn": "完成",
        "ai_ollama_btn": "Ollama",
        "ai_api_btn": "API 密钥...",
        "ai_edit_btn": "编辑...",
        "ai_clear": "清空",
        "ai_ph": "免费 AI 问答（例如：'汇总当前工作表'、'查找错误'）...",
        "ai_send": "发送",
        "ai_apply": "应用公式",
        "ai_apply_fill": "+ 填充整列",
        "ai_exec": "执行操作",
        "audit_in_grp": "解析公式（自动读取当前单元格或手动粘贴）",
        "audit_human_grp": "通俗语言解释（无需死记语法）",
        "audit_steps_grp": "分步拆解（由外向内）",
        "audit_deps_grp": "单元格依赖关系（双击跳转）",
        "audit_code_grp": "多语言代码转换 (Python / JS / TS / SQL / C# / VBA)",
        "rules_grp": "识别到的业务规则（点击跳转单元格）",
        "export_grp": "导出蓝图与多语言代码",
        "btn_copy": "复制",
        "btn_save": "保存...",
        "sug_apply_all": "应用到所有行",
        "sug_insert": "插入公式",
        "sug_fill_col": "+ 填充整列",
        "grp_clipboard": "剪贴板",
        "grp_font": "字体",
        "grp_alignment": "对齐方式",
        "grp_number": "数字",
        "grp_styles": "样式",
        "grp_cells": "单元格",
        "grp_editing": "编辑",
        "grp_core": "核心表格处理",
        "grp_plugins": "可选插件与扩展",
        "grp_addins": "加载项与 AI",
    },
    "fr": {
        "file": "Fichier",
        "home": "Accueil",
        "insert": "Insertion",
        "draw": "Dessin",
        "page_layout": "Mise en page",
        "formulas": "Formules",
        "data": "Données",
        "review": "Révision",
        "view": "Affichage",
        "help": "Aide",
        "automate": "Automatiser",
        "search_ph": "Rechercher ou décrire un calcul...",
        "auto_off": "Enreg. auto : Dés.",
        "auto_on": "Enreg. auto : Act.",
        "collapse_rib": "Réduire ^",
        "expand_rib": "Afficher v",
        "panel_toggle": "Assistant",
        "fullscreen": "Plein Écran (F11)",
        "pane_title": "Assistant Formules & IA",
        "active_cell": "Cellule Active",
        "tab_auto": "Automatique",
        "tab_ai": "Assistant IA",
        "tab_audit": "Analyser",
        "tab_export": "Exporter",
        "ready": "Prêt",
        "sheet_hint": "Clic droit sur l'onglet pour Renommer / Supprimer",
        "view_normal": "Normal",
        "view_audit": "Audit",
        "view_formulas": "Formules",
        "formula_ph": "Valeur ou cliquez sur fx / Assistant pour formule automatique...",
        "formula_empty": "Cellule vide - choisissez une suggestion à droite ou cliquez sur fx",
        "meaning_prefix": "Sens",
        "input_label": "Entrée/Texte",
        "insert_cell_btn": "Insérer dans la cellule",
        "fill_rows_btn": "+ Remplir la colonne",
        "batch_group": "Automatisation Tableau 1-Clic",
        "nlp_group": "Décrivez votre objectif en langage clair",
        "suggest_group": "Suggestions intelligentes pour cette cellule",
        "suggest_empty": "Aucun motif automatique détecté ici. Saisissez un objectif ci-dessous ou demandez à l'IA.",
        "params_group": "Paramètres (Cliquez sur Pick puis sur la grille)",
        "btn_total_row": "+ Ligne Total",
        "btn_anti_err": "Anti-Erreur",
        "btn_tidy": "Mettre en forme",
        "intent_ph": "Ex : 'multiplier quantité et prix', 'si vip remise 10%'...",
        "cat_all": "Tout",
        "chip_ex_1": "qté * prix unitaire",
        "chip_ex_2": "si vip remise 10%",
        "chip_ex_3": "somme totale si vip",
        "ai_cfg_btn": "Régler",
        "ai_done_btn": "Terminer",
        "ai_ollama_btn": "Ollama",
        "ai_api_btn": "Clés API...",
        "ai_edit_btn": "Éditer...",
        "ai_clear": "Effacer",
        "ai_ph": "Demander à l'IA gratuite (ex: 'résumer la feuille', 'trouver les erreurs')...",
        "ai_send": "Envoyer",
        "ai_apply": "Appliquer Formule",
        "ai_apply_fill": "+ Remplir Colonne",
        "ai_exec": "Exécuter",
        "audit_in_grp": "Formule analysée (Cellule active ou collage manuel)",
        "audit_human_grp": "Explication en langage humain",
        "audit_steps_grp": "Décomposition étape par étape",
        "audit_deps_grp": "Dépendances (Double-clic pour ouvrir)",
        "audit_code_grp": "Conversion de code (Python / JS / TS / SQL / C# / VBA)",
        "rules_grp": "Règles métier détectées (Cliquez pour localiser)",
        "export_grp": "Exporter le plan & le code multi-langage",
        "btn_copy": "Copier",
        "btn_save": "Enregistrer...",
        "sug_apply_all": "Appliquer à toutes les lignes",
        "sug_insert": "Insérer",
        "sug_fill_col": "+ Remplir colonne",
        "grp_clipboard": "Presse-papiers",
        "grp_font": "Police",
        "grp_alignment": "Alignement",
        "grp_number": "Nombre",
        "grp_styles": "Styles",
        "grp_cells": "Cellules",
        "grp_editing": "Édition",
        "grp_core": "Tableau Core",
        "grp_plugins": "Extensions & Modules Optionnels",
        "grp_addins": "Compléments & IA",
    },
}


def tr(lang: str, key: str) -> str:
    table = UI_STRINGS.get(lang, UI_STRINGS["id"])
    return table.get(key, UI_STRINGS["en"].get(key, key))


RefResolver = Callable[[Optional[str], str], str]


def _default_resolver(sheet: Optional[str], ref: str) -> str:
    return f"[{sheet}!{ref}]" if sheet else f"[{ref}]"


def _op_word(op: str, lang: str) -> str:
    maps = {
        "id": {"=": "sama dengan", "<>": "tidak sama dengan", ">": "lebih besar dari", "<": "lebih kecil dari", ">=": "lebih besar/sama dengan", "<=": "lebih kecil/sama dengan", "+": "+", "-": "-", "*": "×", "/": "÷", "^": "pangkat", "&": "digabung dengan"},
        "en": {"=": "equals", "<>": "not equal to", ">": "is greater than", "<": "is less than", ">=": "is at least", "<=": "is at most", "+": "+", "-": "-", "*": "×", "/": "÷", "^": "to the power of", "&": "joined with"},
        "zh": {"=": "等于", "<>": "不等于", ">": "大于", "<": "小于", ">=": "大于等于", "<=": "小于等于", "+": "+", "-": "-", "*": "×", "/": "÷", "^": "次方", "&": "连接"},
        "fr": {"=": "est égal à", "<>": "est différent de", ">": "est supérieur à", "<": "est inférieur à", ">=": "est supérieur ou égal à", "<=": "est inférieur ou égal à", "+": "+", "-": "-", "*": "×", "/": "÷", "^": "puissance", "&": "concaténé avec"},
    }
    return maps.get(lang, maps["en"]).get(op, op)


def explain_ast_lang(node: ASTNode, lang: str = "id", resolve_ref: RefResolver = _default_resolver) -> str:
    """Translates a parsed Excel AST into readable English, Indonesian, Chinese, or French."""
    if lang == "id":
        from .formula_kb import explain_ast_id
        return explain_ast_id(node, resolve_ref)

    if isinstance(node, LiteralNode):
        if node.kind == "string":
            return f'"{node.value}"'
        if node.kind == "bool":
            if lang == "zh":
                return "真 (TRUE)" if node.value == "TRUE" else "假 (FALSE)"
            if lang == "fr":
                return "VRAI" if node.value == "TRUE" else "FAUX"
            return node.value
        return node.value

    if isinstance(node, RefNode):
        return resolve_ref(node.sheet, node.ref)

    if isinstance(node, UnaryOpNode):
        inner = explain_ast_lang(node.operand, lang, resolve_ref)
        return f"{inner}%" if node.op == "%" else f"({node.op}{inner})"

    if isinstance(node, BinaryOpNode):
        l = explain_ast_lang(node.left, lang, resolve_ref)
        r = explain_ast_lang(node.right, lang, resolve_ref)
        return f"({l} {_op_word(node.op, lang)} {r})"

    if isinstance(node, FuncCallNode):
        fn = node.name.upper()
        a = [explain_ast_lang(arg, lang, resolve_ref) for arg in node.args]

        if lang == "en":
            if fn == "IF" and len(a) >= 2:
                return f"IF {a[0]}, THEN {a[1]}, OTHERWISE {a[2] if len(a) > 2 else 'empty'}"
            if fn == "IFS":
                return "Multi-check: " + "; ".join(f"if {a[i]} → {a[i+1]}" for i in range(0, len(a) - 1, 2))
            if fn == "AND":
                return "ALL conditions hold (" + " AND ".join(a) + ")"
            if fn == "OR":
                return "ANY condition holds (" + " OR ".join(a) + ")"
            if fn == "NOT" and a:
                return f"NOT ({a[0]})"
            if fn == "IFERROR" and len(a) >= 2:
                return f"Evaluate {a[0]}; if ERROR return {a[1]}"
            if fn == "XLOOKUP" and len(a) >= 3:
                nf = f", else {a[3]}" if len(a) > 3 else ""
                return f"Look up {a[0]} in {a[1]} and return matching {a[2]}{nf}"
            if fn == "VLOOKUP" and len(a) >= 3:
                return f"Find {a[0]} in first column of {a[1]}, return column #{a[2]}"
            if fn == "SUM":
                return f"Sum of ({', '.join(a)})"
            if fn == "SUMIF" and len(a) >= 2:
                tgt = a[2] if len(a) > 2 else a[0]
                return f"Sum {tgt} where {a[0]} matches {a[1]}"
            if fn == "COUNTIF" and len(a) >= 2:
                return f"Count cells in {a[0]} matching {a[1]}"
            if fn == "AVERAGE":
                return f"Average of ({', '.join(a)})"
            if fn == "ROUND" and len(a) >= 2:
                return f"Round {a[0]} to {a[1]} decimal places"
            if fn == "PMT" and len(a) >= 3:
                return f"Loan payment (rate={a[0]}, periods={a[1]}, principal={a[2]})"
            return f"{fn}({', '.join(a)})"

        if lang == "zh":
            if fn == "IF" and len(a) >= 2:
                return f"如果 {a[0]}，则 {a[1]}，否则 {a[2] if len(a) > 2 else '空'}"
            if fn == "IFS":
                return "多条件判断：" + "；".join(f"若 {a[i]} → {a[i+1]}" for i in range(0, len(a) - 1, 2))
            if fn == "AND":
                return "同时满足 (" + " 且 ".join(a) + ")"
            if fn == "OR":
                return "满足任意一项 (" + " 或 ".join(a) + ")"
            if fn == "NOT" and a:
                return f"非 ({a[0]})"
            if fn == "IFERROR" and len(a) >= 2:
                return f"计算 {a[0]}；若出错则返回 {a[1]}"
            if fn == "XLOOKUP" and len(a) >= 3:
                nf = f"，未找到则返回 {a[3]}" if len(a) > 3 else ""
                return f"在 {a[1]} 中查找 {a[0]}，返回对应的 {a[2]}{nf}"
            if fn == "SUM":
                return f"求和 ({', '.join(a)})"
            if fn == "SUMIF" and len(a) >= 2:
                tgt = a[2] if len(a) > 2 else a[0]
                return f"当 {a[0]} 符合 {a[1]} 时对 {tgt} 求和"
            if fn == "COUNTIF" and len(a) >= 2:
                return f"统计 {a[0]} 中符合 {a[1]} 的个数"
            if fn == "AVERAGE":
                return f"平均值 ({', '.join(a)})"
            if fn == "ROUND" and len(a) >= 2:
                return f"将 {a[0]} 四舍五入保留 {a[1]} 位小数"
            if fn == "PMT" and len(a) >= 3:
                return f"计算每期还款额（利率={a[0]}，期数={a[1]}，本金={a[2]}）"
            return f"{fn}({', '.join(a)})"

        if lang == "fr":
            if fn == "IF" and len(a) >= 2:
                return f"SI {a[0]}, ALORS {a[1]}, SINON {a[2] if len(a) > 2 else 'vide'}"
            if fn == "IFS":
                return "Conditions multiples : " + " ; ".join(f"si {a[i]} → {a[i+1]}" for i in range(0, len(a) - 1, 2))
            if fn == "AND":
                return "TOUTES les conditions sont vraies (" + " ET ".join(a) + ")"
            if fn == "OR":
                return "AU MOINS UNE condition est vraie (" + " OU ".join(a) + ")"
            if fn == "NOT" and a:
                return f"NON ({a[0]})"
            if fn == "IFERROR" and len(a) >= 2:
                return f"Calculer {a[0]} ; si ERREUR renvoyer {a[1]}"
            if fn == "XLOOKUP" and len(a) >= 3:
                nf = f", sinon {a[3]}" if len(a) > 3 else ""
                return f"Rechercher {a[0]} dans {a[1]} et renvoyer {a[2]}{nf}"
            if fn == "SUM":
                return f"Somme de ({', '.join(a)})"
            if fn == "SUMIF" and len(a) >= 2:
                tgt = a[2] if len(a) > 2 else a[0]
                return f"Additionner {tgt} où {a[0]} correspond à {a[1]}"
            if fn == "COUNTIF" and len(a) >= 2:
                return f"Compter dans {a[0]} ce qui correspond à {a[1]}"
            if fn == "AVERAGE":
                return f"Moyenne de ({', '.join(a)})"
            if fn == "ROUND" and len(a) >= 2:
                return f"Arrondir {a[0]} à {a[1]} décimales"
            if fn == "PMT" and len(a) >= 3:
                return f"Mensualité de prêt (taux={a[0]}, durée={a[1]}, capital={a[2]})"
            return f"{fn}({', '.join(a)})"

    return str(node)
