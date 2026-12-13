"""
AutoXword Automation Recipes & Find-and-Replace Engine.
Supports persistent custom JSON recipes + one-click document cleanup, TOC refresh,
executive summary callout injection, and document comparison.
"""

from __future__ import annotations
from dataclasses import dataclass, asdict
import difflib
import html as _html
import json
import os
import re
from typing import Any, Dict, List

from .doc_audit import auto_fix_document_issues
from .doc_model import WordDocumentModel, extract_body_inner_html
from .portable_config import get_portable_base_dir


@dataclass
class DocRecipe:
    id: str
    name: str
    description: str
    steps: List[Dict[str, Any]]
    builtin: bool = False


BUILTIN_RECIPES: List[DocRecipe] = [
    DocRecipe(
        id="polish_clean_audit",
        name="Polish Typography & Clean Spacing",
        description="Normalize double spaces, verify primary heading hierarchy, and refresh clean Word formatting.",
        steps=[{"op": "autofix"}],
        builtin=True,
    ),
    DocRecipe(
        id="insert_exec_toc",
        name="Refresh Table of Contents Banner",
        description="Scans H1–H3 headings and inserts/updates an executive Table of Contents block at the top.",
        steps=[{"op": "prepend_toc"}],
        builtin=True,
    ),
    DocRecipe(
        id="apply_confidential_watermark",
        name="Mark Document CONFIDENTIAL + Footer Stamp",
        description="Sets diagonal CONFIDENTIAL watermark, enables page numbers, and updates security footer.",
        steps=[{"op": "confidential_stamp"}],
        builtin=True,
    ),
    DocRecipe(
        id="append_signoff_block",
        name="Append Executive Sign-Off & Approval Table",
        description="Adds a formatted 3-column approval signature block at the end of the document.",
        steps=[{"op": "append_signoff"}],
        builtin=True,
    ),
    DocRecipe(
        id="thesis_format_4433",
        name="Format Skripsi / Thesis 4-4-3-3 cm (A4, Spasi 1.5)",
        description="Applies Indonesian/University Thesis A4 margins (40mm top/left, 30mm bottom/right), 1.5 spacing, page numbers, & cover suppression.",
        steps=[{"op": "thesis_4433"}, {"op": "autofix"}],
        builtin=True,
    ),
]


def _user_recipes_path() -> str:
    return os.path.join(get_portable_base_dir(), "autoxword_recipes.json")


def load_all_recipes() -> List[DocRecipe]:
    recipes = list(BUILTIN_RECIPES)
    p = _user_recipes_path()
    if os.path.exists(p):
        try:
            with open(p, "r", encoding="utf-8") as f:
                raw = json.load(f)
            if isinstance(raw, list):
                for item in raw:
                    recipes.append(DocRecipe(
                        id=str(item.get("id") or "custom"),
                        name=str(item.get("name") or "Custom Recipe"),
                        description=str(item.get("description") or ""),
                        steps=list(item.get("steps") or []),
                        builtin=False,
                    ))
        except Exception:
            pass
    return recipes


def save_user_recipe(recipe: DocRecipe) -> None:
    p = _user_recipes_path()
    existing = [r for r in load_all_recipes() if not r.builtin and r.id != recipe.id]
    existing.append(recipe)
    with open(p, "w", encoding="utf-8") as f:
        json.dump([asdict(r) for r in existing], f, indent=2, ensure_ascii=False)


def delete_user_recipe(recipe_id: str) -> None:
    p = _user_recipes_path()
    existing = [r for r in load_all_recipes() if not r.builtin and r.id != recipe_id]
    with open(p, "w", encoding="utf-8") as f:
        json.dump([asdict(r) for r in existing], f, indent=2, ensure_ascii=False)


def run_recipe(doc: WordDocumentModel, recipe: DocRecipe) -> str:
    summary: List[str] = []
    for st in recipe.steps:
        op = str(st.get("op") or "")
        if op == "autofix":
            n = auto_fix_document_issues(doc)
            summary.append(f"Auto-fixed {n} typography/heading issue(s).")
        elif op == "prepend_toc":
            doc.push_undo()
            doc.upsert_toc_into_body()
            doc.is_dirty = True
            summary.append("Inserted refreshed Table of Contents from document headings.")
        elif op == "confidential_stamp":
            doc.push_undo()
            doc.section.watermark = "CONFIDENTIAL"
            doc.section.show_page_numbers = True
            if not doc.section.footer_text:
                doc.section.footer_text = "Confidential — Internal Distribution Only"
            doc.is_dirty = True
            summary.append("Applied CONFIDENTIAL watermark and page numbers.")
        elif op == "append_signoff":
            doc.push_undo()
            th = doc.doc_theme
            signoff = (
                f'<h2 style="color:{th.heading_color};">Approval &amp; Sign-Off</h2>'
                '<table border="1" cellspacing="0" cellpadding="6" width="100%">'
                f'<tr style="background:{th.heading_color}; color:#FFFFFF;"><th>Role</th><th>Name</th><th>Signature &amp; Date</th></tr>'
                '<tr><td>Prepared By</td><td>____________________</td><td>____ / ____ / 2026</td></tr>'
                '<tr><td>Reviewed By</td><td>____________________</td><td>____ / ____ / 2026</td></tr>'
                '<tr><td>Approved By</td><td>____________________</td><td>____ / ____ / 2026</td></tr>'
                '</table>'
            )
            doc.body_html = (doc.body_html or "") + "\n" + signoff
            doc.is_dirty = True
            summary.append("Appended 3-row executive approval & signature table.")
        elif op == "replace_text":
            cnt = find_replace_in_document(
                doc, str(st.get("find") or ""), str(st.get("replace") or ""),
                case_sensitive=bool(st.get("case_sensitive", False)),
            )
            summary.append(f"Replaced {cnt} occurrence(s).")
        elif op == "thesis_4433":
            doc.push_undo()
            doc.section.page_size = "A4"
            doc.section.orientation = "portrait"
            doc.section.margin_top_mm = 40.0
            doc.section.margin_left_mm = 40.0
            doc.section.margin_bottom_mm = 30.0
            doc.section.margin_right_mm = 30.0
            doc.section.line_spacing = 1.5
            doc.section.different_first_page = True
            doc.section.show_page_numbers = True
            doc.is_dirty = True
            summary.append("Applied Skripsi 4-4-3-3 cm A4 thesis layout (1.5 spacing, cover suppressed).")
    return " ".join(summary) or f"Executed '{recipe.name}'."


def find_replace_in_document(
    doc: WordDocumentModel,
    find_text: str,
    replace_text: str,
    case_sensitive: bool = False,
) -> int:
    """Replace visible text occurrences outside HTML tags and <style> blocks cleanly."""
    if not find_text:
        return 0
    flags = 0 if case_sensitive else re.I
    pattern = re.compile(re.escape(find_text), flags)
    inner = extract_body_inner_html(doc.body_html)
    parts = re.split(r"(<[^>]+>)", inner)
    count = 0
    in_style = False
    for i, chunk in enumerate(parts):
        if i % 2 == 1:
            low = chunk.lower()
            if low.startswith("<style"):
                in_style = True
            elif low.startswith("</style"):
                in_style = False
        elif chunk and not in_style:
            unesc = _html.unescape(chunk)
            new_txt, n = pattern.subn(lambda _m: replace_text, unesc)
            if n > 0:
                count += n
                parts[i] = _html.escape(new_txt)
    if count > 0:
        doc.push_undo()
        doc.body_html = "".join(parts)
        doc.record_track_change("edit", f"Replace '{find_text}' -> '{replace_text}' ({count}x)")
        doc.is_dirty = True
    return count


def compare_documents_diff(doc_a: WordDocumentModel, doc_b: WordDocumentModel) -> List[str]:
    lines_a = doc_a.plain_text().splitlines()
    lines_b = doc_b.plain_text().splitlines()
    return list(difflib.unified_diff(
        lines_a, lines_b,
        fromfile=doc_a.title or "Current Document",
        tofile=doc_b.title or "Compared Document",
        lineterm="",
    ))
