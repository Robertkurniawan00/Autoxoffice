"""
AutoXslide Automation Recipe & Batch Macro Engine.
Supports built-in presentation macros and user-saved workflows in autoxslide_recipes.json.
"""

from __future__ import annotations
import json
import os
from typing import Any, Dict, List

from .deck_model import DeckModel, SlideElement
from .portable_config import get_portable_base_dir


BUILTIN_RECIPES: List[Dict[str, Any]] = [
    {
        "id": "add_slide_numbers",
        "name": "Stamp Slide Numbers Footer",
        "description": "Add consistent 'Slide N / Total' footer badges to all content slides.",
        "steps": [{"action": "stamp_slide_numbers"}],
    },
    {
        "id": "apply_fade_all",
        "name": "Apply Smooth Fade Transition (All Slides)",
        "description": "Set 'fade' transition (350ms) across every slide in the presentation.",
        "steps": [{"action": "set_transition_all", "transition": "fade", "ms": 350}],
    },
    {
        "id": "standardize_fonts",
        "name": "Standardize Presentation Font (Segoe UI)",
        "description": "Normalize all slide typography to theme font family while preserving hierarchy.",
        "steps": [{"action": "standardize_fonts", "font_family": "Segoe UI"}],
    },
    {
        "id": "add_agenda_slide",
        "name": "Generate Executive Agenda Slide",
        "description": "Insert a numbered Agenda slide right after Slide 1 from all slide titles.",
        "steps": [{"action": "insert_agenda_slide"}],
    },
    {
        "id": "generate_missing_notes",
        "name": "Auto-Fill Empty Speaker Notes",
        "description": "Create concise presenter cues on slides where speaker notes are blank.",
        "steps": [{"action": "fill_missing_notes"}],
    },
]


def get_recipes_path() -> str:
    return os.path.join(get_portable_base_dir(), "autoxslide_recipes.json")


def load_all_recipes() -> List[Dict[str, Any]]:
    items = [dict(r, builtin=True) for r in BUILTIN_RECIPES]
    path = get_recipes_path()
    if os.path.exists(path):
        try:
            with open(path, "r", encoding="utf-8") as f:
                raw = json.load(f)
            if isinstance(raw, list):
                for r in raw:
                    if isinstance(r, dict) and r.get("name"):
                        items.append(dict(r, builtin=False))
        except Exception:
            pass
    return items


def save_user_recipe(name: str, description: str, steps: List[Dict[str, Any]]) -> None:
    path = get_recipes_path()
    existing: List[Dict[str, Any]] = []
    if os.path.exists(path):
        try:
            with open(path, "r", encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data, list):
                existing = [r for r in data if isinstance(r, dict)]
        except Exception:
            existing = []
    rid = f"user_{len(existing) + 1}_{abs(hash(name)) % 10000}"
    existing.append({"id": rid, "name": name.strip(), "description": description.strip(), "steps": steps})
    tmp = f"{path}.tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(existing, f, indent=2, ensure_ascii=False)
    os.replace(tmp, path)


def delete_user_recipe(recipe_id: str) -> bool:
    path = get_recipes_path()
    if not os.path.exists(path):
        return False
    try:
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
        if not isinstance(data, list):
            return False
        kept = [r for r in data if isinstance(r, dict) and r.get("id") != recipe_id]
        if len(kept) == len(data):
            return False
        with open(path, "w", encoding="utf-8") as f:
            json.dump(kept, f, indent=2, ensure_ascii=False)
        return True
    except Exception:
        return False


def find_replace_in_deck(deck: DeckModel, find_text: str, replace_text: str, match_case: bool = False) -> int:
    """Replace matching text across all slide titles, element texts, tables, and notes."""
    if not find_text:
        return 0
    deck.push_undo()
    count = 0
    needle = find_text if match_case else find_text.lower()

    def _sub(s: str) -> tuple[str, int]:
        if not s:
            return s, 0
        if match_case:
            hits = s.count(find_text)
            return (s.replace(find_text, replace_text), hits) if hits else (s, 0)
        low = s.lower()
        out: List[str] = []
        i = 0
        hits = 0
        while i < len(s):
            pos = low.find(needle, i)
            if pos < 0:
                out.append(s[i:])
                break
            out.append(s[i:pos])
            out.append(replace_text)
            hits += 1
            i = pos + len(find_text)
        return "".join(out), hits

    for slide in deck.slides:
        slide.title, c = _sub(slide.title)
        count += c
        slide.notes, c = _sub(slide.notes)
        count += c
        for el in slide.elements:
            if el.text:
                el.text, c = _sub(el.text)
                count += c
            if el.kind == "table" and el.table_data:
                for ri, row in enumerate(el.table_data):
                    for ci, val in enumerate(row):
                        new_v, c = _sub(str(val))
                        el.table_data[ri][ci] = new_v
                        count += c
    if count:
        deck.is_dirty = True
    return count


def run_recipe(deck: DeckModel, recipe: Dict[str, Any]) -> str:
    """Execute a recipe's step list cleanly against DeckModel."""
    steps = recipe.get("steps") or []
    if not steps:
        return "Recipe contains no steps."
    deck.push_undo()
    summary_parts: List[str] = []
    th = deck.theme

    for st in steps:
        act = str(st.get("action") or "")
        if act == "stamp_slide_numbers":
            total = len(deck.slides)
            stamped = 0
            for idx, s in enumerate(deck.slides, start=1):
                if s.layout == "title":
                    continue
                s.elements = [e for e in s.elements if e.role != "footer_num"]
                s.elements.append(SlideElement(
                    kind="text",
                    x=deck.slide_w - 130.0,
                    y=deck.slide_h - 32.0,
                    w=90.0,
                    h=22.0,
                    text=f"{idx} / {total}",
                    font_size=10.0,
                    text_color=th.muted,
                    align="right",
                    valign="middle",
                    role="footer_num",
                ))
                stamped += 1
            summary_parts.append(f"Stamped slide numbers on {stamped} slide(s)")

        elif act == "set_transition_all":
            tr_name = str(st.get("transition") or "fade")
            ms = int(st.get("ms") or 350)
            for s in deck.slides:
                s.transition = tr_name
                s.transition_ms = ms
            summary_parts.append(f"Applied '{tr_name}' ({ms}ms) to {len(deck.slides)} slides")

        elif act == "standardize_fonts":
            ff = str(st.get("font_family") or th.font_body or "Segoe UI")
            changed = 0
            for s in deck.slides:
                for el in s.elements:
                    if el.font_family != ff:
                        el.font_family = ff
                        changed += 1
            summary_parts.append(f"Updated font family to '{ff}' on {changed} element(s)")

        elif act == "insert_agenda_slide":
            non_title = [s.title for s in deck.slides if s.layout != "title"]
            titles = [f"{idx_t}. {ttl}" for idx_t, ttl in enumerate(non_title, start=1)]
            body = "\n".join(titles[:10]) if titles else "• Executive Overview\n• Key Metrics\n• Action Plan"
            pos = 1 if len(deck.slides) >= 1 else 0
            slide = deck.build_slide_from_layout("title_content", title_text="Agenda & Key Topics", body_text=body)
            deck.slides.insert(pos, slide)
            deck.active_slide_idx = pos
            summary_parts.append("Inserted Agenda slide")

        elif act == "fill_missing_notes":
            filled = 0
            for idx, s in enumerate(deck.slides, start=1):
                if not s.notes.strip():
                    s.notes = f"Slide {idx} ({s.title}): highlight headline takeaway and invite questions."
                    filled += 1
            summary_parts.append(f"Generated speaker notes on {filled} slide(s)")

        elif act == "find_replace":
            f_txt = str(st.get("find") or "")
            r_txt = str(st.get("replace") or "")
            if f_txt:
                # Avoid double push_undo inside recipe loop
                orig_push = deck.push_undo
                deck.push_undo = lambda: None
                try:
                    hits = find_replace_in_deck(deck, f_txt, r_txt, match_case=bool(st.get("match_case", False)))
                finally:
                    deck.push_undo = orig_push
                summary_parts.append(f"Replaced {hits} occurrence(s)")

    deck.is_dirty = True
    return "; ".join(summary_parts) if summary_parts else "Completed."
