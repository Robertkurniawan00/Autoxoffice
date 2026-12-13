"""
AutoXslide Deck Quality & Readability Audit Engine.
Analyzes presentation decks for readability, typography, layout bounds,
contrast ratios, and speaker-notes completeness — with 1-click Auto-Fix.
"""

from __future__ import annotations
from dataclasses import dataclass
from typing import List

from .deck_model import DeckModel


@dataclass
class DeckAuditFinding:
    slide_idx: int
    element_id: str
    severity: str  # high | medium | low
    code: str
    message: str
    fixable: bool = False


def _rel_luminance(hex_color: str) -> float:
    h = (hex_color or "#FFFFFF").strip().lstrip("#")
    if len(h) != 6:
        return 1.0
    try:
        rgb = [int(h[i:i + 2], 16) / 255.0 for i in (0, 2, 4)]
    except Exception:
        return 1.0
    lin = [c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4 for c in rgb]
    return 0.2126 * lin[0] + 0.7152 * lin[1] + 0.0722 * lin[2]


def contrast_ratio(c1: str, c2: str) -> float:
    l1 = _rel_luminance(c1)
    l2 = _rel_luminance(c2)
    hi, lo = max(l1, l2), min(l1, l2)
    return (hi + 0.05) / (lo + 0.05)


def audit_deck(deck: DeckModel) -> List[DeckAuditFinding]:
    """Inspect every slide in DeckModel and return structured audit findings."""
    findings: List[DeckAuditFinding] = []
    for s_idx, slide in enumerate(deck.slides):
        total_words = 0
        has_title = bool(slide.title.strip() and slide.title.strip().lower() not in ("untitled slide", "click to add slide title"))

        for el in slide.elements:
            if not getattr(el, "visible", True) or el.role == "accent_bar":
                continue
            words = len((el.text or "").split())
            total_words += words

            # Out-of-bounds geometry check
            if el.x < -4.0 or el.y < -4.0 or (el.x + el.w) > deck.slide_w + 4.0 or (el.y + el.h) > deck.slide_h + 4.0:
                findings.append(DeckAuditFinding(
                    slide_idx=s_idx, element_id=el.id, severity="medium",
                    code="OUT_OF_BOUNDS",
                    message=f"Slide {s_idx + 1}: Element '{el.kind}' extends outside canvas ({deck.slide_w:.0f}x{deck.slide_h:.0f}).",
                    fixable=not getattr(el, "locked", False),
                ))

            # Accessibility alt text check on images & charts
            if el.kind == "image" and not getattr(el, "alt_text", "").strip():
                findings.append(DeckAuditFinding(
                    slide_idx=s_idx, element_id=el.id, severity="low",
                    code="MISSING_ALT_TEXT",
                    message=f"Slide {s_idx + 1}: Image lacks descriptive Alt Text for accessibility.",
                    fixable=False,
                ))

            # Unreadable tiny text (< 11pt)
            if el.text.strip() and el.font_size < 11.0 and el.kind not in ("badge", "kpi_card"):
                findings.append(DeckAuditFinding(
                    slide_idx=s_idx, element_id=el.id, severity="high",
                    code="TINY_FONT",
                    message=f"Slide {s_idx + 1}: Font size {el.font_size:.0f}pt is below 11pt presentation minimum.",
                    fixable=not getattr(el, "locked", False),
                ))

            # Contrast ratio check against element fill or slide background
            if el.text.strip():
                bg_ref = el.fill_color if (el.fill_color and el.fill_color.lower() != "transparent") else slide.bg_color
                cr = contrast_ratio(el.text_color, bg_ref)
                if cr < 3.2:
                    findings.append(DeckAuditFinding(
                        slide_idx=s_idx, element_id=el.id, severity="high",
                        code="LOW_CONTRAST",
                        message=f"Slide {s_idx + 1}: Text contrast {cr:.2f}:1 ({el.text_color} on {bg_ref}) is below 3.2:1.",
                        fixable=not getattr(el, "locked", False),
                    ))

        if not has_title and slide.layout != "blank":
            findings.append(DeckAuditFinding(
                slide_idx=s_idx, element_id="", severity="low",
                code="MISSING_TITLE",
                message=f"Slide {s_idx + 1}: Slide lacks a descriptive title.",
                fixable=False,
            ))

        if total_words > 85:
            findings.append(DeckAuditFinding(
                slide_idx=s_idx, element_id="", severity="medium",
                code="TEXT_WALL",
                message=f"Slide {s_idx + 1}: Contains {total_words} words (recommended <= 80 words for clarity).",
                fixable=False,
            ))

        if not slide.notes.strip() and not slide.hidden:
            findings.append(DeckAuditFinding(
                slide_idx=s_idx, element_id="", severity="low",
                code="NO_NOTES",
                message=f"Slide {s_idx + 1}: Speaker notes are empty.",
                fixable=True,
            ))

    return findings


def auto_fix_deck_issues(deck: DeckModel) -> int:
    """Automatically resolve fixable audit findings (bounds, tiny fonts, contrast, empty notes)."""
    findings = audit_deck(deck)
    if not any(f.fixable for f in findings):
        return 0
    deck.push_undo()
    fixed = 0
    for f in findings:
        if not f.fixable or not (0 <= f.slide_idx < len(deck.slides)):
            continue
        slide = deck.slides[f.slide_idx]
        if f.code == "NO_NOTES" and not slide.notes.strip():
            slide.notes = f"Key talking points for '{slide.title}': summarize main metric and next action."
            fixed += 1
            continue
        el = slide.get_element(f.element_id)
        if el is None:
            continue
        if f.code == "OUT_OF_BOUNDS":
            el.w = min(el.w, deck.slide_w - 16.0)
            el.h = min(el.h, deck.slide_h - 16.0)
            el.x = max(8.0, min(el.x, deck.slide_w - el.w - 8.0))
            el.y = max(8.0, min(el.y, deck.slide_h - el.h - 8.0))
            fixed += 1
        elif f.code == "TINY_FONT":
            el.font_size = 12.0
            fixed += 1
        elif f.code == "LOW_CONTRAST":
            bg_ref = el.fill_color if (el.fill_color and el.fill_color.lower() != "transparent") else slide.bg_color
            lum = _rel_luminance(bg_ref)
            el.text_color = "#FFFFFF" if lum < 0.42 else "#0F172A"
            fixed += 1
    if fixed:
        deck.is_dirty = True
    return fixed
