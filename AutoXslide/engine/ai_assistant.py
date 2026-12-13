"""
AutoXslide AI & Slide Design Assistant Engine.
Supports:
1. Built-in Grounded Slide AI (offline, deterministic against live DeckModel + structured slide mutations)
2. Local / Cloud Multi-API Providers (Ollama, Gemini, DeepSeek, Copilot, Groq, OpenRouter, Kimi, Zhipu GLM, OpenAI, Custom)
3. Customizable Persona Engine (To the Point Recommended, Executive Storyteller, Minimalist Designer, Academic, Custom)
"""

from __future__ import annotations
from dataclasses import dataclass, field
from datetime import datetime
import json
import os
import re
import urllib.parse
import urllib.request
import xml.etree.ElementTree as ET
import zipfile
from typing import Any, Dict, List, Optional, Tuple

from .deck_audit import audit_deck, auto_fix_deck_issues
from .deck_model import DECK_THEMES, DeckModel, SlideElement, SlideItem


SLIDE_JOB_SKILLS: List[Dict[str, str]] = [
    {
        "id": "auto",
        "name": "Auto Router (All Slide Skills)",
        "prompt": "Auto-detect whether to build slides, condense copy, design charts/tables, write speaker notes, or audit deck quality.",
    },
    {
        "id": "storyline",
        "name": "Storyline & Deck Architect",
        "prompt": "Turn raw topics or bullet points into crisp executive slide sequences with strong titles.",
    },
    {
        "id": "copywriter",
        "name": "Bullet Condenser & Copywriter",
        "prompt": "Shorten dense paragraphs into concise, high-impact scannable slide bullets.",
    },
    {
        "id": "visual_layout",
        "name": "Visual Layout, KPI & Chart Designer",
        "prompt": "Convert metrics and tables into KPI cards, comparison boards, or native bar/line/pie charts.",
    },
    {
        "id": "speaker_coach",
        "name": "Speaker Notes & Q&A Coach",
        "prompt": "Draft timed talking points, transitions, and executive Q&A prep notes for slides.",
    },
    {
        "id": "design_audit",
        "name": "Deck Audit & Visual Consistency",
        "prompt": "Identify tiny fonts, text walls, low contrast, out-of-bounds shapes, and apply fixes.",
    },
]

AI_PERSONA_PRESETS: List[Dict[str, str]] = [
    {
        "id": "direct",
        "name": "To the Point (Recommended)",
        "instruction": "Be crisp, factual, direct, zero fluff, zero filler praise. State exact slide numbers, edits, or direct answers first.",
    },
    {
        "id": "executive",
        "name": "Executive Storyteller",
        "instruction": "Frame takeaways top-down (Answer First / Pyramid Principle) with business impact and metrics.",
    },
    {
        "id": "designer",
        "name": "Minimalist Presentation Designer",
        "instruction": "Prioritize whitespace, <= 35 words per slide, visual hierarchy, and high-contrast typography.",
    },
    {
        "id": "academic",
        "name": "Academic & Research Presenter",
        "instruction": "Use structured methodology, hypothesis framing, empirical results, and objective precision.",
    },
    {
        "id": "custom",
        "name": "Custom User Persona",
        "instruction": "",
    },
]

PROVIDER_INFO: Dict[str, Dict[str, Any]] = {
    "local": {"label": "Built-in Unlimited AI (Offline, 0 Credit)", "url": "", "default_model": "builtin-slide-ai", "needs_key": False},
    "ollama": {"label": "Ollama Local LLM (Unlimited, Free)", "url": "http://127.0.0.1:11434/v1/chat/completions", "default_model": "llama3.2", "needs_key": False},
    "lmstudio": {"label": "LM Studio Local LLM (Unlimited, Free)", "url": "http://127.0.0.1:1234/v1/chat/completions", "default_model": "local-model", "needs_key": False},
    "llamacpp": {"label": "llama.cpp Local Server (Unlimited, Free)", "url": "http://127.0.0.1:8080/v1/chat/completions", "default_model": "local-gguf", "needs_key": False},
    "groq": {"label": "Groq Free Tier (API Key)", "url": "https://api.groq.com/openai/v1/chat/completions", "default_model": "llama-3.3-70b-versatile", "needs_key": True},
    "openrouter": {"label": "OpenRouter (:free Unlimited Models)", "url": "https://openrouter.ai/api/v1/chat/completions", "default_model": "meta-llama/llama-3.3-70b-instruct:free", "needs_key": True},
    "gemini": {"label": "Google Gemini Free Tier", "url": "https://generativelanguage.googleapis.com/v1beta/openai/chat/completions", "default_model": "gemini-2.5-flash", "needs_key": True},
    "deepseek": {"label": "DeepSeek API", "url": "https://api.deepseek.com/chat/completions", "default_model": "deepseek-chat", "needs_key": True},
    "openai": {"label": "OpenAI API", "url": "https://api.openai.com/v1/chat/completions", "default_model": "gpt-4o-mini", "needs_key": True},
    "copilot": {"label": "GitHub Copilot / Models", "url": "https://models.inference.ai.azure.com/chat/completions", "default_model": "openai/gpt-4o", "needs_key": True},
    "kimi": {"label": "Moonshot Kimi", "url": "https://api.moonshot.cn/v1/chat/completions", "default_model": "moonshot-v1-8k", "needs_key": True},
    "zhipu": {"label": "Zhipu GLM", "url": "https://open.bigmodel.cn/api/paas/v4/chat/completions", "default_model": "glm-4-flash", "needs_key": True},
    "custom": {"label": "Custom OpenAI-Compatible (Local/API)", "url": "http://127.0.0.1:8000/v1/chat/completions", "default_model": "custom-model", "needs_key": False},
}

DECK_MAKER_STYLES: List[Tuple[str, str]] = [
    ("executive", "Auto / Executive Briefing"),
    ("skripsi_sidang", "Sidang Skripsi / Tugas Akhir"),
    ("lecture_seminar", "Materi Kuliah / Seminar"),
    ("tech_architecture", "Proyek Teknis / Sistem IT"),
    ("pitch_deck", "Proposal Kegiatan / Startup Pitch"),
]


@dataclass
class SlideActionSuggestion:
    action_type: str  # add_slide | add_chart | add_table | condense_slide | update_notes | apply_theme | audit_fix | none
    label: str
    params: Dict[str, Any] = field(default_factory=dict)


@dataclass
class AssistantReply:
    text: str
    provider: str = "Built-in Free AI"
    model: str = "builtin-slide-ai"
    action: Optional[SlideActionSuggestion] = None


def _ensure_http_url(url: str) -> str:
    cleaned = (url or "").strip()
    parsed = urllib.parse.urlparse(cleaned)
    if parsed.scheme not in ("http", "https") or not parsed.netloc:
        raise ValueError("URL endpoint must start with http:// or https://")
    return cleaned


def resolve_persona_instruction(persona_id: str, custom_persona: str = "") -> str:
    if persona_id == "custom" and custom_persona.strip():
        return custom_persona.strip()
    for p in AI_PERSONA_PRESETS:
        if p["id"] == persona_id and p["instruction"]:
            return p["instruction"]
    return AI_PERSONA_PRESETS[0]["instruction"]


def list_ollama_models(base_url: str = "http://127.0.0.1:11434") -> Tuple[List[str], str]:
    try:
        clean = _ensure_http_url(base_url).rstrip("/")
        if clean.endswith("/v1/chat/completions"):
            clean = clean[:-len("/v1/chat/completions")]
        elif clean.endswith("/v1"):
            clean = clean[:-3]
        req = urllib.request.Request(f"{clean}/api/tags", method="GET")
        with urllib.request.urlopen(req, timeout=4) as resp:
            data = json.loads(resp.read(1024 * 1024).decode("utf-8"))
        names = [str(m.get("name")) for m in data.get("models", []) if m.get("name")]
        return names, ""
    except Exception as ex:
        return [], str(ex)


def list_openai_local_models(base_url: str) -> Tuple[List[str], str]:
    """Query OpenAI-compatible /v1/models on local unlimited servers (LM Studio / llama.cpp)."""
    try:
        clean = _ensure_http_url(base_url).rstrip("/")
        if clean.endswith("/chat/completions"):
            clean = clean[:-len("/chat/completions")]
        models_url = clean if clean.endswith("/models") else (f"{clean}/models" if clean.endswith("/v1") else f"{clean}/v1/models")
        req = urllib.request.Request(models_url, method="GET")
        with urllib.request.urlopen(req, timeout=4) as resp:
            data = json.loads(resp.read(1024 * 1024).decode("utf-8"))
        names = [str(m.get("id")) for m in data.get("data", []) if m.get("id")]
        return names, ""
    except Exception as ex:
        return [], str(ex)


def extract_source_text_from_file(path: str) -> str:
    """Extract readable plain/heading text from .docx, .md, .txt, or .csv without hallucination."""
    ext = os.path.splitext(path)[1].lower()
    if ext == ".docx":
        ns = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
        lines: List[str] = []
        with zipfile.ZipFile(path, "r") as zf:
            xml_bytes = zf.read("word/document.xml")
        root = ET.fromstring(xml_bytes)
        for p in root.iter(f"{ns}p"):
            txt = "".join(t.text or "" for t in p.iter(f"{ns}t")).strip()
            if not txt:
                continue
            p_style = p.find(f"{ns}pPr/{ns}pStyle")
            sval = (p_style.attrib.get(f"{ns}val") or "").lower() if p_style is not None else ""
            if sval.startswith("heading") or re.match(r"^(bab\s+[ivx0-9]+|chapter\s+\d+)", txt, re.I):
                lines.append(f"# {txt}")
            else:
                lines.append(txt)
        return "\n".join(lines)
    with open(path, "r", encoding="utf-8", errors="ignore") as f:
        return f.read()


def _condense_to_bullets(text: str, max_bullets: int = 5, max_words: int = 16) -> List[str]:
    raw_items: List[str] = []
    for ln in (text or "").splitlines():
        s = ln.strip()
        if not s:
            continue
        if s.startswith(("-", "*", "•")) or re.match(r"^\d+[.)]\s+", s):
            raw_items.append(re.sub(r"^(?:[-*•]+|\d+[.)])\s*", "", s).strip())
        else:
            for sent in re.split(r"(?<=[.!?])\s+", s):
                st = sent.strip()
                if st:
                    raw_items.append(st)
    bullets: List[str] = []
    for item in raw_items:
        words = item.split()
        if not words:
            continue
        clipped = " ".join(words[:max_words]) + ("..." if len(words) > max_words else "")
        bullets.append(f"• {clipped}")
        if len(bullets) >= max_bullets:
            break
    return bullets


def _extract_grounded_metrics(source_text: str) -> List[Tuple[str, float]]:
    """Extract only explicit Label: Number pairs actually written in user source_text."""
    pairs: List[Tuple[str, float]] = []
    seen = set()
    for ln in (source_text or "").splitlines():
        m = re.match(r"^\s*[-*•]?\s*([A-Za-z0-9 _/()\-]{2,28})\s*[:=]\s*([-+]?\d+(?:[.,]\d+)?)\s*%?\s*$", ln)
        if m:
            lbl = m.group(1).strip()
            try:
                val = float(m.group(2).replace(",", "."))
            except ValueError:
                continue
            if lbl.lower() not in seen:
                seen.add(lbl.lower())
                pairs.append((lbl, val))
        if len(pairs) >= 6:
            break
    return pairs


def _extract_grounded_table(source_text: str) -> Optional[List[List[str]]]:
    """Extract a real Markdown pipe table (`| a | b |`) or delimiter table from source text if present."""
    rows: List[List[str]] = []
    for raw in (source_text or "").splitlines():
        s = raw.strip()
        if s.startswith("|") and s.endswith("|") and "|" in s[1:-1]:
            if re.fullmatch(r"[\|\s:\-]+", s):
                continue
            cells = [c.strip() for c in s.strip("|").split("|")]
            if len(cells) >= 2:
                rows.append(cells[:5])
        if len(rows) >= 6:
            break
    if len(rows) >= 2 and all(len(r) == len(rows[0]) for r in rows):
        return rows
    return None


def _make_aesthetic_slide(
    deck: DeckModel,
    sp: Dict[str, Any],
    idx: int = 0,
    eyebrow_tag: str = "PRESENTATION",
) -> SlideItem:
    """Render high-craft, zero-overlap aesthetic layouts (hero_title, card_grid, timeline_flow, comparison, closing_hero)."""
    th = deck.theme
    stitle = str(sp.get("title") or f"Slide {idx + 1}").strip()[:80]
    layout = str(sp.get("layout") or ("hero_title" if idx == 0 else "title_content"))
    bullets = [str(b).lstrip("•-* ").strip() for b in (sp.get("bullets") or []) if str(b).strip()]
    subtitle = str(sp.get("subtitle") or "")
    notes = str(sp.get("notes") or "")
    pal = list(th.chart_palette) or [th.primary, th.accent, "#10B981", "#38BDF8"]

    # 1. Hero Title Slide
    if layout in ("title", "hero_title"):
        hero_fs = 28.0 if len(stitle) > 40 else 33.0
        sl = SlideItem(title=stitle, layout="title", bg_color=th.bg, notes=notes)
        sl.elements = [
            SlideElement(kind="rect", x=0.0, y=0.0, w=18.0, h=540.0, fill_color=th.primary, role="accent_bar"),
            SlideElement(kind="round_rect", x=760.0, y=38.0, w=156.0, h=464.0, fill_color=th.surface, border_color=th.border, border_width=1.0, corner_radius=14.0),
            SlideElement(kind="round_rect", x=788.0, y=82.0, w=100.0, h=100.0, fill_color=th.primary, corner_radius=16.0),
            SlideElement(kind="round_rect", x=788.0, y=206.0, w=100.0, h=14.0, fill_color=th.accent, corner_radius=7.0),
            SlideElement(kind="round_rect", x=788.0, y=234.0, w=72.0, h=10.0, fill_color=th.border, corner_radius=5.0),
            SlideElement(kind="round_rect", x=62.0, y=98.0, w=196.0, h=28.0, text=eyebrow_tag[:24].upper(), font_size=10.5, bold=True, align="center", valign="middle", text_color="#FFFFFF", fill_color=th.accent, corner_radius=14.0),
            SlideElement(kind="text", x=62.0, y=144.0, w=668.0, h=170.0, text=stitle, font_family=th.font_heading, font_size=hero_fs, bold=True, text_color=th.text, role="title"),
            SlideElement(kind="rect", x=62.0, y=326.0, w=112.0, h=5.0, fill_color=th.accent, role="accent_bar"),
            SlideElement(kind="text", x=62.0, y=348.0, w=650.0, h=96.0, text=subtitle or "Structured Executive Deck", font_family=th.font_body, font_size=15.0, text_color=th.muted, role="subtitle"),
        ]
        return sl

    # 2. Card Grid Layout (2, 3, or 4 aesthetic cards with colored top accent strips)
    if layout == "card_grid" and len(bullets) >= 2:
        cards = bullets[:4]
        n_c = len(cards)
        margin_x = 56.0
        gap = 18.0
        total_w = 960.0 - 2 * margin_x
        cw = (total_w - gap * (n_c - 1)) / n_c
        sl = SlideItem(title=stitle, layout="two_column", bg_color=th.bg, notes=notes)
        els = [
            SlideElement(kind="rect", x=0.0, y=0.0, w=960.0, h=6.0, fill_color=th.primary, role="accent_bar"),
            SlideElement(kind="text", x=56.0, y=28.0, w=848.0, h=52.0, text=stitle, font_family=th.font_heading, font_size=25.0, bold=True, text_color=th.text, role="title"),
            SlideElement(kind="rect", x=56.0, y=82.0, w=80.0, h=4.0, fill_color=th.accent, role="accent_bar"),
        ]
        for ci, ctext in enumerate(cards):
            cx = margin_x + ci * (cw + gap)
            col_c = pal[ci % len(pal)]
            # Split card title vs body on ':' or '-' if available
            if ":" in ctext and len(ctext.split(":", 1)[0]) <= 34:
                ct_head, ct_body = [p.strip() for p in ctext.split(":", 1)]
            else:
                words = ctext.split()
                ct_head = " ".join(words[:4]) if len(words) > 4 else f"Key Pillar {ci + 1}"
                ct_body = ctext
            els.append(SlideElement(
                kind="round_rect", x=cx, y=114.0, w=cw, h=350.0,
                fill_color=th.surface, border_color=th.border, border_width=1.2, corner_radius=12.0, shadow=True,
            ))
            els.append(SlideElement(kind="rect", x=cx, y=114.0, w=cw, h=6.0, fill_color=col_c, role="accent_bar"))
            els.append(SlideElement(
                kind="round_rect", x=cx + 16.0, y=132.0, w=40.0, h=24.0,
                text=f"0{ci + 1}", font_size=11.0, bold=True, align="center", valign="middle",
                text_color="#FFFFFF", fill_color=col_c, corner_radius=6.0,
            ))
            head_fs = 13.5 if len(ct_head) > 15 else 15.0
            els.append(SlideElement(
                kind="text", x=cx + 16.0, y=166.0, w=cw - 32.0, h=66.0,
                text=ct_head, font_family=th.font_heading, font_size=head_fs, bold=True, text_color=th.text,
            ))
            els.append(SlideElement(
                kind="text", x=cx + 16.0, y=236.0, w=cw - 32.0, h=214.0,
                text=ct_body, font_family=th.font_body, font_size=12.5, text_color=th.muted, role="body",
            ))
        sl.elements = els
        return sl

    # 3. Horizontal Process / Timeline Flow with chevron arrows
    if layout == "timeline_flow" and len(bullets) >= 2:
        steps = bullets[:4]
        n_s = len(steps)
        margin_x = 52.0
        arrow_w = 24.0
        gap = 8.0
        avail = 960.0 - 2 * margin_x - (n_s - 1) * (arrow_w + 2 * gap)
        sw = avail / n_s
        sl = SlideItem(title=stitle, layout="title_content", bg_color=th.bg, notes=notes)
        els = [
            SlideElement(kind="rect", x=0.0, y=0.0, w=960.0, h=6.0, fill_color=th.primary, role="accent_bar"),
            SlideElement(kind="text", x=52.0, y=28.0, w=856.0, h=52.0, text=stitle, font_family=th.font_heading, font_size=25.0, bold=True, text_color=th.text, role="title"),
        ]
        for si, stxt in enumerate(steps):
            sx = margin_x + si * (sw + arrow_w + 2 * gap)
            col_s = pal[si % len(pal)]
            els.append(SlideElement(
                kind="round_rect", x=sx, y=126.0, w=sw, h=332.0,
                fill_color=th.surface, border_color=col_s, border_width=1.4, corner_radius=12.0, shadow=True,
            ))
            els.append(SlideElement(
                kind="round_rect", x=sx + 14.0, y=144.0, w=min(92.0, sw - 28.0), h=26.0,
                text=f"STEP 0{si + 1}", font_size=10.5, bold=True, align="center", valign="middle",
                text_color="#FFFFFF", fill_color=col_s, corner_radius=13.0,
            ))
            els.append(SlideElement(
                kind="text", x=sx + 14.0, y=188.0, w=sw - 28.0, h=250.0,
                text=stxt, font_family=th.font_body, font_size=13.5, text_color=th.text, role="body",
            ))
            if si < n_s - 1:
                els.append(SlideElement(
                    kind="arrow_right", x=sx + sw + gap, y=276.0, w=arrow_w, h=28.0,
                    fill_color=th.accent, border_color="transparent",
                ))
        sl.elements = els
        return sl

    # 4. Closing / Q&A Hero Banner Slide
    if layout == "closing_hero":
        sl = SlideItem(title=stitle, layout="title_content", bg_color=th.bg, notes=notes)
        norm_b = "\n".join(f"• {b}" for b in bullets[:5])
        sl.elements = [
            SlideElement(kind="rect", x=0.0, y=0.0, w=960.0, h=6.0, fill_color=th.accent, role="accent_bar"),
            SlideElement(kind="round_rect", x=56.0, y=42.0, w=848.0, h=456.0, fill_color=th.surface, border_color=th.primary, border_width=1.5, corner_radius=16.0, shadow=True),
            SlideElement(kind="round_rect", x=92.0, y=74.0, w=186.0, h=28.0, text="KEY TAKEAWAYS & Q&A", font_size=10.5, bold=True, align="center", valign="middle", text_color="#FFFFFF", fill_color=th.primary, corner_radius=14.0),
            SlideElement(kind="text", x=92.0, y=118.0, w=776.0, h=56.0, text=stitle, font_family=th.font_heading, font_size=26.0, bold=True, text_color=th.text, role="title"),
            SlideElement(kind="rect", x=92.0, y=182.0, w=100.0, h=4.0, fill_color=th.accent, role="accent_bar"),
            SlideElement(kind="text", x=92.0, y=204.0, w=776.0, h=262.0, text=norm_b, font_family=th.font_body, font_size=15.0, text_color=th.text, role="body"),
        ]
        return sl

    # 5. Polished Standard / Two-Column / Comparison Layouts via DeckModel
    norm_layout = layout if layout in ("section_header", "title_content", "two_column", "comparison") else "title_content"
    norm_b = [f"• {b}" for b in bullets[:6]]
    return deck.build_slide_from_layout(norm_layout, title_text=stitle, body_text="\n".join(norm_b), notes=notes)


def _build_slides_from_specs(
    title: str,
    specs: List[Dict[str, Any]],
    theme_id: str,
    eyebrow_tag: str = "AUTOOFFICE DECK",
) -> DeckModel:
    deck = DeckModel(title=(title or "AI Generated Presentation")[:64], aspect="16:9", theme_id=theme_id)
    th = deck.theme
    for idx, sp in enumerate(specs):
        slide = _make_aesthetic_slide(deck, sp, idx=idx, eyebrow_tag=eyebrow_tag)

        # If grounded table or chart data was parsed from user's real text, attach cleanly
        chart_info = sp.get("chart")
        table_rows = sp.get("table")
        if isinstance(chart_info, dict) and chart_info.get("categories") and chart_info.get("values"):
            for el in list(slide.elements):
                if el.role == "body":
                    el.w = 395.0
                    el.h = 365.0
                    el.font_size = min(el.font_size, 14.0)
                    lines = [ln for ln in el.text.splitlines() if ln.strip()][:4]
                    el.text = "\n".join(lines)
            cats = list(chart_info["categories"])[:8]
            vals = [float(v) for v in chart_info["values"][:8]]
            is_series = any(k in " ".join(cats).lower() for k in ("q1", "jan", "feb", "202", "day", "bln", "month", "week"))
            slide.elements.append(SlideElement(
                kind="chart_line" if is_series else "chart_bar",
                x=470.0, y=115.0, w=434.0, h=320.0,
                fill_color=th.surface, border_color=th.border, border_width=1.0, corner_radius=10.0,
                text_color=th.text,
                chart_data={
                    "title": str(chart_info.get("title") or sp.get("title") or "Metrics"),
                    "categories": cats,
                    "series": [{"name": "Source Data", "values": vals}],
                    "palette": list(th.chart_palette),
                    "text_color": th.text,
                    "show_labels": True,
                },
            ))
        elif isinstance(table_rows, list) and len(table_rows) >= 2:
            for el in list(slide.elements):
                if el.role == "body":
                    el.h = 110.0
            slide.elements.append(SlideElement(
                kind="table", x=56.0, y=240.0, w=848.0, h=225.0,
                fill_color=th.surface, border_color=th.primary, border_width=1.0,
                text_color=th.text, font_size=13.0,
                table_data=[[str(c) for c in row] for row in table_rows[:6]],
            ))
        deck.slides.append(slide)
    if not deck.slides:
        deck.add_slide("title", title_text=deck.title)
    deck.active_slide_idx = 0
    deck.is_dirty = True
    return deck


def _synthesize_grounded_offline_specs(
    topic: str,
    source_text: str,
    deck_style: str,
    slide_count: int,
    lang: str,
) -> List[Dict[str, Any]]:
    """Build honest, structured slides from pasted source text OR transparent draft templates without hallucinated numbers."""
    src = (source_text or "").strip()
    is_id = (lang or "id").lower() == "id"
    specs: List[Dict[str, Any]] = []

    if src:
        sections: List[Tuple[str, List[str]]] = []
        cur_hdr = topic.strip() or ("Ringkasan Materi" if is_id else "Presentation Overview")
        cur_lines: List[str] = []
        for raw in src.splitlines():
            ln = raw.strip()
            if not ln:
                continue
            is_heading = (
                ln.startswith("#")
                or re.match(r"^(bab\s+[ivx0-9]+|chapter\s+\d+|\d+\.\s+[A-Z])", ln, re.I)
                or (len(ln) <= 64 and ln.endswith(":") and not ln.startswith(("-", "*", "•")))
            )
            if is_heading:
                if cur_lines:
                    sections.append((cur_hdr, cur_lines))
                cur_hdr = ln.lstrip("#").rstrip(":").strip()
                cur_lines = []
            else:
                cur_lines.append(ln)
        if cur_lines:
            sections.append((cur_hdr, cur_lines))

        # Split overloaded section(s) cleanly across requested slide budget
        if len(sections) < max(2, slide_count - 2) and len(sections) >= 1:
            rebuilt: List[Tuple[str, List[str]]] = []
            target_content = max(2, slide_count - 1)
            for shdr, slines in sections:
                if len(slines) >= 4 and len(rebuilt) + 1 < target_content:
                    non_metric = [ln for ln in slines if not re.match(r"^\s*[-*•]?\s*[A-Za-z0-9 _/()\-]{2,28}\s*[:=]\s*[-+]?\d", ln)]
                    metric_only = [ln for ln in slines if ln not in non_metric]
                    if len(non_metric) >= 2 and metric_only:
                        rebuilt.append((shdr, non_metric))
                        rebuilt.append(("Data & Metrics Overview" if not is_id else "Ringkasan Data & Metrik", metric_only))
                        continue
                    mid = (len(slines) + 1) // 2
                    rebuilt.append((shdr, slines[:mid]))
                    rebuilt.append((f"{shdr} (Part 2)" if not is_id else f"{shdr} (Lanjutan)", slines[mid:]))
                elif len(slines) == 1 and len(slines[0].split()) > 55:
                    sents = [s.strip() for s in re.split(r"(?<=[.!?])\s+", slines[0]) if s.strip()]
                    chunk_sz = max(2, (len(sents) + target_content - 1) // target_content)
                    for ci in range(0, len(sents), chunk_sz):
                        grp = sents[ci:ci + chunk_sz]
                        hdr_words = grp[0].split()[:5]
                        rebuilt.append((" ".join(hdr_words).rstrip(".,;:"), grp))
                else:
                    rebuilt.append((shdr, slines))
            sections = rebuilt

        sub = (
            f"Disusun otomatis dari materi sumber ({len(src.split())} kata • 0% data rekayasa)"
            if is_id else
            f"Synthesized directly from source material ({len(src.split())} words • Zero fabricated data)"
        )
        specs.append({
            "layout": "hero_title",
            "title": topic.strip() or (sections[0][0] if sections else "Presentation"),
            "subtitle": sub,
            "notes": f"Title slide grounded from {len(sections)} extracted source section(s).",
        })

        tbl_rows = _extract_grounded_table(src)
        metrics = _extract_grounded_metrics(src)
        sec_list = sections[:max(2, slide_count - 1)]
        chart_idx = -1
        if len(metrics) >= 3:
            for j, (shdr, slines) in enumerate(sec_list):
                txt_j = f"{shdr} {' '.join(slines)}".lower()
                if any(k in txt_j for k in ("benchmark", "hasil", "metrik", "metric", "data", "evaluasi", "result")):
                    chart_idx = j
                    break
            if chart_idx < 0:
                chart_idx = len(sec_list) - 1
        tbl_idx = -1
        if tbl_rows is not None:
            tbl_idx = 0 if chart_idx != 0 else (1 if len(sec_list) > 1 else 0)

        for idx_s, (shdr, slines) in enumerate(sec_list):
            raw_sec = "\n".join(slines)
            bullets = _condense_to_bullets(raw_sec, max_bullets=5, max_words=15)
            if not bullets:
                bullets = [f"• {shdr}"]
            has_chart_here = (idx_s == chart_idx and len(metrics) >= 3)
            has_tbl_here = (idx_s == tbl_idx and tbl_rows is not None and not has_chart_here)
            low_ctx = f"{shdr} {raw_sec[:220]}".lower()
            if has_chart_here or has_tbl_here:
                auto_layout = "title_content"
            elif any(k in low_ctx for k in ("metod", "tahap", "alur", "step", "roadmap", "timeline", "proses")):
                auto_layout = "timeline_flow" if len(bullets) >= 2 else "title_content"
            elif idx_s == len(sec_list) - 1 and len(sec_list) >= 3:
                auto_layout = "closing_hero"
            elif len(bullets) in (2, 3, 4) and (idx_s == 0 or idx_s % 2 == 1):
                auto_layout = "card_grid"
            else:
                auto_layout = "two_column" if len(bullets) >= 4 else "title_content"
            entry: Dict[str, Any] = {
                "layout": auto_layout,
                "title": shdr,
                "bullets": bullets,
                "notes": raw_sec[:700],
            }
            if has_chart_here:
                entry["chart"] = {
                    "title": shdr if len(shdr) <= 32 else "Extracted Source Metrics",
                    "categories": [m[0] for m in metrics],
                    "values": [m[1] for m in metrics],
                }
            elif has_tbl_here:
                entry["table"] = tbl_rows
            specs.append(entry)
        return specs

    # Topic-only mode: explicit structural templates without inventing fake metrics
    clean_topic = topic.strip() or ("Presentasi Utama" if is_id else "Key Presentation")
    blueprints = {
        "skripsi_sidang": [
            ("hero_title", clean_topic, "Presentasi Sidang Skripsi / Tugas Akhir • [Nama Mahasiswa] • [NIM]"),
            ("card_grid", "1. Latar Belakang & Rumusan Masalah", [
                f"Urgensi Masalah: Konteks utama penelitian mengenai {clean_topic}",
                "Celah Riset: Identifikasi permasalahan nyata di objek kajian",
                "Rumusan Masalah: Pertanyaan inti penelitian (Bab I)",
                "Tujuan & Batasan: Target capaian dan ruang lingkup studi",
            ]),
            ("two_column", "2. Landasan Teori & Penelitian Terdahulu", [
                "Teori inti dan definisi variabel penelitian [Sitasi Bab II]",
                "Ringkasan 2–3 studi terdahulu yang relevan",
                "Research gap yang menjadi pembeda skripsi ini",
                "Kerangka pemikiran & hipotesis penelitian",
            ]),
            ("timeline_flow", "3. Metodologi & Alur Penelitian", [
                "Desain Riset: Jenis & pendekatan [Kuantitatif / R&D]",
                "Data & Sampel: Populasi, teknik sampling, dan instrumen [N]",
                "Analisis Model: Uji validitas, reliabilitas, & pemodelan",
                "Evaluasi Akhir: Pengujian akurasi / hipotesis terhadap target",
            ]),
            ("comparison", "4. Hasil Pengujian & Pembahasan", [
                "Ringkasan temuan utama pengujian terhadap hipotesis [isi hasil asli Anda]",
                "Perbandingan kondisi sebelum vs sesudah / antar variabel",
                "Interpretasi hasil dikaitkan dengan teori pada Bab II",
                "Keterbatasan teknis yang ditemukan selama eksperimen",
            ]),
            ("closing_hero", "5. Kesimpulan, Kontribusi & Tanya Jawab", [
                "Jawaban ringkas dan lugas atas seluruh Rumusan Masalah",
                "Kontribusi praktis dan akademik dari hasil penelitian",
                "Saran pengembangan untuk peneliti selanjutnya",
                "Terima kasih — Siap Menerima Masukan Dewan Penguji",
            ]),
        ],
        "lecture_seminar": [
            ("hero_title", clean_topic, "Materi Kuliah & Diskusi Seminar • Program Studi"),
            ("card_grid", "Tujuan Pembelajaran & Peta Konsep", [
                f"Fondasi: Memahami konsep dasar tentang {clean_topic}",
                "Analisis: Mengkaji studi kasus dan penerapan praktis",
                "Evaluasi: Menyusun argumen kritis untuk diskusi kelas",
            ]),
            ("two_column", "Konsep Inti & Terminologi", [
                "Definisi utama dan komponen penyusun topik",
                "Hubungan sebab-akibat serta prinsip kerja utama",
                "Perbandingan pendekatan klasik vs pendekatan modern",
                "Parameter evaluasi keberhasilan [isi referensi kuliah]",
            ]),
            ("timeline_flow", "Alur Studi Kasus & Implementasi", [
                "Konteks Kasus: Identifikasi situasi nyata di lapangan",
                "Penerapan Konsep: Cara kerja metode / kerangka teori",
                "Tantangan & Solusi: Hambatan teknis & mitigasi praktis",
            ]),
            ("closing_hero", "Ringkasan & Pertanyaan Diskusi", [
                "3 poin rangkuman materi inti hari ini",
                "Pertanyaan pemantik diskusi kelompok",
                "Referensi bacaan lanjutan [isi buku/jurnal]",
            ]),
        ],
        "tech_architecture": [
            ("hero_title", clean_topic, "Architecture Overview, System Design & Engineering Roadmap"),
            ("card_grid", "Problem Statement & Core Pillars", [
                f"Challenge: Technical scope addressed by {clean_topic}",
                "Reliability: Latency, correctness, and resilience constraints",
                "Interfaces: Clean modular boundaries & integration endpoints",
            ]),
            ("timeline_flow", "System Architecture & Data Pipeline", [
                "Input Layer: Schema validation & authentication checks",
                "Core Engine: Deterministic business logic & processing",
                "Storage & API: Persistent state & standardized responses",
                "Observability: Automated tests, logging & error bounds",
            ]),
            ("comparison", "Design Trade-Offs & Validation", [
                "Chosen architecture vs alternative approaches",
                "Verification plan: unit tests, load checks, and edge cases",
                "Measured benchmark [insert verified test metrics]",
            ]),
            ("closing_hero", "Implementation Roadmap & Next Steps", [
                "Phase 1: Core foundation and automated test suite",
                "Phase 2: Integration, security audit, and documentation",
                "Immediate engineering owners and open architecture decisions",
            ]),
        ],
        "pitch_deck": [
            ("hero_title", clean_topic, "Proposal Inisiatif, Nilai Manfaat & Rencana Eksekusi"),
            ("card_grid", "Masalah & Kebutuhan Pengguna", [
                f"Hambatan Utama: Masalah nyata di balik {clean_topic}",
                "Segmen Terdampak: Pihak yang paling membutuhkan solusi",
                "Celah Solusi Lama: Mengapa pendekatan saat ini belum memadai",
            ]),
            ("two_column", "Solusi yang Diusulkan", [
                "Cara kerja solusi dan fitur/program inti",
                "Keunggulan utama dan nilai tambah yang ditawarkan",
                "Lingkup pelaksanaan tahap awal (pilot)",
                "Kebutuhan sumber daya & mitra kolaborasi",
            ]),
            ("timeline_flow", "Rencana Kerja & Indikator Keberhasilan", [
                "Persiapan: Desain program, tim & kebutuhan dasar",
                "Uji Coba (Pilot): Eksekusi terukur pada kelompok kecil",
                "Evaluasi & Skala: Review KPI [isi target resmi tim Anda]",
            ]),
            ("closing_hero", "Tim, Timeline & Tindak Lanjut", [
                "Pembagian peran tim pelaksana secara akuntabel",
                "Jadwal pencapaian mingguan/bulanan",
                "Persetujuan dan langkah tindak lanjut berikutnya",
            ]),
        ],
        "executive": [
            ("hero_title", clean_topic, "Structured Executive Overview • Zero Fabricated Metrics"),
            ("card_grid", "Agenda & Executive Pillars", [
                f"Objective: Primary strategic scope for {clean_topic}",
                "Key Challenges: Bottlenecks and decisions required",
                "Evaluation: Options assessment & risk trade-offs",
                "Execution: Accountable action plan and checkpoints",
            ]),
            ("two_column", "Key Findings & Current Baseline", [
                "Verified operational observations [insert your source facts]",
                "Strengths to preserve and bottlenecks to resolve",
                "Stakeholder impact across teams or departments",
                "Data gaps or assumptions requiring confirmation",
            ]),
            ("comparison", "Options Comparison & Recommendation", [
                "Option A (Incremental) vs Option B (Recommended)",
                "Resource requirements, timeline, and risk profile",
                "Expected impact [add validated KPI targets]",
            ]),
            ("closing_hero", "Action Plan & Next Decisions", [
                "Immediate priorities with accountable owners",
                "Milestone review dates and escalation checkpoints",
                "Open decisions requested in this meeting",
            ]),
        ],
    }
    chosen = blueprints.get(deck_style, blueprints["executive"])
    for idx_b, item in enumerate(chosen[:max(3, slide_count)]):
        if idx_b == 0:
            specs.append({"layout": item[0], "title": item[1], "subtitle": item[2], "notes": "Title slide."})
        else:
            specs.append({"layout": item[0], "title": item[1], "bullets": item[2], "notes": f"Notes for {item[1]}."})
    # Pad extra sections cleanly if user requested more slides than base blueprint
    while len(specs) < slide_count:
        n = len(specs) + 1
        specs.append({
            "layout": "title_content",
            "title": f"{clean_topic} — Bagian Lanjutan {n}",
            "bullets": [
                "Tambahkan poin pendukung atau bukti empiris dari sumber Anda",
                "Rinci implikasi praktis atau analisis tambahan",
            ],
            "notes": f"Additional structured slide #{n}.",
        })
    return specs


def _parse_ai_slide_specs(raw_text: str) -> Optional[List[Dict[str, Any]]]:
    s = (raw_text or "").strip()
    s = re.sub(r"^```(?:json)?\s*", "", s, flags=re.I)
    s = re.sub(r"\s*```$", "", s)
    m = re.search(r"\[.*\]", s, flags=re.S)
    if not m:
        return None
    try:
        arr = json.loads(m.group(0))
        if isinstance(arr, list) and arr and all(isinstance(x, dict) for x in arr):
            return arr
    except Exception:
        return None
    return None


def _resolve_endpoint(provider: str, cfg: Dict[str, Any], info: Dict[str, Any]) -> str:
    prov_url = str(cfg.get(f"{provider}_url") or "").strip()
    if prov_url:
        return prov_url
    if provider == "ollama" and cfg.get("ollama_url"):
        return str(cfg["ollama_url"]).strip()
    if provider == "custom" and cfg.get("custom_ai_url"):
        return str(cfg["custom_ai_url"]).strip()
    return str(info.get("url") or "")


def generate_ai_slide_deck(
    topic: str,
    source_text: str = "",
    deck_style: str = "executive",
    slide_count: int = 6,
    theme_id: str = "corporate_coral",
    lang: str = "id",
    cfg: Optional[Dict[str, Any]] = None,
) -> Tuple[DeckModel, str]:
    """Generate an entire multi-slide DeckModel prioritizing zero-credit/unlimited AI & zero hallucination."""
    c = dict(cfg or {})
    provider = str(c.get("ai_provider") or "local").lower()
    info = PROVIDER_INFO.get(provider, PROVIDER_INFO["local"])
    model_name = str(c.get(f"{provider}_model") or info["default_model"]).strip() or info["default_model"]
    api_key = str(c.get(f"{provider}_api_key") or "").strip()
    endpoint = _resolve_endpoint(provider, c, info)

    clamped_count = max(3, min(12, int(slide_count or 6)))
    clean_topic = (topic or "").strip() or "Untitled AI Presentation"
    eff_source = (source_text or "").strip()

    tag_map = {
        "skripsi_sidang": "SKRIPSI / THESIS DEFENSE",
        "lecture_seminar": "LECTURE & SEMINAR",
        "tech_architecture": "SYSTEM ARCHITECTURE",
        "pitch_deck": "PROPOSAL & PITCH",
        "executive": "EXECUTIVE BRIEFING",
    }
    eyebrow = tag_map.get(deck_style, "EXECUTIVE DECK")

    # Try unlimited local LLM or configured free-tier API if active & eligible
    if provider != "local" and (not info.get("needs_key") or api_key):
        try:
            ep = _ensure_http_url(endpoint)
            sys_msg = (
                "You are AutoXslide Grounded Aesthetic Deck Architect. Return ONLY a valid JSON array of slide objects.\n"
                "Schema per slide: {\"layout\": \"hero_title\"|\"card_grid\"|\"timeline_flow\"|\"two_column\"|\"comparison\"|\"title_content\"|\"closing_hero\", "
                "\"title\": str, \"subtitle\": str (for hero_title), \"bullets\": [str, ...], \"notes\": str}.\n"
                "CRITICAL ANTI-HALLUCINATION RULE: Never invent fake statistics, percentages, revenue, or citations not present in Source Material. "
                "Vary visual layouts (use hero_title first, card_grid for pillars, timeline_flow for steps/methodology, closing_hero at end)."
            )
            usr_msg = (
                f"Topic/Title: {clean_topic}\nStyle: {deck_style}\nLanguage: {lang}\nTarget Slides: {clamped_count}\n\n"
                f"Source Material (use ONLY facts from below when provided):\n{eff_source[:6000] if eff_source else '(None — create grounded structural draft)'}"
            )
            payload = {
                "model": model_name,
                "messages": [{"role": "system", "content": sys_msg}, {"role": "user", "content": usr_msg}],
                "temperature": 0.2,
                "max_tokens": 1800,
            }
            headers = {"Content-Type": "application/json"}
            if api_key:
                headers["Authorization"] = f"Bearer {api_key}"
            req = urllib.request.Request(ep, data=json.dumps(payload).encode("utf-8"), headers=headers, method="POST")
            with urllib.request.urlopen(req, timeout=30) as resp:
                data = json.loads(resp.read(4 * 1024 * 1024).decode("utf-8"))
            raw_content = data["choices"][0]["message"]["content"]
            specs = _parse_ai_slide_specs(raw_content)
            if specs:
                deck = _build_slides_from_specs(clean_topic, specs, theme_id=theme_id, eyebrow_tag=eyebrow)
                return deck, f"Generated {len(deck.slides)} aesthetic slides via {info['label']} ({model_name})."
        except Exception as ex:
            specs = _synthesize_grounded_offline_specs(clean_topic, eff_source, deck_style, clamped_count, lang)
            deck = _build_slides_from_specs(clean_topic, specs, theme_id=theme_id, eyebrow_tag=eyebrow)
            return deck, (
                f"{info['label']} unreachable or invalid JSON ({ex}). "
                f"Built {len(deck.slides)} grounded aesthetic slides via Built-in Unlimited Offline Synthesizer (0 hallucinated numbers)."
            )

    specs = _synthesize_grounded_offline_specs(clean_topic, eff_source, deck_style, clamped_count, lang)
    deck = _build_slides_from_specs(clean_topic, specs, theme_id=theme_id, eyebrow_tag=eyebrow)
    src_note = "from pasted/imported source text" if eff_source else f"using '{deck_style}' grounded aesthetic blueprint"
    return deck, f"Generated {len(deck.slides)} aesthetic slides via Built-in Unlimited AI (Offline, 0 Credit) {src_note}."


def apply_ai_suggestion(deck: DeckModel, sug: SlideActionSuggestion) -> str:
    """Apply an AssistantReply action cleanly onto DeckModel with undo support."""
    if not sug or sug.action_type == "none":
        return "No canvas change requested."
    p = sug.params
    if sug.action_type == "add_slide":
        slide = deck.add_slide(
            layout=str(p.get("layout") or "title_content"),
            insert_after=deck.active_slide_idx,
            title_text=str(p.get("title") or "New Slide"),
            body_text=str(p.get("body") or ""),
            notes=str(p.get("notes") or ""),
        )
        return f"Added slide #{deck.active_slide_idx + 1}: {slide.title}"
    if sug.action_type == "update_notes":
        slide = deck.active_slide
        if slide is None:
            return "No active slide."
        deck.push_undo()
        slide.notes = str(p.get("notes") or "")
        deck.is_dirty = True
        return f"Updated speaker notes for Slide {deck.active_slide_idx + 1}."
    if sug.action_type == "condense_slide":
        slide = deck.active_slide
        if slide is None:
            return "No active slide."
        deck.push_undo()
        changed = 0
        for el in slide.elements:
            if not getattr(el, "visible", True) or el.role in ("title", "subtitle", "footer", "accent_bar"):
                continue
            if el.kind in ("text", "round_rect", "callout", "kpi_card") and el.text.strip():
                lines = [ln.strip("•- ").strip() for ln in el.text.splitlines() if ln.strip()]
                condensed = []
                for ln in lines[:5]:
                    words = ln.split()
                    if len(words) > 12:
                        condensed.append("• " + " ".join(words[:12]) + "...")
                    else:
                        condensed.append("• " + ln)
                el.text = "\n".join(condensed)
                changed += 1
        deck.is_dirty = True
        return f"Condensed {changed} body block(s) on Slide {deck.active_slide_idx + 1}."
    if sug.action_type == "add_chart":
        slide = deck.active_slide
        if slide is None:
            return "No active slide."
        deck.push_undo()
        th = deck.theme
        ch = SlideElement(
            kind=str(p.get("kind") or "chart_bar"), x=80.0, y=125.0, w=520.0, h=280.0,
            fill_color=th.surface, border_color=th.border, border_width=1.0, corner_radius=10.0,
            text_color=th.text,
            chart_data={
                "title": str(p.get("title") or "Key Metrics"),
                "categories": list(p.get("categories") or ["Q1", "Q2", "Q3", "Q4"]),
                "series": list(p.get("series") or [{"name": "Actual", "values": [24, 42, 65, 88]}]),
                "palette": list(th.chart_palette), "text_color": th.text,
            },
        )
        slide.elements.append(ch)
        deck.is_dirty = True
        return f"Inserted chart onto Slide {deck.active_slide_idx + 1}."
    if sug.action_type == "add_table":
        slide = deck.active_slide
        if slide is None:
            return "No active slide."
        deck.push_undo()
        th = deck.theme
        tbl = SlideElement(
            kind="table", x=80.0, y=130.0, w=540.0, h=220.0,
            fill_color=th.surface, border_color=th.primary, border_width=1.0, text_color=th.text,
            font_size=13.0,
            table_data=list(p.get("table_data") or [["Metric", "Q1", "Q2", "Q3"], ["Revenue", "$1.2M", "$1.5M", "$1.9M"]]),
        )
        slide.elements.append(tbl)
        deck.is_dirty = True
        return f"Inserted table onto Slide {deck.active_slide_idx + 1}."
    if sug.action_type == "apply_theme":
        tid = str(p.get("theme_id") or "corporate_coral")
        deck.apply_theme(tid, recolor_slides=True)
        return f"Applied theme: {DECK_THEMES.get(tid, deck.theme).name}"
    if sug.action_type == "audit_fix":
        fixed = auto_fix_deck_issues(deck)
        return f"Auto-fixed {fixed} readability/layout issue(s)."
    if sug.action_type in ("restyle_cards", "restyle_timeline"):
        slide = deck.active_slide
        if slide is None:
            return "No active slide."
        items: List[str] = []
        for el in slide.elements:
            if el.role in ("title", "subtitle", "footer", "accent_bar"):
                continue
            for ln in (el.text or "").splitlines():
                clean_ln = re.sub(r"^(?:STEP\s*\d+\s*[:|\-]*|[•\-*]+|\d+[.)])\s*", "", ln.strip(), flags=re.I).strip()
                if clean_ln and len(clean_ln) > 2:
                    items.append(clean_ln)
        if not items:
            return "Active slide has no body points to transform."
        deck.push_undo()
        mode = "card_grid" if sug.action_type == "restyle_cards" else "timeline_flow"
        styled = _make_aesthetic_slide(
            deck,
            {"layout": mode, "title": slide.title, "bullets": items[:4], "notes": slide.notes},
            idx=deck.active_slide_idx,
        )
        slide.elements = styled.elements
        slide.layout = mode
        deck.is_dirty = True
        return f"Converted Slide {deck.active_slide_idx + 1} into aesthetic {mode.replace('_', ' ')} layout ({min(4, len(items))} blocks)."
    if sug.action_type == "beautify_deck":
        fixed = auto_fix_deck_issues(deck)
        added_bars = 0
        deck.push_undo()
        th = deck.theme
        for sl in deck.slides:
            if not any(e.role == "accent_bar" for e in sl.elements):
                sl.elements.insert(0, SlideElement(kind="rect", x=0.0, y=0.0, w=960.0, h=6.0, fill_color=th.primary, role="accent_bar"))
                added_bars += 1
        deck.is_dirty = True
        return f"Beautified deck: fixed {fixed} contrast/font issue(s) and added {added_bars} theme accent header bar(s)."
    return "Action complete."


_GREETING_RE = re.compile(
    r"^(hi|hey|hello|halo|hai|yo|hola|bonjour|nihao|你好|apa kabar|good morning|good afternoon|"
    r"good evening|selamat pagi|selamat siang|selamat sore|selamat malam|thanks|thank you|makasih|terima kasih)[!.? ]*$"
)


def _is_non_slide_general_question(low: str) -> bool:
    slide_terms = (
        "slide", "deck", "presentasi", "presentation", "agenda", "kpi", "grafik", "chart",
        "tabel", "table", "notes", "catatan", "pembicara", "audit", "kontras", "contrast",
        "font", "ringkas", "singkat", "padat", "condense", "bullet", "tema", "theme", "layout",
    )
    if any(t in low for t in slide_terms):
        return False
    general_cues = (
        "siapa", "siapakah", "artis", "aktor", "presiden", "menteri", "ibukota", "ibu kota",
        "negara", "kota", "film", "lagu", "bola", "sejarah", "cuaca", "berita", "terbaik",
        "menurutmu", "menurut anda", "kenapa ", "mengapa ", "kapan ", "dimana ", "di mana ",
        "who is ", "who are ", "what is the capital", "weather", "best ",
    )
    return any(c in low for c in general_cues)


def _answer_custom_query(
    q: str, provider_label: str, model_name: str, persona_id: str, lang: str = "id"
) -> Optional[str]:
    low = q.lower().strip()
    now = datetime.now()
    days_id = ["Senin", "Selasa", "Rabu", "Kamis", "Jumat", "Sabtu", "Minggu"]
    day_id = days_id[now.weekday()]
    day_en = now.strftime("%A")

    if re.search(
        r"\b(hari ini hari apa|sekarang hari apa|hari apa sekarang|hari apa ini|tanggal berapa|jam berapa|"
        r"what day is (?:it|today)|what is today'?s date|what date is it|what time is it)\b",
        low,
    ):
        return f"{day_id} ({day_en}), {now.strftime('%d %B %Y')} • {now.strftime('%H:%M')} (waktu sistem lokal)."
    if re.search(
        r"\b(apa model ai|model ai apa|pakai ai apa|pakai model apa|siapa kamu|siapa anda|"
        r"what ai model|which model|what model are you|who are you|active model)\b",
        low,
    ):
        p_name = next((p["name"] for p in AI_PERSONA_PRESETS if p["id"] == persona_id), AI_PERSONA_PRESETS[0]["name"])
        if "built-in" in provider_label.lower() or "local" in provider_label.lower():
            return (
                f"Engine aktif: Built-in Slide AI (offline, tanpa model LLM eksternal).\n"
                f"Persona aktif: {p_name}.\n"
                "Untuk memakai LLM eksternal (Ollama, Gemini, Groq, OpenRouter, DeepSeek, Kimi, Zhipu), pilih di 'API...'."
                if lang == "id" else
                f"Active Engine: Built-in Slide AI (offline, no external LLM loaded).\nActive Persona: {p_name}."
            )
        return f"Engine: {provider_label} | Model: {model_name} | Persona: {p_name}."
    return None


def _ask_offline_slide_ai(
    deck: DeckModel,
    prompt: str,
    skill_id: str,
    persona_id: str,
    lang: str = "id",
    history: Optional[List[Tuple[str, str]]] = None,
) -> AssistantReply:
    q = prompt.strip()
    low = q.lower()
    if not q:
        return AssistantReply(
            text="Masukkan instruksi atau pertanyaan mengenai presentasi Anda." if lang == "id"
            else "Enter a presentation request or question.",
            provider="Built-in Free AI",
        )

    meta_ans = _answer_custom_query(q, "Built-in Slide AI (Offline)", "builtin-slide-ai", persona_id, lang=lang)
    if meta_ans:
        return AssistantReply(text=meta_ans, provider="Built-in Free AI", model="builtin-slide-ai")

    cur = deck.active_slide
    cur_idx = deck.active_slide_idx + 1

    # 0. Greetings & Help (never trigger slide edits or raw summaries)
    if _GREETING_RE.fullmatch(low):
        msg = (
            f"Halo! Saya Local Free AI untuk AutoXslide (Offline, Tanpa Kredit).\n"
            f"Deck aktif: '{deck.title}' ({len(deck.slides)} slide) | Slide #{cur_idx}: '{cur.title if cur else ''}'.\n"
            "Contoh perintah yang bisa Anda ketik:\n"
            "- 'beautify deck' (percantik tipografi & hierarki semua slide)\n"
            "- 'ubah slide ini jadi card grid' / 'ubah jadi timeline'\n"
            "- 'audit deck ini'\n"
            "- 'siapkan Q&A penguji / tanya jawab'\n"
            "- 'buat slide strategi Q1' / 'buat catatan pembicara'"
            if lang == "id" else
            f"Hello! I am Local Free AI for AutoXslide (Offline, Zero Credit).\n"
            f"Active deck: '{deck.title}' ({len(deck.slides)} slides) | Slide #{cur_idx}: '{cur.title if cur else ''}'.\n"
            "Try asking:\n"
            "- 'beautify deck' (harmonize typography & accent bars across slides)\n"
            "- 'restyle as card grid' / 'convert to timeline flow'\n"
            "- 'audit deck'\n"
            "- 'prepare Q&A defense questions'\n"
            "- 'create Q1 strategy slide' / 'draft speaker notes'"
        )
        return AssistantReply(text=msg, provider="Built-in Free AI", model="builtin-slide-ai")

    if low in ("help", "bantuan", "menu", "what can you do", "bisa apa", "?"):
        msg = (
            f"Deck aktif: '{deck.title}' ({len(deck.slides)} slide, tema {deck.theme.name}).\n"
            "Kemampuan offline: AI Slide Maker aesthetic (hero, card grid, timeline), beautify seluruh deck, "
            "ubah layout ke card grid / timeline, ringkas bullet, buat catatan pembicara, simulasi Q&A, dan audit keterbacaan/kontras."
            if lang == "id" else
            f"Active deck: '{deck.title}' ({len(deck.slides)} slides, theme {deck.theme.name}).\n"
            "Offline capabilities: aesthetic AI Slide Maker (hero, card grid, timeline), beautify entire deck, "
            "restyle slides to cards/timeline, condense bullets, speaker notes, Q&A prep, and readability/contrast audit."
        )
        return AssistantReply(text=msg, provider="Built-in Free AI", model="builtin-slide-ai")

    # 0b. Aesthetic Deck Beautifier & Layout Restyle Actions (Cards Grid / Timeline Flow)
    if any(k in low for k in ("beautify", "percantik", "polish", "estetik", "aesthetic", "harmonize", "upgrade visual")):
        return AssistantReply(
            text=(
                f"Siap mempercantik seluruh {len(deck.slides)} slide di '{deck.title}' agar selaras dengan palet tema '{deck.theme.name}' "
                f"(penyelarasan font, accent bar atas, kontras latar, serta pembatas kartu yang rapi)."
                if lang == "id" else
                f"Ready to polish all {len(deck.slides)} slides in '{deck.title}' using the '{deck.theme.name}' palette "
                f"(harmonized typography, accent bars, surface contrast, and clean border radius)."
            ),
            provider="Built-in Unlimited AI",
            action=SlideActionSuggestion("beautify_deck", "Beautify All Slides"),
        )

    if any(k in low for k in ("card grid", "cards grid", "jadi card", "jadi kartu", "restyle card", "grid layout")):
        return AssistantReply(
            text=(
                f"Siap mengubah isi Slide #{cur_idx} ('{cur.title if cur else ''}') menjadi tata letak 3–4 Card Grid modern lengkap dengan nomor badge dan accent strip."
                if lang == "id" else
                f"Ready to transform Slide #{cur_idx} ('{cur.title if cur else ''}') into a clean Card Grid layout with numbered badges and accent strips."
            ),
            provider="Built-in Unlimited AI",
            action=SlideActionSuggestion("restyle_cards", "Restyle Slide as Card Grid"),
        )

    if any(k in low for k in ("timeline", "alir", "tahapan", "roadmap", "step flow", "alur proses")):
        return AssistantReply(
            text=(
                f"Siap menata ulang poin di Slide #{cur_idx} ('{cur.title if cur else ''}') menjadi Timeline Flow horizontal dengan indikator tahap STEP 1..N."
                if lang == "id" else
                f"Ready to convert Slide #{cur_idx} ('{cur.title if cur else ''}') into a horizontal Timeline Flow diagram with STEP badges."
            ),
            provider="Built-in Unlimited AI",
            action=SlideActionSuggestion("restyle_timeline", "Restyle Slide as Timeline Flow"),
        )

    # 0c. Q&A Defense / Executive / Audience Anticipation (anchored ONLY to actual deck text)
    if any(k in low for k in ("tanya jawab", "penguji", "qa prep", "q&a", "simulasi sidang", "pertanyaan audiens", "critic", "challenger")):
        all_titles = [sl.title for sl in deck.slides if sl.title.strip()][:5]
        cur_pts = [el.text.splitlines()[0].strip() for el in (cur.elements if cur else []) if el.role != "title" and el.text.strip()][:3]
        focus_title = cur.title if cur else (all_titles[0] if all_titles else deck.title)
        evidence_ref = "; ".join(cur_pts) if cur_pts else focus_title
        hist_hint = f" (melanjutkan topik sebelumnya)" if history and lang == "id" else ""
        qas = (
            f"Simulasi Tanya-Jawab berbasis isi Slide #{cur_idx} '{focus_title}'{hist_hint}:\n"
            f"1. Mengapa fokus utama pada '{focus_title}' lebih efektif dibanding pendekatan baseline? [Rujukan Anda: {evidence_ref[:90]}]\n"
            f"2. Metrik atau batasan apa yang paling menentukan validitas klaim di slide ini? (Pastikan menjawab dengan angka/bukti asli dari data Anda).\n"
            f"3. Apa langkah mitigasi jika asumsi pada '{all_titles[-1] if all_titles else focus_title}' berubah?\n"
            "Tip: Klik Apply untuk menyimpan panduan Q&A ini ke Speaker Notes slide aktif."
            if lang == "id" else
            f"Grounded Q&A Prep based on Slide #{cur_idx} '{focus_title}':\n"
            f"1. Why is this approach on '{focus_title}' preferable to the baseline? [Anchored text: {evidence_ref[:90]}]\n"
            f"2. Which constraint or metric most strongly bounds the validity of these results?\n"
            f"3. How does '{all_titles[-1] if all_titles else focus_title}' handle edge cases or execution risks?\n"
            "Tip: Click Apply to append this Q&A guide to the active slide's Speaker Notes."
        )
        return AssistantReply(
            text=qas,
            provider="Built-in Unlimited AI",
            action=SlideActionSuggestion("update_notes", "Add Q&A Prep to Notes", {"notes": qas}),
        )

    # Intent 1: Audit / Fix / Clutter / Contrast
    if skill_id == "design_audit" or any(k in low for k in ("audit", "rapikan", "kontras", "contrast", "font", "baca", "perbaiki")):
        issues = audit_deck(deck)
        if not issues:
            return AssistantReply(
                text=f"Deck '{deck.title}' ({len(deck.slides)} slides): 0 readability/contrast issues found.",
                provider="Built-in Free AI",
            )
        top = "\n".join(f"- [{i.severity.upper()}] {i.message}" for i in issues[:6])
        return AssistantReply(
            text=f"Found {len(issues)} issue(s) across {len(deck.slides)} slides:\n{top}",
            provider="Built-in Free AI",
            action=SlideActionSuggestion("audit_fix", "Auto-Fix Issues"),
        )

    # Intent 1b: Multi-Slide Full Deck / Skripsi / Presentasi Generator
    if any(k in low for k in ("full deck", "ai slide maker", "buatkan presentasi", "buat presentasi", "presentasi skripsi", "generate presentation", "multi slide")):
        style = "skripsi_sidang" if any(w in low for w in ("skripsi", "thesis", "sidang", "ta ")) else "executive"
        clean_t = re.sub(r"^(buatkan|buat|generate|create)\s+(presentasi|deck|slide\s*maker)?\s*", "", q, flags=re.I).strip() or deck.title
        return AssistantReply(
            text=f"Siap membuat presentasi penuh '{clean_t}' ({style}) secara gratis & unlimited. Klik Apply untuk membuka AI Slide Maker.",
            provider="Built-in Unlimited AI",
            action=SlideActionSuggestion("open_ai_slide_maker", "Open AI Slide Maker", {"topic": clean_t, "style": style}),
        )

    # Intent 2: Speaker Notes
    if skill_id == "speaker_coach" or any(k in low for k in ("notes", "catatan", "script", "pembicara", "bicara", "talking point")):
        title = cur.title if cur else deck.title
        facts = [el.text.splitlines()[0] for el in (cur.elements if cur else []) if el.role != "title" and el.text.strip()][:3]
        draft = f"Open Slide {cur_idx} ({title}) by stating the core takeaway. Key points to cover: " + (
            "; ".join(facts) if facts else "walk audience through the visual evidence and close with next steps."
        )
        return AssistantReply(
            text=f"Draft Speaker Notes for Slide {cur_idx}:\n{draft}",
            provider="Built-in Free AI",
            action=SlideActionSuggestion("update_notes", "Apply Notes to Slide", {"notes": draft}),
        )

    # Intent 3: Condense / Shorten / Bulletize
    if skill_id == "copywriter" or any(k in low for k in ("ringkas", "singkat", "padat", "shorten", "condense", "bullet")):
        return AssistantReply(
            text=f"Slide {cur_idx} ('{cur.title if cur else ''}') can be tightened to <= 5 crisp bullets (max 12 words/line) for fast audience scanning.",
            provider="Built-in Free AI",
            action=SlideActionSuggestion("condense_slide", "Condense Slide Bullets"),
        )

    # Intent 4: KPI / Chart / Comparison Slide Creation
    if skill_id == "visual_layout" or any(k in low for k in ("kpi", "dashboard", "grafik", "chart", "banding", "compar")):
        layout = "comparison" if any(k in low for k in ("banding", "compar", "vs", "option")) else "kpi_dashboard"
        title_txt = "KPI Performance Snapshot" if layout == "kpi_dashboard" else "Strategic Options Comparison"
        return AssistantReply(
            text=f"Ready to insert a '{layout}' slide tailored to theme '{deck.theme.name}'. Click Apply to add it after Slide {cur_idx}.",
            provider="Built-in Unlimited AI",
            action=SlideActionSuggestion("add_slide", f"Add {title_txt}", {"layout": layout, "title": title_txt}),
        )

    # Intent 5: Create New Slide / Deck Outline
    if skill_id == "storyline" or any(k in low for k in ("buat slide", "new slide", "add slide", "create slide", "agenda")) or (
        "buatkan" in low and not _is_non_slide_general_question(low)
    ):
        topic = re.sub(r"^(buatkan|buat|create|add)\s+(slide\s+)?", "", q, flags=re.IGNORECASE).strip() or "Key Initiative"
        body = "• Objective & scope for stakeholders\n• Quantified baseline vs target metric\n• Execution owners & Q1-Q4 milestones"
        return AssistantReply(
            text=f"Prepared structured slide '{topic[:60]}' with 3 scannable bullets.",
            provider="Built-in Free AI",
            action=SlideActionSuggestion("add_slide", "Insert New Slide", {"layout": "title_content", "title": topic[:64], "body": body}),
        )

    if _is_non_slide_general_question(low):
        return AssistantReply(
            text=(
                f"Pertanyaan '{q}' bersifat pengetahuan umum dan tidak tersedia pada mode offline AutoXslide.\n"
                "Built-in Free AI berjalan offline khusus untuk desain & materi presentasi.\n"
                "Untuk tanya-jawab umum, pilih LLM eksternal (Gemini / Groq / OpenRouter / Ollama) via tombol 'API...'."
                if lang == "id" else
                f"'{q}' is a general-knowledge question outside offline slide design.\n"
                "Choose an external LLM (Gemini / Groq / OpenRouter / Ollama) via 'API...' for general Q&A."
            ),
            provider="Built-in Free AI",
        )

    # Clean unmatched fallback
    return AssistantReply(
        text=(
            f"Belum ada perintah slide yang cocok untuk '{q}'.\n"
            "Coba: 'audit deck', 'buat slide strategi AI', 'tambah KPI dashboard', 'buat catatan pembicara', atau 'ringkas bullet slide ini'."
            if lang == "id" else
            f"No matching slide command for '{q}'.\n"
            "Try: 'audit deck', 'create AI strategy slide', 'add KPI dashboard', 'draft speaker notes', or 'condense slide bullets'."
        ),
        provider="Built-in Free AI",
    )


def ask_presentation_assistant(
    deck: DeckModel,
    prompt: str,
    cfg: Dict[str, Any],
    skill_id: str = "auto",
    lang: Optional[str] = None,
    history: Optional[List[Tuple[str, str]]] = None,
) -> AssistantReply:
    eff_lang = str(lang or cfg.get("language") or "id")
    provider = str(cfg.get("ai_provider") or "local").lower()
    persona_id = str(cfg.get("ai_persona") or "direct")
    custom_persona = str(cfg.get("ai_custom_persona") or "")

    if provider == "local" or provider not in PROVIDER_INFO:
        return _ask_offline_slide_ai(deck, prompt, skill_id, persona_id, lang=eff_lang, history=history)

    info = PROVIDER_INFO[provider]
    model_name = str(cfg.get(f"{provider}_model") or info["default_model"]).strip() or info["default_model"]
    api_key = str(cfg.get(f"{provider}_api_key") or "").strip()
    endpoint = _resolve_endpoint(provider, cfg, info)

    meta_ans = _answer_custom_query(prompt, info["label"], model_name, persona_id, lang=eff_lang)
    if meta_ans:
        return AssistantReply(text=meta_ans, provider=info["label"], model=model_name)

    if info["needs_key"] and not api_key:
        return AssistantReply(
            text=f"{info['label']} requires an API key. Configure it in AI Engine settings or switch to Built-in Free AI / Ollama.",
            provider=info["label"],
            model=model_name,
        )

    try:
        endpoint = _ensure_http_url(endpoint)
        cur = deck.active_slide
        deck_outline = "; ".join(f"{i+1}. {sl.title}" for i, sl in enumerate(deck.slides[:15]))
        ctx_summary = (
            f"Presentation: {deck.title} | Slides ({len(deck.slides)}): {deck_outline} | Theme: {deck.theme.name} | Aspect: {deck.aspect}\n"
            f"Active Slide #{deck.active_slide_idx + 1}: {cur.title if cur else 'None'}\n"
            f"Notes: {(cur.notes[:200] if cur else '')}\n"
            f"Elements text: "
            + " | ".join(el.text.replace("\n", " ")[:120] for el in (cur.elements if cur else []) if el.text.strip())
        )
        persona_inst = resolve_persona_instruction(persona_id, custom_persona)
        sys_msg = (
            "You are AutoXslide AI, a concise expert presentation assistant.\n"
            f"Persona rule: {persona_inst}\n"
            f"Skill focus: {next((s['prompt'] for s in SLIDE_JOB_SKILLS if s['id'] == skill_id), 'General slide assistance')}\n"
            "Never fabricate numbers or slides not present in the context. Output plain concise text without filler."
        )
        messages: List[Dict[str, str]] = [{"role": "system", "content": sys_msg}]
        if history:
            for h_role, h_txt in history[-6:]:
                role = "assistant" if str(h_role).lower() == "assistant" else "user"
                clean_h = str(h_txt or "").strip()
                if clean_h:
                    messages.append({"role": role, "content": clean_h[:800]})
        messages.append({"role": "user", "content": f"Context:\n{ctx_summary}\n\nRequest: {prompt}"})
        payload = {
            "model": model_name,
            "messages": messages,
            "temperature": 0.25,
            "max_tokens": 700,
        }
        headers = {"Content-Type": "application/json"}
        if api_key:
            headers["Authorization"] = f"Bearer {api_key}"
        req = urllib.request.Request(endpoint, data=json.dumps(payload).encode("utf-8"), headers=headers, method="POST")
        with urllib.request.urlopen(req, timeout=25) as resp:
            data = json.loads(resp.read(4 * 1024 * 1024).decode("utf-8"))
        content = data["choices"][0]["message"]["content"].strip()
        return AssistantReply(text=content, provider=info["label"], model=model_name)
    except Exception as ex:
        fallback = _ask_offline_slide_ai(deck, prompt, skill_id, persona_id, lang=eff_lang, history=history)
        fallback.text = f"[{info['label']} unavailable: {ex}]\n\nOffline fallback:\n{fallback.text}"
        return fallback
