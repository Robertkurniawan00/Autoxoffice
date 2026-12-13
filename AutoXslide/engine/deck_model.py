"""
AutoXslide Presentation Deck Model.
Logical coordinate space: points (72 pt = 1 inch = 12,700 OOXML EMU):
- 16:9 Widescreen : 960.0 x 540.0 pt (13.333" x 7.5")
- 4:3  Standard   : 720.0 x 540.0 pt (10.000" x 7.5")
"""

from __future__ import annotations
from dataclasses import dataclass, field, asdict
from datetime import date
import json
import uuid
from typing import Any, Dict, List, Optional, Tuple


SLIDE_DIMENSIONS: Dict[str, Tuple[float, float]] = {
    "16:9": (960.0, 540.0),
    "4:3": (720.0, 540.0),
}

ELEMENT_KINDS: Tuple[str, ...] = (
    "text",
    "rect",
    "round_rect",
    "ellipse",
    "triangle",
    "diamond",
    "pentagon",
    "hexagon",
    "star_5",
    "chevron",
    "plus_cross",
    "cloud",
    "heart",
    "trapezoid",
    "parallelogram",
    "cylinder",
    "callout_round",
    "brace_left",
    "brace_right",
    "arrow_right",
    "line",
    "callout",
    "kpi_card",
    "badge",
    "table",
    "chart_bar",
    "chart_hbar",
    "chart_stacked",
    "chart_line",
    "chart_area",
    "chart_pie",
    "chart_doughnut",
    "image",
)

TRANSITIONS: Tuple[str, ...] = (
    "none",
    "fade",
    "slide_left",
    "slide_right",
    "zoom",
    "wipe",
    "push",
    "split",
    "morph",
    "cut",
)

ANIMATIONS: Tuple[str, ...] = (
    "none",
    "fade",
    "fly_in",
    "zoom",
    "wipe",
)

SLIDE_LAYOUTS: Tuple[str, ...] = (
    "title",
    "title_content",
    "two_column",
    "section_header",
    "comparison",
    "kpi_dashboard",
    "blank",
)


@dataclass
class SlideThemePreset:
    id: str
    name: str
    bg: str
    surface: str
    primary: str
    accent: str
    text: str
    muted: str
    border: str
    font_heading: str = "Segoe UI"
    font_body: str = "Segoe UI"
    chart_palette: Tuple[str, ...] = ("#D24726", "#2563EB", "#059669", "#D97706", "#7C3AED")


DECK_THEMES: Dict[str, SlideThemePreset] = {
    "corporate_coral": SlideThemePreset(
        id="corporate_coral",
        name="PowerPoint Coral",
        bg="#FFFFFF",
        surface="#FFF7F5",
        primary="#B7472A",
        accent="#D24726",
        text="#1E293B",
        muted="#64748B",
        border="#F1D5CE",
        chart_palette=("#D24726", "#0EA5E9", "#10B981", "#F59E0B", "#6366F1"),
    ),
    "executive_navy": SlideThemePreset(
        id="executive_navy",
        name="Executive Navy",
        bg="#F8FAFC",
        surface="#FFFFFF",
        primary="#1E3A8A",
        accent="#2563EB",
        text="#0F172A",
        muted="#475569",
        border="#CBD5E1",
        chart_palette=("#1E3A8A", "#2563EB", "#0284C7", "#0D9488", "#F59E0B"),
    ),
    "obsidian_tech": SlideThemePreset(
        id="obsidian_tech",
        name="Obsidian Tech",
        bg="#0F172A",
        surface="#1E293B",
        primary="#F97316",
        accent="#38BDF8",
        text="#F8FAFC",
        muted="#94A3B8",
        border="#334155",
        chart_palette=("#F97316", "#38BDF8", "#10B981", "#A855F7", "#FACC15"),
    ),
    "emerald_strategy": SlideThemePreset(
        id="emerald_strategy",
        name="Emerald Strategy",
        bg="#FFFFFF",
        surface="#ECFDF5",
        primary="#065F46",
        accent="#10B981",
        text="#0F172A",
        muted="#475569",
        border="#A7F3D0",
        chart_palette=("#065F46", "#10B981", "#0EA5E9", "#F59E0B", "#6366F1"),
    ),
    "warm_editorial": SlideThemePreset(
        id="warm_editorial",
        name="Warm Editorial",
        bg="#FAF6F0",
        surface="#FFFFFF",
        primary="#7C2D12",
        accent="#C2410C",
        text="#292524",
        muted="#78716C",
        border="#E7E0D6",
        chart_palette=("#9A3412", "#D97706", "#3F6212", "#0369A1", "#7E22CE"),
    ),
    "nordic_slate": SlideThemePreset(
        id="nordic_slate",
        name="Nordic Slate",
        bg="#1B212C",
        surface="#252E3D",
        primary="#38BDF8",
        accent="#88C0D0",
        text="#ECEFF4",
        muted="#9AA7BD",
        border="#3B475C",
        chart_palette=("#38BDF8", "#88C0D0", "#A3BE8C", "#EBCB8B", "#B48EAD"),
    ),
}


def _new_id(prefix: str = "el") -> str:
    return f"{prefix}_{uuid.uuid4().hex[:8]}"


@dataclass
class SlideElement:
    id: str = field(default_factory=lambda: _new_id("el"))
    kind: str = "text"
    x: float = 80.0
    y: float = 80.0
    w: float = 360.0
    h: float = 120.0
    text: str = ""
    font_family: str = "Segoe UI"
    font_size: float = 18.0
    bold: bool = False
    italic: bool = False
    underline: bool = False
    strike: bool = False
    line_spacing: float = 1.15
    text_color: str = "#1E293B"
    align: str = "left"  # left | center | right | justify
    valign: str = "top"  # top | middle | bottom
    fill_color: str = "transparent"
    border_color: str = "transparent"
    border_width: float = 0.0
    border_dash: str = "solid"  # solid | dash | dot
    corner_radius: float = 8.0
    opacity: float = 1.0
    rotation: float = 0.0
    flip_h: bool = False
    flip_v: bool = False
    animation: str = "none"
    anim_order: int = 0
    anim_duration_ms: int = 400
    role: str = ""  # title | subtitle | body | footer | ""
    visible: bool = True
    locked: bool = False
    group_id: str = ""
    shadow: bool = False
    gradient_end: str = ""
    indent_level: int = 0
    link_target: str = ""  # external https://... or 'slide:3'
    alt_text: str = ""
    table_data: List[List[str]] = field(default_factory=list)
    chart_data: Dict[str, Any] = field(default_factory=dict)
    image_b64: str = ""
    image_ext: str = "png"

    def to_dict(self) -> Dict[str, Any]:
        return asdict(self)

    @classmethod
    def from_dict(cls, data: Dict[str, Any]) -> "SlideElement":
        valid = {f.name for f in cls.__dataclass_fields__.values()}
        filtered = {k: v for k, v in data.items() if k in valid}
        el = cls(**filtered)
        if el.w < 4.0:
            el.w = 4.0
        if el.h < 4.0 and el.kind != "line":
            el.h = 4.0
        return el


@dataclass
class SlideItem:
    id: str = field(default_factory=lambda: _new_id("sld"))
    title: str = "Untitled Slide"
    layout: str = "title_content"
    bg_color: str = "#FFFFFF"
    transition: str = "none"
    transition_ms: int = 350
    auto_advance_sec: float = 0.0
    rehearsed_sec: float = 0.0
    notes: str = ""
    section_name: str = ""
    hidden: bool = False
    elements: List[SlideElement] = field(default_factory=list)
    ink_strokes: List[Dict[str, Any]] = field(default_factory=list)
    comments: List[Dict[str, str]] = field(default_factory=list)

    def get_element(self, element_id: str) -> Optional[SlideElement]:
        for el in self.elements:
            if el.id == element_id:
                return el
        return None

    def add_element(self, kind: str, x: float = 80.0, y: float = 120.0, w: float = 200.0, h: float = 120.0, **kwargs: Any) -> SlideElement:
        el = SlideElement(kind=kind, x=float(x), y=float(y), w=float(w), h=float(h), **kwargs)
        self.elements.append(el)
        return el

    def to_dict(self) -> Dict[str, Any]:
        return {
            "id": self.id,
            "title": self.title,
            "layout": self.layout,
            "bg_color": self.bg_color,
            "transition": self.transition,
            "transition_ms": self.transition_ms,
            "auto_advance_sec": self.auto_advance_sec,
            "rehearsed_sec": self.rehearsed_sec,
            "notes": self.notes,
            "section_name": self.section_name,
            "hidden": self.hidden,
            "elements": [el.to_dict() for el in self.elements],
            "ink_strokes": list(self.ink_strokes),
            "comments": list(self.comments),
        }

    @classmethod
    def from_dict(cls, data: Dict[str, Any]) -> "SlideItem":
        return cls(
            id=str(data.get("id") or _new_id("sld")),
            title=str(data.get("title") or "Untitled Slide"),
            layout=str(data.get("layout") or "title_content"),
            bg_color=str(data.get("bg_color") or "#FFFFFF"),
            transition=str(data.get("transition") or "none"),
            transition_ms=max(100, int(data.get("transition_ms") or 350)),
            auto_advance_sec=max(0.0, float(data.get("auto_advance_sec") or 0.0)),
            rehearsed_sec=max(0.0, float(data.get("rehearsed_sec") or 0.0)),
            notes=str(data.get("notes") or ""),
            section_name=str(data.get("section_name") or ""),
            hidden=bool(data.get("hidden", False)),
            elements=[SlideElement.from_dict(e) for e in data.get("elements", []) if isinstance(e, dict)],
            ink_strokes=list(data.get("ink_strokes") or []),
            comments=[dict(c) for c in (data.get("comments") or []) if isinstance(c, dict)],
        )


def _contrast_for_bg(hex_color: str) -> str:
    h = (hex_color or "#FFFFFF").strip().lstrip("#")
    if len(h) == 6:
        try:
            r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
            lum = (0.299 * r + 0.587 * g + 0.114 * b) / 255.0
            return "#FFFFFF" if lum < 0.55 else "#0F172A"
        except Exception:
            pass
    return "#FFFFFF"


class DeckModel:
    """In-memory presentation document model with snapshot undo/redo."""

    MAX_UNDO = 50

    def __init__(self, title: str = "Untitled Presentation", aspect: str = "16:9", theme_id: str = "corporate_coral"):
        self.title: str = title
        self.author: str = "AutoXslide Studio"
        self.aspect: str = aspect if aspect in SLIDE_DIMENSIONS else "16:9"
        self.slide_w, self.slide_h = SLIDE_DIMENSIONS[self.aspect]
        self.theme_id: str = theme_id if theme_id in DECK_THEMES else "corporate_coral"
        self.slides: List[SlideItem] = []
        self.active_slide_idx: int = 0
        self.file_path: Optional[str] = None
        self.is_dirty: bool = False
        self.master_config: Dict[str, Any] = {
            "accent_pos": "top",
            "header_badge": "",
            "font_heading": "Segoe UI",
            "font_body": "Segoe UI",
        }
        self._undo_stack: List[str] = []
        self._redo_stack: List[str] = []

    @property
    def theme(self) -> SlideThemePreset:
        return DECK_THEMES.get(self.theme_id, DECK_THEMES["corporate_coral"])

    @property
    def active_slide(self) -> Optional[SlideItem]:
        if 0 <= self.active_slide_idx < len(self.slides):
            return self.slides[self.active_slide_idx]
        return None

    def set_aspect(self, aspect: str) -> None:
        if aspect not in SLIDE_DIMENSIONS or aspect == self.aspect:
            return
        old_w, old_h = self.slide_w, self.slide_h
        new_w, new_h = SLIDE_DIMENSIONS[aspect]
        self.push_undo()
        sx = new_w / old_w
        sy = new_h / old_h
        for s in self.slides:
            for el in s.elements:
                el.x = round(el.x * sx, 2)
                el.y = round(el.y * sy, 2)
                el.w = round(el.w * sx, 2)
                el.h = round(el.h * sy, 2)
        self.aspect = aspect
        self.slide_w, self.slide_h = new_w, new_h
        self.is_dirty = True

    def _snapshot(self) -> str:
        return json.dumps(
            {
                "title": self.title,
                "author": self.author,
                "aspect": self.aspect,
                "slide_w": self.slide_w,
                "slide_h": self.slide_h,
                "theme_id": self.theme_id,
                "active_slide_idx": self.active_slide_idx,
                "master_config": dict(self.master_config),
                "slides": [s.to_dict() for s in self.slides],
            },
            ensure_ascii=False,
        )

    def _restore_snapshot(self, snap: str) -> None:
        data = json.loads(snap)
        self.title = str(data.get("title") or "Untitled Presentation")
        self.author = str(data.get("author") or "AutoXslide Studio")
        aspect = str(data.get("aspect") or "16:9")
        if aspect in SLIDE_DIMENSIONS:
            self.aspect = aspect
            self.slide_w, self.slide_h = SLIDE_DIMENSIONS[self.aspect]
        else:
            self.aspect = aspect
            self.slide_w = float(data.get("slide_w") or 960.0)
            self.slide_h = float(data.get("slide_h") or 540.0)
        tid = str(data.get("theme_id") or "corporate_coral")
        self.theme_id = tid if tid in DECK_THEMES else "corporate_coral"
        if isinstance(data.get("master_config"), dict):
            self.master_config = dict(data["master_config"])
        self.slides = [SlideItem.from_dict(s) for s in data.get("slides", [])]
        idx = int(data.get("active_slide_idx") or 0)
        self.active_slide_idx = max(0, min(idx, max(0, len(self.slides) - 1)))
        self.is_dirty = True

    def push_undo(self) -> None:
        snap = self._snapshot()
        if self._undo_stack and self._undo_stack[-1] == snap:
            return
        self._undo_stack.append(snap)
        if len(self._undo_stack) > self.MAX_UNDO:
            self._undo_stack.pop(0)
        self._redo_stack.clear()

    def undo(self) -> bool:
        if not self._undo_stack:
            return False
        self._redo_stack.append(self._snapshot())
        snap = self._undo_stack.pop()
        self._restore_snapshot(snap)
        return True

    def redo(self) -> bool:
        if not self._redo_stack:
            return False
        self._undo_stack.append(self._snapshot())
        snap = self._redo_stack.pop()
        self._restore_snapshot(snap)
        return True

    def apply_theme(self, theme_id: str, recolor_slides: bool = True) -> None:
        if theme_id not in DECK_THEMES:
            return
        old_th = self.theme
        self.push_undo()
        self.theme_id = theme_id
        new_th = self.theme
        if recolor_slides:
            for s in self.slides:
                if s.bg_color.upper() in (old_th.bg.upper(), "#FFFFFF", "#F8FAFC", "#0F172A", "#1B212C", "#FAF6F0"):
                    s.bg_color = new_th.bg
                elif s.bg_color.upper() == old_th.primary.upper():
                    s.bg_color = new_th.primary
                is_primary_slide = s.bg_color.upper() == new_th.primary.upper()
                for el in s.elements:
                    if el.role == "accent_bar" or el.fill_color.upper() == old_th.primary.upper():
                        el.fill_color = new_th.primary
                        if el.text_color.upper() == "#FFFFFF" or el.kind == "badge":
                            el.text_color = _contrast_for_bg(new_th.primary)
                    elif el.fill_color.upper() == old_th.surface.upper():
                        el.fill_color = new_th.surface
                    if el.border_color.upper() in (old_th.border.upper(), old_th.accent.upper()):
                        el.border_color = new_th.border if el.border_color.upper() == old_th.border.upper() else new_th.accent
                    if is_primary_slide and (not el.fill_color or el.fill_color.lower() == "transparent"):
                        el.text_color = _contrast_for_bg(new_th.primary)
                    elif el.role == "title":
                        el.text_color = new_th.primary if new_th.bg.upper() != "#0F172A" else new_th.text
                    elif el.role in ("subtitle", "footer", "muted"):
                        el.text_color = new_th.muted
                    elif el.fill_color and el.fill_color.lower() != "transparent":
                        el.text_color = _contrast_for_bg(el.fill_color)
                    elif el.role in ("body", "kpi") or el.text_color.upper() in (old_th.text.upper(), "#1E293B", "#0F172A", "#F8FAFC", "#ECEFF4"):
                        el.text_color = new_th.text
                    if el.kind.startswith("chart_") and isinstance(el.chart_data, dict):
                        el.chart_data["palette"] = list(new_th.chart_palette)
                        el.chart_data["text_color"] = new_th.text
                    if el.role == "title":
                        el.font_family = new_th.font_heading
                    elif el.role in ("body", "subtitle", "footer", "kpi", "muted"):
                        el.font_family = new_th.font_body
        self.is_dirty = True

    def build_slide_from_layout(
        self,
        layout: str = "title_content",
        title_text: str = "",
        body_text: str = "",
        notes: str = "",
    ) -> SlideItem:
        th = self.theme
        w, h = self.slide_w, self.slide_h
        m = 56.0
        layout = layout if layout in SLIDE_LAYOUTS else "title_content"
        els: List[SlideElement] = []

        if layout == "title":
            slide = SlideItem(
                title=title_text or "Presentation Title",
                layout="title",
                bg_color=th.primary,
                notes=notes,
            )
            fg = _contrast_for_bg(th.primary)
            els.append(SlideElement(
                kind="rect", x=0.0, y=h - 14.0, w=w, h=14.0,
                fill_color=th.accent, border_color="transparent", role="accent_bar",
            ))
            els.append(SlideElement(
                kind="badge", x=m, y=130.0, w=180.0, h=28.0,
                text="EXECUTIVE DECK", font_size=11.0, bold=True,
                fill_color=th.accent, text_color=_contrast_for_bg(th.accent),
                align="center", valign="middle", corner_radius=6.0, role="badge",
            ))
            els.append(SlideElement(
                kind="text", x=m, y=168.0, w=w - 2 * m, h=124.0,
                text=title_text or "Strategic Presentation Title",
                font_family=th.font_heading, font_size=34.0, bold=True,
                text_color=fg, align="left", valign="middle", role="title",
            ))
            els.append(SlideElement(
                kind="text", x=m, y=296.0, w=w - 2 * m, h=64.0,
                text=body_text or "Prepared with AutoXslide Studio • Key Insights & Action Plan",
                font_family=th.font_body, font_size=18.0,
                text_color=fg, opacity=0.9, align="left", valign="top", role="subtitle",
            ))
            slide.elements = els
            return slide

        if layout == "section_header":
            slide = SlideItem(
                title=title_text or "Section Title",
                layout="section_header",
                bg_color=th.surface,
                notes=notes,
            )
            els.append(SlideElement(
                kind="rect", x=0.0, y=0.0, w=16.0, h=h,
                fill_color=th.primary, role="accent_bar",
            ))
            els.append(SlideElement(
                kind="text", x=m + 12.0, y=190.0, w=w - 2 * m, h=84.0,
                text=title_text or "01. Section Overview",
                font_family=th.font_heading, font_size=36.0, bold=True,
                text_color=th.primary, valign="middle", role="title",
            ))
            els.append(SlideElement(
                kind="text", x=m + 12.0, y=282.0, w=w - 2 * m, h=64.0,
                text=body_text or "Concise section summary and objectives for stakeholders.",
                font_family=th.font_body, font_size=16.0,
                text_color=th.muted, role="subtitle",
            ))
            slide.elements = els
            return slide

        # Common header + top accent bar for content layouts
        slide = SlideItem(
            title=title_text or "Slide Title",
            layout=layout,
            bg_color=th.bg,
            notes=notes,
        )
        els.append(SlideElement(
            kind="rect", x=0.0, y=0.0, w=w, h=6.0,
            fill_color=th.primary, role="accent_bar",
        ))
        els.append(SlideElement(
            kind="text", x=m, y=28.0, w=w - 2 * m, h=56.0,
            text=title_text or "Click to add slide title",
            font_family=th.font_heading, font_size=26.0, bold=True,
            text_color=th.text, valign="middle", role="title",
        ))

        if layout == "two_column":
            col_w = (w - 2 * m - 24.0) / 2.0
            els.append(SlideElement(
                kind="round_rect", x=m, y=104.0, w=col_w, h=376.0,
                text=body_text or "• Key Finding One\n• Supporting Metric & Trend\n• Strategic Takeaway",
                font_family=th.font_body, font_size=15.0,
                text_color=th.text, fill_color=th.surface, border_color=th.border,
                border_width=1.0, corner_radius=10.0, role="body",
            ))
            els.append(SlideElement(
                kind="round_rect", x=m + col_w + 24.0, y=104.0, w=col_w, h=376.0,
                text="• Operational Impact\n• Execution Timeline (Q1–Q4)\n• Next Steps & Owners",
                font_family=th.font_body, font_size=15.0,
                text_color=th.text, fill_color=th.surface, border_color=th.border,
                border_width=1.0, corner_radius=10.0, role="body",
            ))
        elif layout == "comparison":
            col_w = (w - 2 * m - 24.0) / 2.0
            els.append(SlideElement(
                kind="badge", x=m, y=102.0, w=col_w, h=34.0,
                text="OPTION A — BASELINE", font_size=12.0, bold=True,
                fill_color=th.muted, text_color="#FFFFFF", align="center", valign="middle",
                corner_radius=6.0,
            ))
            els.append(SlideElement(
                kind="badge", x=m + col_w + 24.0, y=102.0, w=col_w, h=34.0,
                text="OPTION B — RECOMMENDED", font_size=12.0, bold=True,
                fill_color=th.primary, text_color=_contrast_for_bg(th.primary), align="center", valign="middle",
                corner_radius=6.0,
            ))
            els.append(SlideElement(
                kind="round_rect", x=m, y=148.0, w=col_w, h=332.0,
                text="• Standard Deployment\n• Linear Growth Trajectory\n• Manual Reporting Cycle",
                font_size=15.0, text_color=th.text, fill_color=th.surface,
                border_color=th.border, border_width=1.0, corner_radius=10.0, role="body",
            ))
            els.append(SlideElement(
                kind="round_rect", x=m + col_w + 24.0, y=148.0, w=col_w, h=332.0,
                text="• Automated Pipeline (+42% Efficiency)\n• Cross-Channel Real-Time Sync\n• Fast ROI within 1 Quarter",
                font_size=15.0, text_color=th.text, fill_color=th.surface,
                border_color=th.accent, border_width=1.5, corner_radius=10.0, role="body",
            ))
        elif layout == "kpi_dashboard":
            card_w = (w - 2 * m - 32.0) / 3.0
            kpis = [
                ("ANNUAL REVENUE\n\n$4.82M\n+28.4% YoY", th.primary),
                ("NET MARGIN\n\n31.6%\n+4.2 pts", th.accent),
                ("ACTIVE CLIENTS\n\n1,420\n96.8% Retention", th.primary),
            ]
            for idx, (ktxt, bcol) in enumerate(kpis):
                els.append(SlideElement(
                    kind="kpi_card", x=m + idx * (card_w + 16.0), y=104.0, w=card_w, h=144.0,
                    text=ktxt, font_size=16.0, bold=True,
                    text_color=th.text, fill_color=th.surface, border_color=bcol,
                    border_width=2.0, align="center", valign="middle", corner_radius=10.0, role="kpi",
                ))
            els.append(SlideElement(
                kind="chart_bar", x=m, y=266.0, w=w - 2 * m, h=218.0,
                fill_color=th.surface, border_color=th.border, border_width=1.0,
                text_color=th.text, corner_radius=10.0,
                chart_data={
                    "title": "Quarterly Performance ($K)",
                    "categories": ["Q1", "Q2", "Q3", "Q4"],
                    "series": [
                        {"name": "Actual", "values": [920, 1140, 1290, 1470]},
                        {"name": "Target", "values": [900, 1050, 1200, 1380]},
                    ],
                    "palette": list(th.chart_palette),
                    "text_color": th.text,
                },
            ))
        elif layout == "blank":
            els = [els[0]]  # Only minimal top bar or completely clean canvas
        else:  # title_content
            els.append(SlideElement(
                kind="text", x=m, y=104.0, w=w - 2 * m, h=376.0,
                text=body_text or "• Primary talking point with clear business outcome\n• Quantitative supporting evidence\n• Recommended decision and timeline",
                font_family=th.font_body, font_size=18.0,
                text_color=th.text, align="left", valign="top", role="body",
            ))

        slide.elements = els
        return slide

    def add_slide(
        self,
        layout: str = "title_content",
        insert_after: Optional[int] = None,
        title_text: str = "",
        body_text: str = "",
        notes: str = "",
    ) -> SlideItem:
        self.push_undo()
        slide = self.build_slide_from_layout(layout, title_text=title_text, body_text=body_text, notes=notes)
        if insert_after is None:
            pos = len(self.slides)
        else:
            pos = max(0, min(insert_after + 1, len(self.slides)))
        self.slides.insert(pos, slide)
        self.active_slide_idx = pos
        self.is_dirty = True
        return slide

    def duplicate_slide(self, idx: int) -> Optional[SlideItem]:
        if not (0 <= idx < len(self.slides)):
            return None
        self.push_undo()
        cloned = SlideItem.from_dict(self.slides[idx].to_dict())
        cloned.id = _new_id("sld")
        cloned.title = f"{cloned.title} (Copy)"
        for el in cloned.elements:
            el.id = _new_id("el")
        self.slides.insert(idx + 1, cloned)
        self.active_slide_idx = idx + 1
        self.is_dirty = True
        return cloned

    def delete_slide(self, idx: int) -> bool:
        if len(self.slides) <= 1 or not (0 <= idx < len(self.slides)):
            return False
        self.push_undo()
        self.slides.pop(idx)
        self.active_slide_idx = max(0, min(self.active_slide_idx, len(self.slides) - 1))
        self.is_dirty = True
        return True

    def move_slide(self, from_idx: int, to_idx: int) -> bool:
        if not (0 <= from_idx < len(self.slides)) or not (0 <= to_idx < len(self.slides)):
            return False
        if from_idx == to_idx:
            return False
        self.push_undo()
        item = self.slides.pop(from_idx)
        self.slides.insert(to_idx, item)
        self.active_slide_idx = to_idx
        self.is_dirty = True
        return True

    def align_elements(self, slide_idx: int, element_ids: List[str], mode: str) -> bool:
        if not (0 <= slide_idx < len(self.slides)) or not element_ids:
            return False
        slide = self.slides[slide_idx]
        targets = [el for el in slide.elements if el.id in element_ids]
        if not targets:
            return False
        self.push_undo()
        w, h = self.slide_w, self.slide_h
        for el in targets:
            if mode == "left":
                el.x = 56.0
            elif mode == "center_h":
                el.x = (w - el.w) / 2.0
            elif mode == "right":
                el.x = w - 56.0 - el.w
            elif mode == "top":
                el.y = 96.0
            elif mode == "middle_v":
                el.y = (h - el.h) / 2.0
            elif mode == "bottom":
                el.y = h - 48.0 - el.h
        self.is_dirty = True
        return True

    def z_order_element(self, slide_idx: int, element_id: str, action: str) -> bool:
        if not (0 <= slide_idx < len(self.slides)):
            return False
        els = self.slides[slide_idx].elements
        pos = next((i for i, e in enumerate(els) if e.id == element_id), -1)
        if pos < 0:
            return False
        if action == "front" and pos < len(els) - 1:
            self.push_undo()
            els.append(els.pop(pos))
        elif action == "back" and pos > 0:
            self.push_undo()
            els.insert(0, els.pop(pos))
        elif action == "forward" and pos < len(els) - 1:
            self.push_undo()
            els[pos], els[pos + 1] = els[pos + 1], els[pos]
        elif action == "backward" and pos > 0:
            self.push_undo()
            els[pos], els[pos - 1] = els[pos - 1], els[pos]
        else:
            return False
        self.is_dirty = True
        return True

    def group_elements(self, slide_idx: int, element_ids: List[str]) -> str:
        if not (0 <= slide_idx < len(self.slides)) or len(element_ids) < 2:
            return ""
        targets = [el for el in self.slides[slide_idx].elements if el.id in element_ids]
        if len(targets) < 2:
            return ""
        self.push_undo()
        gid = _new_id("grp")
        for el in targets:
            el.group_id = gid
        self.is_dirty = True
        return gid

    def ungroup_elements(self, slide_idx: int, element_ids: List[str]) -> int:
        if not (0 <= slide_idx < len(self.slides)) or not element_ids:
            return 0
        targets = [el for el in self.slides[slide_idx].elements if el.id in element_ids and el.group_id]
        if not targets:
            return 0
        self.push_undo()
        gids = {el.group_id for el in targets}
        cnt = 0
        for el in self.slides[slide_idx].elements:
            if el.group_id in gids:
                el.group_id = ""
                cnt += 1
        self.is_dirty = True
        return cnt

    def distribute_elements(self, slide_idx: int, element_ids: List[str], axis: str = "horizontal") -> bool:
        if not (0 <= slide_idx < len(self.slides)) or len(element_ids) < 3:
            return False
        targets = [el for el in self.slides[slide_idx].elements if el.id in element_ids]
        if len(targets) < 3:
            return False
        self.push_undo()
        if axis in ("horizontal", "h"):
            targets.sort(key=lambda e: e.x + e.w / 2.0)
            c0 = targets[0].x + targets[0].w / 2.0
            c1 = targets[-1].x + targets[-1].w / 2.0
            step = (c1 - c0) / (len(targets) - 1)
            for i, el in enumerate(targets):
                el.x = round((c0 + i * step) - el.w / 2.0, 1)
        else:
            targets.sort(key=lambda e: e.y + e.h / 2.0)
            c0 = targets[0].y + targets[0].h / 2.0
            c1 = targets[-1].y + targets[-1].h / 2.0
            step = (c1 - c0) / (len(targets) - 1)
            for i, el in enumerate(targets):
                el.y = round((c0 + i * step) - el.h / 2.0, 1)
        self.is_dirty = True
        return True

    def set_custom_slide_size(self, new_w_pt: float, new_h_pt: float) -> None:
        new_w_pt = max(360.0, min(2400.0, float(new_w_pt)))
        new_h_pt = max(270.0, min(1800.0, float(new_h_pt)))
        self.push_undo()
        sx = new_w_pt / max(1.0, self.slide_w)
        sy = new_h_pt / max(1.0, self.slide_h)
        for s in self.slides:
            for el in s.elements:
                el.x = round(el.x * sx, 2)
                el.y = round(el.y * sy, 2)
                el.w = round(el.w * sx, 2)
                el.h = round(el.h * sy, 2)
        self.slide_w, self.slide_h = new_w_pt, new_h_pt
        ratio = new_w_pt / new_h_pt
        if abs(ratio - (4.0 / 3.0)) < 0.08:
            self.aspect = "4:3"
        elif abs(ratio - (16.0 / 9.0)) < 0.08:
            self.aspect = "16:9"
        else:
            self.aspect = "Custom"
        self.is_dirty = True

    def replace_font_in_deck(self, old_font: str, new_font: str) -> int:
        if not old_font or not new_font or old_font == new_font:
            return 0
        self.push_undo()
        cnt = 0
        for s in self.slides:
            for el in s.elements:
                if el.font_family.lower() == old_font.lower():
                    el.font_family = new_font
                    cnt += 1
        if cnt:
            self.is_dirty = True
        return cnt

    def apply_master_config(self, master_cfg: Dict[str, Any]) -> None:
        self.push_undo()
        self.master_config.update(master_cfg)
        accent_pos = str(self.master_config.get("accent_pos") or "top")
        badge = str(self.master_config.get("header_badge") or "").strip()
        fh = str(self.master_config.get("font_heading") or self.theme.font_heading)
        fb = str(self.master_config.get("font_body") or self.theme.font_body)
        th = self.theme

        for s in self.slides:
            s.elements = [e for e in s.elements if e.role not in ("master_badge",)]
            for el in s.elements:
                if el.role == "title":
                    el.font_family = fh
                elif el.role in ("body", "subtitle", "kpi"):
                    el.font_family = fb
                if el.role == "accent_bar":
                    el.visible = (accent_pos != "none")
                    if accent_pos == "top":
                        el.x, el.y, el.w, el.h = 0.0, 0.0, self.slide_w, 6.0
                    elif accent_pos == "bottom":
                        el.x, el.y, el.w, el.h = 0.0, self.slide_h - 6.0, self.slide_w, 6.0
                    elif accent_pos == "left":
                        el.x, el.y, el.w, el.h = 0.0, 0.0, 8.0, self.slide_h
            if badge and s.layout != "title":
                s.elements.append(SlideElement(
                    kind="badge", x=self.slide_w - 170.0, y=14.0, w=120.0, h=20.0,
                    text=badge[:24], font_size=9.0, bold=True,
                    fill_color=th.primary, text_color=_contrast_for_bg(th.primary),
                    align="center", valign="middle", corner_radius=4.0, role="master_badge",
                ))
        self.is_dirty = True

    def add_summary_zoom_slide(self) -> SlideItem:
        """Create a clickable Summary Zoom overview slide linking to deck slides."""
        self.push_undo()
        th = self.theme
        slide = self.build_slide_from_layout("blank", title_text="Executive Summary Zoom")
        slide.title = "Executive Summary Zoom"
        slide.elements.append(SlideElement(
            kind="text", x=56.0, y=24.0, w=self.slide_w - 112.0, h=48.0,
            text="Presentation Summary Zoom (Click to Jump)",
            font_family=th.font_heading, font_size=24.0, bold=True, text_color=th.text, role="title",
        ))
        pos = 1 if self.slides else 0
        targets = [(i, s) for i, s in enumerate(self.slides) if s.layout != "title"][:6]
        cols = 3
        cw = (self.slide_w - 144.0) / cols
        ch = 165.0
        for idx, (orig_i, sref) in enumerate(targets):
            new_snum = (orig_i + 1) + (1 if orig_i >= pos else 0)
            r, c = divmod(idx, cols)
            x = 56.0 + c * (cw + 16.0)
            y = 96.0 + r * (ch + 20.0)
            slide.elements.append(SlideElement(
                kind="round_rect", x=x, y=y, w=cw, h=ch,
                text=f"SLIDE {new_snum}\n\n{sref.title[:38]}",
                font_size=14.0, bold=True, text_color=th.text,
                fill_color=th.surface, border_color=th.primary, border_width=1.5,
                align="center", valign="middle", corner_radius=10.0,
                shadow=True, link_target=f"slide:{new_snum}",
            ))
        self.slides.insert(pos, slide)
        self.active_slide_idx = pos
        self.is_dirty = True
        return slide

    def reset_slide(self, idx: int) -> bool:
        if not (0 <= idx < len(self.slides)):
            return False
        cur = self.slides[idx]
        body = "\n".join(el.text for el in cur.elements if el.role == "body" and el.text.strip())
        self.push_undo()
        rebuilt = self.build_slide_from_layout(cur.layout, title_text=cur.title, body_text=body, notes=cur.notes)
        rebuilt.comments = list(cur.comments)
        rebuilt.hidden = cur.hidden
        self.slides[idx] = rebuilt
        self.is_dirty = True
        return True

    def add_smartart_diagram(self, slide_idx: int, diagram_kind: str = "process_3step") -> List[SlideElement]:
        """Insert structured native SmartArt diagrams (process, pyramid, matrix, timeline)."""
        if not (0 <= slide_idx < len(self.slides)):
            return []
        slide = self.slides[slide_idx]
        self.push_undo()
        th = self.theme
        added: List[SlideElement] = []

        if diagram_kind == "pyramid_hierarchy":
            tiers = [
                ("VISION & STRATEGY", 240.0, 120.0, th.primary, _contrast_for_bg(th.primary)),
                ("KEY INITIATIVES & KPIs", 420.0, 210.0, th.accent, _contrast_for_bg(th.accent)),
                ("OPERATIONAL EXECUTION & TEAMS", 620.0, 300.0, th.surface, th.text),
            ]
            for lbl, bw, y, bg, fg in tiers:
                el = SlideElement(
                    kind="round_rect", x=(self.slide_w - bw) / 2.0, y=y, w=bw, h=76.0,
                    text=lbl, font_size=14.0, bold=True, text_color=fg,
                    fill_color=bg, border_color=th.border, border_width=1.5,
                    align="center", valign="middle", corner_radius=8.0,
                )
                added.append(el)
        elif diagram_kind == "cycle_matrix":
            cw = (self.slide_w - 160.0) / 2.0
            ch = 165.0
            quads = [
                ("1. DISCOVER\nAnalyze baseline & demand", 72.0, 118.0),
                ("2. DESIGN\nArchitect scalable solution", 72.0 + cw + 16.0, 118.0),
                ("3. DELIVER\nExecute agile milestones", 72.0, 118.0 + ch + 16.0),
                ("4. MEASURE\nTrack ROI & iterate", 72.0 + cw + 16.0, 118.0 + ch + 16.0),
            ]
            for qtxt, qx, qy in quads:
                added.append(SlideElement(
                    kind="round_rect", x=qx, y=qy, w=cw, h=ch,
                    text=qtxt, font_size=15.0, bold=True, text_color=th.text,
                    fill_color=th.surface, border_color=th.primary, border_width=1.5,
                    align="center", valign="middle", corner_radius=12.0,
                ))
        elif diagram_kind == "timeline_4":
            y_line = 260.0
            added.append(SlideElement(kind="line", x=64.0, y=y_line, w=self.slide_w - 128.0, h=4.0, border_color=th.primary, border_width=3.0))
            step_w = (self.slide_w - 150.0) / 4.0
            for idx, milestone in enumerate(["Q1: Kickoff", "Q2: Pilot", "Q3: Scale", "Q4: Review"]):
                mx = 64.0 + idx * (step_w + 10.0)
                added.append(SlideElement(
                    kind="round_rect", x=mx, y=148.0 if idx % 2 == 0 else 284.0, w=step_w, h=100.0,
                    text=f"{milestone}\n• Deliverable {idx + 1}", font_size=13.0, bold=True,
                    text_color=th.text, fill_color=th.surface, border_color=th.accent, border_width=1.5,
                    align="center", valign="middle", corner_radius=8.0,
                ))
        else:  # process_3step
            bw = (self.slide_w - 224.0) / 3.0
            for idx, title in enumerate(["STEP 1: INPUT\nCollect & audit data", "STEP 2: PROCESS\nModel & validate KPIs", "STEP 3: OUTPUT\nDeliver insights"]):
                bx = 64.0 + idx * (bw + 48.0)
                added.append(SlideElement(
                    kind="round_rect", x=bx, y=170.0, w=bw, h=180.0,
                    text=title, font_size=15.0, bold=True, text_color=th.text,
                    fill_color=th.surface, border_color=th.primary, border_width=1.5,
                    align="center", valign="middle", corner_radius=10.0,
                ))
                if idx < 2:
                    added.append(SlideElement(
                        kind="arrow_right", x=bx + bw + 8.0, y=242.0, w=32.0, h=36.0,
                        fill_color=th.accent, border_color="transparent",
                    ))

        slide.elements.extend(added)
        self.is_dirty = True
        return added

    def apply_header_footer(
        self,
        show_slide_number: bool = True,
        footer_text: str = "",
        show_date: bool = False,
        skip_title_slide: bool = True,
    ) -> int:
        """Apply consistent slide numbers, date stamp & footer bar across slides."""
        self.push_undo()
        th = self.theme
        total = len(self.slides)
        updated = 0
        today_str = date.today().isoformat()
        for idx, s in enumerate(self.slides, start=1):
            s.elements = [e for e in s.elements if e.role not in ("footer_num", "footer_text", "footer_date")]
            if skip_title_slide and s.layout == "title":
                continue
            y_pos = self.slide_h - 30.0
            if show_date:
                s.elements.append(SlideElement(
                    kind="text", x=56.0, y=y_pos, w=130.0, h=20.0,
                    text=today_str, font_size=9.5, text_color=th.muted,
                    align="left", valign="middle", role="footer_date",
                ))
            if footer_text.strip():
                s.elements.append(SlideElement(
                    kind="text", x=200.0, y=y_pos, w=self.slide_w - 400.0, h=20.0,
                    text=footer_text.strip(), font_size=9.5, text_color=th.muted,
                    align="center", valign="middle", role="footer_text",
                ))
            if show_slide_number:
                s.elements.append(SlideElement(
                    kind="text", x=self.slide_w - 140.0, y=y_pos, w=84.0, h=20.0,
                    text=f"{idx} / {total}", font_size=9.5, text_color=th.muted,
                    align="right", valign="middle", role="footer_num",
                ))
            updated += 1
        self.is_dirty = True
        return updated

    def get_deck_statistics(self) -> Dict[str, Any]:
        words = 0
        notes_words = 0
        shapes = 0
        tables = 0
        charts = 0
        images = 0
        comments = 0
        rehearsed = 0.0
        hidden_cnt = 0
        for s in self.slides:
            if s.hidden:
                hidden_cnt += 1
            notes_words += len((s.notes or "").split())
            comments += len(s.comments)
            rehearsed += float(s.rehearsed_sec or 0.0)
            for el in s.elements:
                if el.role == "accent_bar":
                    continue
                words += len((el.text or "").split())
                if el.kind == "table":
                    tables += 1
                elif el.kind.startswith("chart_"):
                    charts += 1
                elif el.kind == "image":
                    images += 1
                else:
                    shapes += 1
        return {
            "slides": len(self.slides),
            "hidden_slides": hidden_cnt,
            "words": words,
            "notes_words": notes_words,
            "shapes_and_text": shapes,
            "tables": tables,
            "charts": charts,
            "images": images,
            "comments": comments,
            "rehearsed_sec": round(rehearsed, 1),
        }

    def compare_decks(self, other: "DeckModel") -> List[Dict[str, str]]:
        """Compare active deck against another DeckModel slide-by-slide."""
        diffs: List[Dict[str, str]] = []
        max_n = max(len(self.slides), len(other.slides))
        for i in range(max_n):
            if i >= len(self.slides):
                diffs.append({"slide": f"Slide {i + 1}", "status": "Added in compared deck", "detail": other.slides[i].title})
            elif i >= len(other.slides):
                diffs.append({"slide": f"Slide {i + 1}", "status": "Missing in compared deck", "detail": self.slides[i].title})
            else:
                a, b = self.slides[i], other.slides[i]
                ta = "\n".join(e.text for e in a.elements if e.text.strip())
                tb = "\n".join(e.text for e in b.elements if e.text.strip())
                if a.title != b.title or ta != tb or len(a.elements) != len(b.elements):
                    diffs.append({
                        "slide": f"Slide {i + 1}",
                        "status": "Modified",
                        "detail": f"Current: '{a.title}' ({len(a.elements)} els) vs Other: '{b.title}' ({len(b.elements)} els)",
                    })
                else:
                    diffs.append({"slide": f"Slide {i + 1}", "status": "Identical", "detail": a.title})
        return diffs


def build_deck_from_outline_text(raw_text: str, title: str = "Generated Presentation", theme_id: str = "corporate_coral") -> DeckModel:
    """Convert raw multi-slide outline (`# Heading` + bullet lines) cleanly into a DeckModel."""
    deck = DeckModel(title=title.strip() or "Generated Presentation", aspect="16:9", theme_id=theme_id)
    blocks: List[tuple[str, List[str]]] = []
    cur_title = ""
    cur_lines: List[str] = []
    for raw_ln in (raw_text or "").splitlines():
        ln = raw_ln.strip()
        if not ln:
            continue
        if ln.startswith("#") or (not ln.startswith(("-", "*", "•")) and ":" not in ln and not cur_title):
            if cur_title:
                blocks.append((cur_title, cur_lines))
            cur_title = ln.lstrip("#").strip()
            cur_lines = []
        elif ln.startswith("---"):
            if cur_title:
                blocks.append((cur_title, cur_lines))
                cur_title = ""
                cur_lines = []
        else:
            clean_b = ln.lstrip("-*• ").strip()
            cur_lines.append(f"• {clean_b}")
    if cur_title:
        blocks.append((cur_title, cur_lines))

    if not blocks:
        deck.add_slide("title", title_text=deck.title)
        return deck

    for idx, (stitle, blines) in enumerate(blocks):
        layout = "title" if idx == 0 else "title_content"
        body = "\n".join(blines)
        deck.slides.append(deck.build_slide_from_layout(layout, title_text=stitle, body_text=body))
    deck.title = deck.slides[0].title
    deck.is_dirty = True
    return deck


def create_sample_deck() -> DeckModel:
    """Create a polished 5-slide executive sample presentation ready out of the box."""
    deck = DeckModel(title="FY2026 Growth & Operations Review", aspect="16:9", theme_id="corporate_coral")
    th = deck.theme

    s1 = deck.build_slide_from_layout(
        "title",
        title_text="FY2026 Revenue & Growth Strategy",
        body_text="Executive Board Briefing • Q4 Performance, KPI Analytics & 2027 Roadmap",
        notes="Welcome the leadership team. Highlight the 28.4% YoY revenue expansion and operating leverage gains.",
    )
    deck.slides.append(s1)

    s2 = deck.build_slide_from_layout(
        "kpi_dashboard",
        title_text="Q4 Executive KPI Snapshot",
        notes="Walk through the three headline metrics before diving into quarterly channel velocity.",
    )
    deck.slides.append(s2)

    s3 = SlideItem(
        title="Regional Revenue Breakdown",
        layout="two_column",
        bg_color=th.bg,
        notes="North America remains the anchor region while APAC grew fastest at +41% YoY.",
        elements=[
            SlideElement(kind="rect", x=0.0, y=0.0, w=960.0, h=6.0, fill_color=th.primary, role="accent_bar"),
            SlideElement(
                kind="text", x=56.0, y=28.0, w=848.0, h=52.0,
                text="Regional Revenue & Channel Mix",
                font_family=th.font_heading, font_size=26.0, bold=True, text_color=th.text, role="title",
            ),
            SlideElement(
                kind="chart_pie", x=56.0, y=104.0, w=410.0, h=376.0,
                fill_color=th.surface, border_color=th.border, border_width=1.0, corner_radius=10.0,
                text_color=th.text,
                chart_data={
                    "title": "Revenue Share by Region",
                    "categories": ["North America", "Europe", "APAC", "LATAM"],
                    "series": [{"name": "Share", "values": [42, 26, 23, 9]}],
                    "palette": list(th.chart_palette),
                    "text_color": th.text,
                },
            ),
            SlideElement(
                kind="table", x=486.0, y=104.0, w=418.0, h=250.0,
                fill_color=th.surface, border_color=th.border, border_width=1.0,
                text_color=th.text, font_size=13.0,
                table_data=[
                    ["Region", "FY26 ($M)", "YoY Growth", "Margin"],
                    ["North America", "2.02", "+19%", "34%"],
                    ["Europe", "1.25", "+24%", "29%"],
                    ["APAC", "1.11", "+41%", "31%"],
                    ["LATAM", "0.44", "+15%", "26%"],
                ],
            ),
            SlideElement(
                kind="callout", x=486.0, y=374.0, w=418.0, h=106.0,
                text="Key Insight: APAC enterprise renewals expanded average contract value by 1.38x in H2.",
                font_size=14.0, bold=True, text_color=th.text,
                fill_color=th.surface, border_color=th.accent, border_width=1.5, corner_radius=10.0,
            ),
        ],
    )
    deck.slides.append(s3)

    s4 = deck.build_slide_from_layout(
        "comparison",
        title_text="Platform Rollout Options (FY2027)",
        notes="Recommend Option B for automated multi-region reconciliation and faster payback.",
    )
    deck.slides.append(s4)

    s5 = SlideItem(
        title="90-Day Execution Roadmap",
        layout="title_content",
        bg_color=th.bg,
        notes="Close with clear owners and dates for Phase 1 through Phase 3.",
        elements=[
            SlideElement(kind="rect", x=0.0, y=0.0, w=960.0, h=6.0, fill_color=th.primary, role="accent_bar"),
            SlideElement(
                kind="text", x=56.0, y=28.0, w=848.0, h=52.0,
                text="90-Day Execution Roadmap",
                font_family=th.font_heading, font_size=26.0, bold=True, text_color=th.text, role="title",
            ),
            SlideElement(
                kind="round_rect", x=56.0, y=108.0, w=264.0, h=164.0,
                text="PHASE 1 (DAYS 1–30)\n\n• Finalize APAC partner SLAs\n• Launch telemetry dashboard",
                font_size=14.0, text_color=th.text, fill_color=th.surface,
                border_color=th.primary, border_width=1.5, corner_radius=10.0,
            ),
            SlideElement(
                kind="arrow_right", x=332.0, y=172.0, w=32.0, h=36.0,
                fill_color=th.accent, border_color="transparent",
            ),
            SlideElement(
                kind="round_rect", x=376.0, y=108.0, w=264.0, h=164.0,
                text="PHASE 2 (DAYS 31–60)\n\n• Automate onboarding flow\n• Migrate 400 tier-1 seats",
                font_size=14.0, text_color=th.text, fill_color=th.surface,
                border_color=th.primary, border_width=1.5, corner_radius=10.0,
            ),
            SlideElement(
                kind="arrow_right", x=652.0, y=172.0, w=32.0, h=36.0,
                fill_color=th.accent, border_color="transparent",
            ),
            SlideElement(
                kind="round_rect", x=696.0, y=108.0, w=208.0, h=164.0,
                text="PHASE 3 (DAYS 61–90)\n\n• Full Q1 KPI audit\n• Scale enterprise tier",
                font_size=14.0, text_color=th.text, fill_color=th.surface,
                border_color=th.accent, border_width=1.5, corner_radius=10.0,
            ),
            SlideElement(
                kind="chart_line", x=56.0, y=296.0, w=848.0, h=190.0,
                fill_color=th.surface, border_color=th.border, border_width=1.0, corner_radius=10.0,
                text_color=th.text,
                chart_data={
                    "title": "Projected Adoption Velocity (%)",
                    "categories": ["Day 15", "Day 30", "Day 45", "Day 60", "Day 75", "Day 90"],
                    "series": [
                        {"name": "Automated Rollout", "values": [18, 36, 54, 72, 86, 95]},
                        {"name": "Baseline", "values": [12, 20, 29, 38, 45, 52]},
                    ],
                    "palette": list(th.chart_palette),
                    "text_color": th.text,
                },
            ),
        ],
    )
    deck.slides.append(s5)
    deck.active_slide_idx = 0
    deck.is_dirty = False
    return deck
