"""
AutoXword Core Document Model:
- Page Setup (Letter, A4, Legal, Executive; Portrait/Landscape; custom margins; 1/2/3 columns)
- Header / Footer, Page Numbers, Watermark, Document Theme & Typography
- Comments, Track Changes Log, Footnotes, Bibliography/Citations, Bookmarks
- Mail Merge data model, Undo/Redo state snapshots, Document Statistics
"""

from __future__ import annotations
from dataclasses import dataclass, field, asdict
from datetime import datetime
import html as _html
import re
from typing import Any, Dict, List, Optional, Tuple
import uuid


def _new_id(prefix: str = "id") -> str:
    return f"{prefix}_{uuid.uuid4().hex[:8]}"


def extract_body_inner_html(raw_html: str) -> str:
    """Return inner HTML inside <body>...</body> if Qt/full-HTML wrapped, else strip head/style wrappers cleanly."""
    s = raw_html or ""
    m = re.search(r"<body\b[^>]*>(.*)</body>", s, flags=re.I | re.S)
    if m:
        return m.group(1).strip()
    s = re.sub(r"<!DOCTYPE[^>]*>", "", s, flags=re.I)
    s = re.sub(r"<head\b[^>]*>.*?</head>", "", s, flags=re.I | re.S)
    return s.strip()


PAGE_SIZES_MM: Dict[str, Tuple[float, float]] = {
    "A4": (210.0, 297.0),
    "A5": (148.0, 210.0),
    "Letter": (215.9, 279.4),
    "Legal": (215.9, 355.6),
    "Executive": (184.1, 266.7),
}


@dataclass
class DocStylePreset:
    id: str
    name: str
    heading_color: str
    accent_color: str
    text_color: str
    page_bg: str
    font_heading: str
    font_body: str


DOC_THEME_PRESETS: Dict[str, DocStylePreset] = {
    "office_blue": DocStylePreset(
        id="office_blue", name="Office Word Blue", heading_color="#185ABD",
        accent_color="#2B579A", text_color="#1F2937", page_bg="#FFFFFF",
        font_heading="Calibri", font_body="Calibri",
    ),
    "modern_slate": DocStylePreset(
        id="modern_slate", name="Executive Slate", heading_color="#0F172A",
        accent_color="#3B82F6", text_color="#1E293B", page_bg="#FFFFFF",
        font_heading="Segoe UI", font_body="Segoe UI",
    ),
    "academic_serif": DocStylePreset(
        id="academic_serif", name="Academic Georgia", heading_color="#7C2D12",
        accent_color="#B45309", text_color="#1C1917", page_bg="#FFFDF9",
        font_heading="Georgia", font_body="Georgia",
    ),
    "emerald_corp": DocStylePreset(
        id="emerald_corp", name="Emerald Corporate", heading_color="#065F46",
        accent_color="#10B981", text_color="#111827", page_bg="#FFFFFF",
        font_heading="Aptos", font_body="Inter",
    ),
    "nordic_clean": DocStylePreset(
        id="nordic_clean", name="Nordic Clean", heading_color="#1E3A8A",
        accent_color="#0EA5E9", text_color="#0F172A", page_bg="#FFFFFF",
        font_heading="Inter", font_body="Inter",
    ),
    "burgundy_editorial": DocStylePreset(
        id="burgundy_editorial", name="Burgundy Editorial", heading_color="#881337",
        accent_color="#BE123C", text_color="#1C1917", page_bg="#FFFDFB",
        font_heading="Georgia", font_body="Calibri",
    ),
}


@dataclass
class DocSectionProps:
    page_size: str = "A4"
    orientation: str = "portrait"   # portrait | landscape
    margin_top_mm: float = 22.0
    margin_bottom_mm: float = 22.0
    margin_left_mm: float = 25.4
    margin_right_mm: float = 25.4
    columns: int = 1                # 1 | 2 | 3
    line_spacing: float = 1.15
    header_text: str = ""
    footer_text: str = ""
    show_page_numbers: bool = True
    different_first_page: bool = False
    watermark: str = ""             # e.g. "CONFIDENTIAL", "DRAFT"
    page_color: str = "#FFFFFF"
    page_border: str = "none"       # none | thin | double | accent
    line_numbers: bool = False

    def page_dimensions_mm(self) -> Tuple[float, float]:
        w, h = PAGE_SIZES_MM.get(self.page_size, PAGE_SIZES_MM["A4"])
        if self.orientation == "landscape":
            return (h, w)
        return (w, h)

    def to_dict(self) -> Dict[str, Any]:
        return asdict(self)

    @classmethod
    def from_dict(cls, d: Dict[str, Any]) -> "DocSectionProps":
        valid = {f for f in cls.__dataclass_fields__}
        return cls(**{k: v for k, v in (d or {}).items() if k in valid})


@dataclass
class DocComment:
    id: str = field(default_factory=lambda: _new_id("cmt"))
    author: str = "Reviewer"
    quote: str = ""
    text: str = ""
    resolved: bool = False
    created_at: str = field(default_factory=lambda: datetime.now().strftime("%Y-%m-%d %H:%M"))

    def to_dict(self) -> Dict[str, Any]:
        return asdict(self)

    @classmethod
    def from_dict(cls, d: Dict[str, Any]) -> "DocComment":
        valid = {f for f in cls.__dataclass_fields__}
        return cls(**{k: v for k, v in (d or {}).items() if k in valid})


@dataclass
class TrackChangeEntry:
    id: str = field(default_factory=lambda: _new_id("chg"))
    author: str = "Author"
    change_type: str = "edit"       # insert | delete | edit | format
    summary: str = ""
    timestamp: str = field(default_factory=lambda: datetime.now().strftime("%H:%M:%S"))
    accepted: Optional[bool] = None

    def to_dict(self) -> Dict[str, Any]:
        return asdict(self)

    @classmethod
    def from_dict(cls, d: Dict[str, Any]) -> "TrackChangeEntry":
        valid = {f for f in cls.__dataclass_fields__}
        return cls(**{k: v for k, v in (d or {}).items() if k in valid})


class WordDocumentModel:
    """Authoritative in-memory document state for AutoXword."""

    def __init__(self, title: str = "Untitled Document", author: str = "Author"):
        self.title: str = title
        self.author: str = author
        self.file_path: str = ""
        self.theme_id: str = "office_blue"
        self.body_html: str = ""
        self.section: DocSectionProps = DocSectionProps()
        self.comments: List[DocComment] = []
        self.track_changes_enabled: bool = False
        self.track_changes: List[TrackChangeEntry] = []
        self.read_only_protected: bool = False
        self.bookmarks: List[str] = []
        self.citations: List[str] = []
        self.footnotes: List[str] = []
        self.endnotes: List[str] = []
        self.captions: List[str] = []
        self.index_terms: List[str] = []
        self.citation_style: str = "APA"
        self.mail_merge_headers: List[str] = []
        self.mail_merge_rows: List[Dict[str, str]] = []
        self.is_dirty: bool = False
        self._undo_stack: List[Dict[str, Any]] = []
        self._redo_stack: List[Dict[str, Any]] = []

    @property
    def doc_theme(self) -> DocStylePreset:
        return DOC_THEME_PRESETS.get(self.theme_id, DOC_THEME_PRESETS["office_blue"])

    def snapshot(self) -> Dict[str, Any]:
        return {
            "title": self.title,
            "author": self.author,
            "theme_id": self.theme_id,
            "body_html": self.body_html,
            "section": self.section.to_dict(),
            "comments": [c.to_dict() for c in self.comments],
            "track_changes_enabled": self.track_changes_enabled,
            "track_changes": [t.to_dict() for t in self.track_changes],
            "read_only_protected": self.read_only_protected,
            "bookmarks": list(self.bookmarks),
            "citations": list(self.citations),
            "footnotes": list(self.footnotes),
            "endnotes": list(self.endnotes),
            "captions": list(self.captions),
            "index_terms": list(self.index_terms),
            "citation_style": self.citation_style,
            "mail_merge_headers": list(self.mail_merge_headers),
            "mail_merge_rows": [dict(r) for r in self.mail_merge_rows],
        }

    def restore_snapshot(self, snap: Dict[str, Any]) -> None:
        self.title = str(snap.get("title") or "Untitled Document")
        self.author = str(snap.get("author") or "Author")
        self.theme_id = str(snap.get("theme_id") or "office_blue")
        self.body_html = str(snap.get("body_html") or "")
        self.section = DocSectionProps.from_dict(snap.get("section") or {})
        self.comments = [DocComment.from_dict(c) for c in (snap.get("comments") or [])]
        self.track_changes_enabled = bool(snap.get("track_changes_enabled", False))
        self.track_changes = [TrackChangeEntry.from_dict(t) for t in (snap.get("track_changes") or [])]
        self.read_only_protected = bool(snap.get("read_only_protected", False))
        self.bookmarks = list(snap.get("bookmarks") or [])
        self.citations = list(snap.get("citations") or [])
        self.footnotes = list(snap.get("footnotes") or [])
        self.endnotes = list(snap.get("endnotes") or [])
        self.captions = list(snap.get("captions") or [])
        self.index_terms = list(snap.get("index_terms") or [])
        self.citation_style = str(snap.get("citation_style") or "APA")
        self.mail_merge_headers = list(snap.get("mail_merge_headers") or [])
        self.mail_merge_rows = [dict(r) for r in (snap.get("mail_merge_rows") or [])]

    def push_undo(self) -> None:
        self._undo_stack.append(self.snapshot())
        if len(self._undo_stack) > 40:
            self._undo_stack.pop(0)
        self._redo_stack.clear()

    def undo(self) -> bool:
        if not self._undo_stack:
            return False
        self._redo_stack.append(self.snapshot())
        self.restore_snapshot(self._undo_stack.pop())
        self.is_dirty = True
        return True

    def redo(self) -> bool:
        if not self._redo_stack:
            return False
        self._undo_stack.append(self.snapshot())
        self.restore_snapshot(self._redo_stack.pop())
        self.is_dirty = True
        return True

    def record_track_change(self, change_type: str, summary: str, author: str = "") -> None:
        if not self.track_changes_enabled:
            return
        self.track_changes.append(TrackChangeEntry(
            author=author or self.author or "Author",
            change_type=change_type,
            summary=summary[:120],
        ))

    def plain_text(self) -> str:
        # Strip style/head tags before stripping HTML tags
        txt = re.sub(r"<style[^>]*>.*?</style>", " ", self.body_html, flags=re.I | re.S)
        txt = re.sub(r"<(br|p|div|h[1-6]|li|tr)\b[^>]*>", "\n", txt, flags=re.I)
        txt = re.sub(r"<[^>]+>", "", txt)
        txt = _html.unescape(txt)
        lines = [ln.strip() for ln in txt.splitlines()]
        return "\n".join(ln for ln in lines if ln)

    def extract_headings(self) -> List[Tuple[int, str]]:
        headings: List[Tuple[int, str]] = []
        for m in re.finditer(r"<h([1-3])\b[^>]*>(.*?)</h\1>", self.body_html, flags=re.I | re.S):
            lvl = int(m.group(1))
            clean = _html.unescape(re.sub(r"<[^>]+>", "", m.group(2))).strip()
            if clean:
                headings.append((lvl, clean))
        return headings

    def get_statistics(self) -> Dict[str, Any]:
        plain = self.plain_text()
        words = re.findall(r"\b\w+(?:['’-]\w+)*\b", plain)
        chars_with_spaces = len(plain)
        chars_no_spaces = len(re.sub(r"\s+", "", plain))
        paragraphs = [p for p in plain.splitlines() if p.strip()]
        sentences = [s for s in re.split(r"[.!?]+", plain) if s.strip()]
        word_count = len(words)
        est_pages = max(1, (word_count + 399) // 400)
        read_min = max(1, round(word_count / 200.0))
        return {
            "title": self.title,
            "words": word_count,
            "characters": chars_with_spaces,
            "characters_no_spaces": chars_no_spaces,
            "paragraphs": len(paragraphs),
            "sentences": len(sentences),
            "headings": len(self.extract_headings()),
            "pages": est_pages,
            "reading_minutes": read_min,
            "comments": len(self.comments),
            "open_comments": sum(1 for c in self.comments if not c.resolved),
            "tracked_changes": len(self.track_changes),
            "footnotes": len(self.footnotes),
            "endnotes": len(self.endnotes),
            "citations": len(self.citations),
            "bookmarks": len(self.bookmarks),
            "captions": len(self.captions),
            "index_terms": len(self.index_terms),
        }

    def apply_theme(self, theme_id: str) -> None:
        if theme_id not in DOC_THEME_PRESETS:
            return
        self.push_undo()
        old_hc = self.doc_theme.heading_color
        self.theme_id = theme_id
        preset = self.doc_theme
        self.section.page_color = preset.page_bg
        html = extract_body_inner_html(self.body_html)
        if html:
            def _recolor_heading(m: re.Match) -> str:
                tag_open = m.group(0)
                if re.search(r"color\s*:", tag_open, re.I):
                    return re.sub(r"(color\s*:\s*)#[0-9a-fA-F]{3,8}", rf"\g<1>{preset.heading_color}", tag_open, count=1, flags=re.I)
                return tag_open[:-1] + f' style="color:{preset.heading_color};">'

            html = re.sub(r"<h[1-3]\b[^>]*>", _recolor_heading, html, flags=re.I)
            if old_hc.lower() != preset.heading_color.lower():
                html = re.sub(re.escape(old_hc), preset.heading_color, html, flags=re.I)
            self.body_html = html
        self.is_dirty = True

    def generate_toc_html(self) -> str:
        headings = self.extract_headings()
        if not headings:
            return "<p><em>No headings (H1–H3) found in document yet.</em></p>"
        th = self.doc_theme
        rows = [
            "<!--AUTOXWORD_TOC_START-->",
            f'<div style="border-left:3px solid {th.accent_color}; padding:8px 14px; background:#F8FAFC; margin:10px 0;">',
            f'<p style="font-weight:bold; color:{th.heading_color}; margin:0 0 6px 0;">Table of Contents</p>',
        ]
        for idx, (lvl, title) in enumerate(headings, start=1):
            indent = (lvl - 1) * 18
            rows.append(
                f'<p style="margin:2px 0 2px {indent}px; color:{th.text_color};">'
                f'{idx}. {_html.escape(title)}</p>'
            )
        rows.append("</div>")
        rows.append("<!--AUTOXWORD_TOC_END-->")
        return "\n".join(rows)

    def upsert_toc_into_body(self) -> None:
        toc_html = self.generate_toc_html()
        inner = extract_body_inner_html(self.body_html)
        if "<!--AUTOXWORD_TOC_START-->" in inner and "<!--AUTOXWORD_TOC_END-->" in inner:
            inner = re.sub(
                r"<!--AUTOXWORD_TOC_START-->.*?<!--AUTOXWORD_TOC_END-->",
                lambda _m: toc_html,
                inner,
                count=1,
                flags=re.S,
            )
        else:
            inner = toc_html + ("\n" + inner if inner else "")
        self.body_html = inner

    def generate_bibliography_html(self) -> str:
        th = self.doc_theme
        if not self.citations:
            return "<p><em>No citations recorded yet. Use Insert Citation to add sources.</em></p>"
        items = sorted(self.citations, key=lambda s: s.lower())
        style = (self.citation_style or "APA").upper()
        title_txt = "Daftar Pustaka" if style == "APA" and "bab" in self.body_html.lower() else "References"
        out = [f'<h2 style="color:{th.heading_color};">{title_txt} ({_html.escape(self.citation_style)})</h2>']
        for i, cit in enumerate(items, start=1):
            if style == "IEEE":
                out.append(f'<p style="margin:4px 0 4px 28px; text-indent:-28px;">[{i}] {_html.escape(cit)}</p>')
            else:
                out.append(f'<p style="margin:4px 0 4px 28px; text-indent:-28px;">{_html.escape(cit)}</p>')
        return "\n".join(out)

    def generate_endnotes_html(self) -> str:
        th = self.doc_theme
        parts: List[str] = []
        if self.footnotes:
            parts.append(f'<h3 style="color:{th.heading_color};">Footnotes</h3>')
            for i, fn in enumerate(self.footnotes, start=1):
                parts.append(f"<p><sup>[{i}]</sup> {_html.escape(fn)}</p>")
        if self.endnotes:
            parts.append(f'<h3 style="color:{th.heading_color};">Endnotes</h3>')
            for i, en in enumerate(self.endnotes, start=1):
                parts.append(f"<p><sup>[{i}]</sup> {_html.escape(en)}</p>")
        return "\n".join(parts) if parts else "<p><em>No footnotes or endnotes recorded yet.</em></p>"

    def generate_table_of_figures_html(self) -> str:
        th = self.doc_theme
        if not self.captions:
            return "<p><em>No figure or table captions added yet.</em></p>"
        out = [f'<h2 style="color:{th.heading_color};">Table of Figures &amp; Tables</h2><ul>']
        for cap in self.captions:
            out.append(f"<li>{_html.escape(cap)}</li>")
        out.append("</ul>")
        return "\n".join(out)

    def generate_index_html(self) -> str:
        th = self.doc_theme
        if not self.index_terms:
            return "<p><em>No index terms marked yet.</em></p>"
        out = [f'<h2 style="color:{th.heading_color};">Alphabetical Index</h2><ul>']
        for term in sorted({t.strip() for t in self.index_terms if t.strip()}, key=str.lower):
            out.append(f"<li>{_html.escape(term)}</li>")
        out.append("</ul>")
        return "\n".join(out)


def create_sample_document() -> WordDocumentModel:
    """Create a realistic Business Executive Report preloaded on startup."""
    doc = WordDocumentModel("Q4_Operations_Briefing_2026", author="Executive Strategy Team")
    doc.section.header_text = "AutoXword Enterprise Briefing • Confidential"
    doc.section.footer_text = "Prepared for Executive Leadership Committee"
    doc.section.show_page_numbers = True
    doc.footnotes = [
        "Revenue figures verified against audited FY2026 Q4 ledger.",
        "Customer retention cohort covers enterprise SaaS plans >= 12 months.",
    ]
    doc.citations = [
        "Porter, M. E. (2025). Operational Leverage in Software Platforms. Harvard Business Review.",
    ]
    doc.comments = [
        DocComment(
            author="Finance VP",
            quote="31.4% operating margin",
            text="Please confirm whether APAC cloud infrastructure savings are included in Q4.",
        )
    ]
    doc.body_html = """
<h1 style="color:#185ABD; font-family:Calibri;">FY2026 Q4 Executive Operations &amp; Growth Report</h1>
<p style="color:#475569; font-style:italic;">Prepared by Strategy &amp; Finance Analytics • Global Edition</p>
<hr/>
<h2 style="color:#185ABD; font-family:Calibri;">1. Executive Summary</h2>
<p>Enterprise operations delivered strong compounding growth across North America, EMEA, and APAC during Q4 2026. Total recurring revenue reached <b>$18.42 million</b> (+28.4% YoY), while disciplined automation expanded net operating margin to <b>31.4%</b>.</p>
<ul>
  <li><b>Net Revenue Retention:</b> Improved to 118.2% driven by multi-seat workflow upgrades.</li>
  <li><b>Operational Throughput:</b> Automated document pipelines cut weekly reporting cycle times by 62%.</li>
  <li><b>Customer Onboarding:</b> Time-to-value decreased from 14 business days to 4.5 days.</li>
</ul>
<h2 style="color:#185ABD; font-family:Calibri;">2. Regional Financial Breakdown</h2>
<table border="1" cellspacing="0" cellpadding="6" width="100%" style="border-collapse:collapse; border-color:#CBD5E1;">
  <tr style="background-color:#185ABD; color:#FFFFFF;">
    <th>Region</th><th>FY2026 Revenue</th><th>YoY Growth</th><th>Margin</th>
  </tr>
  <tr><td>North America</td><td>$8.90M</td><td>+26%</td><td>34%</td></tr>
  <tr><td>Europe (EMEA)</td><td>$5.32M</td><td>+29%</td><td>30%</td></tr>
  <tr><td>Asia-Pacific (APAC)</td><td>$4.20M</td><td>+35%</td><td>28%</td></tr>
</table>
<h2 style="color:#185ABD; font-family:Calibri;">3. Strategic Priorities for 2027</h2>
<p>Next fiscal year prioritizes three execution pillars: standardizing cross-regional reporting templates, expanding zero-touch compliance audits, and rolling out collaborative AI review workflows across regional teams.</p>
<blockquote><p style="color:#1E40AF;"><i>“Precision documentation and reproducible metrics form the backbone of scalable executive execution.”</i></p></blockquote>
""".strip()
    return doc


def parse_bibtex_entries(raw_bib: str) -> List[Dict[str, str]]:
    """Parse standard @article/@book/@inproceedings/@phdthesis BibTeX entries cleanly without external deps."""
    entries: List[Dict[str, str]] = []
    chunks = re.split(r"@([a-zA-Z]+)\s*\{", raw_bib or "")
    # chunks[1::2] are entry types, chunks[2::2] are bodies
    for kind, body in zip(chunks[1::2], chunks[2::2]):
        fields: Dict[str, str] = {"type": kind.strip().lower()}
        for m in re.finditer(
            r"([a-zA-Z_]+)\s*=\s*(?:\{((?:[^{}]|\{[^{}]*\})*)\}|\"([^\"]*)\"|(\d{4}))",
            body,
            flags=re.S,
        ):
            k = m.group(1).strip().lower()
            v = next((g for g in (m.group(2), m.group(3), m.group(4)) if g is not None), "")
            fields[k] = re.sub(r"\s+", " ", v.replace("{", "").replace("}", "")).strip()
        if fields.get("title") or fields.get("author"):
            entries.append(fields)
    return entries


def format_citation_entry(entry: Dict[str, str], style: str = "APA", index_num: int = 1) -> Tuple[str, str]:
    """Return (in_text_citation, formatted_bibliography_entry) for APA, IEEE, MLA, Chicago, or Harvard."""
    author = (entry.get("author") or "Anonymous").strip()
    year = (entry.get("year") or "n.d.").strip()
    title = (entry.get("title") or "Untitled Work").strip().rstrip(".")
    source = (
        entry.get("journal")
        or entry.get("booktitle")
        or entry.get("publisher")
        or entry.get("school")
        or entry.get("institution")
        or entry.get("source")
        or ""
    ).strip()
    vol = (entry.get("volume") or "").strip()
    pages = (entry.get("pages") or "").strip()
    doi = (entry.get("doi") or entry.get("url") or "").strip()

    first_surname = re.split(r"\s+and\s+|,|;", author)[0].strip().split()[-1] if author else "Anon"
    has_et_al = bool(re.search(r"\band\b|&|;", author))
    in_text_author = f"{first_surname} et al." if has_et_al else first_surname
    st = (style or "APA").strip().upper()

    vol_part = f", {vol}" if vol else ""
    pg_part = f", pp. {pages}" if pages else ""
    src_part = f" {source}{vol_part}{pg_part}." if source else ""
    doi_part = f" https://doi.org/{doi}" if (doi and not doi.startswith("http")) else (f" {doi}" if doi else "")

    if st == "IEEE":
        in_text = f"[{index_num}]"
        bib = f'{author}, "{title},"{src_part} {year}.{doi_part}'.replace("..", ".").strip()
    elif st == "MLA":
        in_text = f"({first_surname})"
        pg_mla = f", pp. {pages}" if pages else ""
        src_mla = f" {source}{vol_part}, {year}{pg_mla}." if source else f" {year}."
        bib = f'{author}. "{title}."{src_mla}{doi_part}'.strip()
    elif st == "CHICAGO":
        in_text = f"({in_text_author} {year})"
        bib = f'{author}. {year}. "{title}."{src_part}{doi_part}'.strip()
    elif st == "HARVARD":
        in_text = f"({in_text_author}, {year})"
        bib = f"{author} ({year}) '{title}'{src_part}{doi_part}".strip()
    else:  # APA 7th
        in_text = f"({in_text_author}, {year})"
        src_apa = f" {source}{vol_part}" if source else ""
        pg_apa = f", {pages}" if pages else ""
        tail = f"{src_apa}{pg_apa}.".strip() if (src_apa or pg_apa) else ""
        bib = f"{author} ({year}). {title}. {tail}{doi_part}".strip()
    return in_text, re.sub(r"\s{2,}", " ", bib)


def create_document_from_template(template_id: str) -> WordDocumentModel:
    """Create an authentic document from built-in Word templates."""
    if template_id == "business_letter":
        d = WordDocumentModel("Formal_Business_Letter", author="Management")
        d.body_html = """
<p><b>Acme Global Technologies Inc.</b><br/>500 Market Street, Suite 1200<br/>San Francisco, CA 94105</p>
<p>December 8, 2026</p>
<p>Dear Partner Leadership Team,</p>
<h2 style="color:#185ABD;">Subject: Annual Strategic Partnership Renewal</h2>
<p>We are pleased to submit the formal proposal for renewing our strategic service agreement for FY2027. Building upon our joint 99.95% SLA performance this year, the updated schedule introduces dedicated priority onboarding and quarterly executive reviews.</p>
<p>Please review the enclosed commercial annex and let us know your convenient time to finalize signatures.</p>
<p>Sincerely,<br/><b>Operations Director</b><br/>Acme Global Technologies Inc.</p>
""".strip()
        return d
    if template_id == "academic_apa":
        d = WordDocumentModel("Academic_Research_Paper", author="Researcher")
        d.section.line_spacing = 1.5
        d.section.header_text = "RUNNING HEAD: WORKFLOW AUTOMATION IMPACT"
        d.body_html = """
<h1 style="text-align:center; color:#111827; font-family:Georgia;">Empirical Analysis of Automated Document Workflows</h1>
<p style="text-align:center; font-family:Georgia;">Department of Information Systems • Peer Review Draft</p>
<h2 style="font-family:Georgia; color:#7C2D12;">Abstract</h2>
<p style="font-family:Georgia;">This study investigates productivity gains achieved through structured XML document templates and rule-based quality auditing across 140 enterprise knowledge teams.</p>
<h2 style="font-family:Georgia; color:#7C2D12;">1. Introduction</h2>
<p style="font-family:Georgia;">Standardized typography, automated consistency validation, and reproducible tabular reporting substantially reduce revision overhead in institutional publications.</p>
<h2 style="font-family:Georgia; color:#7C2D12;">References</h2>
<p style="font-family:Georgia;">Smith, J., &amp; Tan, L. (2025). Structured Office Formats at Scale. <i>Journal of Applied Informatics</i>, 19(2), 44–59.</p>
""".strip()
        return d
    if template_id == "resume_cv":
        d = WordDocumentModel("Executive_Resume_CV", author="Candidate")
        d.body_html = """
<h1 style="color:#185ABD;">ALEXANDER CHEN</h1>
<p><b>Principal Product &amp; Operations Architect</b> • alex.chen@example.com • +1 (415) 555-0192</p>
<hr/>
<h2 style="color:#185ABD;">Professional Summary</h2>
<p>10+ years leading enterprise automation platforms, cross-functional product engineering, and revenue operations across SaaS organizations.</p>
<h2 style="color:#185ABD;">Core Experience</h2>
<p><b>VP of Platform Operations — Vertex Systems</b> (2022–Present)</p>
<ul>
  <li>Scaled global delivery operations across 3 continents, cutting deployment friction by 48%.</li>
  <li>Architected standardized reporting &amp; executive analytics suite used by 12,000+ monthly active users.</li>
</ul>
<h2 style="color:#185ABD;">Education &amp; Certifications</h2>
<p>M.S. Industrial Engineering • Certified Lean Six Sigma Black Belt</p>
""".strip()
        return d
    if template_id == "skripsi_id":
        d = WordDocumentModel("Skripsi_Tugas_Akhir", author="Mahasiswa Tingkat Akhir")
        d.section.page_size = "A4"
        d.section.margin_top_mm = 40.0
        d.section.margin_left_mm = 40.0
        d.section.margin_bottom_mm = 30.0
        d.section.margin_right_mm = 30.0
        d.section.line_spacing = 1.5
        d.section.different_first_page = True
        d.section.show_page_numbers = True
        d.citation_style = "APA"
        d.citations = [
            "Creswell, J. W. (2018). Research Design: Qualitative, Quantitative, and Mixed Methods Approaches. SAGE Publications.",
            "Sugiyono. (2022). Metode Penelitian Kuantitatif, Kualitatif, dan R&D. Alfabeta.",
        ]
        d.body_html = """
<div style="text-align:center; padding:32px 18px;">
  <h1 style="font-family:Times New Roman; color:#0F172A; font-size:16pt;">IMPLEMENTASI ANALISIS DATA OTOMATIS DALAM MENINGKATKAN EFISIENSI PENELITIAN</h1>
  <p style="font-family:Times New Roman; font-size:12pt;"><b>SKRIPSI / TUGAS AKHIR</b></p>
  <p style="font-family:Times New Roman; font-size:11pt;">Diajukan sebagai salah satu syarat memperoleh gelar Sarjana (S1)</p>
  <p style="font-family:Times New Roman; font-size:12pt; margin-top:24px;">Disusun Oleh:<br/><b>[Nama Mahasiswa]</b><br/>NIM: [Nomor Induk Mahasiswa]</p>
  <p style="font-family:Times New Roman; font-size:11pt; margin-top:24px;"><b>PROGRAM STUDI [NAMA PRODI] • FAKULTAS [NAMA FAKULTAS]</b><br/>[NAMA UNIVERSITAS] • 2026</p>
</div>
<hr/>
<h2 style="font-family:Times New Roman; color:#185ABD;">ABSTRAK</h2>
<p style="font-family:Times New Roman;">Penelitian ini bertujuan untuk menganalisis efektivitas pendekatan terstruktur dalam penyelesaian permasalahan utama objek penelitian. Metode yang digunakan adalah pendekatan kuantitatif/eksperimental dengan pengumpulan data primer dan sekunder. Hasil penelitian diharapkan memberikan kontribusi teoretis maupun praktis bagi pengembangan keilmuan. <i>Kata Kunci: Skripsi, Metodologi, Analisis Data, Evaluasi.</i></p>
<h1 style="font-family:Times New Roman; color:#185ABD;">BAB I PENDAHULUAN</h1>
<h2 style="font-family:Times New Roman; color:#185ABD;">1.1 Latar Belakang Masalah</h2>
<p style="font-family:Times New Roman;">Perkembangan teknologi dan kebutuhan pengambilan keputusan berbasis data menuntut adanya sistem kerja yang terukur dan terdokumentasi secara sistematis (Sugiyono, 2022).</p>
<h2 style="font-family:Times New Roman; color:#185ABD;">1.2 Rumusan Masalah</h2>
<ul>
  <li>Bagaimana merancang model analisis yang akurat sesuai variabel penelitian?</li>
  <li>Seberapa besar pengaruh variabel independen terhadap variabel dependen yang diteliti?</li>
</ul>
<h2 style="font-family:Times New Roman; color:#185ABD;">1.3 Tujuan dan Manfaat Penelitian</h2>
<p style="font-family:Times New Roman;">Tujuan penelitian ini adalah memperoleh bukti empiris terhadap hipotesis yang diajukan sekaligus menjadi referensi akademik bagi peneliti selanjutnya.</p>
<h1 style="font-family:Times New Roman; color:#185ABD;">BAB II TINJAUAN PUSTAKA</h1>
<h2 style="font-family:Times New Roman; color:#185ABD;">2.1 Landasan Teori</h2>
<p style="font-family:Times New Roman;">Uraian teori utama, konsep variabel X dan Y, serta kerangka pemikiran disusun berdasarkan literatur ilmiah lima tahun terakhir (Creswell, 2018).</p>
<h1 style="font-family:Times New Roman; color:#185ABD;">BAB III METODOLOGI PENELITIAN</h1>
<p style="font-family:Times New Roman;">Penelitian ini menggunakan desain deskriptif-kuantitatif dengan teknik sampling purposive dan analisis statistik uji validitas, reliabilitas, serta regresi linier.</p>
<h1 style="font-family:Times New Roman; color:#185ABD;">BAB IV HASIL DAN PEMBAHASAN</h1>
<p style="font-family:Times New Roman;">Ringkasan temuan olah data dan interpretasi hasil uji hipotesis disajikan dalam bentuk tabel dan pembahasan komparatif.</p>
<h1 style="font-family:Times New Roman; color:#185ABD;">BAB V PENUTUP</h1>
<p style="font-family:Times New Roman;">Kesimpulan merangkum jawaban atas rumusan masalah pada Bab I, diikuti saran praktis untuk penelitian lanjutan.</p>
""".strip()
        return d
    if template_id == "thesis_en":
        d = WordDocumentModel("Undergraduate_Thesis_Draft", author="Final-Year Student")
        d.section.page_size = "A4"
        d.section.margin_top_mm = 25.4
        d.section.margin_left_mm = 38.1
        d.section.margin_bottom_mm = 25.4
        d.section.margin_right_mm = 25.4
        d.section.line_spacing = 1.5
        d.section.different_first_page = True
        d.citations = [
            "Creswell, J. W. (2018). Research Design: Qualitative, Quantitative, and Mixed Methods Approaches. SAGE.",
        ]
        d.body_html = """
<div style="text-align:center; padding:30px 18px;">
  <h1 style="font-family:Times New Roman; color:#0F172A;">TITLE OF FINAL-YEAR THESIS OR CAPSTONE PROJECT</h1>
  <p style="font-family:Times New Roman;">A Thesis Submitted in Partial Fulfillment of the Requirements for the Bachelor's Degree</p>
  <p style="font-family:Times New Roman;">By <b>[Student Name]</b> • Student ID: [ID Number]<br/>Department of [Department] • [University Name] • 2026</p>
</div><hr/>
<h2 style="font-family:Times New Roman; color:#185ABD;">Abstract</h2>
<p style="font-family:Times New Roman;">Concise summary covering problem motivation, methodology, empirical findings, and key implications. <i>Keywords: Thesis, Methodology, Empirical Study.</i></p>
<h1 style="font-family:Times New Roman; color:#185ABD;">Chapter 1: Introduction</h1>
<p style="font-family:Times New Roman;">Background, research questions, objectives, and scope of study.</p>
<h1 style="font-family:Times New Roman; color:#185ABD;">Chapter 2: Literature Review</h1>
<p style="font-family:Times New Roman;">Critical synthesis of prior studies and theoretical framework (Creswell, 2018).</p>
<h1 style="font-family:Times New Roman; color:#185ABD;">Chapter 3: Research Methodology</h1>
<p style="font-family:Times New Roman;">Research design, sampling strategy, instruments, and analytical procedures.</p>
<h1 style="font-family:Times New Roman; color:#185ABD;">Chapter 4: Results &amp; Discussion</h1>
<p style="font-family:Times New Roman;">Empirical findings, statistical tables, and comparison with existing literature.</p>
<h1 style="font-family:Times New Roman; color:#185ABD;">Chapter 5: Conclusion &amp; Recommendations</h1>
<p style="font-family:Times New Roman;">Summary of conclusions, study limitations, and future research directions.</p>
""".strip()
        return d
    if template_id == "internship_report":
        d = WordDocumentModel("Laporan_Magang_KP_KKN", author="Mahasiswa")
        d.section.page_size = "A4"
        d.section.margin_top_mm = 40.0
        d.section.margin_left_mm = 40.0
        d.section.margin_bottom_mm = 30.0
        d.section.margin_right_mm = 30.0
        d.section.line_spacing = 1.5
        d.section.different_first_page = True
        d.body_html = """
<h1 style="text-align:center; font-family:Times New Roman; color:#185ABD;">LAPORAN KERJA PRAKTIK / MAGANG INDUSTRI</h1>
<p style="text-align:center; font-family:Times New Roman;">Disusun Oleh: <b>[Nama Mahasiswa]</b> (NIM: [NIM]) • Dosen Pembimbing Lapangan: [Nama Dosen]</p>
<hr/>
<h2 style="font-family:Times New Roman; color:#185ABD;">BAB I PENDAHULUAN</h2>
<p style="font-family:Times New Roman;">Latar belakang pelaksanaan kerja praktik, tujuan, waktu pelaksanaan, dan sistematika penulisan laporan.</p>
<h2 style="font-family:Times New Roman; color:#185ABD;">BAB II PROFIL INSTANSI / MITRA</h2>
<p style="font-family:Times New Roman;">Sejarah singkat perusahaan/instansi, struktur organisasi, dan alur kerja divisi tempat magang.</p>
<h2 style="font-family:Times New Roman; color:#185ABD;">BAB III PELAKSANAAN KEGIATAN &amp; PEMBAHASAN</h2>
<p style="font-family:Times New Roman;">Logbook aktivitas mingguan, proyek yang dikerjakan, kendala teknis, serta solusi yang diterapkan.</p>
<h2 style="font-family:Times New Roman; color:#185ABD;">BAB IV KESIMPULAN DAN SARAN</h2>
<p style="font-family:Times New Roman;">Ringkasan kompetensi yang diperoleh mahasiswa dan rekomendasi untuk mitra serta kampus.</p>
""".strip()
        return d
    if template_id == "journal_ieee":
        d = WordDocumentModel("IEEE_Research_Paper", author="Author Name")
        d.section.page_size = "Letter"
        d.section.columns = 2
        d.section.line_spacing = 1.0
        d.citation_style = "IEEE"
        d.citations = [
            'A. Vaswani et al., "Attention Is All You Need," Advances in Neural Information Processing Systems, vol. 30, 2017.',
        ]
        d.body_html = """
<h1 style="text-align:center; font-family:Times New Roman; color:#0F172A;">Automated Document Quality Verification Using Structural Rule Engines</h1>
<p style="text-align:center; font-family:Times New Roman;"><i>Department of Computer Science • Undergraduate Capstone Paper</i></p>
<h2 style="font-family:Times New Roman; color:#185ABD;">Abstract</h2>
<p style="font-family:Times New Roman;">This paper presents a lightweight desktop engine for academic writing compliance, automated citation cross-checking, and zero-dependency OOXML generation. <i>Index Terms—Academic writing, OOXML, citation verification.</i></p>
<h2 style="font-family:Times New Roman; color:#185ABD;">I. Introduction</h2>
<p style="font-family:Times New Roman;">Final-year students frequently encounter formatting inconsistencies when preparing conference manuscripts [1].</p>
<h2 style="font-family:Times New Roman; color:#185ABD;">II. Proposed Architecture</h2>
<p style="font-family:Times New Roman;">Describe methodology, dataset characteristics, and evaluation metrics.</p>
<h2 style="font-family:Times New Roman; color:#185ABD;">III. Results and Conclusion</h2>
<p style="font-family:Times New Roman;">Summarize experimental validation and future extensions.</p>
""".strip()
        return d
    if template_id == "blank":
        d = WordDocumentModel("Blank_Document", author="Author")
        d.body_html = "<p></p>"
        return d
    return create_sample_document()
