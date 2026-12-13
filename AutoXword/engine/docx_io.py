"""
AutoXword Pure-Python OOXML (.docx) + Multi-Format Document I/O:
- Saves valid ECMA-376 .docx packages readable by Microsoft Word 2024 & LibreOffice Writer
- Reads external .docx (paragraphs, headings, runs, tables, images, comments, section geometry)
- Exports paginated Vector PDF (QPdfWriter + headers/footers/watermarks/page numbers), HTML5,
  Markdown (.md), Plain Text (.txt), Rich Text (.rtf), and AutoXword JSON (.axword)
"""

from __future__ import annotations
import base64
from html.parser import HTMLParser
import html as _html
import json
import os
import re
from typing import Any, Dict, List, Optional, Tuple
import xml.etree.ElementTree as ET
import zipfile

from .doc_model import (
    DocComment, WordDocumentModel, extract_body_inner_html,
)


_NS_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_NS_WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
_NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
_NS_PIC = "http://schemas.openxmlformats.org/drawingml/2006/picture"
_MM_TO_TWIPS = 56.692913  # 1440 / 25.4
_VOID_HTML_TAGS = {"br", "hr", "img", "meta", "link", "input"}


def _xml_esc(txt: str) -> str:
    return (
        (txt or "")
        .replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
    )


class _SimpleHtmlBlockParser(HTMLParser):
    """Lightweight HTML -> structured blocks (p, h1-h3, li, table, hr, pagebreak, img) for OOXML export."""

    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.blocks: List[Dict[str, Any]] = []
        self._cur_block: Optional[Dict[str, Any]] = None
        self._style_stack: List[Dict[str, Any]] = []
        self._in_table = False
        self._table_rows: List[List[str]] = []
        self._table_hdr_flags: List[bool] = []
        self._cur_row: Optional[List[str]] = None
        self._cur_row_is_hdr: bool = False
        self._cur_cell: Optional[List[str]] = None
        self._skip_depth = 0
        self._list_stack: List[str] = []

    def _active_fmt(self) -> Dict[str, Any]:
        fmt: Dict[str, Any] = {
            "bold": False, "italic": False, "underline": False, "strike": False,
            "color": "", "bg_color": "", "sz_pt": 0.0, "font_family": "",
            "vert_align": "", "href": "",
        }
        for st in self._style_stack:
            for k, v in st.items():
                if v:
                    fmt[k] = v
        return fmt

    def _start_block(self, btype: str, align: str = "") -> None:
        self._cur_block = {"type": btype, "align": align, "runs": []}

    def _flush_block(self) -> None:
        if self._cur_block is not None:
            self.blocks.append(self._cur_block)
            self._cur_block = None

    @staticmethod
    def _parse_align_color(attrs_dict: Dict[str, str]) -> Tuple[str, str]:
        st = attrs_dict.get("style", "")
        al = attrs_dict.get("align", "")
        m_al = re.search(r"text-align\s*:\s*(left|center|right|justify)", st, re.I)
        if m_al:
            al = m_al.group(1).lower()
        col = ""
        m_c = re.search(r"(?:^|;)\s*color\s*:\s*(#[0-9a-fA-F]{6})", st, re.I)
        if m_c:
            col = m_c.group(1).lstrip("#").upper()
        return al, col

    def handle_starttag(self, tag: str, attrs: List[Tuple[str, Optional[str]]]) -> None:
        t = tag.lower()
        ad = {k.lower(): (v or "") for k, v in attrs}
        if t in ("style", "script", "head"):
            self._skip_depth += 1
            return
        if self._skip_depth:
            return
        al, col = self._parse_align_color(ad)
        st_css = ad.get("style", "")

        if t == "table":
            self._flush_block()
            self._in_table = True
            self._table_rows = []
            self._table_hdr_flags = []
            return
        if t == "tr" and self._in_table:
            self._cur_row = []
            self._cur_row_is_hdr = bool(re.search(r"background(?:-color)?\s*:", st_css, re.I))
            return
        if t in ("td", "th") and self._in_table:
            if t == "th":
                self._cur_row_is_hdr = True
            self._cur_cell = []
            return
        if self._in_table:
            if t == "br" and self._cur_cell is not None:
                self._cur_cell.append("\n")
            elif t in ("b", "strong") and not self._table_rows:
                self._cur_row_is_hdr = True
            return

        if t in ("p", "div") and re.search(r"page-break-(?:before|after)\s*:\s*always", st_css, re.I):
            self._flush_block()
            self.blocks.append({"type": "pagebreak"})
            if t in _VOID_HTML_TAGS:
                return

        if t in ("h1", "h2", "h3", "p", "div", "blockquote"):
            if self._cur_block is None:
                btype = t if t in ("h1", "h2", "h3", "blockquote") else "p"
                if btype == "p":
                    m_ml = re.search(r"margin-left\s*:\s*(\d+(?:\.\d+)?)\s*px", st_css, re.I)
                    if m_ml and float(m_ml.group(1)) >= 24.0:
                        btype = "blockquote"
                self._start_block(btype, al)
        elif t == "ul":
            self._list_stack.append("bullet")
        elif t == "ol":
            self._list_stack.append("number")
        elif t == "li":
            self._flush_block()
            cur_list = self._list_stack[-1] if self._list_stack else "bullet"
            self._start_block("li_num" if cur_list == "number" else "li_bul", al)
        elif t == "hr":
            self._flush_block()
            self.blocks.append({"type": "hr"})
            return
        elif t == "br":
            if self._cur_block is not None:
                self._cur_block["runs"].append({"text": "\n", **self._active_fmt()})
            return
        elif t == "img":
            src = ad.get("src", "")
            m = re.match(r"data:image/(png|jpeg|jpg|gif|bmp|webp);base64,(.+)", src, re.I | re.S)
            if m:
                self._flush_block()
                self.blocks.append({
                    "type": "image",
                    "ext": m.group(1).lower(),
                    "b64": m.group(2).strip(),
                    "alt": ad.get("alt", ""),
                })
            return

        if t in _VOID_HTML_TAGS:
            return

        st_entry: Dict[str, Any] = {}
        if t in ("b", "strong") or re.search(r"font-weight\s*:\s*(bold|[6-9]00)", st_css, re.I):
            st_entry["bold"] = True
        if t in ("i", "em") or re.search(r"font-style\s*:\s*italic", st_css, re.I):
            st_entry["italic"] = True
        if t == "u" or re.search(r"text-decoration[^;]*underline", st_css, re.I):
            st_entry["underline"] = True
        if t in ("s", "strike", "del") or re.search(r"text-decoration[^;]*line-through", st_css, re.I):
            st_entry["strike"] = True
        if t == "sup":
            st_entry["vert_align"] = "superscript"
        elif t == "sub":
            st_entry["vert_align"] = "subscript"
        if t == "a" and ad.get("href"):
            st_entry["href"] = ad["href"].strip()
            st_entry["underline"] = True
            if not col:
                st_entry["color"] = "185ABD"
        if col:
            st_entry["color"] = col
        m_bg = re.search(r"background-color\s*:\s*(#[0-9a-fA-F]{6})", st_css, re.I)
        if m_bg:
            st_entry["bg_color"] = m_bg.group(1).lstrip("#").upper()
        m_fs = re.search(r"font-size\s*:\s*(\d+(?:\.\d+)?)\s*(pt|px)", st_css, re.I)
        if m_fs:
            val_sz = float(m_fs.group(1))
            if m_fs.group(2).lower() == "px":
                val_sz *= 0.75
            if 6.0 <= val_sz <= 72.0:
                st_entry["sz_pt"] = val_sz
        m_ff = re.search(r"font-family\s*:\s*([^;\"']+)", st_css, re.I)
        if m_ff:
            ff = m_ff.group(1).split(",")[0].strip().strip("'\"")
            if ff:
                st_entry["font_family"] = ff
        self._style_stack.append(st_entry)

    def handle_endtag(self, tag: str) -> None:
        t = tag.lower()
        if t in _VOID_HTML_TAGS:
            return
        if t in ("style", "script", "head"):
            self._skip_depth = max(0, self._skip_depth - 1)
            return
        if self._skip_depth:
            return
        if self._in_table:
            if t in ("td", "th") and self._cur_row is not None and self._cur_cell is not None:
                self._cur_row.append("".join(self._cur_cell).strip())
                self._cur_cell = None
            elif t == "tr" and self._cur_row is not None:
                if self._cur_row:
                    self._table_rows.append(self._cur_row)
                    self._table_hdr_flags.append(self._cur_row_is_hdr)
                self._cur_row = None
                self._cur_row_is_hdr = False
            elif t == "table":
                if self._table_rows:
                    self.blocks.append({
                        "type": "table",
                        "rows": self._table_rows,
                        "hdr_flags": self._table_hdr_flags,
                    })
                self._in_table = False
                self._table_rows = []
                self._table_hdr_flags = []
            elif t in ("p", "div") and self._cur_cell is not None and self._cur_cell and not self._cur_cell[-1].endswith("\n"):
                self._cur_cell.append("\n")
            return

        if t in ("h1", "h2", "h3", "p", "div", "blockquote", "li"):
            self._flush_block()
        elif t in ("ul", "ol") and self._list_stack:
            self._list_stack.pop()
        if self._style_stack:
            self._style_stack.pop()

    def handle_data(self, data: str) -> None:
        if self._skip_depth:
            return
        if self._in_table:
            if self._cur_cell is not None:
                self._cur_cell.append(data)
            return
        if not data:
            return
        clean = data.replace("\r", "")
        if not clean.strip() and self._cur_block is None:
            return
        if self._cur_block is None:
            self._start_block("p")
        self._cur_block["runs"].append({"text": clean, **self._active_fmt()})


def save_docx(doc: WordDocumentModel, out_path: str) -> None:
    """Write a complete valid OOXML .docx archive containing formatted content & metadata."""
    parser = _SimpleHtmlBlockParser()
    parser.feed(extract_body_inner_html(doc.body_html) or "<p></p>")
    parser._flush_block()

    sec = doc.section
    pw_mm, ph_mm = sec.page_dimensions_mm()
    pw_tw = int(round(pw_mm * _MM_TO_TWIPS))
    ph_tw = int(round(ph_mm * _MM_TO_TWIPS))
    mt_tw = int(round(sec.margin_top_mm * _MM_TO_TWIPS))
    mb_tw = int(round(sec.margin_bottom_mm * _MM_TO_TWIPS))
    ml_tw = int(round(sec.margin_left_mm * _MM_TO_TWIPS))
    mr_tw = int(round(sec.margin_right_mm * _MM_TO_TWIPS))
    content_tw = max(2400, pw_tw - ml_tw - mr_tw)

    body_parts: List[str] = []
    media_files: List[Tuple[str, bytes, str]] = []  # arc_name, raw_bytes, rId
    ext_links: List[Tuple[str, str]] = []  # url, rId
    has_comments = bool(doc.comments)
    has_footnotes = bool(getattr(doc, "footnotes", []))
    has_endnotes = bool(getattr(doc, "endnotes", []))
    # Fixed rIds: rId1=styles, rId2=header1, rId3=footer1, rId4=numbering
    next_rid = 5
    cmt_rid = ""
    if has_comments:
        cmt_rid = f"rId{next_rid}"
        next_rid += 1
    fn_rid = ""
    if has_footnotes:
        fn_rid = f"rId{next_rid}"
        next_rid += 1
    en_rid = ""
    if has_endnotes:
        en_rid = f"rId{next_rid}"
        next_rid += 1

    def _build_rpr_xml(rn: Dict[str, Any]) -> str:
        rpr: List[str] = []
        if rn.get("font_family"):
            ff = _xml_esc(str(rn["font_family"]))
            rpr.append(f'<w:rFonts w:ascii="{ff}" w:hAnsi="{ff}"/>')
        if rn.get("bold"):
            rpr.append("<w:b/>")
        if rn.get("italic"):
            rpr.append("<w:i/>")
        if rn.get("underline"):
            rpr.append('<w:u w:val="single"/>')
        if rn.get("strike"):
            rpr.append("<w:strike/>")
        if rn.get("vert_align") in ("superscript", "subscript"):
            rpr.append(f'<w:vertAlign w:val="{rn["vert_align"]}"/>')
        if rn.get("color"):
            rpr.append(f'<w:color w:val="{rn["color"]}"/>')
        if rn.get("sz_pt") and float(rn["sz_pt"]) > 0:
            sz_hp = int(round(float(rn["sz_pt"]) * 2.0))
            rpr.append(f'<w:sz w:val="{sz_hp}"/><w:szCs w:val="{sz_hp}"/>')
        if rn.get("bg_color"):
            rpr.append(f'<w:shd w:val="clear" w:color="auto" w:fill="{rn["bg_color"]}"/>')
        return f"<w:rPr>{''.join(rpr)}</w:rPr>" if rpr else ""

    for blk in parser.blocks:
        btype = blk.get("type")
        if btype == "hr":
            body_parts.append(
                '<w:p><w:pPr><w:pBdr><w:bottom w:val="single" w:sz="6" w:space="1" w:color="CBD5E1"/></w:pBdr></w:pPr></w:p>'
            )
            continue
        if btype == "pagebreak":
            body_parts.append('<w:p><w:r><w:br w:type="page"/></w:r></w:p>')
            continue
        if btype == "image":
            try:
                raw = base64.b64decode(blk["b64"])
                ext = "jpg" if blk["ext"] == "jpeg" else blk["ext"]
                idx_img = len(media_files) + 1
                arc_img = f"word/media/image{idx_img}.{ext}"
                rid = f"rId{next_rid}"
                next_rid += 1
                media_files.append((arc_img, raw, rid))
                cx, cy = 4200000, 2600000
                alt_attr = f' descr="{_xml_esc(blk.get("alt") or "")}"' if blk.get("alt") else ""
                body_parts.append(
                    f'<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:drawing>'
                    f'<wp:inline><wp:extent cx="{cx}" cy="{cy}"/><wp:docPr id="{idx_img}" name="Pic{idx_img}"{alt_attr}/>'
                    f'<a:graphic xmlns:a="{_NS_A}"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
                    f'<pic:pic xmlns:pic="{_NS_PIC}"><pic:nvPicPr><pic:cNvPr id="{idx_img}" name="Pic{idx_img}"{alt_attr}/><pic:cNvPicPr/></pic:nvPicPr>'
                    f'<pic:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
                    f'<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
                    f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>'
                    f'</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>'
                )
            except Exception:
                pass
            continue
        if btype == "table":
            rows = blk.get("rows") or []
            hdr_flags = blk.get("hdr_flags") or []
            ncols = max((len(r) for r in rows), default=1)
            col_w = max(800, content_tw // max(1, ncols))
            grid_xml = "<w:tblGrid>" + "".join(f'<w:gridCol w:w="{col_w}"/>' for _ in range(ncols)) + "</w:tblGrid>"
            tbl_xml = [
                f'<w:tbl><w:tblPr><w:tblW w:w="{content_tw}" w:type="dxa"/>'
                '<w:tblBorders><w:top w:val="single" w:sz="4" w:color="CBD5E1"/>'
                '<w:left w:val="single" w:sz="4" w:color="CBD5E1"/><w:bottom w:val="single" w:sz="4" w:color="CBD5E1"/>'
                '<w:right w:val="single" w:sz="4" w:color="CBD5E1"/><w:insideH w:val="single" w:sz="4" w:color="CBD5E1"/>'
                f'<w:insideV w:val="single" w:sz="4" w:color="CBD5E1"/></w:tblBorders></w:tblPr>{grid_xml}'
            ]
            hc_hex = doc.doc_theme.heading_color.lstrip("#").upper() or "185ABD"
            for r_i, row in enumerate(rows):
                is_hdr = hdr_flags[r_i] if r_i < len(hdr_flags) else (r_i == 0)
                tbl_xml.append("<w:tr>")
                for ci in range(ncols):
                    cell = row[ci] if ci < len(row) else ""
                    shd = f'<w:shd w:val="clear" w:fill="{hc_hex}"/>' if is_hdr else ""
                    clr = '<w:color w:val="FFFFFF"/><w:b/>' if is_hdr else ""
                    cell_lines = cell.split("\n")
                    c_runs = []
                    for li_idx, ln_txt in enumerate(cell_lines):
                        if li_idx > 0:
                            c_runs.append("<w:r><w:br/></w:r>")
                        c_runs.append(f'<w:r><w:rPr>{clr}</w:rPr><w:t xml:space="preserve">{_xml_esc(ln_txt)}</w:t></w:r>')
                    tbl_xml.append(
                        f'<w:tc><w:tcPr><w:tcW w:w="{col_w}" w:type="dxa"/>{shd}</w:tcPr><w:p>{"".join(c_runs)}</w:p></w:tc>'
                    )
                tbl_xml.append("</w:tr>")
            tbl_xml.append("</w:tbl>")
            body_parts.append("".join(tbl_xml))
            continue

        ppr: List[str] = []
        if btype in ("h1", "h2", "h3"):
            ppr.append(f'<w:pStyle w:val="Heading{btype[1]}"/>')
        elif btype == "blockquote":
            ppr.append('<w:ind w:left="540"/>')
        elif btype == "li_bul":
            ppr.append('<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>')
        elif btype == "li_num":
            ppr.append('<w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr>')
        al = blk.get("align")
        if al in ("left", "center", "right", "justify"):
            jc = "both" if al == "justify" else al
            ppr.append(f'<w:jc w:val="{jc}"/>')
        ppr_xml = f"<w:pPr>{''.join(ppr)}</w:pPr>" if ppr else ""

        runs_xml: List[str] = []
        for rn in blk.get("runs") or []:
            txt = rn.get("text") or ""
            if not txt:
                continue
            rpr_xml = _build_rpr_xml(rn)
            if txt == "\n":
                runs_xml.append("<w:r><w:br/></w:r>")
            elif rn.get("href"):
                l_rid = f"rId{next_rid}"
                next_rid += 1
                ext_links.append((str(rn["href"]), l_rid))
                runs_xml.append(f'<w:hyperlink r:id="{l_rid}"><w:r>{rpr_xml}<w:t xml:space="preserve">{_xml_esc(txt)}</w:t></w:r></w:hyperlink>')
            else:
                runs_xml.append(f'<w:r>{rpr_xml}<w:t xml:space="preserve">{_xml_esc(txt)}</w:t></w:r>')
        body_parts.append(f"<w:p>{ppr_xml}{''.join(runs_xml)}</w:p>")

    if not body_parts:
        body_parts.append("<w:p><w:r><w:t/></w:r></w:p>")

    orient_attr = ' w:orient="landscape"' if sec.orientation == "landscape" else ""
    cols_xml = f'<w:cols w:num="{max(1, min(3, sec.columns))}"/>' if sec.columns > 1 else ""
    bdr_xml = ""
    if sec.page_border == "thin":
        bdr_xml = '<w:pgBorders w:offsetFrom="page"><w:top w:val="single" w:sz="6" w:color="64748B"/><w:left w:val="single" w:sz="6" w:color="64748B"/><w:bottom w:val="single" w:sz="6" w:color="64748B"/><w:right w:val="single" w:sz="6" w:color="64748B"/></w:pgBorders>'
    elif sec.page_border == "double":
        bdr_xml = '<w:pgBorders w:offsetFrom="page"><w:top w:val="double" w:sz="8" w:color="185ABD"/><w:left w:val="double" w:sz="8" w:color="185ABD"/><w:bottom w:val="double" w:sz="8" w:color="185ABD"/><w:right w:val="double" w:sz="8" w:color="185ABD"/></w:pgBorders>'
    elif sec.page_border == "accent":
        bdr_xml = '<w:pgBorders w:offsetFrom="page"><w:top w:val="single" w:sz="16" w:color="185ABD"/><w:left w:val="single" w:sz="16" w:color="185ABD"/><w:bottom w:val="single" w:sz="16" w:color="185ABD"/><w:right w:val="single" w:sz="16" w:color="185ABD"/></w:pgBorders>'
    ln_xml = '<w:lnNumType w:countBy="1"/>' if sec.line_numbers else ""
    title_pg_xml = "<w:titlePg/>" if sec.different_first_page else ""
    sect_pr = (
        f'<w:sectPr>'
        f'<w:headerReference w:type="default" r:id="rId2"/>'
        f'<w:footerReference w:type="default" r:id="rId3"/>'
        f'{title_pg_xml}'
        f'<w:pgSz w:w="{pw_tw}" w:h="{ph_tw}"{orient_attr}/>'
        f'<w:pgMar w:top="{mt_tw}" w:right="{mr_tw}" w:bottom="{mb_tw}" w:left="{ml_tw}" w:header="720" w:footer="720" w:gutter="0"/>'
        f'{bdr_xml}{ln_xml}{cols_xml}</w:sectPr>'
    )

    document_xml = (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{_NS_W}" xmlns:r="{_NS_R}" xmlns:wp="{_NS_WP}">'
        f'<w:body>{"".join(body_parts)}{sect_pr}</w:body></w:document>'
    )
    styles_xml = (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:styles xmlns:w="{_NS_W}">'
        f'<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
        f'<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:rPr><w:b/><w:sz w:val="36"/><w:color w:val="185ABD"/></w:rPr></w:style>'
        f'<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:rPr><w:b/><w:sz w:val="28"/><w:color w:val="185ABD"/></w:rPr></w:style>'
        f'<w:style w:type="paragraph" w:styleId="Heading3"><w:name w:val="heading 3"/><w:rPr><w:b/><w:sz w:val="24"/></w:rPr></w:style>'
        f'</w:styles>'
    )
    numbering_xml = (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:numbering xmlns:w="{_NS_W}">'
        '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum>'
        '<w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum>'
        '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>'
        '<w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>'
        '</w:numbering>'
    )
    header_xml = (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:hdr xmlns:w="{_NS_W}"><w:p><w:pPr><w:jc w:val="right"/></w:pPr>'
        f'<w:r><w:rPr><w:sz w:val="18"/><w:color w:val="64748B"/></w:rPr>'
        f'<w:t xml:space="preserve">{_xml_esc(sec.header_text)}</w:t></w:r></w:p></w:hdr>'
    )
    ftr_runs = []
    if sec.footer_text:
        ftr_runs.append(f'<w:r><w:rPr><w:sz w:val="18"/><w:color w:val="64748B"/></w:rPr><w:t xml:space="preserve">{_xml_esc(sec.footer_text)}</w:t></w:r>')
    if sec.show_page_numbers:
        if sec.footer_text:
            ftr_runs.append('<w:r><w:rPr><w:sz w:val="18"/><w:color w:val="64748B"/></w:rPr><w:t xml:space="preserve">  |  Page </w:t></w:r>')
        else:
            ftr_runs.append('<w:r><w:rPr><w:sz w:val="18"/><w:color w:val="64748B"/></w:rPr><w:t xml:space="preserve">Page </w:t></w:r>')
        ftr_runs.append('<w:fldSimple w:instr="PAGE"><w:r><w:rPr><w:sz w:val="18"/><w:color w:val="64748B"/></w:rPr><w:t>1</w:t></w:r></w:fldSimple>')
    footer_xml = (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:ftr xmlns:w="{_NS_W}"><w:p><w:pPr><w:jc w:val="center"/></w:pPr>{"".join(ftr_runs)}</w:p></w:ftr>'
    )

    rels = [
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>',
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>',
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>',
        '<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>',
    ]
    if has_comments:
        rels.append(f'<Relationship Id="{cmt_rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/>')
    if has_footnotes:
        rels.append(f'<Relationship Id="{fn_rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>')
    if has_endnotes:
        rels.append(f'<Relationship Id="{en_rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes" Target="endnotes.xml"/>')
    for arc_img, _raw, rid in media_files:
        rel_target = arc_img.replace("word/", "", 1)
        rels.append(
            f'<Relationship Id="{rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="{rel_target}"/>'
        )
    for url_str, l_rid in ext_links:
        rels.append(
            f'<Relationship Id="{l_rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="{_xml_esc(url_str)}" TargetMode="External"/>'
        )
    doc_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + "".join(rels)
        + "</Relationships>"
    )
    root_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
        '</Relationships>'
    )
    core_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
        'xmlns:dc="http://purl.org/dc/elements/1.1/">'
        f'<dc:title>{_xml_esc(doc.title)}</dc:title>'
        f'<dc:creator>{_xml_esc(doc.author)}</dc:creator>'
        '</cp:coreProperties>'
    )
    ct_overrides = [
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>',
        '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>',
        '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>',
        '<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>',
        '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>',
        '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>',
    ]
    if has_comments:
        ct_overrides.append(
            '<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>'
        )
    if has_footnotes:
        ct_overrides.append(
            '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>'
        )
    if has_endnotes:
        ct_overrides.append(
            '<Override PartName="/word/endnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml"/>'
        )
    content_types_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Default Extension="png" ContentType="image/png"/>'
        '<Default Extension="jpg" ContentType="image/jpeg"/>'
        '<Default Extension="gif" ContentType="image/gif"/>'
        '<Default Extension="bmp" ContentType="image/bmp"/>'
        '<Default Extension="webp" ContentType="image/webp"/>'
        + "".join(ct_overrides)
        + "</Types>"
    )

    meta_payload = json.dumps(doc.snapshot(), ensure_ascii=False, indent=2)

    with zipfile.ZipFile(out_path, "w", compression=zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", content_types_xml)
        z.writestr("_rels/.rels", root_rels_xml)
        z.writestr("docProps/core.xml", core_xml)
        z.writestr("word/document.xml", document_xml)
        z.writestr("word/styles.xml", styles_xml)
        z.writestr("word/header1.xml", header_xml)
        z.writestr("word/footer1.xml", footer_xml)
        z.writestr("word/numbering.xml", numbering_xml)
        z.writestr("word/_rels/document.xml.rels", doc_rels_xml)
        if has_comments:
            cmts = []
            for idx_c, c in enumerate(doc.comments):
                cmts.append(
                    f'<w:comment w:id="{idx_c}" w:author="{_xml_esc(c.author)}" w:date="2026-12-08T00:00:00Z">'
                    f'<w:p><w:r><w:t xml:space="preserve">{_xml_esc(c.text)}</w:t></w:r></w:p></w:comment>'
                )
            z.writestr(
                "word/comments.xml",
                f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:comments xmlns:w="{_NS_W}">{"".join(cmts)}</w:comments>',
            )
        if has_footnotes:
            fns = "".join(
                f'<w:footnote w:id="{i + 1}"><w:p><w:r><w:t xml:space="preserve">{_xml_esc(fn)}</w:t></w:r></w:p></w:footnote>'
                for i, fn in enumerate(doc.footnotes)
            )
            z.writestr("word/footnotes.xml", f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:footnotes xmlns:w="{_NS_W}">{fns}</w:footnotes>')
        if has_endnotes:
            ens = "".join(
                f'<w:endnote w:id="{i + 1}"><w:p><w:r><w:t xml:space="preserve">{_xml_esc(en)}</w:t></w:r></w:p></w:endnote>'
                for i, en in enumerate(doc.endnotes)
            )
            z.writestr("word/endnotes.xml", f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:endnotes xmlns:w="{_NS_W}">{ens}</w:endnotes>')
        for arc_img, raw, _rid in media_files:
            z.writestr(arc_img, raw)
        z.writestr("word/axword_meta.json", meta_payload)

    doc.file_path = out_path
    doc.is_dirty = False


def load_docx(in_path: str) -> WordDocumentModel:
    """Load AutoXword or external Microsoft Word .docx file cleanly."""
    with zipfile.ZipFile(in_path, "r") as z:
        names = set(z.namelist())
        if "word/axword_meta.json" in names:
            snap = json.loads(z.read("word/axword_meta.json").decode("utf-8"))
            doc = WordDocumentModel(title=os.path.splitext(os.path.basename(in_path))[0])
            doc.restore_snapshot(snap)
            doc.file_path = in_path
            doc.is_dirty = False
            return doc

        # Parse generic OOXML word/document.xml
        doc = WordDocumentModel(title=os.path.splitext(os.path.basename(in_path))[0])
        w_tag = lambda name: f"{{{_NS_W}}}{name}"
        if "docProps/core.xml" in names:
            try:
                cr_meta = ET.fromstring(z.read("docProps/core.xml"))
                for el in cr_meta:
                    if el.tag.endswith("}title") and el.text:
                        doc.title = el.text.strip()
                    elif el.tag.endswith("}creator") and el.text:
                        doc.author = el.text.strip()
            except Exception:
                pass
        rel_map: Dict[str, str] = {}
        ext_link_map: Dict[str, str] = {}
        if "word/_rels/document.xml.rels" in names:
            rr = ET.fromstring(z.read("word/_rels/document.xml.rels"))
            for ch in rr:
                rid = ch.attrib.get("Id", "")
                tgt = ch.attrib.get("Target", "")
                if ch.attrib.get("TargetMode", "") == "External" and rid and tgt:
                    ext_link_map[rid] = tgt
                elif rid and tgt:
                    rel_map[rid] = "word/" + tgt.lstrip("/") if not tgt.startswith("word/") else tgt

        num_kind_map: Dict[str, str] = {}
        if "word/numbering.xml" in names:
            try:
                nr = ET.fromstring(z.read("word/numbering.xml"))
                abs_map: Dict[str, str] = {}
                for an in nr.findall(w_tag("abstractNum")):
                    aid = an.attrib.get(w_tag("abstractNumId"), "")
                    lvl = an.find(w_tag("lvl"))
                    nf = lvl.find(w_tag("numFmt")) if lvl is not None else None
                    if aid and nf is not None:
                        abs_map[aid] = "ul" if nf.attrib.get(w_tag("val"), "") == "bullet" else "ol"
                for nm in nr.findall(w_tag("num")):
                    nid = nm.attrib.get(w_tag("numId"), "")
                    ar = nm.find(w_tag("abstractNumId"))
                    if nid and ar is not None:
                        num_kind_map[nid] = abs_map.get(ar.attrib.get(w_tag("val"), ""), "ul")
            except Exception:
                pass

        root = ET.fromstring(z.read("word/document.xml"))
        html_blocks: List[str] = []
        active_list_tag = ""

        def _close_list() -> None:
            nonlocal active_list_tag
            if active_list_tag:
                html_blocks.append(f"</{active_list_tag}>")
                active_list_tag = ""

        def _render_run_el(r_node: ET.Element) -> str:
            rpr = r_node.find(w_tag("rPr"))
            b = rpr is not None and rpr.find(w_tag("b")) is not None
            it = rpr is not None and rpr.find(w_tag("i")) is not None
            u = rpr is not None and rpr.find(w_tag("u")) is not None
            s = rpr is not None and rpr.find(w_tag("strike")) is not None
            va_el = rpr.find(w_tag("vertAlign")) if rpr is not None else None
            va = va_el.attrib.get(w_tag("val"), "") if va_el is not None else ""
            out_s: List[str] = []
            txt = "".join((t.text or "") for t in r_node.findall(w_tag("t")))
            if txt:
                chunk = _html.escape(txt)
                if b:
                    chunk = f"<b>{chunk}</b>"
                if it:
                    chunk = f"<i>{chunk}</i>"
                if u:
                    chunk = f"<u>{chunk}</u>"
                if s:
                    chunk = f"<s>{chunk}</s>"
                if va == "superscript":
                    chunk = f"<sup>{chunk}</sup>"
                elif va == "subscript":
                    chunk = f"<sub>{chunk}</sub>"
                out_s.append(chunk)
            if r_node.find(w_tag("br")) is not None:
                out_s.append("<br/>")
            for blip in r_node.findall(f".//{{{_NS_A}}}blip"):
                emb = blip.attrib.get(f"{{{_NS_R}}}embed", "")
                arc = rel_map.get(emb, "")
                if arc in names:
                    ext = os.path.splitext(arc)[1].lstrip(".").lower() or "png"
                    b64 = base64.b64encode(z.read(arc)).decode("ascii")
                    out_s.append(f'<img src="data:image/{ext};base64,{b64}" width="420"/>')
            return "".join(out_s)

        body = root.find(w_tag("body"))
        if body is not None:
            for node in body:
                if node.tag == w_tag("p"):
                    ppr = node.find(w_tag("pPr"))
                    style_id = ""
                    jc = ""
                    list_tag = ""
                    if ppr is not None:
                        ps = ppr.find(w_tag("pStyle"))
                        if ps is not None:
                            style_id = ps.attrib.get(w_tag("val"), "").lower()
                        je = ppr.find(w_tag("jc"))
                        if je is not None:
                            jc = je.attrib.get(w_tag("val"), "")
                            if jc == "both":
                                jc = "justify"
                        npr = ppr.find(w_tag("numPr"))
                        if npr is not None:
                            nid_el = npr.find(w_tag("numId"))
                            if nid_el is not None:
                                list_tag = num_kind_map.get(nid_el.attrib.get(w_tag("val"), ""), "ul")

                    parts: List[str] = []
                    for ch in node:
                        if ch.tag == w_tag("r"):
                            parts.append(_render_run_el(ch))
                        elif ch.tag == w_tag("hyperlink"):
                            hrid = ch.attrib.get(f"{{{_NS_R}}}id", "")
                            url = ext_link_map.get(hrid, "")
                            inner_h = "".join(_render_run_el(rc) for rc in ch.findall(w_tag("r")))
                            if url and inner_h:
                                parts.append(f'<a href="{_html.escape(url)}">{inner_h}</a>')
                            elif inner_h:
                                parts.append(inner_h)

                    align_attr = f' style="text-align:{jc};"' if jc in ("left", "center", "right", "justify") else ""
                    if list_tag:
                        if active_list_tag != list_tag:
                            _close_list()
                            html_blocks.append(f"<{list_tag}>")
                            active_list_tag = list_tag
                        html_blocks.append(f"<li{align_attr}>{''.join(parts)}</li>")
                    else:
                        _close_list()
                        tag_name = "p"
                        if "heading1" in style_id or style_id == "title":
                            tag_name = "h1"
                        elif "heading2" in style_id:
                            tag_name = "h2"
                        elif "heading3" in style_id:
                            tag_name = "h3"
                        html_blocks.append(f"<{tag_name}{align_attr}>{''.join(parts)}</{tag_name}>")
                elif node.tag == w_tag("tbl"):
                    _close_list()
                    rows_html = ['<table border="1" cellspacing="0" cellpadding="5" width="100%">']
                    for r_i, tr in enumerate(node.findall(w_tag("tr"))):
                        rows_html.append("<tr>")
                        ctag = "th" if r_i == 0 else "td"
                        for tc in tr.findall(w_tag("tc")):
                            cell_txt = " ".join(
                                (t.text or "") for t in tc.findall(f".//{w_tag('t')}")
                            ).strip()
                            rows_html.append(f"<{ctag}>{_html.escape(cell_txt)}</{ctag}>")
                        rows_html.append("</tr>")
                    rows_html.append("</table>")
                    html_blocks.append("".join(rows_html))
                elif node.tag == w_tag("sectPr"):
                    _close_list()
                    pg_sz = node.find(w_tag("pgSz"))
                    if pg_sz is not None:
                        w_tw = float(pg_sz.attrib.get(w_tag("w"), "11906"))
                        h_tw = float(pg_sz.attrib.get(w_tag("h"), "16838"))
                        if w_tw > h_tw:
                            doc.section.orientation = "landscape"
                    if node.find(w_tag("titlePg")) is not None:
                        doc.section.different_first_page = True
            _close_list()
        if "word/comments.xml" in names:
            cr = ET.fromstring(z.read("word/comments.xml"))
            for c_el in cr.findall(w_tag("comment")):
                author = c_el.attrib.get(w_tag("author"), "Reviewer")
                txt = " ".join((t.text or "") for t in c_el.findall(f".//{w_tag('t')}")).strip()
                if txt:
                    doc.comments.append(DocComment(author=author, text=txt))
        if "word/footnotes.xml" in names:
            fr = ET.fromstring(z.read("word/footnotes.xml"))
            for fn_el in fr.findall(w_tag("footnote")):
                fid = fn_el.attrib.get(w_tag("id"), "0")
                if int(fid) > 0:
                    ft = " ".join((t.text or "") for t in fn_el.findall(f".//{w_tag('t')}")).strip()
                    if ft:
                        doc.footnotes.append(ft)
        if "word/endnotes.xml" in names:
            er = ET.fromstring(z.read("word/endnotes.xml"))
            for en_el in er.findall(w_tag("endnote")):
                eid = en_el.attrib.get(w_tag("id"), "0")
                if int(eid) > 0:
                    et = " ".join((t.text or "") for t in en_el.findall(f".//{w_tag('t')}")).strip()
                    if et:
                        doc.endnotes.append(et)
        doc.body_html = "\n".join(html_blocks) if html_blocks else "<p></p>"
        doc.file_path = in_path
        doc.is_dirty = False
        return doc


def save_axword_json(doc: WordDocumentModel, out_path: str) -> None:
    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(doc.snapshot(), f, indent=2, ensure_ascii=False)
    doc.file_path = out_path
    doc.is_dirty = False


def export_markdown(doc: WordDocumentModel, out_path: str) -> None:
    parser = _SimpleHtmlBlockParser()
    parser.feed(doc.body_html or "")
    parser._flush_block()
    lines: List[str] = []
    for blk in parser.blocks:
        bt = blk.get("type")
        if bt == "hr":
            lines.append("---")
        elif bt == "table":
            rows = blk.get("rows") or []
            if rows:
                lines.append("| " + " | ".join(rows[0]) + " |")
                lines.append("| " + " | ".join("---" for _ in rows[0]) + " |")
                for r in rows[1:]:
                    lines.append("| " + " | ".join(r) + " |")
        else:
            txt = "".join(rn.get("text", "") for rn in blk.get("runs") or []).strip()
            if not txt:
                continue
            if bt == "h1":
                lines.append(f"# {txt}")
            elif bt == "h2":
                lines.append(f"## {txt}")
            elif bt == "h3":
                lines.append(f"### {txt}")
            elif bt == "blockquote":
                lines.append(f"> {txt}")
            elif bt == "li_bul":
                lines.append(f"- {txt}")
            elif bt == "li_num":
                lines.append(f"1. {txt}")
            else:
                lines.append(txt)
        lines.append("")
    with open(out_path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines).strip() + "\n")


def export_plain_text(doc: WordDocumentModel, out_path: str) -> None:
    with open(out_path, "w", encoding="utf-8") as f:
        f.write(doc.plain_text() + "\n")


def export_rtf(doc: WordDocumentModel, out_path: str) -> None:
    """Export document cleanly to Universal Rich Text Format (.rtf)."""
    txt = doc.plain_text()
    escaped_lines = []
    for ln in txt.splitlines():
        safe = "".join(
            ch if ord(ch) < 128 else f"\\u{ord(ch)}?"
            for ch in ln.replace("\\", "\\\\").replace("{", "\\{").replace("}", "\\}")
        )
        escaped_lines.append(safe + "\\par")
    rtf = "{\\rtf1\\ansi\\deff0{\\fonttbl{\\f0 Calibri;}}\\fs22\n" + "\n".join(escaped_lines) + "\n}"
    with open(out_path, "w", encoding="utf-8") as f:
        f.write(rtf)


def export_html5_document(doc: WordDocumentModel, out_path: str) -> None:
    sec = doc.section
    th = doc.doc_theme
    max_w = "980px" if sec.orientation == "landscape" else "816px"
    col_css = f"column-count:{sec.columns}; column-gap:28px;" if sec.columns > 1 else ""
    wm_html = (
        f'<div style="position:fixed; top:45%; left:22%; font-size:64px; opacity:0.08; '
        f'transform:rotate(-35deg); pointer-events:none; font-weight:700;">{_html.escape(sec.watermark)}</div>'
        if sec.watermark else ""
    )
    page_doc = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8"/>
<title>{_html.escape(doc.title)}</title>
<style>
  body {{ background:#E2E8F0; font-family:'{th.font_body}', sans-serif; padding:28px; margin:0; }}
  .page {{ background:{sec.page_color}; color:{th.text_color}; max-width:{max_w}; margin:0 auto; padding:48px 56px;
           box-shadow:0 8px 28px rgba(0,0,0,0.12); line-height:{sec.line_spacing}; {col_css} }}
  .hdr {{ color:#64748B; font-size:12px; text-align:right; border-bottom:1px solid #E2E8F0; padding-bottom:6px; margin-bottom:20px; }}
  .ftr {{ color:#64748B; font-size:12px; text-align:center; border-top:1px solid #E2E8F0; padding-top:8px; margin-top:24px; }}
  table {{ border-collapse:collapse; width:100%; margin:12px 0; }}
  th, td {{ border:1px solid #CBD5E1; padding:6px 8px; text-align:left; }}
</style>
</head>
<body>
{wm_html}
<div class="page">
  <div class="hdr">{_html.escape(sec.header_text)}</div>
  {extract_body_inner_html(doc.body_html)}
  <div class="ftr">{_html.escape(sec.footer_text)}</div>
</div>
</body>
</html>"""
    with open(out_path, "w", encoding="utf-8") as f:
        f.write(page_doc)


def export_document_pdf(doc: WordDocumentModel, out_path: str) -> None:
    """Export paginated Vector PDF via PySide6 QPdfWriter with header, footer, watermark & page numbers."""
    from PySide6.QtCore import QMarginsF, QRectF, Qt
    from PySide6.QtGui import QColor, QFont, QPageLayout, QPageSize, QPainter, QPdfWriter, QPen, QTextDocument
    from PySide6.QtWidgets import QApplication

    _app = QApplication.instance() or QApplication([])
    sec = doc.section
    writer = QPdfWriter(out_path)
    writer.setResolution(150)

    ps_map = {
        "A4": QPageSize.PageSizeId.A4,
        "A5": QPageSize.PageSizeId.A5,
        "Letter": QPageSize.PageSizeId.Letter,
        "Legal": QPageSize.PageSizeId.Legal,
        "Executive": QPageSize.PageSizeId.ExecutiveStandard,
    }
    page_size = QPageSize(ps_map.get(sec.page_size, QPageSize.PageSizeId.A4))
    orient = (
        QPageLayout.Orientation.Landscape
        if sec.orientation == "landscape"
        else QPageLayout.Orientation.Portrait
    )
    margins = QMarginsF(sec.margin_left_mm, sec.margin_top_mm, sec.margin_right_mm, sec.margin_bottom_mm)
    writer.setPageLayout(QPageLayout(page_size, orient, margins, QPageLayout.Unit.Millimeter))

    qdoc = QTextDocument()
    qdoc.setDefaultFont(QFont(doc.doc_theme.font_body, 11))
    inner_html = extract_body_inner_html(doc.body_html) or "<p></p>"
    qdoc.setHtml(
        f'<style>img {{ max-width: 100%; height: auto; }} body {{ color: {doc.doc_theme.text_color}; }}</style>{inner_html}'
    )

    layout = writer.pageLayout()
    full_rect = layout.fullRectPixels(writer.resolution())
    p_rect = layout.paintRectPixels(writer.resolution())
    page_w = float(p_rect.width())
    page_h = float(p_rect.height())
    left_inset = float(p_rect.left() - full_rect.left())
    top_inset = float(p_rect.top() - full_rect.top())
    bottom_inset = float(full_rect.bottom() - p_rect.bottom())
    qdoc.setPageSize(p_rect.size())

    painter = QPainter(writer)
    total_pages = max(1, qdoc.pageCount())

    for page_idx in range(total_pages):
        if page_idx > 0:
            writer.newPage()
        painter.save()
        if sec.page_color and sec.page_color.lower() != "#ffffff":
            painter.fillRect(
                QRectF(-left_inset, -top_inset, float(full_rect.width()), float(full_rect.height())),
                QColor(sec.page_color),
            )
        if sec.watermark:
            painter.save()
            painter.setPen(QColor(148, 163, 184, 52))
            painter.setFont(QFont("Segoe UI", 42, QFont.Weight.Bold))
            painter.translate(page_w / 2.0, page_h / 2.0)
            painter.rotate(-35.0)
            painter.drawText(QRectF(-page_w / 2.0, -60, page_w, 120), Qt.AlignmentFlag.AlignCenter, sec.watermark)
            painter.restore()

        # Optional Page Border clamped safely inside paper edges
        if sec.page_border != "none":
            pad_b = min(10.0, max(2.0, min(left_inset, top_inset, bottom_inset) * 0.45))
            pen_col = QColor("#185ABD") if sec.page_border in ("double", "accent") else QColor("#64748B")
            pen_w = 3.0 if sec.page_border == "accent" else 1.5
            painter.setPen(QPen(pen_col, pen_w))
            painter.drawRect(QRectF(-pad_b, -pad_b, page_w + pad_b * 2.0, page_h + pad_b * 2.0))
            if sec.page_border == "double":
                pad_in = max(1.0, pad_b * 0.45)
                painter.drawRect(QRectF(-pad_in, -pad_in, page_w + pad_in * 2.0, page_h + pad_in * 2.0))

        painter.setPen(QColor("#64748B"))
        painter.setFont(QFont("Segoe UI", 8))
        suppress_first = sec.different_first_page and page_idx == 0
        if sec.header_text and not suppress_first and top_inset >= 16.0:
            hdr_y = max(-top_inset + 4.0, -28.0)
            painter.drawText(QRectF(0, hdr_y, page_w, 22.0), Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter, sec.header_text)
        ftr_parts = []
        if sec.footer_text:
            ftr_parts.append(sec.footer_text)
        if sec.show_page_numbers:
            ftr_parts.append(f"Page {page_idx + 1} of {total_pages}")
        if ftr_parts and not suppress_first and bottom_inset >= 16.0:
            ftr_y = min(page_h + 6.0, page_h + bottom_inset - 24.0)
            painter.drawText(QRectF(0, ftr_y, page_w, 22.0), Qt.AlignmentFlag.AlignCenter, "  |  ".join(ftr_parts))

        # Body page slice
        painter.translate(0.0, -page_idx * page_h)
        clip = QRectF(0.0, page_idx * page_h, page_w, page_h)
        qdoc.drawContents(painter, clip)
        painter.restore()
    painter.end()


def import_markdown_to_doc(in_path: str) -> WordDocumentModel:
    with open(in_path, "r", encoding="utf-8") as f:
        lines = f.read().splitlines()
    title = os.path.splitext(os.path.basename(in_path))[0]
    doc = WordDocumentModel(title=title)
    html_parts: List[str] = []
    in_ul = False
    for raw in lines:
        s = raw.strip()
        if not s:
            if in_ul:
                html_parts.append("</ul>")
                in_ul = False
            continue
        if s.startswith("### "):
            if in_ul:
                html_parts.append("</ul>")
                in_ul = False
            html_parts.append(f"<h3>{_html.escape(s[4:])}</h3>")
        elif s.startswith("## "):
            if in_ul:
                html_parts.append("</ul>")
                in_ul = False
            html_parts.append(f'<h2 style="color:#185ABD;">{_html.escape(s[3:])}</h2>')
        elif s.startswith("# "):
            if in_ul:
                html_parts.append("</ul>")
                in_ul = False
            html_parts.append(f'<h1 style="color:#185ABD;">{_html.escape(s[2:])}</h1>')
        elif s.startswith(("- ", "* ")):
            if not in_ul:
                html_parts.append("<ul>")
                in_ul = True
            html_parts.append(f"<li>{_html.escape(s[2:])}</li>")
        else:
            if in_ul:
                html_parts.append("</ul>")
                in_ul = False
            html_parts.append(f"<p>{_html.escape(s)}</p>")
    if in_ul:
        html_parts.append("</ul>")
    doc.body_html = "\n".join(html_parts) if html_parts else "<p></p>"
    doc.file_path = in_path
    doc.is_dirty = False
    return doc


def open_any_document_file(in_path: str) -> WordDocumentModel:
    low = in_path.lower()
    if low.endswith(".docx"):
        return load_docx(in_path)
    if low.endswith((".axword", ".json")):
        with open(in_path, "r", encoding="utf-8") as f:
            data = json.load(f)
        doc = WordDocumentModel(os.path.splitext(os.path.basename(in_path))[0])
        doc.restore_snapshot(data)
        doc.file_path = in_path
        doc.is_dirty = False
        return doc
    if low.endswith((".md", ".markdown")):
        return import_markdown_to_doc(in_path)
    if low.endswith((".html", ".htm")):
        with open(in_path, "r", encoding="utf-8") as f:
            raw = f.read()
        m = re.search(r"<body[^>]*>(.*?)</body>", raw, re.I | re.S)
        doc = WordDocumentModel(os.path.splitext(os.path.basename(in_path))[0])
        doc.body_html = m.group(1) if m else raw
        doc.file_path = in_path
        doc.is_dirty = False
        return doc
    with open(in_path, "r", encoding="utf-8", errors="replace") as f:
        txt = f.read()
    doc = WordDocumentModel(os.path.splitext(os.path.basename(in_path))[0])
    doc.body_html = "\n".join(f"<p>{_html.escape(ln)}</p>" if ln.strip() else "<p><br/></p>" for ln in txt.splitlines())
    doc.file_path = in_path
    doc.is_dirty = False
    return doc
