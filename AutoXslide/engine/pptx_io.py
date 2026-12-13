"""
AutoXslide Pure-Python OOXML Presentation (.pptx) Reader & Writer.
Reads and writes real ISO/IEC 29500 PresentationML (.pptx) ZIP archives cleanly
using only Python standard library (zipfile + xml.etree.ElementTree), plus JSON (.axslide)
and Markdown (.md) outline import/export. Zero external runtime binary dependencies.
"""

from __future__ import annotations
import base64
import csv
from datetime import datetime, timezone
import hashlib
import json
import os
import posixpath
import re
from typing import Any, Dict, List, Optional, Tuple
import xml.etree.ElementTree as ET
from xml.sax.saxutils import escape as _raw_xml_escape
import zipfile


def xml_escape(s: str) -> str:
    return _raw_xml_escape(s, {'"': "&quot;", "'": "&apos;"})

from .deck_model import (
    DECK_THEMES,
    DeckModel,
    SlideElement,
    SlideItem,
    create_sample_deck,
)


EMU_PER_PT = 12700
_MAX_ZIP_ENTRIES = 5000
_MAX_UNCOMPRESSED_BYTES = 100 * 1024 * 1024

NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
NS_REL = "http://schemas.openxmlformats.org/package/2006/relationships"


def _hex6(color: str, fallback: str = "1E293B") -> str:
    c = (color or "").strip().lstrip("#").upper()
    if re.fullmatch(r"[0-9A-F]{6}", c):
        return c
    if len(c) == 8 and re.fullmatch(r"[0-9A-F]{8}", c):
        return c[2:]
    return fallback


def _pt_to_emu(pt: float) -> int:
    return int(round(float(pt) * EMU_PER_PT))


def _emu_to_pt(emu: Any, default: float = 0.0) -> float:
    try:
        return round(float(emu) / EMU_PER_PT, 2)
    except Exception:
        return default


def _prst_for_kind(kind: str) -> str:
    return {
        "text": "rect",
        "rect": "rect",
        "round_rect": "roundRect",
        "ellipse": "ellipse",
        "triangle": "triangle",
        "diamond": "diamond",
        "pentagon": "pentagon",
        "hexagon": "hexagon",
        "star_5": "star5",
        "chevron": "chevron",
        "plus_cross": "plus",
        "cloud": "cloud",
        "heart": "heart",
        "trapezoid": "trapezoid",
        "parallelogram": "parallelogram",
        "cylinder": "can",
        "callout_round": "wedgeRoundRectCallout",
        "brace_left": "leftBrace",
        "brace_right": "rightBrace",
        "arrow_right": "rightArrow",
        "line": "line",
        "callout": "wedgeRoundRectCallout",
        "kpi_card": "roundRect",
        "badge": "roundRect",
    }.get(kind, "rect")


def _kind_for_prst(prst: str) -> str:
    return {
        "rect": "rect",
        "roundRect": "round_rect",
        "ellipse": "ellipse",
        "triangle": "triangle",
        "diamond": "diamond",
        "pentagon": "pentagon",
        "hexagon": "hexagon",
        "star5": "star_5",
        "chevron": "chevron",
        "plus": "plus_cross",
        "cloud": "cloud",
        "heart": "heart",
        "trapezoid": "trapezoid",
        "parallelogram": "parallelogram",
        "can": "cylinder",
        "leftBrace": "brace_left",
        "rightBrace": "brace_right",
        "rightArrow": "arrow_right",
        "line": "line",
        "straightConnector1": "line",
        "wedgeRoundRectCallout": "callout",
    }.get(prst, "rect")


def _align_to_ooxml(align: str) -> str:
    return {"left": "l", "center": "ctr", "right": "r", "justify": "just"}.get(align, "l")


def _ooxml_to_align(algn: str) -> str:
    return {"l": "left", "ctr": "center", "r": "right", "just": "justify"}.get(algn, "left")


def _valign_to_ooxml(valign: str) -> str:
    return {"top": "t", "middle": "ctr", "bottom": "b"}.get(valign, "t")


def _ooxml_to_valign(anchor: str) -> str:
    return {"t": "top", "ctr": "middle", "b": "bottom"}.get(anchor, "top")


def _col_letter_idx(idx: int) -> str:
    # 0 -> A, 1 -> B ...
    s = ""
    n = idx + 1
    while n > 0:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def _build_chart_xml(chart_data: Dict[str, Any], kind: str) -> str:
    title = xml_escape(str(chart_data.get("title") or "Chart"))
    cats = [str(c) for c in (chart_data.get("categories") or ["Q1", "Q2", "Q3", "Q4"])]
    series_list = chart_data.get("series") or [{"name": "Series 1", "values": [10, 20, 30, 40]}]
    palette = chart_data.get("palette") or ["#D24726", "#2563EB", "#059669", "#D97706", "#7C3AED"]

    tag = "c:barChart"
    extra = '<c:barDir val="col"/><c:grouping val="clustered"/>'
    if kind == "chart_hbar":
        tag = "c:barChart"
        extra = '<c:barDir val="bar"/><c:grouping val="clustered"/>'
    elif kind == "chart_stacked":
        tag = "c:barChart"
        extra = '<c:barDir val="col"/><c:grouping val="stacked"/>'
    elif kind == "chart_line":
        tag = "c:lineChart"
        extra = '<c:grouping val="standard"/>'
    elif kind == "chart_area":
        tag = "c:areaChart"
        extra = '<c:grouping val="standard"/>'
    elif kind == "chart_pie":
        tag = "c:pieChart"
        extra = '<c:varyColors val="1"/>'
    elif kind == "chart_doughnut":
        tag = "c:doughnutChart"
        extra = '<c:varyColors val="1"/><c:holeSize val="50"/>'

    cat_pts = "".join(
        f'<c:pt idx="{i}"><c:v>{xml_escape(c)}</c:v></c:pt>' for i, c in enumerate(cats)
    )
    cat_ref = f"Sheet1!$A$2:$A${len(cats) + 1}"

    ser_xml_parts: List[str] = []
    for s_idx, ser in enumerate(series_list):
        sname = xml_escape(str(ser.get("name") or f"Series {s_idx + 1}"))
        vals = list(ser.get("values") or [])
        while len(vals) < len(cats):
            vals.append(0)
        col_hex = _hex6(str(palette[s_idx % len(palette)]), "2563EB")
        val_pts = "".join(
            f'<c:pt idx="{vi}"><c:v>{float(vals[vi]) if isinstance(vals[vi], (int, float)) else 0}</c:v></c:pt>'
            for vi in range(len(cats))
        )
        col_l = _col_letter_idx(s_idx + 1)
        val_ref = f"Sheet1!${col_l}$2:${col_l}${len(cats) + 1}"
        dlbls_xml = (
            '<c:dLbls><c:showLegendKey val="0"/><c:showVal val="1"/>'
            '<c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/></c:dLbls>'
            if chart_data.get("show_labels")
            else ""
        )
        trend_xml = (
            '<c:trendline><c:name>Linear Trend</c:name><c:trendlineType val="linear"/></c:trendline>'
            if (s_idx == 0 and chart_data.get("show_trendline") and kind not in ("chart_pie", "chart_doughnut"))
            else ""
        )
        ser_xml_parts.append(
            f'<c:ser><c:idx val="{s_idx}"/><c:order val="{s_idx}"/>'
            f'<c:tx><c:v>{sname}</c:v></c:tx>'
            f'<c:spPr><a:solidFill><a:srgbClr val="{col_hex}"/></a:solidFill></c:spPr>'
            f'{trend_xml}{dlbls_xml}'
            f'<c:cat><c:strRef><c:f>{cat_ref}</c:f><c:strCache><c:ptCount val="{len(cats)}"/>{cat_pts}</c:strCache></c:strRef></c:cat>'
            f'<c:val><c:numRef><c:f>{val_ref}</c:f><c:numCache><c:formatCode>General</c:formatCode>'
            f'<c:ptCount val="{len(cats)}"/>{val_pts}</c:numCache></c:numRef></c:val>'
            f'</c:ser>'
        )

    axes_xml = ""
    if kind != "chart_pie":
        axes_xml = (
            '<c:axId val="111"/><c:axId val="222"/>'
            '</{tag}>'
            '<c:catAx><c:axId val="111"/><c:scaling><c:orientation val="minMax"/></c:scaling>'
            '<c:delete val="0"/><c:axPos val="b"/><c:crossAx val="222"/></c:catAx>'
            '<c:valAx><c:axId val="222"/><c:scaling><c:orientation val="minMax"/></c:scaling>'
            '<c:delete val="0"/><c:axPos val="l"/><c:crossAx val="111"/></c:valAx>'
        ).replace("{tag}", tag)
    else:
        axes_xml = f"</{tag}>"

    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<c:chartSpace xmlns:c="{NS_C}" xmlns:a="{NS_A}" xmlns:r="{NS_R}">'
        '<c:lang val="en-US"/><c:chart>'
        f'<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>{title}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>'
        f'<c:plotArea><c:layout/><{tag}>{extra}{"".join(ser_xml_parts)}{axes_xml}'
        '</c:plotArea><c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend>'
        '<c:plotVisOnly val="1"/></c:chart></c:chartSpace>'
    )


def _tx_body_xml(el: SlideElement) -> str:
    lines = (el.text or "").split("\n")
    algn = _align_to_ooxml(el.align)
    anchor = _valign_to_ooxml(el.valign)
    sz = int(round(max(6.0, el.font_size) * 100))
    b_attr = ' b="1"' if el.bold else ' b="0"'
    i_attr = ' i="1"' if el.italic else ' i="0"'
    u_attr = ' u="sng"' if el.underline else ' u="none"'
    s_attr = ' strike="sngStrike"' if el.strike else ' strike="noStrike"'
    tcol = _hex6(el.text_color, "1E293B")
    ff = xml_escape(el.font_family or "Segoe UI")

    p_parts: List[str] = []
    lvl = max(0, min(8, int(getattr(el, "indent_level", 0) or 0)))
    ln_spc = int(round(max(80, min(300, float(getattr(el, "line_spacing", 1.15) or 1.15) * 100)) * 1000))
    for ln in lines:
        escaped = xml_escape(ln)
        p_parts.append(
            f'<a:p><a:pPr algn="{algn}" lvl="{lvl}"><a:lnSpc><a:spcPct val="{ln_spc}"/></a:lnSpc></a:pPr>'
            f'<a:r><a:rPr lang="en-US" sz="{sz}"{b_attr}{i_attr}{u_attr}{s_attr} dirty="0">'
            f'<a:solidFill><a:srgbClr val="{tcol}"/></a:solidFill>'
            f'<a:latin typeface="{ff}"/><a:cs typeface="{ff}"/>'
            f'</a:rPr><a:t>{escaped}</a:t></a:r></a:p>'
        )
    if not p_parts:
        p_parts.append(f'<a:p><a:pPr algn="{algn}"/><a:endParaRPr lang="en-US" sz="{sz}"/></a:p>')
    return f'<p:txBody><a:bodyPr wrap="square" anchor="{anchor}" lIns="76200" tIns="50800" rIns="76200" bIns="50800"/><a:lstStyle/>{"".join(p_parts)}</p:txBody>'


def _shape_sp_pr_xml(el: SlideElement) -> str:
    x, y, w, h = _pt_to_emu(el.x), _pt_to_emu(el.y), max(12700, _pt_to_emu(el.w)), max(6350, _pt_to_emu(el.h))
    rot = int(round((el.rotation or 0.0) * 60000))
    rot_attr = f' rot="{rot}"' if rot else ""
    fh_attr = ' flipH="1"' if getattr(el, "flip_h", False) else ""
    fv_attr = ' flipV="1"' if getattr(el, "flip_v", False) else ""
    prst = _prst_for_kind(el.kind)
    alpha_pct = max(5000, min(100000, int(round(float(getattr(el, "opacity", 1.0) or 1.0) * 100000))))
    alpha_xml = f'<a:alpha val="{alpha_pct}"/>' if alpha_pct < 99500 else ""

    if el.fill_color and el.fill_color.lower() != "transparent":
        g_end = getattr(el, "gradient_end", "")
        if g_end and g_end.lower() != "transparent":
            fill_xml = (
                f'<a:gradFill><a:gsLst>'
                f'<a:gs pos="0"><a:srgbClr val="{_hex6(el.fill_color, "FFFFFF")}">{alpha_xml}</a:srgbClr></a:gs>'
                f'<a:gs pos="100000"><a:srgbClr val="{_hex6(g_end, "CBD5E1")}">{alpha_xml}</a:srgbClr></a:gs>'
                f'</a:gsLst><a:lin ang="2700000" scaled="1"/></a:gradFill>'
            )
        else:
            fill_xml = f'<a:solidFill><a:srgbClr val="{_hex6(el.fill_color, "FFFFFF")}">{alpha_xml}</a:srgbClr></a:solidFill>'
    else:
        fill_xml = "<a:noFill/>"

    dash_val = {"dash": "dash", "dot": "dot"}.get(getattr(el, "border_dash", "solid"), "solid")
    dash_xml = f'<a:prstDash val="{dash_val}"/>' if dash_val != "solid" else ""
    if el.border_width > 0 and el.border_color and el.border_color.lower() != "transparent":
        bw = _pt_to_emu(el.border_width)
        ln_xml = f'<a:ln w="{bw}"><a:solidFill><a:srgbClr val="{_hex6(el.border_color, "94A3B8")}"/></a:solidFill>{dash_xml}</a:ln>'
    elif el.kind == "line":
        bw = max(19050, _pt_to_emu(el.border_width or 2.0))
        lcol = _hex6(el.border_color if el.border_color != "transparent" else el.text_color, "1E293B")
        ln_xml = f'<a:ln w="{bw}"><a:solidFill><a:srgbClr val="{lcol}"/></a:solidFill>{dash_xml}</a:ln>'
    else:
        ln_xml = "<a:ln><a:noFill/></a:ln>"

    eff_xml = '<a:effectLst><a:outerShdw blurRad="63500" dist="38100" dir="2700000"><a:srgbClr val="000000"><a:alpha val="32000"/></a:srgbClr></a:outerShdw></a:effectLst>' if getattr(el, "shadow", False) else ""

    return (
        f'<p:spPr><a:xfrm{rot_attr}{fh_attr}{fv_attr}><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/></a:xfrm>'
        f'<a:prstGeom prst="{prst}"><a:avLst/></a:prstGeom>{fill_xml}{ln_xml}{eff_xml}</p:spPr>'
    )


def _table_xml(el: SlideElement, obj_id: int) -> str:
    x, y, w, h = _pt_to_emu(el.x), _pt_to_emu(el.y), max(12700, _pt_to_emu(el.w)), max(12700, _pt_to_emu(el.h))
    rows = el.table_data or [["Header 1", "Header 2"], ["Value 1", "Value 2"]]
    ncols = max((len(r) for r in rows), default=1)
    nrows = max(1, len(rows))
    col_w = max(12700, w // ncols)
    row_h = max(12700, h // nrows)
    sz = int(round(max(8.0, el.font_size or 12.0) * 100))
    tcol = _hex6(el.text_color, "1E293B")
    hdr_fill = _hex6(el.border_color if el.border_color != "transparent" else "B7472A", "B7472A")
    body_fill = _hex6(el.fill_color if el.fill_color != "transparent" else "FFFFFF", "FFFFFF")
    meta = xml_escape("axmeta:" + json.dumps({"kind": "table", "role": el.role, "animation": el.animation}, ensure_ascii=False))

    grid_cols = "".join(f'<a:gridCol w="{col_w}"/>' for _ in range(ncols))
    tr_parts: List[str] = []
    for r_i, row in enumerate(rows):
        tc_parts: List[str] = []
        is_hdr = r_i == 0
        cell_bg = hdr_fill if is_hdr else body_fill
        cell_fg = "FFFFFF" if is_hdr else tcol
        b_flag = ' b="1"' if is_hdr else ' b="0"'
        for c_i in range(ncols):
            val = xml_escape(str(row[c_i] if c_i < len(row) else ""))
            tc_parts.append(
                f'<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r>'
                f'<a:rPr lang="en-US" sz="{sz}"{b_flag}><a:solidFill><a:srgbClr val="{cell_fg}"/></a:solidFill></a:rPr>'
                f'<a:t>{val}</a:t></a:r></a:p></a:txBody>'
                f'<a:tcPr><a:solidFill><a:srgbClr val="{cell_bg}"/></a:solidFill></a:tcPr></a:tc>'
            )
        tr_parts.append(f'<a:tr h="{row_h}">{"".join(tc_parts)}</a:tr>')

    return (
        f'<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="{obj_id}" name="Table {obj_id}" descr="{meta}"/>'
        f'<p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>'
        f'<p:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/></p:xfrm>'
        f'<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">'
        f'<a:tbl><a:tblPr firstRow="1" bandRow="1"/><a:tblGrid>{grid_cols}</a:tblGrid>{"".join(tr_parts)}</a:tbl>'
        f'</a:graphicData></a:graphic></p:graphicFrame>'
    )


def save_pptx(deck: DeckModel, file_path: str) -> None:
    """Save DeckModel as a standard OOXML .pptx ZIP package atomically."""
    slide_cx = _pt_to_emu(deck.slide_w)
    slide_cy = _pt_to_emu(deck.slide_h)
    aspect_type = "screen16x9" if deck.aspect == "16:9" else "screen4x3"
    th = deck.theme

    content_overrides: List[str] = [
        '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>',
        '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>',
        '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>',
        '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>',
        '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>',
        '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>',
    ]

    pres_rels: List[str] = [
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>',
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>',
    ]
    sld_id_list: List[str] = []

    slide_blobs: Dict[str, bytes] = {}
    chart_counter = 0
    media_counter = 0
    media_exts: set = set()
    media_dedup: Dict[Tuple[bytes, str], str] = {}

    for s_idx, slide in enumerate(deck.slides, start=1):
        rid = f"rId{s_idx + 2}"
        pres_rels.append(
            f'<Relationship Id="{rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide{s_idx}.xml"/>'
        )
        sld_id_list.append(f'<p:sldId id="{255 + s_idx}" r:id="{rid}"/>')
        content_overrides.append(
            f'<Override PartName="/ppt/slides/slide{s_idx}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>'
        )

        s_rels: List[str] = [
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
        ]
        s_rel_id = 2

        sp_tree_items: List[str] = []
        obj_id = 2
        for el in slide.elements:
            if el.kind == "table":
                sp_tree_items.append(_table_xml(el, obj_id))
                obj_id += 1
            elif el.kind.startswith("chart_"):
                chart_counter += 1
                crid = f"rId{s_rel_id}"
                s_rel_id += 1
                s_rels.append(
                    f'<Relationship Id="{crid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart{chart_counter}.xml"/>'
                )
                content_overrides.append(
                    f'<Override PartName="/ppt/charts/chart{chart_counter}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>'
                )
                slide_blobs[f"ppt/charts/chart{chart_counter}.xml"] = _build_chart_xml(el.chart_data, el.kind).encode("utf-8")
                x, y, w, h = _pt_to_emu(el.x), _pt_to_emu(el.y), max(12700, _pt_to_emu(el.w)), max(12700, _pt_to_emu(el.h))
                meta = xml_escape("axmeta:" + json.dumps({"kind": el.kind, "chart_data": el.chart_data, "fill_color": el.fill_color, "border_color": el.border_color, "border_width": el.border_width, "corner_radius": el.corner_radius, "text_color": el.text_color, "animation": el.animation}, ensure_ascii=False))
                sp_tree_items.append(
                    f'<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="{obj_id}" name="Chart {obj_id}" descr="{meta}"/>'
                    f'<p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>'
                    f'<p:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/></p:xfrm>'
                    f'<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">'
                    f'<c:chart xmlns:c="{NS_C}" xmlns:r="{NS_R}" r:id="{crid}"/>'
                    f'</a:graphicData></a:graphic></p:graphicFrame>'
                )
                obj_id += 1
            elif el.kind == "image" and el.image_b64:
                try:
                    raw_img = base64.b64decode(el.image_b64)
                except Exception:
                    raw_img = b""
                if raw_img:
                    ext = (el.image_ext or "png").lower().strip(".")
                    if ext not in ("png", "jpg", "jpeg", "bmp", "gif"):
                        ext = "png"
                    media_exts.add(ext)
                    digest_k = (hashlib.sha256(raw_img).digest(), ext)
                    media_fname = media_dedup.get(digest_k)
                    if not media_fname:
                        media_counter += 1
                        media_fname = f"image{media_counter}.{ext}"
                        media_dedup[digest_k] = media_fname
                        slide_blobs[f"ppt/media/{media_fname}"] = raw_img
                    mrid = f"rId{s_rel_id}"
                    s_rel_id += 1
                    s_rels.append(
                        f'<Relationship Id="{mrid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/{media_fname}"/>'
                    )
                    x, y, w, h = _pt_to_emu(el.x), _pt_to_emu(el.y), max(12700, _pt_to_emu(el.w)), max(12700, _pt_to_emu(el.h))
                    rot_pic = int(round((el.rotation or 0.0) * 60000))
                    rot_p_attr = f' rot="{rot_pic}"' if rot_pic else ""
                    pic_meta = xml_escape("axmeta:" + json.dumps({
                        "kind": "image", "rotation": el.rotation, "flip_h": el.flip_h, "flip_v": el.flip_v,
                        "visible": el.visible, "locked": el.locked, "group_id": el.group_id,
                        "link_target": el.link_target, "alt_text": getattr(el, "alt_text", ""),
                    }, ensure_ascii=False))
                    sp_tree_items.append(
                        f'<p:pic><p:nvPicPr><p:cNvPr id="{obj_id}" name="Picture {obj_id}" descr="{pic_meta}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>'
                        f'<p:blipFill><a:blip r:embed="{mrid}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
                        f'<p:spPr><a:xfrm{rot_p_attr}><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>'
                    )
                    obj_id += 1
            else:
                meta = xml_escape("axmeta:" + json.dumps({
                    "kind": el.kind, "role": el.role, "corner_radius": el.corner_radius,
                    "opacity": el.opacity, "animation": el.animation,
                    "line_spacing": el.line_spacing, "anim_order": el.anim_order,
                    "anim_duration_ms": el.anim_duration_ms,
                    "visible": el.visible, "locked": el.locked, "group_id": el.group_id,
                    "shadow": el.shadow, "gradient_end": el.gradient_end,
                    "indent_level": el.indent_level, "link_target": el.link_target,
                    "flip_h": getattr(el, "flip_h", False), "flip_v": getattr(el, "flip_v", False),
                    "border_dash": getattr(el, "border_dash", "solid"),
                    "alt_text": getattr(el, "alt_text", ""),
                }, ensure_ascii=False))
                tx_box = ' txBox="1"' if el.kind == "text" else ""
                sp_tree_items.append(
                    f'<p:sp><p:nvSpPr><p:cNvPr id="{obj_id}" name="Shape {obj_id}" descr="{meta}"/>'
                    f'<p:cNvSpPr{tx_box}/><p:nvPr/></p:nvSpPr>'
                    f'{_shape_sp_pr_xml(el)}{_tx_body_xml(el)}</p:sp>'
                )
                obj_id += 1

        # Optional slide-level metadata stored invisibly in spTree grpSpPr/cNvPr descr if needed
        slide_meta = xml_escape("axslide:" + json.dumps({
            "title": slide.title, "layout": slide.layout, "transition": slide.transition,
            "transition_ms": slide.transition_ms, "hidden": slide.hidden, "theme_id": deck.theme_id,
            "aspect": deck.aspect, "deck_title": deck.title, "section_name": slide.section_name,
            "master_config": deck.master_config if s_idx == 1 else {},
            "auto_advance_sec": slide.auto_advance_sec, "rehearsed_sec": slide.rehearsed_sec,
            "comments": slide.comments, "ink_strokes": slide.ink_strokes,
        }, ensure_ascii=False))

        bg_hex = _hex6(slide.bg_color, "FFFFFF")
        if slide.notes.strip():
            nrid = f"rId{s_rel_id}"
            s_rel_id += 1
            s_rels.append(
                f'<Relationship Id="{nrid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="../notesSlides/notesSlide{s_idx}.xml"/>'
            )
            content_overrides.append(
                f'<Override PartName="/ppt/notesSlides/notesSlide{s_idx}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/>'
            )
            slide_blobs[f"ppt/notesSlides/_rels/notesSlide{s_idx}.xml.rels"] = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                f'<Relationships xmlns="{NS_REL}">'
                f'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="../slides/slide{s_idx}.xml"/>'
                '</Relationships>'
            ).encode("utf-8")
            notes_ps = "".join(f'<a:p><a:r><a:t>{xml_escape(ln)}</a:t></a:r></a:p>' for ln in slide.notes.split("\n"))
            slide_blobs[f"ppt/notesSlides/notesSlide{s_idx}.xml"] = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                f'<p:notes xmlns:a="{NS_A}" xmlns:r="{NS_R}" xmlns:p="{NS_P}">'
                '<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
                '<p:grpSpPr/>'
                '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Notes"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>'
                f'<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>{notes_ps}</p:txBody></p:sp>'
                '</p:spTree></p:cSld></p:notes>'
            ).encode("utf-8")

        show_attr = ' show="0"' if slide.hidden else ""
        slide_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<p:sld xmlns:a="{NS_A}" xmlns:r="{NS_R}" xmlns:p="{NS_P}"{show_attr}>'
            f'<p:cSld><p:bg><p:bgPr><a:solidFill><a:srgbClr val="{bg_hex}"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>'
            f'<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name="SlideRoot" descr="{slide_meta}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
            '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
            f'{"".join(sp_tree_items)}</p:spTree></p:cSld></p:sld>'
        )
        slide_blobs[f"ppt/slides/slide{s_idx}.xml"] = slide_xml.encode("utf-8")
        slide_blobs[f"ppt/slides/_rels/slide{s_idx}.xml.rels"] = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<Relationships xmlns="{NS_REL}">{"".join(s_rels)}</Relationships>'
        ).encode("utf-8")

    # Core shared package parts
    media_defaults = [
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
        '<Default Extension="xml" ContentType="application/xml"/>',
    ]
    mime_map = {"png": "image/png", "jpg": "image/jpeg", "jpeg": "image/jpeg", "bmp": "image/bmp", "gif": "image/gif"}
    for ext in sorted(media_exts):
        media_defaults.append(f'<Default Extension="{ext}" ContentType="{mime_map.get(ext, "image/png")}"/>')

    content_types_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        f'{"".join(media_defaults)}{"".join(content_overrides)}</Types>'
    )
    root_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<Relationships xmlns="{NS_REL}">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>'
        '</Relationships>'
    )
    now_iso = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    core_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
        'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" '
        'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
        f'<dc:title>{xml_escape(deck.title)}</dc:title>'
        f'<dc:creator>{xml_escape(deck.author)}</dc:creator>'
        f'<dcterms:created xsi:type="dcterms:W3CDTF">{now_iso}</dcterms:created>'
        f'<dcterms:modified xsi:type="dcterms:W3CDTF">{now_iso}</dcterms:modified>'
        '</cp:coreProperties>'
    )
    app_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">'
        '<Application>AutoXslide Studio 1.0</Application>'
        f'<Slides>{len(deck.slides)}</Slides>'
        '</Properties>'
    )
    presentation_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<p:presentation xmlns:a="{NS_A}" xmlns:r="{NS_R}" xmlns:p="{NS_P}">'
        '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>'
        f'<p:sldIdLst>{"".join(sld_id_list)}</p:sldIdLst>'
        f'<p:sldSz cx="{slide_cx}" cy="{slide_cy}" type="{aspect_type}"/>'
        f'<p:notesSz cx="{slide_cy}" cy="{slide_cx}"/>'
        '</p:presentation>'
    )
    pres_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<Relationships xmlns="{NS_REL}">{"".join(pres_rels)}</Relationships>'
    )
    slide_master_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<p:sldMaster xmlns:a="{NS_A}" xmlns:r="{NS_R}" xmlns:p="{NS_P}">'
        '<p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>'
        '<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        '<p:grpSpPr/></p:spTree></p:cSld>'
        '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" '
        'accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
        '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>'
        '</p:sldMaster>'
    )
    slide_master_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<Relationships xmlns="{NS_REL}">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>'
        '</Relationships>'
    )
    slide_layout_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<p:sldLayout xmlns:a="{NS_A}" xmlns:r="{NS_R}" xmlns:p="{NS_P}" type="blank" preserve="1">'
        '<p:cSld name="Blank"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        '<p:grpSpPr/></p:spTree></p:cSld>'
        '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>'
    )
    slide_layout_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<Relationships xmlns="{NS_REL}">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>'
        '</Relationships>'
    )
    theme_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<a:theme xmlns:a="{NS_A}" name="{xml_escape(th.name)}">'
        '<a:themeElements><a:clrScheme name="AutoXslide">'
        f'<a:dk1><a:srgbClr val="{_hex6(th.text, "1E293B")}"/></a:dk1>'
        f'<a:lt1><a:srgbClr val="{_hex6(th.bg, "FFFFFF")}"/></a:lt1>'
        f'<a:dk2><a:srgbClr val="{_hex6(th.primary, "B7472A")}"/></a:dk2>'
        f'<a:lt2><a:srgbClr val="{_hex6(th.surface, "F8FAFC")}"/></a:lt2>'
        f'<a:accent1><a:srgbClr val="{_hex6(th.accent, "D24726")}"/></a:accent1>'
        '<a:accent2><a:srgbClr val="2563EB"/></a:accent2>'
        '<a:accent3><a:srgbClr val="10B981"/></a:accent3>'
        '<a:accent4><a:srgbClr val="F59E0B"/></a:accent4>'
        '<a:accent5><a:srgbClr val="7C3AED"/></a:accent5>'
        '<a:accent6><a:srgbClr val="0EA5E9"/></a:accent6>'
        '<a:hlink><a:srgbClr val="2563EB"/></a:hlink>'
        '<a:folHlink><a:srgbClr val="7C3AED"/></a:folHlink>'
        '</a:clrScheme>'
        f'<a:fontScheme name="AutoXslide"><a:majorFont><a:latin typeface="{xml_escape(th.font_heading)}"/></a:majorFont>'
        f'<a:minorFont><a:latin typeface="{xml_escape(th.font_body)}"/></a:minorFont></a:fontScheme>'
        '<a:fmtScheme name="AutoXslide"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>'
        '<a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>'
        '<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>'
        '<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>'
        '</a:fmtScheme></a:themeElements></a:theme>'
    )

    tmp_path = f"{file_path}.tmp"
    os.makedirs(os.path.dirname(os.path.abspath(file_path)) or ".", exist_ok=True)
    try:
        with zipfile.ZipFile(tmp_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            zf.writestr("[Content_Types].xml", content_types_xml.encode("utf-8"))
            zf.writestr("_rels/.rels", root_rels_xml.encode("utf-8"))
            zf.writestr("docProps/core.xml", core_xml.encode("utf-8"))
            zf.writestr("docProps/app.xml", app_xml.encode("utf-8"))
            zf.writestr("ppt/presentation.xml", presentation_xml.encode("utf-8"))
            zf.writestr("ppt/_rels/presentation.xml.rels", pres_rels_xml.encode("utf-8"))
            zf.writestr("ppt/slideMasters/slideMaster1.xml", slide_master_xml.encode("utf-8"))
            zf.writestr("ppt/slideMasters/_rels/slideMaster1.xml.rels", slide_master_rels_xml.encode("utf-8"))
            zf.writestr("ppt/slideLayouts/slideLayout1.xml", slide_layout_xml.encode("utf-8"))
            zf.writestr("ppt/slideLayouts/_rels/slideLayout1.xml.rels", slide_layout_rels_xml.encode("utf-8"))
            zf.writestr("ppt/theme/theme1.xml", theme_xml.encode("utf-8"))
            for part_name, blob in slide_blobs.items():
                zf.writestr(part_name, blob)
        os.replace(tmp_path, file_path)
    finally:
        if os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except Exception:
                pass
    deck.file_path = os.path.abspath(file_path)
    deck.is_dirty = False


def _local(tag: str) -> str:
    return tag.split("}", 1)[-1] if "}" in tag else tag


def _find_child(node: Optional[ET.Element], local_name: str) -> Optional[ET.Element]:
    if node is None:
        return None
    for ch in node:
        if _local(ch.tag) == local_name:
            return ch
    return None


def _parse_rels(zf: zipfile.ZipFile, rels_path: str) -> Dict[str, str]:
    if rels_path not in zf.namelist():
        return {}
    out: Dict[str, str] = {}
    root = ET.fromstring(zf.read(rels_path))
    for ch in root:
        if _local(ch.tag) == "Relationship":
            rid = ch.attrib.get("Id", "")
            tgt = ch.attrib.get("Target", "")
            if rid and tgt:
                out[rid] = tgt
    return out


def _resolve_part(base_part: str, rel_target: str) -> str:
    base_dir = posixpath.dirname(base_part)
    joined = posixpath.normpath(posixpath.join(base_dir, rel_target.lstrip("/"))) if not rel_target.startswith("/") else rel_target.lstrip("/")
    return joined


def _parse_color_node(parent: Optional[ET.Element], default: str = "") -> str:
    if parent is None:
        return default
    for ch in parent:
        ln = _local(ch.tag)
        if ln == "srgbClr":
            val = ch.attrib.get("val", "")
            if re.fullmatch(r"[0-9A-Fa-f]{6}", val):
                return f"#{val.upper()}"
        elif ln == "schemeClr":
            scheme = ch.attrib.get("val", "")
            return {
                "tx1": "#1E293B", "dk1": "#1E293B", "bg1": "#FFFFFF", "lt1": "#FFFFFF",
                "accent1": "#B7472A", "accent2": "#2563EB", "accent3": "#10B981",
            }.get(scheme, default)
    return default


def _parse_chart_part(chart_bytes: bytes) -> Dict[str, Any]:
    root = ET.fromstring(chart_bytes)
    title = ""
    categories: List[str] = []
    series_list: List[Dict[str, Any]] = []
    chart_kind = "chart_bar"

    for elem in root.iter():
        ln = _local(elem.tag)
        if ln == "title" and not title:
            title = "".join(t.text or "" for t in elem.iter() if _local(t.tag) == "t").strip()
        elif ln == "lineChart":
            chart_kind = "chart_line"
        elif ln == "pieChart":
            chart_kind = "chart_pie"
        elif ln == "barChart":
            chart_kind = "chart_bar"
        elif ln == "ser":
            sname = ""
            tx = _find_child(elem, "tx")
            if tx is not None:
                v = next((n.text for n in tx.iter() if _local(n.tag) == "v" and n.text), "")
                if not v:
                    v = "".join(n.text or "" for n in tx.iter() if _local(n.tag) == "t")
                sname = str(v or f"Series {len(series_list) + 1}")
            if not categories:
                cat = _find_child(elem, "cat")
                if cat is not None:
                    pts: List[Tuple[int, str]] = []
                    for pt in cat.iter():
                        if _local(pt.tag) == "pt":
                            idx = int(pt.attrib.get("idx", len(pts)))
                            vn = _find_child(pt, "v")
                            pts.append((idx, vn.text if vn is not None and vn.text else ""))
                    pts.sort(key=lambda x: x[0])
                    categories = [p[1] for p in pts]
            val_node = _find_child(elem, "val")
            vals: List[float] = []
            if val_node is not None:
                vpts: List[Tuple[int, float]] = []
                for pt in val_node.iter():
                    if _local(pt.tag) == "pt":
                        idx = int(pt.attrib.get("idx", len(vpts)))
                        vn = _find_child(pt, "v")
                        try:
                            num = float(vn.text) if vn is not None and vn.text else 0.0
                        except Exception:
                            num = 0.0
                        vpts.append((idx, num))
                vpts.sort(key=lambda x: x[0])
                vals = [p[1] for p in vpts]
            series_list.append({"name": sname or f"Series {len(series_list) + 1}", "values": vals})

    show_labels = any(_local(n.tag) == "showVal" and n.attrib.get("val", "1") == "1" for n in root.iter())
    show_trendline = any(_local(n.tag) == "trendline" for n in root.iter())
    return {
        "kind": chart_kind,
        "chart_data": {
            "title": title or "Chart",
            "categories": categories or [f"Item {i+1}" for i in range(max((len(s["values"]) for s in series_list), default=3))],
            "series": series_list or [{"name": "Series 1", "values": [10, 20, 30]}],
            "show_labels": show_labels,
            "show_trendline": show_trendline,
        },
    }


def load_pptx(file_path: str) -> DeckModel:
    """Load any OOXML .pptx presentation into DeckModel safely."""
    with zipfile.ZipFile(file_path, "r") as zf:
        infos = zf.infolist()
        if len(infos) > _MAX_ZIP_ENTRIES:
            raise ValueError("Archive exceeds maximum entry limit.")
        total_bytes = sum(i.file_size for i in infos)
        if total_bytes > _MAX_UNCOMPRESSED_BYTES:
            raise ValueError("Archive exceeds uncompressed size safety limit (100 MB).")

        pres_xml = zf.read("ppt/presentation.xml")
        pres_root = ET.fromstring(pres_xml)
        pres_rels = _parse_rels(zf, "ppt/_rels/presentation.xml.rels")

        slide_w, slide_h, aspect = 960.0, 540.0, "16:9"
        sld_sz = _find_child(pres_root, "sldSz")
        if sld_sz is not None:
            cx = _emu_to_pt(sld_sz.attrib.get("cx"), 960.0)
            cy = _emu_to_pt(sld_sz.attrib.get("cy"), 540.0)
            if cx > 0 and cy > 0:
                ratio = cx / cy
                if abs(ratio - (4.0 / 3.0)) < 0.08:
                    aspect = "4:3"
                elif abs(ratio - (16.0 / 9.0)) < 0.08:
                    aspect = "16:9"
                else:
                    aspect = "Custom"
                slide_w, slide_h = cx, cy

        title = os.path.splitext(os.path.basename(file_path))[0]
        if "docProps/core.xml" in zf.namelist():
            try:
                c_root = ET.fromstring(zf.read("docProps/core.xml"))
                for elem in c_root.iter():
                    if _local(elem.tag) == "title" and elem.text and elem.text.strip():
                        title = elem.text.strip()
                        break
            except Exception:
                pass

        deck = DeckModel(title=title, aspect=aspect, theme_id="corporate_coral")
        deck.slide_w, deck.slide_h = slide_w, slide_h

        # Slide order from p:sldIdLst
        slide_targets: List[str] = []
        sld_id_lst = _find_child(pres_root, "sldIdLst")
        if sld_id_lst is not None:
            for snode in sld_id_lst:
                rid = snode.attrib.get(f"{{{NS_R}}}id") or ""
                if not rid:
                    for k, v in snode.attrib.items():
                        if k.endswith("}id") or k == "r:id":
                            rid = v
                            break
                if rid in pres_rels:
                    slide_targets.append(_resolve_part("ppt/presentation.xml", pres_rels[rid]))
        if not slide_targets:
            slide_targets = sorted(
                n for n in zf.namelist()
                if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)
            )

        for s_idx, s_part in enumerate(slide_targets, start=1):
            if s_part not in zf.namelist():
                continue
            s_root = ET.fromstring(zf.read(s_part))
            rels_part = posixpath.join(posixpath.dirname(s_part), "_rels", posixpath.basename(s_part) + ".rels")
            s_rels = _parse_rels(zf, rels_part)

            bg_color = "#FFFFFF"
            c_sld = _find_child(s_root, "cSld")
            bg_node = _find_child(c_sld, "bg")
            if bg_node is not None:
                bg_pr = _find_child(bg_node, "bgPr")
                sf = _find_child(bg_pr, "solidFill")
                c_found = _parse_color_node(sf, "")
                if c_found:
                    bg_color = c_found

            slide_meta: Dict[str, Any] = {}
            sp_tree = _find_child(c_sld, "spTree")
            if sp_tree is not None:
                nv_grp = _find_child(sp_tree, "nvGrpSpPr")
                cnv_grp = _find_child(nv_grp, "cNvPr")
                if cnv_grp is not None:
                    descr = cnv_grp.attrib.get("descr", "")
                    if descr.startswith("axslide:"):
                        try:
                            slide_meta = json.loads(descr[len("axslide:"):])
                        except Exception:
                            slide_meta = {}

            if slide_meta.get("theme_id") in DECK_THEMES and s_idx == 1:
                deck.theme_id = slide_meta["theme_id"]
            if slide_meta.get("deck_title") and s_idx == 1:
                deck.title = str(slide_meta["deck_title"])
            if slide_meta.get("master_config") and s_idx == 1:
                deck.master_config.update(slide_meta["master_config"])

            elements: List[SlideElement] = []
            if sp_tree is not None:
                # Flatten any nested <p:grpSp> groups alongside top-level shapes cleanly
                flat_nodes = []
                def _collect_nodes(container):
                    for nd in container:
                        if _local(nd.tag) == "grpSp":
                            _collect_nodes(nd)
                        else:
                            flat_nodes.append(nd)
                _collect_nodes(sp_tree)
                for node in flat_nodes:
                    ln = _local(node.tag)
                    if ln == "sp":
                        nv = _find_child(node, "nvSpPr")
                        cnv = _find_child(nv, "cNvPr")
                        cnv_sp = _find_child(nv, "cNvSpPr")
                        is_tx_box = (cnv_sp is not None and cnv_sp.attrib.get("txBox") == "1")
                        axmeta: Dict[str, Any] = {}
                        if cnv is not None and cnv.attrib.get("descr", "").startswith("axmeta:"):
                            try:
                                axmeta = json.loads(cnv.attrib["descr"][len("axmeta:"):])
                            except Exception:
                                axmeta = {}

                        sp_pr = _find_child(node, "spPr")
                        xfrm = _find_child(sp_pr, "xfrm")
                        off = _find_child(xfrm, "off")
                        ext = _find_child(xfrm, "ext")
                        x = _emu_to_pt(off.attrib.get("x") if off is not None else 0, 60.0)
                        y = _emu_to_pt(off.attrib.get("y") if off is not None else 0, 60.0)
                        w = _emu_to_pt(ext.attrib.get("cx") if ext is not None else 200 * EMU_PER_PT, 200.0)
                        h = _emu_to_pt(ext.attrib.get("cy") if ext is not None else 60 * EMU_PER_PT, 60.0)
                        rot = 0.0
                        flip_h_xml = False
                        flip_v_xml = False
                        if xfrm is not None:
                            flip_h_xml = xfrm.attrib.get("flipH") == "1"
                            flip_v_xml = xfrm.attrib.get("flipV") == "1"
                            if "rot" in xfrm.attrib:
                                try:
                                    rot = round(float(xfrm.attrib["rot"]) / 60000.0, 1)
                                except Exception:
                                    rot = 0.0

                        prst_node = _find_child(sp_pr, "prstGeom")
                        prst = prst_node.attrib.get("prst", "rect") if prst_node is not None else "rect"
                        kind = str(axmeta.get("kind") or ("text" if is_tx_box else _kind_for_prst(prst)))

                        fill_node = _find_child(sp_pr, "solidFill")
                        fill_color = _parse_color_node(fill_node, "transparent")
                        ln_node = _find_child(sp_pr, "ln")
                        border_color = "transparent"
                        border_width = 0.0
                        if ln_node is not None and _find_child(ln_node, "noFill") is None:
                            ln_sf = _find_child(ln_node, "solidFill")
                            bc = _parse_color_node(ln_sf, "")
                            if bc:
                                border_color = bc
                                border_width = max(1.0, _emu_to_pt(ln_node.attrib.get("w"), 1.0))

                        tx_body = _find_child(node, "txBody")
                        text_lines: List[str] = []
                        font_size = 16.0
                        font_family = "Segoe UI"
                        bold = False
                        italic = False
                        underline = False
                        strike = False
                        text_color = "#1E293B"
                        align = "left"
                        valign = "top"
                        if tx_body is not None:
                            bpr = _find_child(tx_body, "bodyPr")
                            if bpr is not None:
                                valign = _ooxml_to_valign(bpr.attrib.get("anchor", "t"))
                            first_r_parsed = False
                            for pnode in tx_body:
                                if _local(pnode.tag) == "p":
                                    ppr = _find_child(pnode, "pPr")
                                    if ppr is not None and "algn" in ppr.attrib and not first_r_parsed:
                                        align = _ooxml_to_align(ppr.attrib["algn"])
                                    runs: List[str] = []
                                    for ch in pnode:
                                        if _local(ch.tag) == "r":
                                            rpr = _find_child(ch, "rPr")
                                            if rpr is not None and not first_r_parsed:
                                                if "sz" in rpr.attrib:
                                                    try:
                                                        font_size = max(8.0, float(rpr.attrib["sz"]) / 100.0)
                                                    except Exception:
                                                        pass
                                                bold = rpr.attrib.get("b") == "1"
                                                italic = rpr.attrib.get("i") == "1"
                                                underline = rpr.attrib.get("u", "none") != "none"
                                                strike = rpr.attrib.get("strike", "noStrike") != "noStrike"
                                                tc = _parse_color_node(_find_child(rpr, "solidFill"), "")
                                                if tc:
                                                    text_color = tc
                                                lat = _find_child(rpr, "latin")
                                                if lat is not None and lat.attrib.get("typeface"):
                                                    font_family = lat.attrib["typeface"]
                                                first_r_parsed = True
                                            tn = _find_child(ch, "t")
                                            if tn is not None and tn.text:
                                                runs.append(tn.text)
                                    text_lines.append("".join(runs))

                        elements.append(SlideElement(
                            kind=kind, x=x, y=y, w=w, h=h,
                            text="\n".join(text_lines),
                            font_family=font_family, font_size=font_size,
                            bold=bold, italic=italic, underline=underline, strike=strike,
                            line_spacing=float(axmeta.get("line_spacing") or 1.15),
                            text_color=text_color, align=align, valign=valign,
                            fill_color=fill_color, border_color=border_color,
                            border_width=border_width,
                            corner_radius=float(axmeta.get("corner_radius") or 8.0),
                            opacity=float(axmeta.get("opacity") or 1.0),
                            rotation=rot,
                            border_dash=str(axmeta.get("border_dash") or "solid"),
                            flip_h=bool(axmeta.get("flip_h", flip_h_xml)),
                            flip_v=bool(axmeta.get("flip_v", flip_v_xml)),
                            alt_text=str(axmeta.get("alt_text") or ""),
                            animation=str(axmeta.get("animation") or "none"),
                            anim_order=int(axmeta.get("anim_order") or 0),
                            anim_duration_ms=int(axmeta.get("anim_duration_ms") or 400),
                            visible=bool(axmeta.get("visible", True)),
                            locked=bool(axmeta.get("locked", False)),
                            group_id=str(axmeta.get("group_id") or ""),
                            shadow=bool(axmeta.get("shadow", False)),
                            gradient_end=str(axmeta.get("gradient_end") or ""),
                            indent_level=int(axmeta.get("indent_level") or 0),
                            link_target=str(axmeta.get("link_target") or ""),
                            role=str(axmeta.get("role") or ""),
                        ))

                    elif ln == "pic":
                        nv = _find_child(node, "nvPicPr")
                        pic_cnv = _find_child(nv, "cNvPr")
                        pic_axmeta: Dict[str, Any] = {}
                        if pic_cnv is not None and pic_cnv.attrib.get("descr", "").startswith("axmeta:"):
                            try:
                                pic_axmeta = json.loads(pic_cnv.attrib["descr"][len("axmeta:"):])
                            except Exception:
                                pic_axmeta = {}
                        bf = _find_child(node, "blipFill")
                        blip = _find_child(bf, "blip")
                        rid = ""
                        if blip is not None:
                            rid = blip.attrib.get(f"{{{NS_R}}}embed") or ""
                            if not rid:
                                for k, v in blip.attrib.items():
                                    if k.endswith("}embed"):
                                        rid = v
                                        break
                        sp_pr = _find_child(node, "spPr")
                        xfrm = _find_child(sp_pr, "xfrm")
                        off = _find_child(xfrm, "off")
                        ext = _find_child(xfrm, "ext")
                        x = _emu_to_pt(off.attrib.get("x") if off is not None else 0, 80.0)
                        y = _emu_to_pt(off.attrib.get("y") if off is not None else 0, 80.0)
                        w = _emu_to_pt(ext.attrib.get("cx") if ext is not None else 240 * EMU_PER_PT, 240.0)
                        h = _emu_to_pt(ext.attrib.get("cy") if ext is not None else 180 * EMU_PER_PT, 180.0)
                        pic_rot = float(pic_axmeta.get("rotation") or ((int(xfrm.attrib.get("rot", "0")) / 60000.0) if (xfrm is not None and "rot" in xfrm.attrib) else 0.0))
                        if rid in s_rels:
                            img_part = _resolve_part(s_part, s_rels[rid])
                            if img_part in zf.namelist():
                                img_bytes = zf.read(img_part)
                                iext = os.path.splitext(img_part)[1].lstrip(".").lower() or "png"
                                elements.append(SlideElement(
                                    kind="image", x=x, y=y, w=w, h=h, rotation=pic_rot,
                                    flip_h=bool(pic_axmeta.get("flip_h", False)),
                                    flip_v=bool(pic_axmeta.get("flip_v", False)),
                                    visible=bool(pic_axmeta.get("visible", True)),
                                    locked=bool(pic_axmeta.get("locked", False)),
                                    group_id=str(pic_axmeta.get("group_id") or ""),
                                    link_target=str(pic_axmeta.get("link_target") or ""),
                                    alt_text=str(pic_axmeta.get("alt_text") or ""),
                                    image_b64=base64.b64encode(img_bytes).decode("ascii"),
                                    image_ext=iext,
                                ))

                    elif ln == "graphicFrame":
                        nv = _find_child(node, "nvGraphicFramePr")
                        cnv = _find_child(nv, "cNvPr")
                        axmeta = {}
                        if cnv is not None and cnv.attrib.get("descr", "").startswith("axmeta:"):
                            try:
                                axmeta = json.loads(cnv.attrib["descr"][len("axmeta:"):])
                            except Exception:
                                axmeta = {}
                        xfrm = _find_child(node, "xfrm")
                        off = _find_child(xfrm, "off")
                        ext = _find_child(xfrm, "ext")
                        x = _emu_to_pt(off.attrib.get("x") if off is not None else 0, 80.0)
                        y = _emu_to_pt(off.attrib.get("y") if off is not None else 0, 120.0)
                        w = _emu_to_pt(ext.attrib.get("cx") if ext is not None else 420 * EMU_PER_PT, 420.0)
                        h = _emu_to_pt(ext.attrib.get("cy") if ext is not None else 220 * EMU_PER_PT, 220.0)

                        tbl = next((e for e in node.iter() if _local(e.tag) == "tbl"), None)
                        chart_ref = next((e for e in node.iter() if _local(e.tag) == "chart"), None)
                        if tbl is not None:
                            tdata: List[List[str]] = []
                            for tr in tbl:
                                if _local(tr.tag) == "tr":
                                    row_vals: List[str] = []
                                    for tc in tr:
                                        if _local(tc.tag) == "tc":
                                            row_vals.append("".join(t.text or "" for t in tc.iter() if _local(t.tag) == "t"))
                                    tdata.append(row_vals)
                            elements.append(SlideElement(
                                kind="table", x=x, y=y, w=w, h=h,
                                table_data=tdata or [["Col 1", "Col 2"], ["A", "B"]],
                                font_size=13.0, fill_color="#FFFFFF", border_color=deck.theme.primary, border_width=1.0,
                                animation=str(axmeta.get("animation") or "none"),
                            ))
                        elif chart_ref is not None:
                            rid = chart_ref.attrib.get(f"{{{NS_R}}}id") or ""
                            if not rid:
                                for k, v in chart_ref.attrib.items():
                                    if k.endswith("}id"):
                                        rid = v
                                        break
                            ckind = str(axmeta.get("kind") or "chart_bar")
                            cdata = axmeta.get("chart_data")
                            if not cdata and rid in s_rels:
                                cpart = _resolve_part(s_part, s_rels[rid])
                                if cpart in zf.namelist():
                                    parsed = _parse_chart_part(zf.read(cpart))
                                    ckind = parsed["kind"]
                                    cdata = parsed["chart_data"]
                            elements.append(SlideElement(
                                kind=ckind, x=x, y=y, w=w, h=h,
                                fill_color=str(axmeta.get("fill_color") or deck.theme.surface),
                                border_color=str(axmeta.get("border_color") or deck.theme.border),
                                border_width=float(axmeta.get("border_width") or 1.0),
                                corner_radius=float(axmeta.get("corner_radius") or 10.0),
                                text_color=str(axmeta.get("text_color") or deck.theme.text),
                                animation=str(axmeta.get("animation") or "none"),
                                chart_data=cdata or {"title": "Chart", "categories": ["A", "B"], "series": [{"name": "S1", "values": [10, 20]}]},
                            ))

            # Speaker Notes
            notes_text = ""
            for rid, tgt in s_rels.items():
                if "notesSlide" in tgt:
                    n_part = _resolve_part(s_part, tgt)
                    if n_part in zf.namelist():
                        n_root = ET.fromstring(zf.read(n_part))
                        lines = []
                        for pnode in n_root.iter():
                            if _local(pnode.tag) == "p":
                                ln_txt = "".join(t.text or "" for t in pnode.iter() if _local(t.tag) == "t")
                                if ln_txt.strip():
                                    lines.append(ln_txt)
                        notes_text = "\n".join(lines)
                    break

            inferred_title = str(slide_meta.get("title") or "")
            if not inferred_title:
                for el in elements:
                    if el.role == "title" and el.text.strip():
                        inferred_title = el.text.strip().splitlines()[0]
                        break
            if not inferred_title:
                for el in elements:
                    if el.text.strip():
                        inferred_title = el.text.strip().splitlines()[0][:60]
                        break

            deck.slides.append(SlideItem(
                title=inferred_title or f"Slide {s_idx}",
                layout=str(slide_meta.get("layout") or "title_content"),
                bg_color=bg_color,
                transition=str(slide_meta.get("transition") or "none"),
                transition_ms=int(slide_meta.get("transition_ms") or 350),
                auto_advance_sec=float(slide_meta.get("auto_advance_sec") or 0.0),
                rehearsed_sec=float(slide_meta.get("rehearsed_sec") or 0.0),
                notes=notes_text,
                section_name=str(slide_meta.get("section_name") or ""),
                hidden=bool(slide_meta.get("hidden", False)) or (s_root.attrib.get("show") == "0"),
                elements=elements,
                ink_strokes=[dict(st) for st in (slide_meta.get("ink_strokes") or []) if isinstance(st, dict)],
                comments=[dict(c) for c in (slide_meta.get("comments") or []) if isinstance(c, dict)],
            ))

    if not deck.slides:
        return create_sample_deck()
    deck.file_path = os.path.abspath(file_path)
    deck.active_slide_idx = 0
    deck.is_dirty = False
    return deck


def save_deck_json(deck: DeckModel, file_path: str) -> None:
    payload = {
        "format": "autoxslide_deck_v1",
        "title": deck.title,
        "author": deck.author,
        "aspect": deck.aspect,
        "slide_w": deck.slide_w,
        "slide_h": deck.slide_h,
        "theme_id": deck.theme_id,
        "master_config": dict(deck.master_config),
        "slides": [s.to_dict() for s in deck.slides],
    }
    tmp = f"{file_path}.tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(payload, f, indent=2, ensure_ascii=False)
    os.replace(tmp, file_path)
    deck.file_path = os.path.abspath(file_path)
    deck.is_dirty = False


def load_deck_json(file_path: str) -> DeckModel:
    with open(file_path, "r", encoding="utf-8") as f:
        data = json.load(f)
    deck = DeckModel(
        title=str(data.get("title") or os.path.splitext(os.path.basename(file_path))[0]),
        aspect=str(data.get("aspect") or "16:9"),
        theme_id=str(data.get("theme_id") or "corporate_coral"),
    )
    if data.get("slide_w") and data.get("slide_h"):
        deck.slide_w = float(data["slide_w"])
        deck.slide_h = float(data["slide_h"])
    if isinstance(data.get("master_config"), dict):
        deck.master_config = dict(data["master_config"])
    deck.author = str(data.get("author") or "AutoXslide Studio")
    deck.slides = [SlideItem.from_dict(s) for s in data.get("slides", []) if isinstance(s, dict)]
    if not deck.slides:
        deck.add_slide("title", title_text=deck.title)
    deck.file_path = os.path.abspath(file_path)
    deck.is_dirty = False
    return deck


def import_markdown_outline(md_path: str) -> DeckModel:
    """Parse Markdown slides separated by `---` or `# / ##` headings into a DeckModel."""
    with open(md_path, "r", encoding="utf-8") as f:
        raw = f.read()
    title = os.path.splitext(os.path.basename(md_path))[0]
    deck = DeckModel(title=title, aspect="16:9", theme_id="corporate_coral")
    chunks = re.split(r"\n-{3,}\n", raw.strip())
    if len(chunks) == 1:
        chunks = re.split(r"(?m)(?=^#{1,2}\s+)", raw.strip())
    chunks = [c.strip() for c in chunks if c.strip()]
    for idx, ch in enumerate(chunks):
        lines = ch.splitlines()
        heading = lines[0].lstrip("#").strip() if lines else f"Slide {idx + 1}"
        body_lines: List[str] = []
        notes_lines: List[str] = []
        in_notes = False
        for ln in lines[1:]:
            if ln.strip().lower().startswith("notes:"):
                in_notes = True
                rest = ln.split(":", 1)[1].strip()
                if rest:
                    notes_lines.append(rest)
            elif in_notes:
                notes_lines.append(ln)
            else:
                body_lines.append(ln.strip())
        layout = "title" if idx == 0 else "title_content"
        body = "\n".join(b for b in body_lines if b)
        deck.slides.append(deck.build_slide_from_layout(
            layout, title_text=heading, body_text=body, notes="\n".join(notes_lines)
        ))
    if not deck.slides:
        deck.add_slide("title", title_text=title)
    deck.title = deck.slides[0].title
    deck.is_dirty = True
    return deck


def export_markdown_outline(deck: DeckModel, md_path: str) -> None:
    parts: List[str] = []
    for i, s in enumerate(deck.slides, start=1):
        prefix = "#" if i == 1 else "##"
        lines = [f"{prefix} {s.title}"]
        for el in s.elements:
            if el.role == "title":
                continue
            if el.text.strip():
                lines.append(el.text.strip())
            if el.kind == "table" and el.table_data:
                hdr = el.table_data[0]
                lines.append("| " + " | ".join(hdr) + " |")
                lines.append("| " + " | ".join(["---"] * len(hdr)) + " |")
                for row in el.table_data[1:]:
                    lines.append("| " + " | ".join(row) + " |")
        if s.notes.strip():
            lines.append(f"\nNotes: {s.notes.strip()}")
        parts.append("\n".join(lines))
    with open(md_path, "w", encoding="utf-8") as f:
        f.write("\n\n---\n\n".join(parts))


def open_any_deck_file(file_path: str) -> DeckModel:
    ext = os.path.splitext(file_path)[1].lower()
    if ext == ".pptx":
        return load_pptx(file_path)
    if ext in (".axslide", ".json"):
        return load_deck_json(file_path)
    if ext in (".md", ".markdown", ".txt"):
        return import_markdown_outline(file_path)
    raise ValueError(f"Unsupported presentation file format: {ext}")


def export_speaker_script_txt(deck: DeckModel, txt_path: str) -> None:
    """Export plain-text timed speaker script across all slides."""
    lines: List[str] = [f"{deck.title} — Speaker Script", "=" * 56, ""]
    for i, s in enumerate(deck.slides, start=1):
        timing = f" [Rehearsed: {s.rehearsed_sec:.0f}s]" if s.rehearsed_sec > 0 else ""
        lines.append(f"SLIDE {i}: {s.title}{timing}")
        lines.append("-" * 40)
        lines.append(s.notes.strip() or "(No speaker notes)")
        lines.append("")
    with open(txt_path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))


def import_csv_to_slide(deck: DeckModel, slide_idx: int, csv_path: str, as_chart: bool = False) -> SlideElement:
    """Import a CSV file onto the target slide as a formatted Table or Bar Chart."""
    if not (0 <= slide_idx < len(deck.slides)):
        raise ValueError("Invalid target slide index.")
    with open(csv_path, "r", encoding="utf-8-sig", newline="") as f:
        rows = [[cell.strip() for cell in row] for row in csv.reader(f) if any(c.strip() for c in row)]
    if not rows:
        raise ValueError("CSV file contains no non-empty rows.")
    rows = rows[:12]
    th = deck.theme
    deck.push_undo()

    if as_chart and len(rows) >= 2 and len(rows[0]) >= 2:
        hdr = rows[0]
        cats = [r[0] for r in rows[1:]]
        series = []
        for ci in range(1, min(len(hdr), 5)):
            vals = []
            for r in rows[1:]:
                raw = (r[ci] if ci < len(r) else "0").replace(",", "").replace("$", "")
                try:
                    vals.append(float(raw))
                except ValueError:
                    vals.append(0.0)
            series.append({"name": hdr[ci] or f"Col {ci}", "values": vals})
        el = SlideElement(
            kind="chart_bar", x=72.0, y=120.0, w=deck.slide_w - 144.0, h=deck.slide_h - 190.0,
            fill_color=th.surface, border_color=th.border, border_width=1.0, corner_radius=10.0,
            text_color=th.text,
            chart_data={
                "title": os.path.splitext(os.path.basename(csv_path))[0],
                "categories": cats,
                "series": series,
                "palette": list(th.chart_palette),
                "text_color": th.text,
            },
        )
    else:
        el = SlideElement(
            kind="table", x=72.0, y=120.0, w=deck.slide_w - 144.0, h=min(340.0, 40.0 + 30.0 * len(rows)),
            fill_color=th.surface, border_color=th.primary, border_width=1.0, text_color=th.text,
            font_size=12.0, table_data=rows,
        )
    deck.slides[slide_idx].elements.append(el)
    deck.is_dirty = True
    return el
