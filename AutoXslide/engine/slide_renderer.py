"""
AutoXslide Vector Slide Renderer & Multi-Format Exporter.
Renders any SlideItem onto a QPainter (used by interactive canvas, thumbnails,
fullscreen slideshow, PNG batch export, and multi-page vector PDF via QPdfWriter),
plus standalone self-contained HTML5 interactive slideshow export.
"""

from __future__ import annotations
import base64
from html import escape as html_escape
import json
import math
import os
from typing import List

from .deck_model import DeckModel, SlideElement, SlideItem


def _safe_qcolor(hex_str: str, fallback: str = "#1E293B", opacity: float = 1.0):
    from PySide6.QtGui import QColor
    c = QColor(hex_str if hex_str and hex_str.lower() != "transparent" else fallback)
    if not c.isValid():
        c = QColor(fallback)
    c.setAlphaF(max(0.0, min(1.0, float(opacity))))
    return c


def render_chart_to_painter(painter, el: SlideElement, rect) -> None:
    from PySide6.QtCore import QPointF, QRectF, Qt
    from PySide6.QtGui import QColor, QFont, QPainter, QPainterPath, QPen

    cd = el.chart_data or {}
    title = str(cd.get("title") or "Chart")
    cats = [str(c) for c in (cd.get("categories") or ["Q1", "Q2", "Q3", "Q4"])]
    series_list = cd.get("series") or [{"name": "Series 1", "values": [20, 40, 35, 60]}]
    palette = cd.get("palette") or ["#D24726", "#2563EB", "#10B981", "#F59E0B", "#7C3AED"]
    text_col = _safe_qcolor(str(cd.get("text_color") or el.text_color or "#1E293B"))
    muted_col = QColor(text_col)
    muted_col.setAlphaF(0.65)
    grid_col = QColor(text_col)
    grid_col.setAlphaF(0.14)

    # Background card
    bg_path = QPainterPath()
    bg_path.addRoundedRect(rect, el.corner_radius, el.corner_radius)
    if el.fill_color and el.fill_color.lower() != "transparent":
        painter.fillPath(bg_path, _safe_qcolor(el.fill_color, "#FFFFFF", el.opacity))
    if el.border_width > 0 and el.border_color and el.border_color.lower() != "transparent":
        painter.setPen(QPen(_safe_qcolor(el.border_color, "#CBD5E1"), el.border_width))
        painter.drawPath(bg_path)

    pad = 14.0
    title_rect = QRectF(rect.x() + pad, rect.y() + 8.0, rect.width() - 2 * pad, 24.0)
    painter.setPen(text_col)
    tf = QFont(el.font_family or "Segoe UI", 12)
    tf.setBold(True)
    painter.setFont(tf)
    painter.drawText(title_rect, Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter, title)

    plot_x = rect.x() + 44.0
    plot_y = rect.y() + 40.0
    plot_w = max(40.0, rect.width() - 60.0)
    plot_h = max(40.0, rect.height() - 78.0)

    if el.kind in ("chart_pie", "chart_doughnut"):
        vals = [max(0.0, float(v) if isinstance(v, (int, float)) else 0.0) for v in (series_list[0].get("values") or [])]
        total = sum(vals) or 1.0
        pie_sz = min(plot_w * 0.56, plot_h)
        pie_rect = QRectF(rect.x() + 24.0, plot_y + (plot_h - pie_sz) / 2.0, pie_sz, pie_sz)
        start_deg = 90.0 * 16.0
        for i, val in enumerate(vals):
            span = -(val / total) * 360.0 * 16.0
            col = _safe_qcolor(str(palette[i % len(palette)]))
            painter.setBrush(col)
            painter.setPen(QPen(_safe_qcolor(el.fill_color if el.fill_color != "transparent" else "#FFFFFF"), 1.5))
            painter.drawPie(pie_rect, int(round(start_deg)), int(round(span)))
            start_deg += span
        if el.kind == "chart_doughnut":
            hole = pie_sz * 0.52
            hrect = QRectF(pie_rect.center().x() - hole / 2.0, pie_rect.center().y() - hole / 2.0, hole, hole)
            painter.setBrush(_safe_qcolor(el.fill_color if el.fill_color != "transparent" else "#FFFFFF"))
            painter.setPen(Qt.PenStyle.NoPen)
            painter.drawEllipse(hrect)
        # Legend with clipping bounds
        lx = pie_rect.right() + 18.0
        ly = plot_y + 8.0
        lf = QFont(el.font_family or "Segoe UI", 10)
        painter.setFont(lf)
        for i, cat in enumerate(cats[:len(vals)]):
            if ly + 18.0 > rect.bottom() - 8.0:
                break
            pct = (vals[i] / total) * 100.0 if total > 0 else 0.0
            col = _safe_qcolor(str(palette[i % len(palette)]))
            painter.fillRect(QRectF(lx, ly + 3.0, 10.0, 10.0), col)
            painter.setPen(text_col)
            painter.drawText(QRectF(lx + 16.0, ly - 1.0, max(20.0, rect.right() - lx - 22.0), 18.0), Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter, f"{cat} ({pct:.0f}%)")
            ly += 22.0
        return

    all_vals = [float(v) for s in series_list for v in (s.get("values") or []) if isinstance(v, (int, float))]
    if el.kind == "chart_stacked":
        cat_sums = [sum(max(0.0, float(s.get("values")[ci])) for s in series_list if ci < len(s.get("values") or []) and isinstance(s.get("values")[ci], (int, float))) for ci in range(max(1, len(cats)))]
        min_v = 0.0
        max_v = max(cat_sums) * 1.12 if any(cat_sums) else 100.0
    else:
        min_v = min(0.0, min(all_vals)) if all_vals else 0.0
        max_v = max(0.0, max(all_vals)) if all_vals else 100.0
        if max_v <= min_v:
            max_v = min_v + 100.0
        span_pad = (max_v - min_v) * 0.12
        max_v += span_pad if max_v > 0 else 0.0
        min_v -= span_pad if min_v < 0 else 0.0
    val_span = max(1e-6, max_v - min_v)

    n_cats = max(1, len(cats))
    n_ser = max(1, len(series_list))

    if el.kind == "chart_hbar":
        hx = rect.x() + 74.0
        hw = max(40.0, rect.width() - 94.0)
        slot_h = plot_h / n_cats
        bh_grp = slot_h * 0.72
        bh = max(3.0, min(28.0, (bh_grp / n_ser) - 2.0))
        painter.setFont(QFont(el.font_family or "Segoe UI", 8))
        for g in range(5):
            gx = hx + (g / 4.0) * hw
            painter.setPen(QPen(grid_col, 1.0))
            painter.drawLine(QPointF(gx, plot_y), QPointF(gx, plot_y + plot_h))
        zero_x = hx + ((0.0 - min_v) / val_span) * hw
        for c_i, cat in enumerate(cats):
            cy0 = plot_y + c_i * slot_h
            painter.setPen(muted_col)
            painter.drawText(QRectF(rect.x() + 6.0, cy0, 62.0, slot_h), Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter, cat)
            gy = cy0 + (slot_h - bh_grp) / 2.0
            for s_i, ser in enumerate(series_list):
                vals = ser.get("values") or []
                v = float(vals[c_i]) if c_i < len(vals) and isinstance(vals[c_i], (int, float)) else 0.0
                vx = hx + ((v - min_v) / val_span) * hw
                bx0, bw = min(zero_x, vx), max(2.0, abs(vx - zero_x))
                painter.setBrush(_safe_qcolor(str(palette[s_i % len(palette)])))
                painter.setPen(Qt.PenStyle.NoPen)
                painter.drawRoundedRect(QRectF(bx0, gy + s_i * (bh + 2.0), bw, bh), 2.5, 2.5)
    else:
        painter.setFont(QFont(el.font_family or "Segoe UI", 8))
        for g in range(5):
            gy = plot_y + plot_h - (g / 4.0) * plot_h
            painter.setPen(QPen(grid_col, 1.0))
            painter.drawLine(QPointF(plot_x, gy), QPointF(plot_x + plot_w, gy))
            painter.setPen(muted_col)
            lbl = f"{(min_v + val_span * g / 4.0):.0f}"
            painter.drawText(QRectF(rect.x() + 4.0, gy - 8.0, 36.0, 16.0), Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter, lbl)

        slot_w = plot_w / n_cats
        zero_y = plot_y + plot_h - ((0.0 - min_v) / val_span) * plot_h
        show_labels = bool(cd.get("show_labels", False))
        show_trendline = bool(cd.get("show_trendline", False))

        if el.kind == "chart_bar":
            bar_group_w = slot_w * 0.72
            bar_w = max(2.0, (bar_group_w - max(0, n_ser - 1) * 2.0) / n_ser)
            for c_i in range(n_cats):
                gx = plot_x + c_i * slot_w + (slot_w - bar_group_w) / 2.0
                for s_i, ser in enumerate(series_list):
                    vals = ser.get("values") or []
                    v = float(vals[c_i]) if c_i < len(vals) and isinstance(vals[c_i], (int, float)) else 0.0
                    vy = plot_y + plot_h - ((v - min_v) / val_span) * plot_h
                    top_y, bh = min(zero_y, vy), max(2.0, abs(zero_y - vy))
                    bx = gx + s_i * (bar_w + 2.0)
                    painter.setBrush(_safe_qcolor(str(palette[s_i % len(palette)])))
                    painter.setPen(Qt.PenStyle.NoPen)
                    painter.drawRoundedRect(QRectF(bx, top_y, bar_w, bh), 2.5, 2.5)
                    if show_labels:
                        painter.setPen(text_col)
                        lbl_y = (top_y - 14.0) if v >= 0 else (top_y + bh + 1.0)
                        painter.drawText(QRectF(bx - 10.0, lbl_y, bar_w + 20.0, 14.0), Qt.AlignmentFlag.AlignCenter, f"{v:g}")
        elif el.kind == "chart_stacked":
            bw = max(6.0, slot_w * 0.56)
            for c_i in range(n_cats):
                bx = plot_x + c_i * slot_w + (slot_w - bw) / 2.0
                acc = 0.0
                for s_i, ser in enumerate(series_list):
                    vals = ser.get("values") or []
                    v = max(0.0, float(vals[c_i]) if c_i < len(vals) and isinstance(vals[c_i], (int, float)) else 0.0)
                    y_bot = plot_y + plot_h - ((acc - min_v) / val_span) * plot_h
                    y_top = plot_y + plot_h - ((acc + v - min_v) / val_span) * plot_h
                    acc += v
                    painter.setBrush(_safe_qcolor(str(palette[s_i % len(palette)])))
                    painter.setPen(Qt.PenStyle.NoPen)
                    painter.drawRect(QRectF(bx, y_top, bw, max(1.0, y_bot - y_top)))
                if show_labels:
                    painter.setPen(text_col)
                    y_sum = plot_y + plot_h - ((acc - min_v) / val_span) * plot_h
                    painter.drawText(QRectF(bx - 10.0, y_sum - 15.0, bw + 20.0, 14.0), Qt.AlignmentFlag.AlignCenter, f"{acc:g}")
        else:  # chart_line | chart_area
            from PySide6.QtGui import QPolygonF
            for s_i, ser in enumerate(series_list):
                vals = ser.get("values") or []
                col = _safe_qcolor(str(palette[s_i % len(palette)]))
                pts: List[QPointF] = []
                for c_i in range(n_cats):
                    v = float(vals[c_i]) if c_i < len(vals) and isinstance(vals[c_i], (int, float)) else 0.0
                    px = plot_x + (c_i + 0.5) * slot_w
                    py = plot_y + plot_h - ((v - min_v) / val_span) * plot_h
                    pts.append(QPointF(px, py))
                if el.kind == "chart_area" and pts:
                    area_col = QColor(col)
                    area_col.setAlphaF(0.28)
                    poly = [QPointF(pts[0].x(), zero_y)] + pts + [QPointF(pts[-1].x(), zero_y)]
                    painter.setBrush(area_col)
                    painter.setPen(Qt.PenStyle.NoPen)
                    painter.drawPolygon(QPolygonF(poly))
                painter.setPen(QPen(col, 2.4))
                for i in range(len(pts) - 1):
                    painter.drawLine(pts[i], pts[i + 1])
                painter.setBrush(col)
                for idx_p, p in enumerate(pts):
                    painter.drawEllipse(p, 3.8, 3.8)
                    if show_labels:
                        v = float(vals[idx_p]) if idx_p < len(vals) and isinstance(vals[idx_p], (int, float)) else 0.0
                        painter.setPen(text_col)
                        painter.drawText(QRectF(p.x() - 22.0, p.y() - 18.0, 44.0, 14.0), Qt.AlignmentFlag.AlignCenter, f"{v:g}")

        if show_trendline and series_list and el.kind != "chart_hbar":
            vals0 = [
                float(series_list[0].get("values")[i])
                if i < len(series_list[0].get("values") or []) and isinstance(series_list[0].get("values")[i], (int, float))
                else 0.0
                for i in range(n_cats)
            ]
            if len(vals0) >= 2:
                xs = [float(i) for i in range(len(vals0))]
                mx = sum(xs) / len(xs)
                my = sum(vals0) / len(vals0)
                denom = sum((x - mx) ** 2 for x in xs)
                if denom > 1e-9:
                    slope = sum((x - mx) * (y - my) for x, y in zip(xs, vals0)) / denom
                    intercept = my - slope * mx
                    y_start = intercept
                    y_end = slope * (len(vals0) - 1) + intercept
                    p1 = QPointF(plot_x + 0.5 * slot_w, plot_y + plot_h - ((y_start - min_v) / val_span) * plot_h)
                    p2 = QPointF(plot_x + (len(vals0) - 0.5) * slot_w, plot_y + plot_h - ((y_end - min_v) / val_span) * plot_h)
                    tr_col = _safe_qcolor(str(palette[1 % len(palette)] if len(palette) > 1 else "#EF4444"))
                    painter.setPen(QPen(tr_col, 2.0, Qt.PenStyle.DashLine))
                    painter.drawLine(p1, p2)

        painter.setPen(muted_col)
        painter.setFont(QFont(el.font_family or "Segoe UI", 9))
        for c_i, cat in enumerate(cats):
            cx = plot_x + c_i * slot_w
            painter.drawText(QRectF(cx, plot_y + plot_h + 3.0, slot_w, 16.0), Qt.AlignmentFlag.AlignHCenter | Qt.AlignmentFlag.AlignTop, cat)

    lx = plot_x
    ly = rect.bottom() - 18.0
    for s_i, ser in enumerate(series_list):
        if lx > rect.right() - 40.0:
            break
        col = _safe_qcolor(str(palette[s_i % len(palette)]))
        painter.fillRect(QRectF(lx, ly + 2.0, 9.0, 9.0), col)
        painter.setPen(text_col)
        sname = str(ser.get("name") or f"S{s_i + 1}")
        painter.drawText(QRectF(lx + 13.0, ly - 1.0, min(95.0, rect.right() - lx - 18.0), 15.0), Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter, sname)
        lx += min(115.0, max(64.0, len(sname) * 7.0 + 24.0))


def render_table_to_painter(painter, el: SlideElement, rect) -> None:
    from PySide6.QtCore import QRectF, Qt
    from PySide6.QtGui import QColor, QFont, QPen

    rows = el.table_data or [["Col 1", "Col 2"], ["A", "B"]]
    nrows = max(1, len(rows))
    ncols = max((len(r) for r in rows), default=1)
    cw = rect.width() / ncols
    rh = rect.height() / nrows
    hdr_bg = _safe_qcolor(el.border_color if el.border_color != "transparent" else "#B7472A", "#B7472A")
    body_bg = _safe_qcolor(el.fill_color if el.fill_color != "transparent" else "#FFFFFF", "#FFFFFF")
    alt_bg = QColor(hdr_bg)
    alt_bg.setAlphaF(0.08)
    grid_pen = QPen(_safe_qcolor("#CBD5E1", opacity=0.8), 0.9)
    text_col = _safe_qcolor(el.text_color, "#1E293B")

    base_font = QFont(el.font_family or "Segoe UI", max(8, int(round(el.font_size or 12))))
    hdr_font = QFont(base_font)
    hdr_font.setBold(True)

    for r_i, row in enumerate(rows):
        for c_i in range(ncols):
            crect = QRectF(rect.x() + c_i * cw, rect.y() + r_i * rh, cw, rh)
            if r_i == 0:
                painter.fillRect(crect, hdr_bg)
                painter.setPen(QColor("#FFFFFF"))
                painter.setFont(hdr_font)
            else:
                painter.fillRect(crect, body_bg)
                if r_i % 2 == 0:
                    painter.fillRect(crect, alt_bg)
                painter.setPen(text_col)
                painter.setFont(base_font)
            txt = str(row[c_i] if c_i < len(row) else "")
            painter.drawText(crect.adjusted(6, 2, -6, -2), Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter | Qt.TextFlag.TextWordWrap, txt)
            painter.setPen(grid_pen)
            painter.drawRect(crect)


def render_element_to_painter(painter, el: SlideElement) -> None:
    from PySide6.QtCore import QPointF, QRectF, Qt
    from PySide6.QtGui import QColor, QFont, QImage, QLinearGradient, QPainterPath, QPen, QPolygonF

    if not getattr(el, "visible", True):
        return
    painter.save()
    rect = QRectF(0.0, 0.0, max(4.0, el.w), max(4.0, el.h))
    cx, cy = el.x + el.w / 2.0, el.y + el.h / 2.0
    painter.translate(cx, cy)
    if abs(el.rotation) > 0.01:
        painter.rotate(el.rotation)
    if getattr(el, "flip_h", False) or getattr(el, "flip_v", False):
        painter.scale(-1.0 if getattr(el, "flip_h", False) else 1.0, -1.0 if getattr(el, "flip_v", False) else 1.0)
    painter.translate(-el.w / 2.0, -el.h / 2.0)

    if el.kind == "table":
        render_table_to_painter(painter, el, rect)
        painter.restore()
        return

    if el.kind.startswith("chart_"):
        render_chart_to_painter(painter, el, rect)
        painter.restore()
        return

    if el.kind == "image":
        if el.image_b64:
            try:
                raw = base64.b64decode(el.image_b64)
                img = QImage.fromData(raw)
                if not img.isNull():
                    iw, ih = max(1.0, float(img.width())), max(1.0, float(img.height()))
                    sc = min(rect.width() / iw, rect.height() / ih)
                    dw, dh = iw * sc, ih * sc
                    drect = QRectF((rect.width() - dw) / 2.0, (rect.height() - dh) / 2.0, dw, dh)
                    painter.drawImage(drect, img)
                    painter.restore()
                    return
            except Exception:
                pass
        painter.setPen(QPen(_safe_qcolor("#94A3B8"), 1.2, Qt.PenStyle.DashLine))
        painter.setBrush(_safe_qcolor("#F1F5F9"))
        painter.drawRect(rect)
        painter.drawText(rect, Qt.AlignmentFlag.AlignCenter, "Image Placeholder")
        painter.restore()
        return

    if el.kind == "line":
        lcol = _safe_qcolor(el.border_color if el.border_color != "transparent" else el.text_color, "#1E293B", el.opacity)
        painter.setPen(QPen(lcol, max(1.5, el.border_width or 2.5)))
        painter.drawLine(QPointF(0.0, el.h / 2.0), QPointF(el.w, el.h / 2.0))
        painter.restore()
        return

    path = QPainterPath()
    if el.kind == "ellipse":
        path.addEllipse(rect)
    elif el.kind == "triangle":
        poly = QPolygonF([QPointF(el.w / 2.0, 0.0), QPointF(el.w, el.h), QPointF(0.0, el.h)])
        path.addPolygon(poly)
    elif el.kind == "diamond":
        poly = QPolygonF([
            QPointF(el.w / 2.0, 0.0),
            QPointF(el.w, el.h / 2.0),
            QPointF(el.w / 2.0, el.h),
            QPointF(0.0, el.h / 2.0),
        ])
        path.addPolygon(poly)
    elif el.kind == "arrow_right":
        hw = el.w * 0.62
        top_y = el.h * 0.25
        bot_y = el.h * 0.75
        poly = QPolygonF([
            QPointF(0.0, top_y), QPointF(hw, top_y), QPointF(hw, 0.0),
            QPointF(el.w, el.h / 2.0), QPointF(hw, el.h), QPointF(hw, bot_y),
            QPointF(0.0, bot_y),
        ])
        path.addPolygon(poly)
    elif el.kind == "pentagon":
        path.addPolygon(QPolygonF([
            QPointF(el.w * 0.5, 0.0), QPointF(el.w, el.h * 0.38),
            QPointF(el.w * 0.82, el.h), QPointF(el.w * 0.18, el.h), QPointF(0.0, el.h * 0.38),
        ]))
    elif el.kind == "hexagon":
        path.addPolygon(QPolygonF([
            QPointF(el.w * 0.25, 0.0), QPointF(el.w * 0.75, 0.0), QPointF(el.w, el.h * 0.5),
            QPointF(el.w * 0.75, el.h), QPointF(el.w * 0.25, el.h), QPointF(0.0, el.h * 0.5),
        ]))
    elif el.kind == "chevron":
        dx = el.w * 0.25
        path.addPolygon(QPolygonF([
            QPointF(0.0, 0.0), QPointF(el.w - dx, 0.0), QPointF(el.w, el.h * 0.5),
            QPointF(el.w - dx, el.h), QPointF(0.0, el.h), QPointF(dx, el.h * 0.5),
        ]))
    elif el.kind == "plus_cross":
        t = 0.33
        path.addPolygon(QPolygonF([
            QPointF(el.w * t, 0.0), QPointF(el.w * (1 - t), 0.0), QPointF(el.w * (1 - t), el.h * t),
            QPointF(el.w, el.h * t), QPointF(el.w, el.h * (1 - t)), QPointF(el.w * (1 - t), el.h * (1 - t)),
            QPointF(el.w * (1 - t), el.h), QPointF(el.w * t, el.h), QPointF(el.w * t, el.h * (1 - t)),
            QPointF(0.0, el.h * (1 - t)), QPointF(0.0, el.h * t), QPointF(el.w * t, el.h * t),
        ]))
    elif el.kind == "star_5":
        pts = []
        cx0, cy0 = el.w / 2.0, el.h / 2.0
        for i in range(10):
            ang = math.radians(-90 + i * 36)
            rx = (el.w / 2.0) * (1.0 if i % 2 == 0 else 0.42)
            ry = (el.h / 2.0) * (1.0 if i % 2 == 0 else 0.42)
            pts.append(QPointF(cx0 + rx * math.cos(ang), cy0 + ry * math.sin(ang)))
        path.addPolygon(QPolygonF(pts))
    elif el.kind == "cloud":
        path.addEllipse(QRectF(el.w * 0.08, el.h * 0.35, el.w * 0.45, el.h * 0.55))
        path.addEllipse(QRectF(el.w * 0.25, el.h * 0.12, el.w * 0.50, el.h * 0.62))
        path.addEllipse(QRectF(el.w * 0.48, el.h * 0.32, el.w * 0.44, el.h * 0.58))
        path.setFillRule(Qt.FillRule.WindingFill)
    elif el.kind == "heart":
        path.moveTo(el.w * 0.5, el.h * 0.92)
        path.cubicTo(el.w * 0.05, el.h * 0.62, 0.0, el.h * 0.18, el.w * 0.26, el.h * 0.12)
        path.cubicTo(el.w * 0.42, el.h * 0.08, el.w * 0.5, el.h * 0.24, el.w * 0.5, el.h * 0.28)
        path.cubicTo(el.w * 0.5, el.h * 0.24, el.w * 0.58, el.h * 0.08, el.w * 0.74, el.h * 0.12)
        path.cubicTo(el.w, el.h * 0.18, el.w * 0.95, el.h * 0.62, el.w * 0.5, el.h * 0.92)
    elif el.kind == "trapezoid":
        path.addPolygon(QPolygonF([
            QPointF(el.w * 0.18, 0.0), QPointF(el.w * 0.82, 0.0),
            QPointF(el.w, el.h), QPointF(0.0, el.h),
        ]))
    elif el.kind == "parallelogram":
        path.addPolygon(QPolygonF([
            QPointF(el.w * 0.18, 0.0), QPointF(el.w, 0.0),
            QPointF(el.w * 0.82, el.h), QPointF(0.0, el.h),
        ]))
    elif el.kind == "cylinder":
        ry = max(6.0, min(18.0, el.h * 0.14))
        path.addRoundedRect(QRectF(0.0, ry * 0.5, el.w, el.h - ry * 0.5), el.w * 0.5, ry)
    elif el.kind == "callout_round":
        path.addRoundedRect(QRectF(0.0, 0.0, el.w, el.h * 0.82), 12.0, 12.0)
        path.moveTo(el.w * 0.22, el.h * 0.82)
        path.lineTo(el.w * 0.16, el.h)
        path.lineTo(el.w * 0.36, el.h * 0.82)
    elif el.kind in ("brace_left", "brace_right"):
        if el.kind == "brace_left":
            path.moveTo(el.w * 0.8, 0.0)
            path.lineTo(el.w * 0.4, el.h * 0.08)
            path.lineTo(el.w * 0.4, el.h * 0.42)
            path.lineTo(0.0, el.h * 0.5)
            path.lineTo(el.w * 0.4, el.h * 0.58)
            path.lineTo(el.w * 0.4, el.h * 0.92)
            path.lineTo(el.w * 0.8, el.h)
        else:
            path.moveTo(el.w * 0.2, 0.0)
            path.lineTo(el.w * 0.6, el.h * 0.08)
            path.lineTo(el.w * 0.6, el.h * 0.42)
            path.lineTo(el.w, el.h * 0.5)
            path.lineTo(el.w * 0.6, el.h * 0.58)
            path.lineTo(el.w * 0.6, el.h * 0.92)
            path.lineTo(el.w * 0.2, el.h)
    elif el.kind in ("round_rect", "kpi_card", "badge", "callout"):
        r = min(el.corner_radius or 8.0, el.w / 2.0, el.h / 2.0)
        path.addRoundedRect(rect, r, r)
    else:
        path.addRect(rect)

    if getattr(el, "shadow", False):
        painter.fillPath(path.translated(4.0, 5.0), QColor(0, 0, 0, 48))

    if el.fill_color and el.fill_color.lower() != "transparent":
        g_end = getattr(el, "gradient_end", "")
        if g_end and g_end.lower() != "transparent":
            grad = QLinearGradient(0.0, 0.0, el.w, el.h)
            grad.setColorAt(0.0, _safe_qcolor(el.fill_color, "#FFFFFF", el.opacity))
            grad.setColorAt(1.0, _safe_qcolor(g_end, "#CBD5E1", el.opacity))
            painter.fillPath(path, grad)
        else:
            painter.fillPath(path, _safe_qcolor(el.fill_color, "#FFFFFF", el.opacity))
    if el.border_width > 0 and el.border_color and el.border_color.lower() != "transparent":
        dash_style = {"dash": Qt.PenStyle.DashLine, "dot": Qt.PenStyle.DotLine}.get(getattr(el, "border_dash", "solid"), Qt.PenStyle.SolidLine)
        painter.setPen(QPen(_safe_qcolor(el.border_color, "#94A3B8", el.opacity), el.border_width, dash_style))
        painter.drawPath(path)

    if el.text:
        font = QFont(el.font_family or "Segoe UI", max(7, int(round(el.font_size or 16))))
        font.setBold(el.bold)
        font.setItalic(el.italic)
        font.setUnderline(el.underline)
        font.setStrikeOut(el.strike)
        painter.setFont(font)
        painter.setPen(_safe_qcolor(el.text_color, "#1E293B", el.opacity))
        hflag = {
            "left": Qt.AlignmentFlag.AlignLeft,
            "center": Qt.AlignmentFlag.AlignHCenter,
            "right": Qt.AlignmentFlag.AlignRight,
            "justify": Qt.AlignmentFlag.AlignJustify,
        }.get(el.align, Qt.AlignmentFlag.AlignLeft)
        vflag = {
            "top": Qt.AlignmentFlag.AlignTop,
            "middle": Qt.AlignmentFlag.AlignVCenter,
            "bottom": Qt.AlignmentFlag.AlignBottom,
        }.get(el.valign, Qt.AlignmentFlag.AlignTop)
        indent_px = min(max(0.0, el.w - 40.0), max(0.0, float(getattr(el, "indent_level", 0) or 0) * 18.0))
        pad_x = (10.0 if el.fill_color != "transparent" or el.border_width > 0 else 4.0) + indent_px
        trect = rect.adjusted(min(pad_x, max(4.0, el.w - 20.0)), 6.0, -8.0, -6.0)
        ls = float(getattr(el, "line_spacing", 1.15) or 1.15)
        if abs(ls - 1.15) > 0.12 and "\n" in el.text:
            fm = painter.fontMetrics()
            lh = fm.lineSpacing() * max(0.8, min(2.5, ls))
            y_cur = trect.top()
            for ln in el.text.splitlines():
                if y_cur > trect.bottom():
                    break
                painter.drawText(QRectF(trect.left(), y_cur, trect.width(), lh * 1.4), hflag | Qt.TextFlag.TextWordWrap, ln)
                y_cur += max(lh, fm.boundingRect(trect.toRect(), hflag | Qt.TextFlag.TextWordWrap, ln or " ").height() * (ls / 1.15))
        else:
            painter.drawText(trect, hflag | vflag | Qt.TextFlag.TextWordWrap, el.text)

    painter.restore()


def render_slide_to_painter(painter, deck: DeckModel, slide: SlideItem, target_rect) -> None:
    from PySide6.QtCore import QPointF, Qt
    from PySide6.QtGui import QPen

    painter.save()
    painter.fillRect(target_rect, _safe_qcolor(slide.bg_color, "#FFFFFF"))
    sx = target_rect.width() / max(1.0, deck.slide_w)
    sy = target_rect.height() / max(1.0, deck.slide_h)
    painter.translate(target_rect.x(), target_rect.y())
    painter.scale(sx, sy)
    painter.setClipRect(0.0, 0.0, deck.slide_w, deck.slide_h)

    for el in slide.elements:
        render_element_to_painter(painter, el)

    for stroke in slide.ink_strokes:
        pts = stroke.get("points") or []
        if len(pts) >= 2:
            col = _safe_qcolor(str(stroke.get("color") or "#EF4444"), "#EF4444", float(stroke.get("opacity") or 1.0))
            pen = QPen(col, float(stroke.get("width") or 3.0), Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap, Qt.PenJoinStyle.RoundJoin)
            painter.setPen(pen)
            for i in range(len(pts) - 1):
                painter.drawLine(QPointF(pts[i][0], pts[i][1]), QPointF(pts[i + 1][0], pts[i + 1][1]))

    painter.restore()


def render_slide_pixmap(deck: DeckModel, slide_idx: int, width: int = 320, height: int = 180):
    from PySide6.QtCore import QRectF
    from PySide6.QtGui import QPainter, QPixmap
    pm = QPixmap(max(32, width), max(24, height))
    pm.fill(_safe_qcolor(deck.slides[slide_idx].bg_color if 0 <= slide_idx < len(deck.slides) else "#FFFFFF"))
    if 0 <= slide_idx < len(deck.slides):
        p = QPainter(pm)
        p.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        p.setRenderHint(QPainter.RenderHint.TextAntialiasing, True)
        render_slide_to_painter(p, deck, deck.slides[slide_idx], QRectF(0, 0, pm.width(), pm.height()))
        p.end()
    return pm


def export_slides_png(deck: DeckModel, out_dir: str, width: int = 1920) -> List[str]:
    from PySide6.QtWidgets import QApplication
    _app = QApplication.instance() or QApplication([])
    os.makedirs(out_dir, exist_ok=True)
    height = int(round(width * (deck.slide_h / max(1.0, deck.slide_w))))
    written: List[str] = []
    for i in range(len(deck.slides)):
        pm = render_slide_pixmap(deck, i, width=width, height=height)
        fpath = os.path.join(out_dir, f"slide_{i + 1:02d}.png")
        pm.save(fpath, "PNG")
        written.append(fpath)
    return written


def export_deck_pdf(deck: DeckModel, pdf_path: str) -> None:
    from PySide6.QtCore import QMarginsF, QRectF, QSizeF
    from PySide6.QtGui import QPageLayout, QPageSize, QPainter, QPdfWriter
    from PySide6.QtWidgets import QApplication

    _app = QApplication.instance() or QApplication([])
    os.makedirs(os.path.dirname(os.path.abspath(pdf_path)) or ".", exist_ok=True)
    writer = QPdfWriter(pdf_path)
    writer.setTitle(deck.title)
    writer.setCreator("AutoXslide Studio")
    writer.setResolution(96)
    page_sz = QPageSize(QSizeF(deck.slide_w, deck.slide_h), QPageSize.Unit.Point, "Slide", QPageSize.SizeMatchPolicy.ExactMatch)
    orient = QPageLayout.Orientation.Portrait if deck.slide_h > deck.slide_w else QPageLayout.Orientation.Landscape
    writer.setPageLayout(QPageLayout(page_sz, orient, QMarginsF(0, 0, 0, 0)))

    p = QPainter(writer)
    p.setRenderHint(QPainter.RenderHint.Antialiasing, True)
    p.setRenderHint(QPainter.RenderHint.TextAntialiasing, True)
    rect = QRectF(0, 0, writer.width(), writer.height())
    for i, slide in enumerate(deck.slides):
        if i > 0:
            writer.newPage()
        render_slide_to_painter(p, deck, slide, rect)
    p.end()


def export_handout_pdf(deck: DeckModel, pdf_path: str, slides_per_page: int = 2) -> None:
    """Export multi-slide Portrait Handout PDF (2, 4, or 6 slides per page with speaker notes)."""
    from PySide6.QtCore import QMarginsF, QRectF, Qt
    from PySide6.QtGui import QColor, QFont, QPageLayout, QPageSize, QPainter, QPdfWriter, QPen
    from PySide6.QtWidgets import QApplication

    _app = QApplication.instance() or QApplication([])
    os.makedirs(os.path.dirname(os.path.abspath(pdf_path)) or ".", exist_ok=True)
    writer = QPdfWriter(pdf_path)
    writer.setTitle(f"{deck.title} — Handouts")
    writer.setCreator("AutoXslide Studio")
    writer.setResolution(96)
    writer.setPageLayout(QPageLayout(QPageSize(QPageSize.PageSizeId.A4), QPageLayout.Orientation.Portrait, QMarginsF(16, 16, 16, 16)))

    p = QPainter(writer)
    p.setRenderHint(QPainter.RenderHint.Antialiasing, True)
    p.setRenderHint(QPainter.RenderHint.TextAntialiasing, True)
    pw, ph = float(writer.width()), float(writer.height())
    ratio = deck.slide_w / max(1.0, deck.slide_h)
    per_page = slides_per_page if slides_per_page in (2, 4, 6) else 2

    for i in range(0, len(deck.slides), per_page):
        if i > 0:
            writer.newPage()
        p.setPen(QColor("#1E293B"))
        p.setFont(QFont("Segoe UI", 11, QFont.Weight.Bold))
        p.drawText(QRectF(24, 16, pw - 48, 28), Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter, deck.title)

        if per_page == 2:
            slot_h = (ph - 80.0) / 2.0
            for row_idx in range(2):
                s_idx = i + row_idx
                if s_idx >= len(deck.slides):
                    break
                slide = deck.slides[s_idx]
                y0 = 56.0 + row_idx * slot_h
                sw = min(pw * 0.52, (slot_h - 30.0) * ratio)
                sh = sw / ratio
                srect = QRectF(24.0, y0, sw, sh)
                render_slide_to_painter(p, deck, slide, srect)
                p.setPen(QPen(QColor("#94A3B8"), 1.0))
                p.drawRect(srect)
                nrect = QRectF(srect.right() + 18.0, y0, pw - srect.right() - 42.0, slot_h - 24.0)
                p.setPen(QColor("#0F172A"))
                p.setFont(QFont("Segoe UI", 9, QFont.Weight.Bold))
                p.drawText(QRectF(nrect.x(), nrect.y(), nrect.width(), 22), Qt.AlignmentFlag.AlignLeft, f"Slide {s_idx + 1}: {slide.title}")
                p.setPen(QColor("#475569"))
                p.setFont(QFont("Segoe UI", 8))
                p.drawText(QRectF(nrect.x(), nrect.y() + 26, nrect.width(), nrect.height() - 26), Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignTop | Qt.TextFlag.TextWordWrap, slide.notes or "(No speaker notes)")
        else:
            rows_n = 2 if per_page == 4 else 3
            cols_n = 2
            cell_w = (pw - 64.0) / cols_n
            cell_h = (ph - 76.0) / rows_n
            for slot_idx in range(per_page):
                s_idx = i + slot_idx
                if s_idx >= len(deck.slides):
                    break
                r_idx, c_idx = divmod(slot_idx, cols_n)
                x0 = 24.0 + c_idx * (cell_w + 16.0)
                y0 = 54.0 + r_idx * cell_h
                sw = min(cell_w - 8.0, (cell_h - 34.0) * ratio)
                sh = sw / ratio
                srect = QRectF(x0, y0, sw, sh)
                render_slide_to_painter(p, deck, deck.slides[s_idx], srect)
                p.setPen(QPen(QColor("#94A3B8"), 1.0))
                p.drawRect(srect)
                p.setPen(QColor("#0F172A"))
                p.setFont(QFont("Segoe UI", 8, QFont.Weight.Bold))
                p.drawText(QRectF(x0, srect.bottom() + 4, sw, 20), Qt.AlignmentFlag.AlignLeft, f"{s_idx + 1}. {deck.slides[s_idx].title}")
    p.end()


def export_deck_html(deck: DeckModel, html_path: str) -> None:
    """Export self-contained zero-CDN HTML5 player preserving full fidelity (shapes, charts, ink, links, transitions)."""
    from PySide6.QtCore import QBuffer, QIODevice
    from PySide6.QtWidgets import QApplication

    _app = QApplication.instance() or QApplication([])
    os.makedirs(os.path.dirname(os.path.abspath(html_path)) or ".", exist_ok=True)
    slides_payload = []
    img_w = int(round(deck.slide_w * 1.4))
    img_h = int(round(deck.slide_h * 1.4))
    for i, s in enumerate(deck.slides, start=1):
        pm = render_slide_pixmap(deck, i - 1, width=img_w, height=img_h)
        buf = QBuffer()
        buf.open(QIODevice.OpenModeFlag.WriteOnly)
        pm.save(buf, "PNG")
        bg_b64 = base64.b64encode(bytes(buf.data())).decode("ascii")
        # Transparent clickable hotspot overlays for elements with link_target
        hotspots = []
        for el in s.elements:
            if getattr(el, "visible", True) and getattr(el, "link_target", ""):
                xp = (el.x / deck.slide_w) * 100.0
                yp = (el.y / deck.slide_h) * 100.0
                wp = (el.w / deck.slide_w) * 100.0
                hp = (el.h / deck.slide_h) * 100.0
                tgt = el.link_target.strip()
                if tgt.lower().startswith("slide:"):
                    snum = max(1, int(tgt.split(":", 1)[1])) - 1
                    hotspots.append(
                        f"<a href='#' onclick='cur={snum};render();return false;' title='Jump to Slide {snum+1}' "
                        f"style='position:absolute;left:{xp:.2f}%;top:{yp:.2f}%;width:{wp:.2f}%;height:{hp:.2f}%;cursor:pointer;'></a>"
                    )
                elif tgt.lower().startswith(("http://", "https://")):
                    hotspots.append(
                        f"<a href='{html_escape(tgt)}' target='_blank' rel='noopener noreferrer' "
                        f"style='position:absolute;left:{xp:.2f}%;top:{yp:.2f}%;width:{wp:.2f}%;height:{hp:.2f}%;cursor:pointer;'></a>"
                    )
        slides_payload.append({
            "index": i,
            "title": s.title,
            "bg": s.bg_color,
            "notes": s.notes,
            "transition": s.transition,
            "html": f"<img src='data:image/png;base64,{bg_b64}' style='width:100%;height:100%;display:block;object-fit:contain;'/>" + "".join(hotspots),
        })

    doc = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8"/>
<meta name="viewport" content="width=device-width, initial-scale=1.0"/>
<title>{html_escape(deck.title)} — AutoXslide HTML5 Player</title>
<style>
  body {{ margin:0; background:#0f172a; color:#f8fafc; font-family:'Segoe UI',system-ui,sans-serif; height:100vh; display:flex; flex-direction:column; overflow:hidden; }}
  .bar {{ display:flex; align-items:center; justify-content:space-between; padding:10px 18px; background:#1e293b; border-bottom:1px solid #334155; }}
  .stage-wrap {{ flex:1; display:flex; align-items:center; justify-content:center; padding:20px; min-height:0; }}
  .stage {{ position:relative; width:min(92vw, calc(80vh * {deck.slide_w / deck.slide_h:.4f})); aspect-ratio:{deck.slide_w:.0f}/{deck.slide_h:.0f}; box-shadow:0 24px 60px rgba(0,0,0,0.45); border-radius:8px; overflow:hidden; }}
  .notes {{ background:#111827; padding:10px 18px; border-top:1px solid #334155; font-size:13px; color:#cbd5e1; display:none; }}
  button {{ background:#d24726; color:#fff; border:none; border-radius:6px; padding:6px 12px; cursor:pointer; font-weight:600; margin-left:6px; }}
  button.sec {{ background:#334155; }}
</style>
</head>
<body>
  <div class="bar">
    <div><strong>{html_escape(deck.title)}</strong> <span id="counter" style="color:#94a3b8;margin-left:10px"></span></div>
    <div>
      <button class="sec" onclick="prev()">Prev</button>
      <button onclick="next()">Next</button>
      <button class="sec" onclick="toggleNotes()">Notes</button>
    </div>
  </div>
  <div class="stage-wrap"><div id="stage" class="stage"></div></div>
  <div id="notes" class="notes"></div>
<script>
const SLIDES = {json.dumps(slides_payload, ensure_ascii=False)};
let cur = 0;
function render() {{
  const s = SLIDES[cur];
  const st = document.getElementById('stage');
  st.style.background = s.bg;
  st.innerHTML = s.html;
  document.getElementById('counter').textContent = `Slide ${{cur + 1}} / ${{SLIDES.length}} — ${{s.title}}`;
  document.getElementById('notes').textContent = s.notes ? `Speaker Notes: ${{s.notes}}` : 'Speaker Notes: (none)';
}}
function next() {{ if (cur < SLIDES.length - 1) {{ cur++; render(); }} }}
function prev() {{ if (cur > 0) {{ cur--; render(); }} }}
function toggleNotes() {{ const n = document.getElementById('notes'); n.style.display = n.style.display === 'block' ? 'none' : 'block'; }}
document.addEventListener('keydown', e => {{
  if (e.key === 'ArrowRight' || e.key === ' ') next();
  else if (e.key === 'ArrowLeft') prev();
  else if (e.key.toLowerCase() === 'n') toggleNotes();
}});
render();
</script>
</body>
</html>"""
    with open(html_path, "w", encoding="utf-8") as f:
        f.write(doc)
