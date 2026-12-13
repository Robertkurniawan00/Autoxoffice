"""
AutoXword Visual Asset Generator:
Renders crisp Chart (Bar / Line / Pie), SmartArt (Process / Pyramid / Matrix),
and Word Shapes (Process Arrow / KPI Card / Banner) to high-DPI transparent PNG base64
so they embed cleanly inside Paper Canvas, OOXML .docx, Vector PDF, and HTML5.
"""

from __future__ import annotations
import base64
from typing import List, Optional

from PySide6.QtCore import QBuffer, QIODevice, QPointF, QRectF, Qt
from PySide6.QtGui import QColor, QFont, QPainter, QPen, QPixmap, QPolygonF
from PySide6.QtWidgets import QApplication


def _pm_to_b64(pm: QPixmap) -> str:
    buf = QBuffer()
    buf.open(QIODevice.OpenModeFlag.WriteOnly)
    pm.save(buf, "PNG")
    return base64.b64encode(bytes(buf.data())).decode("ascii")


def render_chart_png_b64(
    kind: str,
    title: str,
    labels: List[str],
    values: List[float],
    palette: Optional[List[str]] = None,
) -> str:
    _app = QApplication.instance() or QApplication([])
    w, h = 560, 300
    pm = QPixmap(w, h)
    pm.fill(QColor("#FFFFFF"))
    p = QPainter(pm)
    p.setRenderHint(QPainter.RenderHint.Antialiasing, True)

    colors = [QColor(c) for c in (palette or ["#185ABD", "#2563EB", "#10B981", "#F59E0B", "#EF4444"])]
    p.setPen(QPen(QColor("#CBD5E1"), 1.2))
    p.drawRoundedRect(2, 2, w - 4, h - 4, 8, 8)

    p.setPen(QColor("#0F172A"))
    p.setFont(QFont("Segoe UI", 12, QFont.Weight.Bold))
    p.drawText(QRectF(16, 10, w - 32, 26), Qt.AlignmentFlag.AlignCenter, title or "Executive Chart")

    vals = [max(0.0, float(v)) for v in values] or [25.0, 50.0, 75.0, 90.0]
    lbls = labels[:len(vals)] if len(labels) >= len(vals) else [f"Cat {i + 1}" for i in range(len(vals))]
    max_v = max(vals) or 1.0

    if kind == "pie":
        tot = sum(vals) or 1.0
        cx, cy, r = 170, 165, 92
        rect = QRectF(cx - r, cy - r, r * 2, r * 2)
        ang = 90.0 * 16.0
        for i, v in enumerate(vals):
            span = (v / tot) * 360.0 * 16.0
            p.setBrush(colors[i % len(colors)])
            p.setPen(QPen(QColor("#FFFFFF"), 2))
            p.drawPie(rect, int(round(ang)), int(round(span)))
            ang += span
        # Legend right
        for i, (lb, v) in enumerate(zip(lbls, vals)):
            ly = 75 + i * 28
            p.fillRect(300, ly, 14, 14, colors[i % len(colors)])
            p.setPen(QColor("#1E293B"))
            p.setFont(QFont("Segoe UI", 9))
            p.drawText(322, ly + 11, f"{lb}: {v:g} ({v / tot * 100:.1f}%)")
    else:
        plot = QRectF(56, 48, w - 84, h - 94)
        p.setPen(QPen(QColor("#E2E8F0"), 1))
        for g in range(5):
            gy = plot.bottom() - (plot.height() * g / 4.0)
            p.drawLine(QPointF(plot.left(), gy), QPointF(plot.right(), gy))
        n = len(vals)
        pts: List[QPointF] = []
        slot_w = plot.width() / max(1, n)
        for i, v in enumerate(vals):
            bar_h = (v / max_v) * plot.height()
            bx = plot.left() + i * slot_w + slot_w * 0.22
            bw = max(16.0, slot_w * 0.56)
            by = plot.bottom() - bar_h
            pts.append(QPointF(plot.left() + (i + 0.5) * slot_w, by))
            if kind == "bar":
                p.setBrush(colors[i % len(colors)])
                p.setPen(Qt.PenStyle.NoPen)
                p.drawRoundedRect(QRectF(bx, by, bw, bar_h), 4, 4)
            p.setPen(QColor("#475569"))
            p.setFont(QFont("Segoe UI", 8))
            p.drawText(QRectF(plot.left() + i * slot_w, plot.bottom() + 4, slot_w, 20), Qt.AlignmentFlag.AlignCenter, lbls[i])
            p.drawText(QRectF(plot.left() + i * slot_w, max(36.0, by - 18), slot_w, 16), Qt.AlignmentFlag.AlignCenter, f"{v:g}")
        if kind == "line" and pts:
            p.setPen(QPen(colors[0], 3))
            for i in range(1, len(pts)):
                p.drawLine(pts[i - 1], pts[i])
            for pt in pts:
                p.setBrush(QColor("#FFFFFF"))
                p.setPen(QPen(colors[0], 2.5))
                p.drawEllipse(pt, 4.5, 4.5)
    p.end()
    return _pm_to_b64(pm)


def render_smartart_png_b64(kind: str, accent_hex: str = "#185ABD") -> str:
    _app = QApplication.instance() or QApplication([])
    w, h = 560, 210
    pm = QPixmap(w, h)
    pm.fill(QColor("#FFFFFF"))
    p = QPainter(pm)
    p.setRenderHint(QPainter.RenderHint.Antialiasing, True)
    c_main = QColor(accent_hex)
    c_soft = QColor("#EFF6FF")

    if kind == "pyramid":
        tiers = ["Strategic Vision", "Operational Pillars", "Execution Metrics"]
        cols = [c_main, QColor("#2563EB"), QColor("#3B82F6")]
        for i, txt in enumerate(tiers):
            top_w = 120 + i * 95
            bot_w = 120 + (i + 1) * 95
            y0 = 18 + i * 56
            y1 = y0 + 50
            cx = w / 2.0
            poly = QPolygonF([
                QPointF(cx - top_w / 2.0, y0), QPointF(cx + top_w / 2.0, y0),
                QPointF(cx + bot_w / 2.0, y1), QPointF(cx - bot_w / 2.0, y1),
            ])
            p.setBrush(cols[i])
            p.setPen(QPen(QColor("#FFFFFF"), 2))
            p.drawPolygon(poly)
            p.setPen(QColor("#FFFFFF"))
            p.setFont(QFont("Segoe UI", 10, QFont.Weight.Bold))
            p.drawText(QRectF(cx - bot_w / 2.0, y0, bot_w, 50), Qt.AlignmentFlag.AlignCenter, txt)
    elif kind == "matrix":
        quads = [("1. Strengths", "#185ABD"), ("2. Opportunities", "#10B981"), ("3. Risks", "#F59E0B"), ("4. Mitigations", "#6366F1")]
        bw, bh = 250, 82
        for i, (lbl, col) in enumerate(quads):
            rx = 22 + (i % 2) * (bw + 16)
            ry = 18 + (i // 2) * (bh + 12)
            p.setBrush(c_soft)
            p.setPen(QPen(QColor(col), 2))
            p.drawRoundedRect(QRectF(rx, ry, bw, bh), 8, 8)
            p.setPen(QColor(col))
            p.setFont(QFont("Segoe UI", 10, QFont.Weight.Bold))
            p.drawText(QRectF(rx + 12, ry + 10, bw - 24, bh - 20), Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignTop, lbl)
    else:  # process_3
        steps = ["Phase 1\nDiscover & Scope", "Phase 2\nBuild & Audit", "Phase 3\nLaunch & Scale"]
        bw = 150
        for i, st in enumerate(steps):
            rx = 22 + i * 182
            p.setBrush(c_main if i == 2 else c_soft)
            p.setPen(QPen(c_main, 2))
            p.drawRoundedRect(QRectF(rx, 50, bw, 100), 10, 10)
            p.setPen(QColor("#FFFFFF") if i == 2 else QColor("#0F172A"))
            p.setFont(QFont("Segoe UI", 10, QFont.Weight.Bold))
            p.drawText(QRectF(rx + 8, 50, bw - 16, 100), Qt.AlignmentFlag.AlignCenter, st)
            if i < 2:
                ax = rx + bw + 6
                p.setPen(QPen(c_main, 2.5))
                p.drawLine(ax, 100, ax + 18, 100)
                p.drawLine(ax + 12, 94, ax + 18, 100)
                p.drawLine(ax + 12, 106, ax + 18, 100)
    p.end()
    return _pm_to_b64(pm)


def render_shape_png_b64(shape_kind: str, label: str, fill_hex: str = "#185ABD") -> str:
    _app = QApplication.instance() or QApplication([])
    w, h = 280, 96
    pm = QPixmap(w, h)
    pm.fill(Qt.GlobalColor.transparent)
    p = QPainter(pm)
    p.setRenderHint(QPainter.RenderHint.Antialiasing, True)
    c = QColor(fill_hex)
    p.setBrush(c)
    p.setPen(QPen(c.darker(120), 2))
    if shape_kind == "arrow":
        poly = QPolygonF([
            QPointF(8, 28), QPointF(204, 28), QPointF(204, 10),
            QPointF(272, 48), QPointF(204, 86), QPointF(204, 68), QPointF(8, 68),
        ])
        p.drawPolygon(poly)
    elif shape_kind == "badge":
        p.drawRoundedRect(8, 16, w - 16, h - 32, 30, 30)
    else:
        p.drawRoundedRect(8, 10, w - 16, h - 20, 12, 12)
    p.setPen(QColor("#FFFFFF"))
    p.setFont(QFont("Segoe UI", 11, QFont.Weight.Bold))
    p.drawText(QRectF(14, 10, w - 44 if shape_kind == "arrow" else w - 28, h - 20), Qt.AlignmentFlag.AlignCenter, label or "Milestone")
    p.end()
    return _pm_to_b64(pm)
