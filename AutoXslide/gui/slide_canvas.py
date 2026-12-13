"""
AutoXslide Interactive WYSIWYG Slide Canvas & Scroll Stage.
Supports selection, drag-to-move with smart center snap guides, 8 resize handles,
double-click inline text editing, double-click chart/table edit signal,
optional snap grid overlay, and freehand ink annotation mode.
"""

from __future__ import annotations
import math
from typing import Any, Dict, List, Optional, Tuple

from PySide6.QtCore import QPoint, QPointF, QRectF, Qt, Signal
from PySide6.QtGui import (
    QColor, QFont, QKeyEvent, QMouseEvent, QPainter, QPen,
)
from PySide6.QtWidgets import (
    QMenu, QScrollArea, QSizePolicy, QTextEdit, QWidget,
)

from engine.deck_model import DeckModel, SlideElement, SlideItem, _new_id
from engine.slide_renderer import render_slide_to_painter
from .slide_styles import get_theme_tokens


_HANDLE_DIRS = ("nw", "n", "ne", "e", "se", "s", "sw", "w")


class SlideCanvasWidget(QWidget):
    """Direct-manipulation PowerPoint slide canvas rendered via QPainter."""

    selectionChanged = Signal(str)
    deckMutated = Signal(str)
    elementEditRequested = Signal(str)
    colorSampled = Signal(str, str)  # hex_color, target_field

    def __init__(self, deck: DeckModel, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.deck = deck
        self.theme_id = "obsidian_pro"
        self.zoom_pct: int = 100
        self.fit_mode: bool = True
        self.show_grid: bool = False
        self.show_rulers: bool = False
        self.draw_mode: bool = False
        self.draw_color: str = "#EF4444"
        self.draw_width: float = 3.0
        self.draw_opacity: float = 1.0
        self.format_painter_style: Optional[Dict[str, Any]] = None
        self.eyedropper_target: str = ""  # "" | "fill_color" | "text_color" | "border_color"

        self.selected_ids: List[str] = []
        self._drag_mode: str = ""  # move | resize_<dir> | draw | marquee
        self._drag_start_pt: QPointF = QPointF()
        self._orig_rect: Tuple[float, float, float, float] = (0, 0, 0, 0)
        self._orig_multi_pos: Dict[str, Tuple[float, float]] = {}
        self._orig_group_rects: Dict[str, Tuple[float, float, float, float]] = {}
        self._marquee_rect: Optional[QRectF] = None
        self._undo_pushed_for_drag: bool = False
        self._snap_v: Optional[float] = None
        self._snap_h: Optional[float] = None
        self._cur_ink_pts: List[List[float]] = []

        self._inline_editor: Optional[QTextEdit] = None
        self._inline_el_id: str = ""

        self.setMouseTracking(True)
        self.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
        self.setSizePolicy(QSizePolicy.Policy.Fixed, QSizePolicy.Policy.Fixed)
        self._update_canvas_size()

    @property
    def selected_id(self) -> str:
        return self.selected_ids[-1] if self.selected_ids else ""

    @selected_id.setter
    def selected_id(self, value: str) -> None:
        self.selected_ids = [value] if value else []

    def set_deck(self, deck: DeckModel) -> None:
        self._commit_inline_editor()
        self.deck = deck
        self.selected_id = ""
        self._update_canvas_size()
        self.update()
        self.selectionChanged.emit("")

    def set_theme(self, theme_id: str) -> None:
        self.theme_id = theme_id
        self.update()

    def _slide_rect_px(self, margin: float = 28.0) -> QRectF:
        sw, sh = max(1.0, self.deck.slide_w), max(1.0, self.deck.slide_h)
        scale = max(0.25, self.zoom_pct / 100.0)
        w = sw * scale
        h = sh * scale
        return QRectF(margin, margin, w, h)

    def update_fit_zoom(self, viewport_w: int, viewport_h: int) -> int:
        if not self.fit_mode:
            self._update_canvas_size()
            return self.zoom_pct
        avail_w = max(240, viewport_w - 64)
        avail_h = max(180, viewport_h - 64)
        sx = avail_w / max(1.0, self.deck.slide_w)
        sy = avail_h / max(1.0, self.deck.slide_h)
        pct = int(round(min(sx, sy) * 100.0))
        self.zoom_pct = max(35, min(180, pct))
        self._update_canvas_size()
        self.update()
        return self.zoom_pct

    def set_zoom_pct(self, pct: int, fit: bool = False) -> None:
        self._commit_inline_editor()
        self.fit_mode = fit
        self.zoom_pct = max(35, min(250, int(pct)))
        self._update_canvas_size()
        self.update()

    def _update_canvas_size(self) -> None:
        r = self._slide_rect_px()
        self.setFixedSize(int(round(r.width() + 56)), int(round(r.height() + 56)))

    def _px_to_pt(self, pos: QPointF) -> QPointF:
        r = self._slide_rect_px()
        sx = self.deck.slide_w / max(1.0, r.width())
        sy = self.deck.slide_h / max(1.0, r.height())
        return QPointF((pos.x() - r.x()) * sx, (pos.y() - r.y()) * sy)

    def _pt_to_px_rect(self, el: SlideElement) -> QRectF:
        r = self._slide_rect_px()
        sx = r.width() / max(1.0, self.deck.slide_w)
        sy = r.height() / max(1.0, self.deck.slide_h)
        return QRectF(r.x() + el.x * sx, r.y() + el.y * sy, el.w * sx, el.h * sy)

    def _handle_rects_pt(self, el: SlideElement) -> Dict[str, QRectF]:
        r = self._slide_rect_px()
        scale = r.width() / max(1.0, self.deck.slide_w)
        hs = 8.0 / max(0.4, scale)
        x, y, w, h = el.x, el.y, el.w, el.h
        cx, cy = x + w / 2.0, y + h / 2.0
        pts = {
            "nw": (x, y), "n": (cx, y), "ne": (x + w, y),
            "e": (x + w, cy), "se": (x + w, y + h), "s": (cx, y + h),
            "sw": (x, y + h), "w": (x, cy),
            "rot": (cx, y - max(16.0, hs * 2.2)),
        }
        return {k: QRectF(px - hs / 2.0, py - hs / 2.0, hs, hs) for k, (px, py) in pts.items()}

    def _point_in_el(self, el: SlideElement, pt: QPointF, pad: float = 2.0) -> bool:
        rot = float(getattr(el, "rotation", 0.0) or 0.0)
        px, py = pt.x(), pt.y()
        if abs(rot) > 0.01:
            cx, cy = el.x + el.w / 2.0, el.y + max(12.0, el.h) / 2.0
            rad = math.radians(-rot)
            dx, dy = px - cx, py - cy
            px = cx + dx * math.cos(rad) - dy * math.sin(rad)
            py = cy + dx * math.sin(rad) + dy * math.cos(rad)
        return QRectF(el.x - pad, el.y - pad, el.w + 2 * pad, max(12.0, el.h) + 2 * pad).contains(QPointF(px, py))

    def _hit_element(self, slide: SlideItem, pt: QPointF) -> Optional[SlideElement]:
        for el in reversed(slide.elements):
            if not getattr(el, "visible", True):
                continue
            pad = 6.0 if el.kind == "line" else 2.0
            if self._point_in_el(el, pt, pad=pad):
                return el
        return None

    def paintEvent(self, event) -> None:
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        p.setRenderHint(QPainter.RenderHint.TextAntialiasing, True)
        t = get_theme_tokens(self.theme_id)
        p.fillRect(self.rect(), QColor(t["stage_bg"]))

        slide = self.deck.active_slide
        if slide is None:
            p.end()
            return

        sr = self._slide_rect_px()
        # Subtle card drop shadow
        p.fillRect(sr.translated(4, 6), QColor(0, 0, 0, 48))
        render_slide_to_painter(p, self.deck, slide, sr)

        # Crisp border around slide sheet
        p.setPen(QPen(QColor(t["pane_border"]), 1.2))
        p.setBrush(Qt.BrushStyle.NoBrush)
        p.drawRect(sr)

        # Optional grid overlay
        if self.show_grid:
            sx = sr.width() / max(1.0, self.deck.slide_w)
            sy = sr.height() / max(1.0, self.deck.slide_h)
            grid_pen = QPen(QColor(148, 163, 184, 70), 0.8, Qt.PenStyle.DotLine)
            p.setPen(grid_pen)
            step = 40.0
            gx = step
            while gx < self.deck.slide_w:
                px = sr.x() + gx * sx
                p.drawLine(QPointF(px, sr.top()), QPointF(px, sr.bottom()))
                gx += step
            gy = step
            while gy < self.deck.slide_h:
                py = sr.y() + gy * sy
                p.drawLine(QPointF(sr.left(), py), QPointF(sr.right(), py))
                gy += step

        # Live freehand stroke preview
        if self._drag_mode == "draw" and len(self._cur_ink_pts) >= 2:
            sx = sr.width() / max(1.0, self.deck.slide_w)
            sy = sr.height() / max(1.0, self.deck.slide_h)
            col = QColor(self.draw_color)
            col.setAlphaF(max(0.15, min(1.0, self.draw_opacity)))
            pen = QPen(col, self.draw_width * sx, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap)
            p.setPen(pen)
            for i in range(len(self._cur_ink_pts) - 1):
                p.drawLine(
                    QPointF(sr.x() + self._cur_ink_pts[i][0] * sx, sr.y() + self._cur_ink_pts[i][1] * sy),
                    QPointF(sr.x() + self._cur_ink_pts[i + 1][0] * sx, sr.y() + self._cur_ink_pts[i + 1][1] * sy),
                )

        # Optional point rulers along stage edges
        if self.show_rulers:
            sx = sr.width() / max(1.0, self.deck.slide_w)
            sy = sr.height() / max(1.0, self.deck.slide_h)
            rpen = QPen(QColor(t["pane_muted"]), 0.9)
            p.setPen(rpen)
            p.setFont(QFont("Segoe UI", 7))
            for xpt in range(0, int(self.deck.slide_w) + 1, 60):
                px = sr.x() + xpt * sx
                p.drawLine(QPointF(px, max(4.0, sr.top() - 8.0)), QPointF(px, sr.top()))
                if xpt % 120 == 0:
                    p.drawText(QRectF(px - 14.0, max(0.0, sr.top() - 20.0), 28.0, 12.0), Qt.AlignmentFlag.AlignCenter, str(xpt))
            for ypt in range(0, int(self.deck.slide_h) + 1, 60):
                py = sr.y() + ypt * sy
                p.drawLine(QPointF(max(4.0, sr.left() - 8.0), py), QPointF(sr.left(), py))
                if ypt % 120 == 0:
                    p.drawText(QRectF(0.0, py - 6.0, max(16.0, sr.left() - 10.0), 12.0), Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter, str(ypt))

        # Selection boxes + 8 resize handles on primary selected element
        accent = QColor(t["accent"])
        for sid in self.selected_ids:
            s_el = slide.get_element(sid)
            if s_el is None:
                continue
            px_rect = self._pt_to_px_rect(s_el)
            p.setPen(QPen(accent, 1.8 if sid == self.selected_id else 1.2, Qt.PenStyle.DashLine if getattr(s_el, "locked", False) else Qt.PenStyle.SolidLine))
            p.setBrush(Qt.BrushStyle.NoBrush)
            p.drawRect(px_rect)

        sel = slide.get_element(self.selected_id) if self.selected_id else None
        if sel is not None and not getattr(sel, "locked", False):
            sx = sr.width() / max(1.0, self.deck.slide_w)
            sy = sr.height() / max(1.0, self.deck.slide_h)
            hrects = self._handle_rects_pt(sel)
            # Stem connecting top-center resize handle to rotation circle
            if "n" in hrects and "rot" in hrects:
                n_c = hrects["n"].center()
                r_c = hrects["rot"].center()
                p.setPen(QPen(accent, 1.2))
                p.drawLine(
                    QPointF(sr.x() + n_c.x() * sx, sr.y() + n_c.y() * sy),
                    QPointF(sr.x() + r_c.x() * sx, sr.y() + r_c.y() * sy),
                )
            for hkey, hrect_pt in hrects.items():
                hpx = QRectF(sr.x() + hrect_pt.x() * sx, sr.y() + hrect_pt.y() * sy, hrect_pt.width() * sx, hrect_pt.height() * sy)
                if hkey == "rot":
                    p.setBrush(accent)
                    p.setPen(QPen(QColor("#FFFFFF"), 1.3))
                    p.drawEllipse(hpx.adjusted(-1.0, -1.0, 1.0, 1.0))
                else:
                    p.fillRect(hpx, QColor("#FFFFFF"))
                    p.setPen(QPen(accent, 1.4))
                    p.drawRect(hpx)

        # Marquee rubber-band rectangle
        if self._drag_mode == "marquee" and self._marquee_rect is not None:
            sx = sr.width() / max(1.0, self.deck.slide_w)
            sy = sr.height() / max(1.0, self.deck.slide_h)
            mr = QRectF(
                sr.x() + self._marquee_rect.x() * sx,
                sr.y() + self._marquee_rect.y() * sy,
                self._marquee_rect.width() * sx,
                self._marquee_rect.height() * sy,
            )
            mc = QColor(t["accent"])
            mc.setAlpha(45)
            p.fillRect(mr, mc)
            p.setPen(QPen(accent, 1.2, Qt.PenStyle.DashLine))
            p.drawRect(mr)

        # Smart center snap guides
        sx = sr.width() / max(1.0, self.deck.slide_w)
        sy = sr.height() / max(1.0, self.deck.slide_h)
        if self._snap_v is not None:
            px = sr.x() + self._snap_v * sx
            p.setPen(QPen(QColor(t["accent"]), 1.2, Qt.PenStyle.DashLine))
            p.drawLine(QPointF(px, sr.top()), QPointF(px, sr.bottom()))
        if self._snap_h is not None:
            py = sr.y() + self._snap_h * sy
            p.setPen(QPen(QColor(t["accent"]), 1.2, Qt.PenStyle.DashLine))
            p.drawLine(QPointF(sr.left(), py), QPointF(sr.right(), py))

        p.end()

    def mousePressEvent(self, event: QMouseEvent) -> None:
        self._commit_inline_editor()
        slide = self.deck.active_slide
        if slide is None:
            return
        pt = self._px_to_pt(event.position())

        if event.button() == Qt.MouseButton.LeftButton and self.eyedropper_target:
            pos_px = event.position().toPoint()
            sampled_pm = self.grab(QRectF(pos_px.x(), pos_px.y(), 1, 1).toRect())
            hex_c = sampled_pm.toImage().pixelColor(0, 0).name().upper()
            tgt = self.eyedropper_target
            self.eyedropper_target = ""
            self.setCursor(Qt.CursorShape.ArrowCursor)
            self.colorSampled.emit(hex_c, tgt)
            return

        if event.button() == Qt.MouseButton.LeftButton and self.draw_mode:
            if 0 <= pt.x() <= self.deck.slide_w and 0 <= pt.y() <= self.deck.slide_h:
                self._drag_mode = "draw"
                self._cur_ink_pts = [[round(pt.x(), 2), round(pt.y(), 2)]]
                self.update()
            return

        if event.button() == Qt.MouseButton.RightButton:
            hit = self._hit_element(slide, pt)
            if hit is not None:
                if hit.id not in self.selected_ids:
                    self.selected_id = hit.id
                self.selectionChanged.emit(self.selected_id)
                self.update()
                self._open_context_menu(event.globalPosition().toPoint(), hit)
            return

        if event.button() != Qt.MouseButton.LeftButton:
            return

        sel = slide.get_element(self.selected_id) if self.selected_id else None
        if sel is not None and not getattr(sel, "locked", False):
            for hdir, hrect in self._handle_rects_pt(sel).items():
                if hrect.adjusted(-4, -4, 4, 4).contains(pt):
                    self._drag_mode = "rotate" if hdir == "rot" else f"resize_{hdir}"
                    self._drag_start_pt = pt
                    self._orig_rect = (sel.x, sel.y, sel.w, sel.h)
                    group_targets = (
                        [e for e in slide.elements if sel.group_id and e.group_id == sel.group_id and not getattr(e, "locked", False)]
                        if getattr(sel, "group_id", "")
                        else [sel]
                    )
                    self._orig_group_rects = {e.id: (e.x, e.y, e.w, e.h) for e in group_targets}
                    self._undo_pushed_for_drag = False
                    return

        hit = self._hit_element(slide, pt)
        shift_held = bool(event.modifiers() & Qt.KeyboardModifier.ShiftModifier)
        if hit is not None:
            if self.format_painter_style is not None:
                self.deck.push_undo()
                for k, v in self.format_painter_style.items():
                    if hasattr(hit, k):
                        setattr(hit, k, v)
                self.format_painter_style = None
                self.deck.is_dirty = True
                self.selected_id = hit.id
                self.selectionChanged.emit(hit.id)
                self.deckMutated.emit("format_painter")
                self.update()
                return

            grp_ids = [e.id for e in slide.elements if hit.group_id and e.group_id == hit.group_id] or [hit.id]
            if shift_held:
                for gid in grp_ids:
                    if gid in self.selected_ids:
                        self.selected_ids.remove(gid)
                    else:
                        self.selected_ids.append(gid)
            elif hit.id not in self.selected_ids:
                self.selected_ids = list(grp_ids)

            if not getattr(hit, "locked", False):
                self._drag_mode = "move"
                self._drag_start_pt = pt
                self._orig_rect = (hit.x, hit.y, hit.w, hit.h)
                self._orig_multi_pos = {
                    e.id: (e.x, e.y) for e in slide.elements if e.id in self.selected_ids and not getattr(e, "locked", False)
                }
                self._undo_pushed_for_drag = False
            else:
                self._drag_mode = ""
        else:
            self.format_painter_style = None
            if not shift_held:
                self.selected_ids = []
            self._drag_mode = "marquee"
            self._drag_start_pt = pt
            self._marquee_rect = QRectF(pt, pt)
        self.selectionChanged.emit(self.selected_id)
        self.update()

    def mouseMoveEvent(self, event: QMouseEvent) -> None:
        slide = self.deck.active_slide
        if slide is None:
            return
        pt = self._px_to_pt(event.position())

        if self._drag_mode == "draw":
            cx = max(0.0, min(self.deck.slide_w, pt.x()))
            cy = max(0.0, min(self.deck.slide_h, pt.y()))
            self._cur_ink_pts.append([round(cx, 2), round(cy, 2)])
            self.update()
            return

        if self._drag_mode == "marquee":
            self._marquee_rect = QRectF(self._drag_start_pt, pt).normalized()
            self.update()
            return

        sel = slide.get_element(self.selected_id) if self.selected_id else None
        if not self._drag_mode and sel is not None:
            if self.eyedropper_target:
                self.setCursor(Qt.CursorShape.CrossCursor)
                return
            cursor = Qt.CursorShape.ArrowCursor
            for hdir, hrect in self._handle_rects_pt(sel).items():
                if not getattr(sel, "locked", False) and hrect.adjusted(-4, -4, 4, 4).contains(pt):
                    cursor = {
                        "nw": Qt.CursorShape.SizeFDiagCursor, "se": Qt.CursorShape.SizeFDiagCursor,
                        "ne": Qt.CursorShape.SizeBDiagCursor, "sw": Qt.CursorShape.SizeBDiagCursor,
                        "n": Qt.CursorShape.SizeVerCursor, "s": Qt.CursorShape.SizeVerCursor,
                        "e": Qt.CursorShape.SizeHorCursor, "w": Qt.CursorShape.SizeHorCursor,
                        "rot": Qt.CursorShape.PointingHandCursor,
                    }.get(hdir, Qt.CursorShape.ArrowCursor)
                    break
            else:
                if self._hit_element(slide, pt) is not None:
                    cursor = Qt.CursorShape.SizeAllCursor
            self.setCursor(cursor)
            return

        if sel is None or not self._drag_mode:
            self.setCursor(Qt.CursorShape.CrossCursor if (self.draw_mode or self.eyedropper_target) else Qt.CursorShape.ArrowCursor)
            return

        dx = pt.x() - self._drag_start_pt.x()
        dy = pt.y() - self._drag_start_pt.y()
        if abs(dx) < 0.8 and abs(dy) < 0.8:
            return

        if not self._undo_pushed_for_drag:
            self.deck.push_undo()
            self._undo_pushed_for_drag = True

        ox, oy, ow, oh = self._orig_rect
        self._snap_v = None
        self._snap_h = None

        if self._drag_mode == "rotate":
            cx, cy = ox + ow / 2.0, oy + oh / 2.0
            deg = (math.degrees(math.atan2(pt.y() - cy, pt.x() - cx)) + 90.0) % 360.0
            if event.modifiers() & Qt.KeyboardModifier.ShiftModifier:
                deg = round(deg / 15.0) * 15.0
            sel.rotation = round(deg, 1) % 360.0
        elif self._drag_mode == "move":
            nx, ny = ox + dx, oy + dy
            mid_x = self.deck.slide_w / 2.0
            mid_y = self.deck.slide_h / 2.0
            if len(self._orig_multi_pos) <= 1:
                x_targets = [mid_x]
                y_targets = [mid_y]
                for sib in slide.elements:
                    if sib.id == sel.id or not getattr(sib, "visible", True) or sib.role == "accent_bar":
                        continue
                    x_targets.extend([sib.x, sib.x + sib.w / 2.0, sib.x + sib.w])
                    y_targets.extend([sib.y, sib.y + sib.h / 2.0, sib.y + sib.h])
                best_dx_snap, best_vx = 6.0, None
                for cand_x in (nx, nx + ow / 2.0, nx + ow):
                    for tx in x_targets:
                        diff = abs(cand_x - tx)
                        if diff < best_dx_snap:
                            best_dx_snap = diff
                            best_vx = (tx, tx - cand_x)
                if best_vx is not None:
                    nx += best_vx[1]
                    self._snap_v = best_vx[0]
                best_dy_snap, best_hy = 6.0, None
                for cand_y in (ny, ny + oh / 2.0, ny + oh):
                    for ty in y_targets:
                        diff = abs(cand_y - ty)
                        if diff < best_dy_snap:
                            best_dy_snap = diff
                            best_hy = (ty, ty - cand_y)
                if best_hy is not None:
                    ny += best_hy[1]
                    self._snap_h = best_hy[0]
            eff_dx = nx - ox
            eff_dy = ny - oy
            for eid, (ex0, ey0) in self._orig_multi_pos.items():
                mel = slide.get_element(eid)
                if mel is not None:
                    mel.x = round(ex0 + eff_dx, 1)
                    mel.y = round(ey0 + eff_dy, 1)
        elif self._drag_mode.startswith("resize_"):
            d = self._drag_mode[len("resize_"):]
            nx, ny, nw, nh = ox, oy, ow, oh
            if "w" in d:
                nw = max(20.0, ow - dx)
                nx = ox + (ow - nw)
            if "e" in d:
                nw = max(20.0, ow + dx)
            if "n" in d:
                nh = max(14.0, oh - dy)
                ny = oy + (oh - nh)
            if "s" in d:
                nh = max(14.0, oh + dy)
            sel.x, sel.y, sel.w, sel.h = round(nx, 1), round(ny, 1), round(nw, 1), round(nh, 1)
            if len(self._orig_group_rects) > 1 and ow > 0 and oh > 0:
                sx_ratio = nw / ow
                sy_ratio = nh / oh
                for eid, (gx0, gy0, gw0, gh0) in self._orig_group_rects.items():
                    if eid == sel.id:
                        continue
                    gel = slide.get_element(eid)
                    if gel is not None:
                        gel.x = round(nx + (gx0 - ox) * sx_ratio, 1)
                        gel.y = round(ny + (gy0 - oy) * sy_ratio, 1)
                        gel.w = round(max(12.0, gw0 * sx_ratio), 1)
                        gel.h = round(max(8.0, gh0 * sy_ratio), 1)

        self.deck.is_dirty = True
        self.update()

    def mouseReleaseEvent(self, event: QMouseEvent) -> None:
        slide = self.deck.active_slide
        if self._drag_mode == "marquee" and slide is not None and self._marquee_rect is not None:
            r = self._marquee_rect
            if r.width() > 4.0 or r.height() > 4.0:
                hits = [
                    e.id for e in slide.elements
                    if getattr(e, "visible", True) and e.role != "accent_bar" and r.intersects(QRectF(e.x, e.y, e.w, e.h))
                ]
                grp_set = {e.group_id for e in slide.elements if e.id in hits and getattr(e, "group_id", "")}
                if grp_set:
                    for e in slide.elements:
                        if getattr(e, "visible", True) and e.group_id in grp_set and e.id not in hits:
                            hits.append(e.id)
                self.selected_ids = hits
                self.selectionChanged.emit(self.selected_id)
        elif self._drag_mode == "draw" and slide is not None and len(self._cur_ink_pts) >= 2:
            self.deck.push_undo()
            slide.ink_strokes.append({
                "color": self.draw_color,
                "width": self.draw_width,
                "opacity": self.draw_opacity,
                "points": self._cur_ink_pts,
            })
            self.deck.is_dirty = True
            self.deckMutated.emit("ink")
        elif self._undo_pushed_for_drag:
            self.deckMutated.emit("geometry")
        self._cur_ink_pts = []
        self._marquee_rect = None
        self._orig_multi_pos = {}
        self._orig_group_rects = {}
        self._drag_mode = ""
        self._snap_v = None
        self._snap_h = None
        self._undo_pushed_for_drag = False
        self.update()

    def mouseDoubleClickEvent(self, event: QMouseEvent) -> None:
        if self.draw_mode:
            return
        slide = self.deck.active_slide
        if slide is None:
            return
        pt = self._px_to_pt(event.position())
        hit = self._hit_element(slide, pt)
        if hit is None:
            return
        self.selected_id = hit.id
        self.selectionChanged.emit(hit.id)
        if getattr(hit, "locked", False):
            return
        if hit.kind == "table" or hit.kind.startswith("chart_") or hit.kind == "image":
            self.elementEditRequested.emit(hit.id)
        else:
            self._open_inline_editor(hit)

    def _open_inline_editor(self, el: SlideElement) -> None:
        self._commit_inline_editor()
        px_rect = self._pt_to_px_rect(el)
        ed = QTextEdit(self)
        ed.setGeometry(px_rect.toRect())
        ed.setPlainText(el.text)
        scale = self._slide_rect_px().width() / max(1.0, self.deck.slide_w)
        font = QFont(el.font_family or "Segoe UI", max(8, int(round((el.font_size or 16) * scale))))
        font.setBold(el.bold)
        font.setItalic(el.italic)
        ed.setFont(font)
        t = get_theme_tokens(self.theme_id)
        bg = el.fill_color if el.fill_color.lower() != "transparent" else (self.deck.active_slide.bg_color if self.deck.active_slide else "#FFFFFF")
        ed.setStyleSheet(f"QTextEdit {{ background: {bg}; color: {el.text_color}; border: 2px solid {t['accent']}; border-radius: 4px; padding: 4px; }}")
        ed.show()
        ed.setFocus()
        self._inline_editor = ed
        self._inline_el_id = el.id

    def _commit_inline_editor(self) -> None:
        if self._inline_editor is None:
            return
        ed = self._inline_editor
        el_id = self._inline_el_id
        self._inline_editor = None
        self._inline_el_id = ""
        new_txt = ed.toPlainText()
        ed.deleteLater()
        slide = self.deck.active_slide
        if slide is None:
            return
        el = slide.get_element(el_id)
        if el is not None and el.text != new_txt:
            self.deck.push_undo()
            el.text = new_txt
            if el.role == "title" and new_txt.strip():
                slide.title = new_txt.strip().splitlines()[0][:80]
            self.deck.is_dirty = True
            self.deckMutated.emit("text")
        self.update()

    def keyPressEvent(self, event: QKeyEvent) -> None:
        if self._inline_editor is not None:
            if event.key() == Qt.Key.Key_Escape:
                self._inline_editor.deleteLater()
                self._inline_editor = None
                self._inline_el_id = ""
                return
            super().keyPressEvent(event)
            return

        slide = self.deck.active_slide
        if slide is None or not self.selected_ids:
            super().keyPressEvent(event)
            return

        movable = [
            e for e in slide.elements
            if e.id in self.selected_ids and not getattr(e, "locked", False)
        ]
        if not movable:
            super().keyPressEvent(event)
            return

        step = 5.0 if (event.modifiers() & Qt.KeyboardModifier.ShiftModifier) else 1.5
        if event.key() in (Qt.Key.Key_Delete, Qt.Key.Key_Backspace):
            del_ids = {e.id for e in movable}
            self.deck.push_undo()
            slide.elements = [e for e in slide.elements if e.id not in del_ids]
            self.selected_ids = [eid for eid in self.selected_ids if eid not in del_ids]
            self.deck.is_dirty = True
            self.selectionChanged.emit(self.selected_id)
            self.deckMutated.emit("delete")
            self.update()
        elif event.key() in (Qt.Key.Key_Left, Qt.Key.Key_Right, Qt.Key.Key_Up, Qt.Key.Key_Down):
            dx = -step if event.key() == Qt.Key.Key_Left else (step if event.key() == Qt.Key.Key_Right else 0.0)
            dy = -step if event.key() == Qt.Key.Key_Up else (step if event.key() == Qt.Key.Key_Down else 0.0)
            self.deck.push_undo()
            for mel in movable:
                mel.x = round(mel.x + dx, 1)
                mel.y = round(mel.y + dy, 1)
            self.deck.is_dirty = True
            self.deckMutated.emit("nudge")
            self.update()
        else:
            super().keyPressEvent(event)

    def _open_context_menu(self, global_pos: QPoint, el: SlideElement) -> None:
        is_locked = bool(getattr(el, "locked", False))
        menu = QMenu(self)
        act_edit = menu.addAction("Edit Text / Data")
        act_edit.setEnabled(not is_locked)
        act_lock = menu.addAction("Unlock Element" if is_locked else "Lock Element")
        menu.addSeparator()
        act_front = menu.addAction("Bring to Front")
        act_back = menu.addAction("Send to Back")
        act_center = menu.addAction("Center Horizontally")
        menu.addSeparator()
        act_dup = menu.addAction("Duplicate Element")
        act_del = menu.addAction("Delete Element")
        for a in (act_front, act_back, act_center, act_del):
            a.setEnabled(not is_locked)
        chosen = menu.exec(global_pos)
        if not chosen:
            return
        slide = self.deck.active_slide
        if slide is None:
            return
        idx = self.deck.active_slide_idx
        if chosen == act_lock:
            self.deck.push_undo()
            el.locked = not is_locked
            self.deck.is_dirty = True
            self.selectionChanged.emit(el.id)
            self.deckMutated.emit("lock")
        elif chosen == act_edit and not is_locked:
            if el.kind == "table" or el.kind.startswith("chart_") or el.kind == "image":
                self.elementEditRequested.emit(el.id)
            else:
                self._open_inline_editor(el)
        elif chosen == act_front and not is_locked:
            if self.deck.z_order_element(idx, el.id, "front"):
                self.deckMutated.emit("zorder")
        elif chosen == act_back and not is_locked:
            if self.deck.z_order_element(idx, el.id, "back"):
                self.deckMutated.emit("zorder")
        elif chosen == act_center and not is_locked:
            if self.deck.align_elements(idx, [el.id], "center_h"):
                self.deckMutated.emit("align")
        elif chosen == act_dup:
            self.deck.push_undo()
            cloned = SlideElement.from_dict(el.to_dict())
            cloned.id = _new_id("el")
            cloned.group_id = ""
            cloned.locked = False
            cloned.x += 20.0
            cloned.y += 20.0
            slide.elements.append(cloned)
            self.selected_id = cloned.id
            self.deck.is_dirty = True
            self.selectionChanged.emit(cloned.id)
            self.deckMutated.emit("duplicate")
        elif chosen == act_del and not is_locked:
            self.deck.push_undo()
            slide.elements = [e for e in slide.elements if e.id != el.id]
            self.selected_id = ""
            self.deck.is_dirty = True
            self.selectionChanged.emit("")
            self.deckMutated.emit("delete")
        self.update()


class SlideStageContainer(QScrollArea):
    """Scrollable viewport container keeping the slide canvas centered and responsive."""

    zoomAutoUpdated = Signal(int)

    def __init__(self, deck: DeckModel, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.canvas = SlideCanvasWidget(deck)
        self.setWidget(self.canvas)
        self.setWidgetResizable(False)
        self.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.setFrameShape(QScrollArea.Shape.NoFrame)

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        if self.canvas.fit_mode:
            pct = self.canvas.update_fit_zoom(self.viewport().width(), self.viewport().height())
            self.zoomAutoUpdated.emit(pct)

    def apply_theme(self, theme_id: str) -> None:
        t = get_theme_tokens(theme_id)
        self.setStyleSheet(f"QScrollArea {{ background: {t['stage_bg']}; border: none; }}")
        self.canvas.set_theme(theme_id)
