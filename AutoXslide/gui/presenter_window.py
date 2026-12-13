"""
AutoXslide Fullscreen Slide Show Window & Presenter View Console.
Supports transitions (fade, slide_left, slide_right, zoom, wipe),
laser pointer cursor, live presentation ink overlay, B/W screen blackout,
keyboard navigation, and synchronized Presenter Console (Current + Next + Timer + Notes).
"""

from __future__ import annotations
import math
from typing import Dict, List, Optional

from PySide6.QtCore import QPointF, QRectF, Qt, QTimer, QUrl, Signal
from PySide6.QtGui import QColor, QDesktopServices, QKeyEvent, QMouseEvent, QPainter, QPen, QPixmap
from PySide6.QtWidgets import (
    QDialog, QHBoxLayout, QLabel, QPlainTextEdit, QPushButton,
    QVBoxLayout, QWidget,
)

from engine.deck_model import DeckModel
from engine.slide_renderer import render_slide_pixmap, render_slide_to_painter


class SlideShowWindow(QWidget):
    """Fullscreen presentation stage with transition animation, laser dot & ink overlay."""

    slideChanged = Signal(int)
    closed = Signal()

    def __init__(
        self,
        deck: DeckModel,
        start_idx: int = 0,
        loop_mode: bool = False,
        rehearse_mode: bool = False,
        parent: Optional[QWidget] = None,
    ):
        super().__init__(parent)
        self.deck = deck
        self.loop_mode = loop_mode
        self.rehearse_mode = rehearse_mode
        self.visible_indices = [i for i, s in enumerate(deck.slides) if not s.hidden] or list(range(len(deck.slides)))
        self.pos_in_visible = 0
        for vi, s_idx in enumerate(self.visible_indices):
            if s_idx >= start_idx:
                self.pos_in_visible = vi
                break

        self.screen_mask: str = ""  # "" | "black" | "white"
        self.laser_mode: bool = False
        self.ink_mode: bool = False
        self.laser_pos: Optional[QPointF] = None
        self.live_ink: List[List[QPointF]] = []
        self._cur_stroke: List[QPointF] = []

        self._anim_progress: float = 1.0
        self._prev_pm: Optional[QPixmap] = None
        self._curr_pm: Optional[QPixmap] = None
        self._anim_timer = QTimer(self)
        self._anim_timer.setInterval(16)
        self._anim_timer.timeout.connect(self._tick_anim)

        self._auto_advance_timer = QTimer(self)
        self._auto_advance_timer.setSingleShot(True)
        self._auto_advance_timer.timeout.connect(self.next_slide)

        self._rehearse_ticks = 0
        self._rehearse_timer = QTimer(self)
        self._rehearse_timer.setInterval(1000)
        self._rehearse_timer.timeout.connect(self._on_rehearse_tick)
        if self.rehearse_mode:
            self._rehearse_timer.start()

        self.setWindowTitle(f"{deck.title} — Slide Show")
        self.setWindowFlags(Qt.WindowType.Window | Qt.WindowType.FramelessWindowHint)
        self.setMouseTracking(True)
        self.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
        self._render_current_frame(animate=False)

    @property
    def current_slide_idx(self) -> int:
        return self.visible_indices[self.pos_in_visible]

    def _fit_stage_rect(self) -> QRectF:
        w, h = float(self.width()), float(self.height())
        ratio = self.deck.slide_w / max(1.0, self.deck.slide_h)
        if w / max(1.0, h) > ratio:
            sh = h
            sw = sh * ratio
        else:
            sw = w
            sh = sw / ratio
        return QRectF((w - sw) / 2.0, (h - sh) / 2.0, sw, sh)

    def _render_current_frame(self, animate: bool = True) -> None:
        s_idx = self.current_slide_idx
        tr_type = self.deck.slides[s_idx].transition
        if animate and tr_type not in ("none", "cut") and self._curr_pm is not None:
            self._prev_pm = self._curr_pm
            self._anim_progress = 0.0
            self._anim_timer.start()
        else:
            self._prev_pm = None
            self._anim_progress = 1.0
            self._anim_timer.stop()

        pw = max(640, self.width() if self.width() > 100 else 1280)
        ph = max(360, int(round(pw * (self.deck.slide_h / max(1.0, self.deck.slide_w)))))
        self._curr_pm = render_slide_pixmap(self.deck, s_idx, width=pw, height=ph)
        self.live_ink.clear()
        self.slideChanged.emit(s_idx)
        self._auto_advance_timer.stop()
        adv = float(self.deck.slides[s_idx].auto_advance_sec or 0.0)
        if adv > 0.0:
            self._auto_advance_timer.start(int(round(adv * 1000.0)))
        self.update()

    def _on_rehearse_tick(self) -> None:
        s_idx = self.current_slide_idx
        self.deck.slides[s_idx].rehearsed_sec = round(float(self.deck.slides[s_idx].rehearsed_sec or 0.0) + 1.0, 1)
        self.deck.is_dirty = True

    def _tick_anim(self) -> None:
        s_idx = self.current_slide_idx
        dur_ms = max(150.0, float(self.deck.slides[s_idx].transition_ms or 450.0))
        step = 16.0 / dur_ms
        self._anim_progress = min(1.0, self._anim_progress + step)
        if self._anim_progress >= 1.0:
            self._anim_timer.stop()
            self._prev_pm = None
        self.update()

    def next_slide(self) -> None:
        if self.pos_in_visible < len(self.visible_indices) - 1:
            self.pos_in_visible += 1
            self.screen_mask = ""
            self._render_current_frame(animate=True)
        elif self.loop_mode and len(self.visible_indices) > 0:
            self.pos_in_visible = 0
            self.screen_mask = ""
            self._render_current_frame(animate=True)
        else:
            self.close()

    def prev_slide(self) -> None:
        if self.pos_in_visible > 0:
            self.pos_in_visible -= 1
            self.screen_mask = ""
            self._render_current_frame(animate=True)

    def jump_to(self, slide_idx: int) -> None:
        if slide_idx in self.visible_indices:
            self.pos_in_visible = self.visible_indices.index(slide_idx)
            self.screen_mask = ""
            self._render_current_frame(animate=True)

    def paintEvent(self, event) -> None:
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        p.fillRect(self.rect(), QColor("#000000"))

        if self.screen_mask == "black":
            p.end()
            return
        if self.screen_mask == "white":
            p.fillRect(self.rect(), QColor("#FFFFFF"))
            p.end()
            return

        rect = self._fit_stage_rect()
        s_idx = self.current_slide_idx
        tr_type = self.deck.slides[s_idx].transition
        if self._anim_progress < 1.0 and self._prev_pm is not None and self._curr_pm is not None:
            t = self._anim_progress
            if tr_type == "push":
                p.save()
                p.setClipRect(rect)
                dx_new = (1.0 - t) * rect.width()
                dx_old = -t * rect.width()
                p.drawPixmap(rect.translated(dx_old, 0).toRect(), self._prev_pm)
                p.drawPixmap(rect.translated(dx_new, 0).toRect(), self._curr_pm)
                p.restore()
            elif tr_type == "slide_left":
                p.save()
                p.setClipRect(rect)
                p.drawPixmap(rect.toRect(), self._prev_pm)
                p.drawPixmap(rect.translated((1.0 - t) * rect.width(), 0).toRect(), self._curr_pm)
                p.restore()
            elif tr_type == "slide_right":
                p.save()
                p.setClipRect(rect)
                p.drawPixmap(rect.toRect(), self._prev_pm)
                p.drawPixmap(rect.translated(-(1.0 - t) * rect.width(), 0).toRect(), self._curr_pm)
                p.restore()
            elif tr_type == "wipe":
                p.drawPixmap(rect.toRect(), self._prev_pm)
                p.save()
                p.setClipRect(QRectF(rect.x(), rect.y(), rect.width() * t, rect.height()))
                p.drawPixmap(rect.toRect(), self._curr_pm)
                p.restore()
            elif tr_type == "split":
                p.drawPixmap(rect.toRect(), self._prev_pm)
                p.save()
                half_w = (rect.width() * t) / 2.0
                cx = rect.center().x()
                p.setClipRect(QRectF(cx - half_w, rect.y(), half_w * 2.0, rect.height()))
                p.drawPixmap(rect.toRect(), self._curr_pm)
                p.restore()
            elif tr_type == "zoom":
                p.drawPixmap(rect.toRect(), self._prev_pm)
                sw = rect.width() * t
                sh = rect.height() * t
                zr = QRectF(rect.center().x() - sw / 2.0, rect.center().y() - sh / 2.0, sw, sh)
                p.drawPixmap(zr.toRect(), self._curr_pm)
            elif tr_type == "morph":
                p.setOpacity(1.0 - 0.5 * t)
                p.drawPixmap(rect.toRect(), self._prev_pm)
                p.setOpacity(t)
                sc = 0.94 + 0.06 * t
                sw, sh = rect.width() * sc, rect.height() * sc
                mr = QRectF(rect.center().x() - sw / 2.0, rect.center().y() - sh / 2.0, sw, sh)
                p.drawPixmap(mr.toRect(), self._curr_pm)
                p.setOpacity(1.0)
            else:
                p.drawPixmap(rect.toRect(), self._prev_pm)
                p.setOpacity(t)
                p.drawPixmap(rect.toRect(), self._curr_pm)
                p.setOpacity(1.0)
        elif self._curr_pm is not None:
            p.drawPixmap(rect.toRect(), self._curr_pm)
        else:
            render_slide_to_painter(p, self.deck, self.deck.slides[s_idx], rect)

        # Live Ink Strokes
        if self.live_ink or self._cur_stroke:
            p.setPen(QPen(QColor("#EF4444"), 3.5, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap))
            for st in self.live_ink:
                for i in range(len(st) - 1):
                    p.drawLine(st[i], st[i + 1])
            for i in range(len(self._cur_stroke) - 1):
                p.drawLine(self._cur_stroke[i], self._cur_stroke[i + 1])

        # Laser Pointer Dot
        if self.laser_mode and self.laser_pos is not None:
            p.setBrush(QColor("#EF4444"))
            p.setPen(QPen(QColor(255, 255, 255, 200), 2.0))
            p.drawEllipse(self.laser_pos, 7.0, 7.0)

        # Bottom-left subtle HUD pill with clickable controls
        hud_rects = self._hud_zones()
        hud = hud_rects["pill"]
        p.setBrush(QColor(15, 23, 42, 175))
        p.setPen(QPen(QColor(255, 255, 255, 55), 1.0))
        p.drawRoundedRect(hud, 8.0, 8.0)
        p.setPen(QColor("#F8FAFC"))
        p.drawText(hud_rects["counter"], Qt.AlignmentFlag.AlignCenter, f"{s_idx + 1}/{len(self.deck.slides)}")
        for key, txt, active_flag in (
            ("prev", "Prev", False),
            ("next", "Next", False),
            ("laser", "Laser", self.laser_mode),
            ("pen", "Pen", self.ink_mode),
            ("esc", "Esc", False),
        ):
            r_btn = hud_rects[key]
            if active_flag:
                p.setBrush(QColor(210, 71, 38, 190))
                p.setPen(Qt.PenStyle.NoPen)
                p.drawRoundedRect(r_btn.adjusted(1, 2, -1, -2), 5.0, 5.0)
            p.setPen(QColor("#F8FAFC"))
            p.drawText(r_btn, Qt.AlignmentFlag.AlignCenter, txt)

        p.end()

    def _hud_zones(self) -> Dict[str, QRectF]:
        y = self.height() - 42.0
        pill = QRectF(18.0, y, 326.0, 28.0)
        return {
            "pill": pill,
            "counter": QRectF(22.0, y, 54.0, 28.0),
            "prev": QRectF(78.0, y, 46.0, 28.0),
            "next": QRectF(126.0, y, 46.0, 28.0),
            "laser": QRectF(174.0, y, 52.0, 28.0),
            "pen": QRectF(228.0, y, 46.0, 28.0),
            "esc": QRectF(276.0, y, 62.0, 28.0),
        }

    def mousePressEvent(self, event: QMouseEvent) -> None:
        pos = event.position()
        if event.button() == Qt.MouseButton.LeftButton:
            hz = self._hud_zones()
            if hz["pill"].contains(pos):
                if hz["prev"].contains(pos):
                    self.prev_slide()
                elif hz["next"].contains(pos):
                    self.next_slide()
                elif hz["laser"].contains(pos):
                    self.laser_mode = not self.laser_mode
                    self.ink_mode = False
                    self.update()
                elif hz["pen"].contains(pos):
                    self.ink_mode = not self.ink_mode
                    self.laser_mode = False
                    self.update()
                elif hz["esc"].contains(pos):
                    self.close()
                return
            if self.ink_mode:
                self._cur_stroke = [pos]
                return
            rect = self._fit_stage_rect()
            if rect.contains(pos) and rect.width() > 0 and rect.height() > 0:
                px_pt = (pos.x() - rect.x()) * (self.deck.slide_w / rect.width())
                py_pt = (pos.y() - rect.y()) * (self.deck.slide_h / rect.height())
                s = self.deck.slides[self.current_slide_idx]
                for el in reversed(s.elements):
                    if not (getattr(el, "visible", True) and el.link_target):
                        continue
                    lx, ly = px_pt, py_pt
                    rot = float(getattr(el, "rotation", 0.0) or 0.0)
                    if abs(rot) > 0.01:
                        cx, cy = el.x + el.w / 2.0, el.y + el.h / 2.0
                        rad = math.radians(-rot)
                        dx, dy = lx - cx, ly - cy
                        lx = cx + dx * math.cos(rad) - dy * math.sin(rad)
                        ly = cy + dx * math.sin(rad) + dy * math.cos(rad)
                    if QRectF(el.x, el.y, el.w, el.h).contains(QPointF(lx, ly)):
                        tgt = el.link_target.strip()
                        if tgt.lower().startswith("slide:"):
                            try:
                                target_idx = int(tgt.split(":", 1)[1]) - 1
                                self.jump_to(target_idx)
                                return
                            except Exception:
                                pass
                        elif tgt.lower().startswith(("http://", "https://")):
                            QDesktopServices.openUrl(QUrl(tgt))
                            return
            self.next_slide()
        elif event.button() == Qt.MouseButton.RightButton:
            self.prev_slide()

    def mouseMoveEvent(self, event: QMouseEvent) -> None:
        if self.laser_mode:
            self.laser_pos = event.position()
            self.update()
        if self.ink_mode and self._cur_stroke:
            self._cur_stroke.append(event.position())
            self.update()

    def mouseReleaseEvent(self, event: QMouseEvent) -> None:
        if self.ink_mode and len(self._cur_stroke) >= 2:
            self.live_ink.append(self._cur_stroke)
        self._cur_stroke = []
        self.update()

    def keyPressEvent(self, event: QKeyEvent) -> None:
        k = event.key()
        if k in (Qt.Key.Key_Right, Qt.Key.Key_Space, Qt.Key.Key_PageDown, Qt.Key.Key_Down):
            self.next_slide()
        elif k in (Qt.Key.Key_Left, Qt.Key.Key_PageUp, Qt.Key.Key_Up, Qt.Key.Key_Backspace):
            self.prev_slide()
        elif k == Qt.Key.Key_Escape:
            self.close()
        elif k == Qt.Key.Key_B:
            self.screen_mask = "" if self.screen_mask == "black" else "black"
            self.update()
        elif k == Qt.Key.Key_W:
            self.screen_mask = "" if self.screen_mask == "white" else "white"
            self.update()
        elif k == Qt.Key.Key_L:
            self.laser_mode = not self.laser_mode
            self.ink_mode = False
            self.update()
        elif k == Qt.Key.Key_P:
            self.ink_mode = not self.ink_mode
            self.laser_mode = False
            self.update()
        elif k == Qt.Key.Key_E:
            self.live_ink.clear()
            self.update()

    def closeEvent(self, event) -> None:
        self._anim_timer.stop()
        self._auto_advance_timer.stop()
        self._rehearse_timer.stop()
        self.closed.emit()
        super().closeEvent(event)


class PresenterConsoleDialog(QDialog):
    """Dual-pane Presenter View with Live Timer, Current/Next Previews, and Speaker Notes."""

    def __init__(self, deck: DeckModel, start_idx: int = 0, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.deck = deck
        self.visible_indices = [i for i, s in enumerate(deck.slides) if not s.hidden] or list(range(len(deck.slides)))
        self.vis_pos = 0
        for vp, s_idx in enumerate(self.visible_indices):
            if s_idx >= start_idx:
                self.vis_pos = vp
                break
        self.cur_idx = self.visible_indices[self.vis_pos] if self.visible_indices else 0
        self._elapsed_sec = 0
        self._timer_running = True

        self.setWindowTitle("AutoXslide — Presenter View Console")
        self.resize(920, 600)

        root = QVBoxLayout(self)
        top = QHBoxLayout()
        self.lbl_clock = QLabel("Elapsed: 00:00")
        self.lbl_clock.setStyleSheet("font-size:13pt; font-weight:800;")
        self.btn_pause = QPushButton("Pause Timer")
        self.btn_pause.clicked.connect(self._toggle_timer)
        self.btn_reset = QPushButton("Reset Timer")
        self.btn_reset.clicked.connect(self._reset_timer)
        self.btn_fullscreen = QPushButton("Launch Fullscreen Show (F5)")
        self.btn_fullscreen.setObjectName("slidePrimary")
        self.btn_fullscreen.clicked.connect(self._launch_fullscreen)
        top.addWidget(self.lbl_clock)
        top.addWidget(self.btn_pause)
        top.addWidget(self.btn_reset)
        top.addStretch(1)
        top.addWidget(self.btn_fullscreen)
        root.addLayout(top)

        mid = QHBoxLayout()
        left = QVBoxLayout()
        self.lbl_cur_hdr = QLabel("Current Slide")
        self.lbl_cur_hdr.setStyleSheet("font-weight:700;")
        self.lbl_cur_img = QLabel()
        self.lbl_cur_img.setAlignment(Qt.AlignmentFlag.AlignCenter)
        nav = QHBoxLayout()
        b_prev = QPushButton("< Previous Slide")
        b_next = QPushButton("Next Slide >")
        b_next.setObjectName("slidePrimary")
        b_prev.clicked.connect(lambda: self._step(-1))
        b_next.clicked.connect(lambda: self._step(1))
        nav.addWidget(b_prev)
        nav.addWidget(b_next)
        left.addWidget(self.lbl_cur_hdr)
        left.addWidget(self.lbl_cur_img, 1)
        left.addLayout(nav)

        right = QVBoxLayout()
        self.lbl_next_hdr = QLabel("Next Slide Preview")
        self.lbl_next_hdr.setStyleSheet("font-weight:700;")
        self.lbl_next_img = QLabel()
        self.lbl_next_img.setAlignment(Qt.AlignmentFlag.AlignCenter)
        right.addWidget(self.lbl_next_hdr)
        right.addWidget(self.lbl_next_img)
        right.addWidget(QLabel("Speaker Notes:"))
        self.notes_view = QPlainTextEdit()
        self.notes_view.setReadOnly(True)
        self.notes_view.setStyleSheet("font-size:11pt;")
        right.addWidget(self.notes_view, 1)

        mid.addLayout(left, 3)
        mid.addLayout(right, 2)
        root.addLayout(mid, 1)

        self._show_win: Optional[SlideShowWindow] = None
        self._tick_timer = QTimer(self)
        self._tick_timer.setInterval(1000)
        self._tick_timer.timeout.connect(self._on_tick)
        self._tick_timer.start()
        self._refresh()

    def _on_tick(self) -> None:
        if self._timer_running:
            self._elapsed_sec += 1
            mm, ss = divmod(self._elapsed_sec, 60)
            self.lbl_clock.setText(f"Elapsed: {mm:02d}:{ss:02d}")

    def _toggle_timer(self) -> None:
        self._timer_running = not self._timer_running
        self.btn_pause.setText("Pause Timer" if self._timer_running else "Resume Timer")

    def _reset_timer(self) -> None:
        self._elapsed_sec = 0
        self.lbl_clock.setText("Elapsed: 00:00")

    def _step(self, delta: int) -> None:
        nxt_pos = self.vis_pos + delta
        if 0 <= nxt_pos < len(self.visible_indices):
            self.vis_pos = nxt_pos
            self.cur_idx = self.visible_indices[nxt_pos]
            if self._show_win and self._show_win.isVisible():
                self._show_win.jump_to(self.cur_idx)
            self._refresh()

    def _refresh(self) -> None:
        cur = self.deck.slides[self.cur_idx]
        ratio = self.deck.slide_h / max(1.0, self.deck.slide_w)
        cw = 400
        ch = max(140, min(420, int(round(cw * ratio))))
        nw = 256
        nh = max(96, min(260, int(round(nw * ratio))))
        self.lbl_cur_hdr.setWordWrap(True)
        self.lbl_cur_hdr.setText(f"Slide {self.cur_idx + 1} / {len(self.deck.slides)} — {cur.title}")
        self.lbl_cur_img.setPixmap(render_slide_pixmap(self.deck, self.cur_idx, width=cw, height=ch))
        self.lbl_next_hdr.setWordWrap(True)
        if self.vis_pos + 1 < len(self.visible_indices):
            nxt_idx = self.visible_indices[self.vis_pos + 1]
            nxt = self.deck.slides[nxt_idx]
            self.lbl_next_hdr.setText(f"Next: Slide {nxt_idx + 1} — {nxt.title}")
            self.lbl_next_img.setPixmap(render_slide_pixmap(self.deck, nxt_idx, width=nw, height=nh))
        else:
            self.lbl_next_hdr.setText("End of Presentation")
            self.lbl_next_img.clear()
        self.notes_view.setPlainText(cur.notes or "(No speaker notes on this slide)")

    def _launch_fullscreen(self) -> None:
        self._show_win = SlideShowWindow(self.deck, start_idx=self.cur_idx)
        self._show_win.slideChanged.connect(self._on_show_changed)
        self._show_win.showFullScreen()

    def _on_show_changed(self, s_idx: int) -> None:
        if s_idx in self.visible_indices:
            self.vis_pos = self.visible_indices.index(s_idx)
        self.cur_idx = s_idx
        self._refresh()

    def closeEvent(self, event) -> None:
        self._tick_timer.stop()
        if self._show_win and self._show_win.isVisible():
            self._show_win.close()
        super().closeEvent(event)
