"""PPT 全屏放映窗口（无边框全屏、黑底自适应、键盘/鼠标翻页、自动播放、黑/白屏）。"""
from __future__ import annotations

import time

from PySide6.QtCore import QPointF, QRectF, Qt, QTimer, Signal
from PySide6.QtGui import QColor, QFont, QImage, QKeyEvent, QPainter, QPaintEvent, QPen
from PySide6.QtWidgets import (QHBoxLayout, QLabel, QMenu, QPushButton, QWidget)

from .pptx_render import render_slide

_HUD_QSS = """
QWidget#Hud {
    background: rgba(18, 23, 34, 225);
    border: 1px solid rgba(255, 255, 255, 48);
    border-radius: 12px;
}
QPushButton {
    color: #e6edf7;
    background: rgba(255, 255, 255, 14);
    border: 1px solid rgba(255, 255, 255, 24);
    border-radius: 7px;
    padding: 5px 12px;
    font-size: 13px;
}
QPushButton:hover { background: rgba(76, 141, 255, 60); border-color: rgba(76, 141, 255, 140); }
QPushButton:checked { background: #2f6fed; border-color: #4c8dff; color: #ffffff; font-weight: 600; }
QLabel { color: #cfd8e3; font-size: 13px; padding: 0 6px; }
"""


class SlideshowWindow(QWidget):
    closed = Signal(int)          # 关闭时发出的当前页下标（0 起）

    def __init__(self, prs, slides, start_index: int = 0, parent=None):
        super().__init__(parent, Qt.Window | Qt.FramelessWindowHint)
        self.setAttribute(Qt.WA_DeleteOnClose, False)
        self.setStyleSheet(_HUD_QSS)
        self.prs = prs
        self.slides = list(slides)
        self.idx = max(0, min(len(self.slides) - 1, start_index))
        self._ended = False
        self._blank: str | None = None        # None / "black" / "white"
        self._numbuf = ""                    # 数字键输入的页码缓冲
        self._num_timer = QTimer(self)
        self._num_timer.setSingleShot(True)
        self._num_timer.setInterval(1200)
        self._num_timer.timeout.connect(self._flush_num)

        self._cache: dict[int, QImage] = {}

        # 底部悬浮控制条
        self.hud = QWidget(self)
        self.hud.setObjectName("Hud")
        hl = QHBoxLayout(self.hud)
        hl.setContentsMargins(12, 7, 12, 7)
        hl.setSpacing(8)

        def b(text, slot, checkable=False, tip=""):
            w = QPushButton(text)
            if checkable:
                w.setCheckable(True)
                w.toggled.connect(slot)
            else:
                w.clicked.connect(slot)
            if tip:
                w.setToolTip(tip)
            hl.addWidget(w)
            return w

        b("上一页", self.prev_slide, tip="上一页 (← / PageUp)")
        self.lbl_pos = QLabel(f"{self.idx + 1} / {len(self.slides)}")
        hl.addWidget(self.lbl_pos)
        b("下一页", self.next_slide, tip="下一页 (→ / 空格 / PageDown)")
        self.btn_auto = b("自动播放", self._toggle_auto, checkable=True, tip="每 4 秒自动翻页 (A 开关，[ / ] 调速)")
        self.btn_pen = b("画笔", self._toggle_pen, checkable=True, tip="墨迹批注：在幻灯片上圈画 (P 开关，C 清除本页墨迹)")
        b("清墨迹", lambda: self._clear_ink(), tip="清除当前页墨迹批注 (C)")
        b("黑屏", lambda: self._toggle_blank("black"), tip="按 B 黑屏 / 恢复")
        b("白屏", lambda: self._toggle_blank("white"), tip="按 W 白屏 / 恢复")
        tip = QLabel("空格 下一页 · Esc 退出")
        tip.setStyleSheet("color:#8b93a3;")
        hl.addWidget(tip)
        b("退出", self._finish, tip="退出放映 (Esc)")
        self.hud.adjustSize()

        # 隐藏鼠标与悬浮条的计时器
        self._hide_timer = QTimer(self)
        self._hide_timer.setSingleShot(True)
        self._hide_timer.setInterval(2600)
        self._hide_timer.timeout.connect(self._hide_idle)

        # 自动播放计时器
        self._auto_timer = QTimer(self)
        self._auto_timer.setInterval(4000)
        self._auto_timer.timeout.connect(self._auto_tick)

        self.setMouseTracking(True)
        self.hud.setMouseTracking(True)
        self.setFocusPolicy(Qt.StrongFocus)
        self._tip = "按 Esc 退出放映 · ←/→ 或空格翻页 · P 画笔批注 · B 黑屏 · A 自动播放"
        self._pen_on = False
        self._drawing = False
        self._strokes: dict[int, list[list[tuple[float, float]]]] = {}
        self._tip_until = time.monotonic() + 4.5

    # ---------- 显示与绘制 ----------
    def start(self):
        self.showFullScreen()
        self.raise_()
        self.activateWindow()
        self.setFocus(Qt.ActiveWindowFocusReason)
        self._poke()

    def _target_rect(self) -> QRectF:
        sw = float(self.prs.slide_width or 12192000)
        sh = float(self.prs.slide_height or 6858000)
        w, h = max(1, self.width()), max(1, self.height())
        s = min(w / sw, h / sh)
        tw, th = sw * s, sh * s
        return QRectF((w - tw) / 2, (h - th) / 2, tw, th)

    def _slide_image(self, i: int) -> QImage | None:
        if i in self._cache:
            return self._cache[i]
        r = self._target_rect()
        tw = max(1, int(round(r.width())))
        th = max(1, int(round(r.height())))
        img = QImage(tw, th, QImage.Format_RGB32)
        img.fill(Qt.white)
        p = QPainter(img)
        try:
            render_slide(self.prs, self.slides[i], p, QRectF(0, 0, tw, th))
        except Exception:
            pass
        p.end()
        # 只缓存当前页附近几页，避免长 PPT 撑爆内存
        if len(self._cache) > 4:
            for k in sorted(self._cache.keys()):
                if abs(k - self.idx) > 1:
                    del self._cache[k]
        self._cache[i] = img
        return img

    def paintEvent(self, ev: QPaintEvent):
        p = QPainter(self)
        p.fillRect(self.rect(), Qt.black)
        if not self.slides or self.idx >= len(self.slides):
            p.end()
            return

        # 黑屏 / 白屏模式
        if self._blank:
            p.fillRect(self.rect(), Qt.black if self._blank == "black" else Qt.white)
        elif self._ended:
            p.setPen(QColor("#8b93a3"))
            f = p.font()
            f.setPointSize(20)
            p.setFont(f)
            p.drawText(self.rect(), Qt.AlignCenter, "放映结束 · 单击或按 Esc 退出")
        else:
            r = self._target_rect()
            # 底部极细阴影边框让白底幻灯片在黑背景下有边界感
            p.fillRect(r.adjusted(2, 3, 2, 3), QColor(0, 0, 0, 160))
            img = self._slide_image(self.idx)
            if img is not None:
                p.drawImage(r.topLeft(), img)

        # 临时提示文字（底部居中，不遮挡太久）
        if time.monotonic() < self._tip_until and not self._blank and not self._ended:
            p.setPen(QColor("#7d889b"))
            f = QFont("Microsoft YaHei UI", 11)
            p.setFont(f)
            p.drawText(QRectF(0, self.height() - 90, self.width(), 26),
                       Qt.AlignCenter, self._tip)
        p.end()

        # 画笔墨迹（归一化到幻灯片区域，缩放不变形）
        r = self._target_rect()
        from PySide6.QtGui import QPainterPath
        p.save()
        pen = QPen(QColor(239, 68, 68, 225), 4.0)
        pen.setCapStyle(Qt.RoundCap)
        pen.setJoinStyle(Qt.RoundJoin)
        p.setPen(pen)
        p.setBrush(Qt.NoBrush)
        for st in self._strokes.get(self.idx, []):
            if not st:
                continue
            path = QPainterPath()
            path.moveTo(r.x() + st[0][0] * r.width(), r.y() + st[0][1] * r.height())
            for nx, ny in st[1:]:
                path.lineTo(r.x() + nx * r.width(), r.y() + ny * r.height())
            p.drawPath(path)
        p.restore()

        # 控制条位置固定在底部居中
        self.hud.adjustSize()
        hx = (self.width() - self.hud.width()) // 2
        hy = self.height() - self.hud.height() - 18
        self.hud.move(hx, hy)
        self.lbl_pos.setText(f"{self.idx + 1} / {len(self.slides)}")

    # ---------- 翻页逻辑 ----------
    def _show_idx(self, i: int):
        if not self.slides:
            return
        self._ended = False
        self._blank = None
        self.idx = max(0, min(len(self.slides) - 1, i))
        self.update()
        self._poke()

    def next_slide(self):
        self._numbuf = ""
        if self._blank:
            self._blank = None
            self.update()
            self._poke()
            return
        if self._ended:
            self._finish()
            return
        if self.idx + 1 >= len(self.slides):
            self._ended = True
            self._auto_timer.stop()
            self.btn_auto.setChecked(False)
            self.update()
            return
        self._show_idx(self.idx + 1)

    def prev_slide(self):
        self._numbuf = ""
        self._blank = None
        self._ended = False
        self._show_idx(self.idx - 1)

    def _auto_tick(self):
        if self.idx + 1 >= len(self.slides):
            self._auto_timer.stop()
            self.btn_auto.setChecked(False)
            self._tip = "已到最后一页，自动播放已暂停"
            self._tip_until = time.monotonic() + 3.5
            self.update()
            return
        self._show_idx(self.idx + 1)

    def _toggle_auto(self, on: bool):
        if on:
            self._auto_timer.start()
        else:
            self._auto_timer.stop()

    def _change_speed(self, delta_ms: int):
        v = max(1000, min(60000, self._auto_timer.interval() + delta_ms))
        self._auto_timer.setInterval(v)
        self._tip = f"自动播放间隔：{v / 1000:.0f} 秒"
        self._tip_until = time.monotonic() + 2.5
        if self.btn_auto.isChecked():
            self._auto_timer.start(v)
        self.update()
        self._poke()

    def _norm_pos(self, pos) -> tuple[float, float]:
        r = self._target_rect()
        if r.width() <= 0 or r.height() <= 0:
            return 0.0, 0.0
        nx = max(0.0, min(1.0, (pos.x() - r.x()) / r.width()))
        ny = max(0.0, min(1.0, (pos.y() - r.y()) / r.height()))
        return nx, ny

    def _toggle_pen(self, on: bool):
        self._pen_on = on
        self._drawing = False
        if hasattr(self, "btn_pen") and self.btn_pen.isChecked() != on:
            self.btn_pen.setChecked(on)
        if on:
            self._tip = "画笔模式：按住左键圈画 · C 清除本页墨迹 · Esc 或再按 P 退出画笔"
        else:
            self._tip = "翻页模式：单击左键或 → 翻下一页"
        self._tip_until = time.monotonic() + 3.0
        self._poke()

    def _clear_ink(self):
        self._strokes.pop(self.idx, None)
        self.update()
        self._poke()

    def _toggle_blank(self, mode: str):
        self._blank = None if self._blank == mode else mode
        self.update()
        self._poke()

    # ---------- 退出与收尾 ----------
    def _finish(self):
        self._auto_timer.stop()
        self._hide_timer.stop()
        self.closed.emit(self.idx if not self._ended else max(0, len(self.slides) - 1))
        self.close()

    def closeEvent(self, ev):
        self._auto_timer.stop()
        self._hide_timer.stop()
        self.unsetCursor()
        super().closeEvent(ev)

    def _poke(self):
        if self.isVisible():
            self.unsetCursor()
        self.hud.show()
        self._hide_timer.start()
        self.update()

    def _hide_idle(self):
        if not self.hud.underMouse():
            self.hud.hide()
            self.setCursor(Qt.BlankCursor)

    def _flush_num(self):
        if self._numbuf:
            n = int(self._numbuf)
            self._numbuf = ""
            if 1 <= n <= len(self.slides):
                self._show_idx(n - 1)

    # ---------- 键盘 / 鼠标 ----------
    def keyPressEvent(self, ev: QKeyEvent):
        k = ev.key()
        if k == Qt.Key_Escape:
            if self._pen_on:
                self._toggle_pen(False)
            else:
                self._finish()
            return
        if k in (Qt.Key_Return, Qt.Key_Enter) and self._numbuf:
            self._num_timer.stop()
            self._flush_num()
            return
        if k in (Qt.Key_Right, Qt.Key_Down, Qt.Key_Space, Qt.Key_PageDown, Qt.Key_Return, Qt.Key_Enter):
            self.next_slide()
            return
        if k in (Qt.Key_Left, Qt.Key_Up, Qt.Key_PageUp, Qt.Key_Backspace):
            self.prev_slide()
            return
        if k == Qt.Key_Home:
            self._show_idx(0)
            return
        if k == Qt.Key_End:
            self._show_idx(len(self.slides) - 1)
            return
        if k == Qt.Key_F5:
            self._show_idx(0)
            return
        if k == Qt.Key_P:
            self._toggle_pen(not self._pen_on)
            return
        if k == Qt.Key_C:
            self._clear_ink()
            return
        if k == Qt.Key_B:
            self._toggle_blank("black")
            return
        if k == Qt.Key_W:
            self._toggle_blank("white")
            return
        if k == Qt.Key_A:
            self.btn_auto.toggle()
            return
        if k == Qt.Key_BracketLeft:
            self._change_speed(-1000)
            return
        if k == Qt.Key_BracketRight:
            self._change_speed(1000)
            return
        txt = ev.text()
        if txt.isdigit():
            self._numbuf = (self._numbuf + txt)[-4:]
            self._tip = f"跳转到第 {self._numbuf} 页（回车确认）"
            self._tip_until = time.monotonic() + 3.0
            self._num_timer.start()
            self.update()
            self._poke()
            return
        super().keyPressEvent(ev)

    def mousePressEvent(self, ev):
        if self._pen_on and ev.button() == Qt.LeftButton:
            self._poke()
            self._drawing = True
            self._cur_stroke = [self._norm_pos(ev.position())]
            self._strokes.setdefault(self.idx, []).append(self._cur_stroke)
            self.update()
            return
        if ev.button() == Qt.LeftButton:
            self._poke()
            self.next_slide()
        elif ev.button() == Qt.RightButton:
            m = QMenu(self)
            m.addAction("下一页 (→)", self.next_slide)
            m.addAction("上一页 (←)", self.prev_slide)
            m.addSeparator()
            m.addAction("跳到第一页", lambda: self._show_idx(0))
            m.addAction("跳到最后一页", lambda: self._show_idx(len(self.slides) - 1))
            m.addSeparator()
            m.addAction("退出放映 (Esc)", self._finish)
            m.exec(ev.globalPosition().toPoint())
        super().mousePressEvent(ev)

    def wheelEvent(self, ev):
        d = ev.angleDelta().y()
        if d < 0:
            self.next_slide()
        elif d > 0:
            self.prev_slide()
        self._poke()

    def mouseReleaseEvent(self, ev):
        if self._drawing:
            self._drawing = False
            self._cur_stroke = None
            self.update()
        super().mouseReleaseEvent(ev)

    def mouseMoveEvent(self, ev):
        if self._pen_on and self._drawing and self._cur_stroke is not None:
            self._cur_stroke.append(self._norm_pos(ev.position()))
            self.update()
        self._poke()
        super().mouseMoveEvent(ev)

    def enterEvent(self, ev):
        self._poke()
        super().enterEvent(ev)
