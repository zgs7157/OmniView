"""图片视图：PNG / JPEG / BMP / GIF / WEBP / SVG / TIFF / ICO 等。

内存策略：
- 位图只在解码时缩一次（超过 MAX_PIXELS 的巨图按比例缩到预览尺寸，不整张进内存）；
- 缩放显示用 QPainter 目标矩形拉伸绘制，不复制缩放后的位图；
- 动图走 QMovie（SetScaledSize 只保留当前帧），不缓存全部帧。
"""
from __future__ import annotations

import os
import time

from PySide6.QtCore import QRect, QRectF, QSize, Qt, Signal
from PySide6.QtGui import QColor, QImage, QImageReader, QMovie, QPainter
from PySide6.QtWidgets import QScrollArea, QVBoxLayout, QWidget

from .common import human_size

MAX_PIXELS = 24_000_000           # 约 4600×4600，解码后 ≈ 96 MB 上限
MIN_SCALE, MAX_SCALE = 0.02, 16.0
SVG_RENDER_MAX = 2048             # SVG 矢量栅格化的长边上限


class _Canvas(QWidget):
    def __init__(self, view: "ImageView"):
        super().__init__()
        self.view = view
        self._press = None
        self.setCursor(Qt.OpenHandCursor)

    def paintEvent(self, _ev):
        v = self.view
        w, h = v._disp
        if w <= 0 or h <= 0:
            return
        p = QPainter(self)
        target = QRect(0, 0, w, h)
        mv = v._movie
        if mv is not None:
            pm = mv.currentPixmap()
            if not pm.isNull():
                p.setRenderHint(QPainter.SmoothPixmapTransform, True)
                p.drawPixmap(target, pm, pm.rect())
        elif v._img is not None and not v._img.isNull():
            if abs(v._scale - 1.0) > 1e-6:
                p.setRenderHint(QPainter.SmoothPixmapTransform, True)
            p.drawImage(target, v._img, v._img.rect())
        p.end()

    def wheelEvent(self, ev):
        if ev.modifiers() & Qt.ControlModifier:
            self.view.zoom_by(1 if ev.angleDelta().y() > 0 else -1)
            ev.accept()
            return
        d = ev.angleDelta()
        sb = (self.view.scroll.horizontalScrollBar()
              if ev.modifiers() & Qt.ShiftModifier else self.view.scroll.verticalScrollBar())
        sb.setValue(sb.value() - (d.y() or d.x()) // 2)
        ev.accept()

    def mousePressEvent(self, ev):
        if ev.button() == Qt.LeftButton:
            self._press = (ev.position().toPoint(),
                           self.view.scroll.horizontalScrollBar().value(),
                           self.view.scroll.verticalScrollBar().value())
            self.setCursor(Qt.ClosedHandCursor)
            ev.accept()

    def mouseMoveEvent(self, ev):
        if self._press is not None:
            p0, hx, vy = self._press
            d = ev.position().toPoint() - p0
            self.view.scroll.horizontalScrollBar().setValue(hx - d.x())
            self.view.scroll.verticalScrollBar().setValue(vy - d.y())
            ev.accept()

    def mouseReleaseEvent(self, ev):
        self._press = None
        self.setCursor(Qt.OpenHandCursor)
        ev.accept()


class _Scroll(QScrollArea):
    def __init__(self, view: "ImageView"):
        super().__init__()
        self.view = view
        self.setWidgetResizable(False)
        self.setAlignment(Qt.AlignCenter)
        self.setFrameShape(QScrollArea.NoFrame)
        self.setStyleSheet("QScrollArea{background:#15171c;border:none;}")

    def resizeEvent(self, ev):
        super().resizeEvent(ev)
        self.view._on_resize()


class ImageView(QWidget):
    pageChanged = Signal(int, int)
    renderCost = Signal(float)
    message = Signal(str)

    def __init__(self, parent=None):
        super().__init__(parent)
        self.path = ""
        self.src = self                    # 关闭标签时 app 会调用 src.stop() 释放动图
        self._img: QImage | None = None
        self._movie: QMovie | None = None
        self._nat = QSize(1, 1)
        self._disp = (0, 0)
        self._scale = 1.0
        self._fit = None                  # "width" 或 None
        self._page = 0
        self._pages = 1
        self._downscaled = False
        self._busy = False
        self.canvas = _Canvas(self)
        self.scroll = _Scroll(self)
        self.scroll.setWidget(self.canvas)
        v = QVBoxLayout(self)
        v.setContentsMargins(0, 0, 0, 0)
        v.addWidget(self.scroll)

    # ---------- 资源释放 ----------
    def stop(self):
        if self._movie is not None:
            self._movie.stop()
            self._movie.deleteLater()
            self._movie = None
        self._img = None

    def _reset(self):
        self.stop()
        self._img = None
        self._nat = QSize(1, 1)
        self._page = 0
        self._pages = 1
        self._downscaled = False
        self._fit = None

    # ---------- 打开 ----------
    def open(self, path: str):
        self.path = path
        self._reset()
        ext = os.path.splitext(path)[1].lower()
        t0 = time.perf_counter()
        if ext in (".svg", ".svgz"):
            self._load_svg(path)
        else:
            self._load_raster(path)
        dt = (time.perf_counter() - t0) * 1000
        self.renderCost.emit(dt)

        vw = self.scroll.viewport().width()
        if vw < 80:
            vw = 1000
        if self._nat.width() > vw:
            self._fit = "width"
            self._set_scale((vw - 2) / max(1, self._nat.width()))
        else:
            self._fit = None
            self._set_scale(1.0)
        self._emit_page()
        extra = "（超大图已缩小预览）" if self._downscaled else ""
        self.message.emit(
            f"{self._nat.width()} × {self._nat.height()} px · "
            f"{human_size(os.path.getsize(path))}{extra}")

    def _load_raster(self, path: str):
        r = QImageReader(path)
        r.setAutoTransform(True)          # EXIF 方向
        if not r.canRead():
            err = r.errorString() or "无法解码"
            raise ValueError(f"无法识别的图片（{err}）")
        cnt = r.imageCount()
        if cnt > 1 and r.supportsAnimation():
            mv = QMovie(path)
            mv.setCacheMode(QMovie.CacheNone)
            if not mv.isValid():
                raise ValueError("动图无法解码")
            mv.frameChanged.connect(self.canvas.update)
            self._movie = mv
            self._nat = mv.currentPixmap().size()
            if self._nat.width() <= 0 or self._nat.height() <= 0:
                sz = r.size()
                self._nat = sz if sz.isValid() else QSize(1, 1)
            self._pages = max(1, cnt)
            mv.start()
            return
        sz = r.size()
        if sz.isValid() and sz.width() > 0 and sz.height() > 0:
            px = sz.width() * sz.height()
            if px > MAX_PIXELS:
                f = (MAX_PIXELS / px) ** 0.5
                r.setScaledSize(QSize(max(1, int(sz.width() * f)),
                                      max(1, int(sz.height() * f))))
                self._downscaled = True
        img = r.read()
        if img.isNull():
            raise ValueError(r.errorString() or "解码失败")
        self._img = img
        self._nat = img.size()
        self._pages = cnt if cnt and cnt > 0 else 1

    def _load_svg(self, path: str):
        from PySide6.QtSvg import QSvgRenderer
        rr = QSvgRenderer(path)
        if not rr.isValid():
            raise ValueError("SVG 解析失败")
        sz = rr.defaultSize()
        if sz.width() <= 0 or sz.height() <= 0:
            sz = QSize(512, 512)
        k = min(2.0, SVG_RENDER_MAX / max(sz.width(), sz.height()))
        w, h = max(1, int(sz.width() * k)), max(1, int(sz.height() * k))
        img = QImage(w, h, QImage.Format_ARGB32_Premultiplied)
        img.fill(QColor("#ffffff"))
        p = QPainter(img)
        rr.render(p, QRectF(0, 0, w, h))
        p.end()
        self._nat = sz
        self._img = img
        self._pages = 1

    # ---------- 缩放 ----------
    def _set_scale(self, s: float):
        if self._busy:
            return
        self._busy = True
        try:
            s = max(MIN_SCALE, min(MAX_SCALE, float(s)))
            self._scale = s
            w = max(1, int(round(self._nat.width() * s)))
            h = max(1, int(round(self._nat.height() * s)))
            self._disp = (w, h)
            if self._movie is not None:
                self._movie.setScaledSize(QSize(w, h))
            self.canvas.setFixedSize(w, h)
            self.canvas.update()
        finally:
            self._busy = False

    def _on_resize(self):
        if self._fit == "width" and not self._busy:
            vw = self.scroll.viewport().width()
            if vw > 80:
                self._set_scale((vw - 2) / max(1, self._nat.width()))

    def zoom_by(self, step: int):
        self._fit = None
        self._set_scale(self._scale * (1.25 if step > 0 else 1 / 1.25))
        self.message.emit(f"缩放 {self._scale * 100:.0f}%")

    def zoom_in(self):
        self.zoom_by(1)

    def zoom_out(self):
        self.zoom_by(-1)

    def zoom_reset(self):
        self._fit = None
        self._set_scale(1.0)
        self.message.emit("缩放 100%")

    def fit_width(self):
        self._fit = "width"
        vw = self.scroll.viewport().width()
        if vw < 80:
            vw = 1000
        self._set_scale((vw - 2) / max(1, self._nat.width()))
        self.message.emit(f"适应宽度 {self._scale * 100:.0f}%")

    # ---------- 多页（TIFF 等） ----------
    def _emit_page(self):
        self.pageChanged.emit(self._page + 1, self._pages)

    def current_page(self) -> int:
        return self._page + 1

    def page_count(self) -> int:
        return self._pages

    def goto_page(self, n: int):
        if self._pages <= 1 or self._movie is not None:
            return
        n = max(1, min(self._pages, int(n)))
        if n - 1 == self._page:
            return
        r = QImageReader(self.path)
        r.setAutoTransform(True)
        sz = r.size()
        if sz.isValid() and sz.width() * sz.height() > MAX_PIXELS:
            f = (MAX_PIXELS / (sz.width() * sz.height())) ** 0.5
            r.setScaledSize(QSize(max(1, int(sz.width() * f)), max(1, int(sz.height() * f))))
        if not r.jumpToImage(n - 1):
            return
        img = r.read()
        if img.isNull():
            return
        self._img = img
        self._page = n - 1
        self._set_scale(self._scale)
        self._emit_page()
        self.message.emit(f"第 {n} / {self._pages} 页 · {img.width()} × {img.height()} px")

    # ---------- 其它接口 ----------
    def search(self, needle: str, on_hit, on_done):
        self.message.emit("图片不支持文字搜索")
        on_done(0)

    def status_text(self) -> str:
        return f"图片 {self._nat.width()}×{self._nat.height()}"