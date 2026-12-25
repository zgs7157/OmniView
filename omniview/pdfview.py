"""PDF 视图：PyMuPDF 直接光栅化，按可视页渲染 + 有界 LRU 位图缓存。"""
from __future__ import annotations

import os
import time
from collections import OrderedDict

try:                       # PyMuPDF 新版包名为 pymupdf，旧版为 fitz
    import pymupdf as fitz
except ImportError:        # pragma: no cover
    import fitz
from PySide6.QtCore import QObject, QPointF, QRectF, QSize, Qt, QThreadPool, QRunnable, QTimer, Signal
from PySide6.QtGui import QColor, QImage, QPainter, QPen, QPixmap
from PySide6.QtWidgets import (QAbstractScrollArea, QFrame, QHBoxLayout, QLabel,
                               QListWidget, QListWidgetItem, QVBoxLayout, QWidget)

PT2PX = 96.0 / 72.0          # 1pt = 1.333 CSS px (100% 缩放 ≈ 实际尺寸)
MAX_RENDER_PX = 4200         # 单页渲染长边上限，防止极端缩放下内存爆掉
CACHE_BUDGET = 200 * 1024 * 1024


class _ThumbTask(QRunnable):
    """一次打开文档、顺序出缩略图：避免 N 个线程各自 open 同一个 PDF。"""

    def __init__(self, path: str, count: int, width: int, sig):
        super().__init__()
        self.path, self.count, self.width, self.sig = path, count, width, sig
        self.setAutoDelete(True)

    def run(self):
        try:
            d = fitz.open(self.path)
        except Exception:
            return
        try:
            for i in range(min(self.count, d.page_count)):
                if self.sig.cancelled:
                    break
                try:
                    page = d.load_page(i)
                    z = self.width / page.rect.width
                    pm = page.get_pixmap(matrix=fitz.Matrix(z, z), alpha=False)
                    img = QImage(pm.samples, pm.width, pm.height, pm.stride,
                                 QImage.Format_RGB888).copy()
                    self.sig.thumb.emit(i, img)
                except Exception:
                    continue
        finally:
            try:
                d.close()
            except Exception:
                pass


class _SearchTask(QRunnable):
    def __init__(self, doc, needle: str, sig, token: int):
        super().__init__()
        self.doc, self.needle, self.sig, self.token = doc, needle, sig, token
        self.setAutoDelete(True)

    def run(self):
        if not self.needle:
            return
        try:
            for i in range(self.doc.page_count):
                if self.sig.cancelled:
                    return
                rects = self.doc.load_page(i).search_for(self.needle)
                if rects:
                    self.sig.hit.emit(self.token, i, [tuple(r) for r in rects])
            self.sig.done.emit(self.token)
        except Exception:
            self.sig.done.emit(self.token)


class _Signals(QObject):
    ready = Signal(int, QPixmap)
    thumb = Signal(int, QImage)
    hit = Signal(int, int, object)
    done = Signal(int)

    def __init__(self):
        super().__init__()
        self.cancelled = False


class PdfCanvas(QAbstractScrollArea):
    pageChanged = Signal(int, int)
    renderCost = Signal(float)
    notePlaced = Signal(int, float, float)

    def __init__(self, parent=None):
        super().__init__(parent)
        self.placing_note = False
        self._page_notes = {}
        self._flash = None
        self._flash_timer = QTimer(self)
        self._flash_timer.setSingleShot(True)
        self._flash_timer.timeout.connect(self._clear_flash)
        self.setFrameShape(QFrame.NoFrame)
        self.doc = None
        self.path = ""
        self.zoom = 1.0
        self._sizes: list[tuple[float, float]] = []
        self._rects: list[QRectF] = []
        self._content = (0.0, 0.0)
        self._cache: OrderedDict = OrderedDict()
        self._cache_bytes = 0
        self._hits: dict[int, list[QRectF]] = {}
        self._cur = 0
        self._dpr = 1.0
        self._refine_timer = None
        self._last_scale = 0.0
        self.horizontalScrollBar().valueChanged.connect(lambda _: self.viewport().update())
        self.verticalScrollBar().valueChanged.connect(self._on_scroll)

    # ---------- 打开 ----------
    def open(self, path: str) -> None:
        self._page_notes = {}
        d = fitz.open(path)
        if d.needs_pass:
            d.authenticate("")
        if d.needs_pass:
            d.close()
            raise RuntimeError("文档已加密，需要密码")
        self.doc = d
        self.path = path
        self._sizes = [(p.rect.width, p.rect.height) for p in d]
        self._cache.clear()
        self._cache_bytes = 0
        self._hits.clear()
        self._relayout()

    @property
    def page_count(self) -> int:
        return len(self._sizes)

    def page_size_px(self, i: int) -> tuple[float, float]:
        w, h = self._sizes[i]
        s = self.zoom * PT2PX
        return w * s, h * s

    def max_page_width_px(self) -> float:
        return max(w for w, _ in self._sizes) * self.zoom * PT2PX

    # ---------- 缩放 ----------
    def set_zoom(self, z: float, anchor: QPointF | None = None) -> None:
        z = max(0.1, min(8.0, z))
        if abs(z - self.zoom) < 1e-4:
            return
        old = self.zoom
        if anchor is not None:
            # 以鼠标位置为中心缩放
            vy = self.verticalScrollBar().value() + anchor.y()
            ratio = z / old
            self.zoom = z
            self._relayout()
            self.verticalScrollBar().setValue(int(vy * ratio - anchor.y()))
        else:
            ratio = z / old
            vy = self.verticalScrollBar().value()
            self.zoom = z
            self._relayout()
            self.verticalScrollBar().setValue(int(vy * ratio))
        self.viewport().update()

    def fit_width(self) -> None:
        if not self.doc:
            return
        avail = self.viewport().width() - 34
        if avail <= 10:
            return
        target = avail / self.max_page_width_px() * self.zoom
        self.zoom = max(0.1, min(8.0, target))
        self._relayout()
        self.viewport().update()

    # ---------- 布局 ----------
    def _relayout(self) -> None:
        if not self._sizes:
            return
        m, gap = 16.0, 14.0
        s = self.zoom * PT2PX
        vw = max(1, self.viewport().width())
        maxw = max(w for w, _ in self._sizes) * s
        cw = max(vw, maxw + 2 * m)
        rects, y = [], m
        for w, h in self._sizes:
            pw, ph = w * s, h * s
            x = (cw - pw) / 2.0
            rects.append(QRectF(x, y, pw, ph))
            y += ph + gap
        self._rects = rects
        self._content = (cw, y - gap + m)
        self.horizontalScrollBar().setRange(0, int(max(0, cw - vw)))
        self.horizontalScrollBar().setPageStep(vw)
        self.verticalScrollBar().setRange(0, int(max(0, self._content[1] - self.viewport().height())))
        self.verticalScrollBar().setPageStep(self.viewport().height())

    def resizeEvent(self, ev):
        super().resizeEvent(ev)
        if self._dpr != self.devicePixelRatioF():
            self._dpr = self.devicePixelRatioF()
            self._cache.clear()
            self._cache_bytes = 0
        self._relayout()

    def _on_scroll(self, _v):
        self.viewport().update()
        self._emit_current()

    def _visible(self) -> list[int]:
        top = self.verticalScrollBar().value() - 400
        bottom = top + self.viewport().height() + 800
        out = []
        for i, r in enumerate(self._rects):
            if r.bottom() < top:
                continue
            if r.top() > bottom:
                break
            out.append(i)
        return out

    def _emit_current(self):
        v = self.verticalScrollBar().value() + self.viewport().height() * 0.35
        idx = self._cur
        for i, r in enumerate(self._rects):
            if r.top() <= v <= r.bottom():
                idx = i
                break
        if idx != self._cur:
            self._cur = idx
            self.pageChanged.emit(idx + 1, len(self._rects))

    # ---------- 渲染 ----------
    def _render(self, idx: int, scale: float) -> QImage:
        page = self.doc.load_page(idx)
        z = min(scale, MAX_RENDER_PX / max(page.rect.width, page.rect.height))
        pm = page.get_pixmap(matrix=fitz.Matrix(z, z), alpha=False)
        img = QImage(pm.samples, pm.width, pm.height, pm.stride,
                     QImage.Format_RGB888).copy()
        img.setDevicePixelRatio(scale / (self.zoom * PT2PX) if self.zoom else self._dpr)
        return img

    def _image(self, idx: int, rect: QRectF) -> QImage | None:
        if not self.doc:
            return None
        scale = self._dpr * self.zoom * PT2PX
        if rect.width() * self._dpr > MAX_RENDER_PX:
            scale = MAX_RENDER_PX / rect.width() * self._dpr
        key = (idx, round(scale, 3))
        img = self._cache.get(key)
        if img is not None:
            self._cache.move_to_end(key)
            return img
        t0 = time.perf_counter()
        try:
            img = self._render(idx, scale)
        except Exception:
            return None
        cost = (time.perf_counter() - t0) * 1000
        self.renderCost.emit(cost)
        img.setDevicePixelRatio(scale / (self.zoom * PT2PX))
        nbytes = img.sizeInBytes()
        self._cache[key] = img
        self._cache_bytes += nbytes
        while self._cache_bytes > CACHE_BUDGET and len(self._cache) > 1:
            _k, v = self._cache.popitem(last=False)
            self._cache_bytes -= v.sizeInBytes()
        return img

    def paintEvent(self, ev):
        p = QPainter(self.viewport())
        p.fillRect(ev.rect(), QColor("#1b1f27"))
        if not self.doc:
            return
        p.translate(-self.horizontalScrollBar().value(), -self.verticalScrollBar().value())
        p.setRenderHint(QPainter.SmoothPixmapTransform, True)
        for idx in self._visible():
            r = self._rects[idx]
            if not r.intersects(QRectF(ev.rect().translated(
                    self.horizontalScrollBar().value(), self.verticalScrollBar().value()))):
                continue
            p.fillRect(r, QColor("#ffffff"))
            img = self._image(idx, r)
            if img is not None:
                p.drawImage(r, img)
            p.setPen(QPen(QColor(0, 0, 0, 70)))
            p.setBrush(Qt.NoBrush)
            p.drawRect(r.adjusted(0, 0, -1, -1))
            for hr in self._hits.get(idx, []):
                p.fillRect(QRectF(r.x() + hr.x() * r.width(),
                                  r.y() + hr.y() * r.height(),
                                  hr.width() * r.width(),
                                  hr.height() * r.height()),
                           QColor(255, 214, 0, 90))

        for vidx in self._visible():
            vr = self._rects[vidx]
            vk = self.zoom * PT2PX
            for (x0, y0, x1, y1) in self._marks_for(vidx):
                bx = QRectF(vr.x() + x0 * vk - 2, vr.y() + y0 * vk - 2,
                            max(20, (x1 - x0) * vk) + 4, max(20, (y1 - y0) * vk) + 4)
                p.fillRect(bx, QColor(255, 200, 0, 40))
                p.setPen(QPen(QColor(230, 160, 20), 1.5))
                p.setBrush(Qt.NoBrush)
                p.drawRect(bx)
        if self._flash is not None and 0 <= self._flash[0] < len(self._rects):
            fidx, rpt = self._flash
            fr_rect = self._rects[fidx]
            k = self.zoom * PT2PX
            box = QRectF(fr_rect.x() + rpt[0] * k, fr_rect.y() + rpt[1] * k,
                         max(20, (rpt[2] - rpt[0]) * k), max(20, (rpt[3] - rpt[1]) * k))
            p.fillRect(box, QColor(255, 200, 0, 55))
            p.setPen(QPen(QColor(235, 140, 0), 2))
            p.setBrush(Qt.NoBrush)
            p.drawRect(box)

    def _marks_for(self, idx: int):
        if idx not in self._page_notes:
            res = []
            try:
                for a in (list(self.doc.load_page(idx).annots() or [])):
                    r = a.rect
                    res.append((float(r.x0), float(r.y0), float(r.x1), float(r.y1)))
            except Exception:
                pass
            self._page_notes[idx] = res
        return self._page_notes[idx]

    def _clear_flash(self):
        self._flash = None
        self.viewport().update()

    def flash(self, page_idx: int, rect_pt):
        self._flash = (page_idx, rect_pt)
        self.viewport().update()
        self._flash_timer.start(1800)

    def keyPressEvent(self, ev):
        if self.placing_note and ev.key() == Qt.Key_Escape:
            self.placing_note = False
            self.unsetCursor()
            ev.accept()
            return
        super().keyPressEvent(ev)

    def mousePressEvent(self, ev):
        if self.placing_note and ev.button() == Qt.LeftButton and self.doc is not None:
            sx, sy = self.horizontalScrollBar().value(), self.verticalScrollBar().value()
            pos_x, pos_y = ev.position().x() + sx, ev.position().y() + sy
            k = self.zoom * PT2PX
            for i, r in enumerate(self._rects):
                if r.contains(QPointF(pos_x, pos_y)):
                    x_pt = max(0.0, min(self._sizes[i][0] - 18.0, (pos_x - r.x()) / k))
                    y_pt = max(0.0, min(self._sizes[i][1] - 18.0, (pos_y - r.y()) / k))
                    self.placing_note = False
                    self.unsetCursor()
                    self.notePlaced.emit(i, x_pt, y_pt)
                    return
        super().mousePressEvent(ev)

    # ---------- 导航 ----------
    def goto_page(self, n: int) -> None:
        n = max(1, min(len(self._rects), n))
        self.verticalScrollBar().setValue(int(self._rects[n - 1].top() - 10))
        self._cur = n - 1
        self.pageChanged.emit(n, len(self._rects))
        self.viewport().update()

    def current_page(self) -> int:
        return self._cur + 1

    # ---------- 检索 ----------
    def search(self, needle: str, on_hit, on_done) -> None:
        self._hits.clear()
        sig = _Signals()
        pool = QThreadPool.globalInstance()

        def _hit(token, page, rects):
            self._hits[page] = [QRectF(*r) for r in rects]
            self.viewport().update()
            on_hit(page, len(rects))

        def _done(token):
            on_done(sum(len(v) for v in self._hits.values()))
        sig.hit.connect(_hit)
        sig.done.connect(_done)
        pool.start(_SearchTask(self.doc, needle, sig, 1))

    def clear_hits(self) -> None:
        self._hits.clear()
        self.viewport().update()

    def wheelEvent(self, ev):
        if ev.modifiers() & Qt.ControlModifier:
            delta = ev.angleDelta().y() / 120.0
            self.set_zoom(self.zoom * (1.15 ** delta), ev.position())
        else:
            super().wheelEvent(ev)


class PdfView(QWidget):
    """左缩略图 + 右画布。"""

    pageChanged = Signal(int, int)
    renderCost = Signal(float)

    def __init__(self, parent=None):
        super().__init__(parent)
        lay = QHBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(0)
        self.rail = QListWidget()
        self.rail.setFrameShape(QFrame.NoFrame)
        self.rail.setFixedWidth(132)
        self.rail.setIconSize(QSize(112, 150))
        self.rail.setSpacing(3)
        self.canvas = PdfCanvas()
        lay.addWidget(self.rail)
        lay.addWidget(self.canvas, 1)
        self.canvas.pageChanged.connect(self._sync_rail)
        self.canvas.pageChanged.connect(self.pageChanged)
        self.canvas.renderCost.connect(self.renderCost)
        self.rail.currentRowChanged.connect(self._rail_click)
        self._sig = _Signals()
        self._sig.thumb.connect(self._thumb_ready)

    def open(self, path: str) -> None:
        self.canvas.open(path)
        self.rail.clear()
        for i in range(self.canvas.page_count):
            it = QListWidgetItem(str(i + 1))
            it.setSizeHint(QSize(118, 158))
            it.setTextAlignment(Qt.AlignHCenter | Qt.AlignBottom)
            self.rail.addItem(it)
        self.canvas.fit_width()
        self.canvas.goto_page(1)
        self.rail.setCurrentRow(0)
        from PySide6.QtCore import QTimer
        QTimer.singleShot(0, self.canvas.fit_width)
        # 首屏画完再补缩略图，别抢首帧
        QTimer.singleShot(160, self._queue_all_thumbs)

    def _queue_all_thumbs(self):
        if self.canvas.doc is None:
            return
        sig = _Signals()
        sig.thumb.connect(self._thumb_ready)
        self._sig.cancelled = True          # 停掉上一份文档的队列
        self._sig = sig
        QThreadPool.globalInstance().start(
            _ThumbTask(self.canvas.path, self.canvas.page_count, 112, sig))

    def _thumb_ready(self, idx: int, img: QImage):
        it = self.rail.item(idx)
        if it is not None and not img.isNull():
            it.setIcon(QPixmap.fromImage(img))

    def _sync_rail(self, page: int, _total: int):
        if self.rail.currentRow() != page - 1:
            self.rail.blockSignals(True)
            self.rail.setCurrentRow(page - 1)
            self.rail.blockSignals(False)
            if 0 <= page - 1 < self.rail.count():
                self.rail.scrollToItem(self.rail.item(page - 1))

    def _rail_click(self, row: int):
        if row >= 0:
            self.canvas.goto_page(row + 1)

    # 统一接口
    def zoom_in(self):
        self.canvas.set_zoom(self.canvas.zoom * 1.2)

    def zoom_out(self):
        self.canvas.set_zoom(self.canvas.zoom / 1.2)

    def zoom_reset(self):
        self.canvas.set_zoom(1.0)

    def fit_width(self):
        self.canvas.fit_width()

    def goto_page(self, n: int):
        self.canvas.goto_page(n)

    def current_page(self):
        return self.canvas.current_page()

    def page_count(self):
        return self.canvas.page_count

    def search(self, needle, on_hit, on_done):
        self.canvas.search(needle, on_hit, on_done)

    def status_text(self) -> str:
        return f"缩放 {self.canvas.zoom*100:.0f}%"

    # ---------- 批注（PDF 原生批注） ----------
    def _clear_pix_cache(self):
        self.canvas._page_notes = {}
        self.canvas._cache.clear()
        self.canvas._cache_bytes = 0
        self.canvas.viewport().update()

    def comment_list(self):
        from .comments import pdf_list_annot
        if self.canvas.doc is None:
            return []
        return pdf_list_annot(self.canvas.doc)

    def add_comment_at(self, page_idx: int, x_pt: float, y_pt: float, text: str):
        doc = self.canvas.doc
        page = doc.load_page(int(page_idx))
        a = page.add_text_annot(fitz.Point(x_pt, y_pt), text, "Note")
        a.set_info(content=text, title="zgs7157")
        a.update()
        self._clear_pix_cache()
        self.save()
        return self.comment_list()

    def edit_comment(self, xref: int, text: str):
        from .comments import pdf_find_annot
        page, a = pdf_find_annot(self.canvas.doc, xref)
        if a is None:
            raise RuntimeError("找不到这条批注")
        info = dict(a.info or {})
        a.set_info(content=text, title=info.get("title") or "zgs7157")
        a.update()
        self._clear_pix_cache()
        self.save()
        return self.comment_list()

    def delete_comment(self, xref: int):
        from .comments import pdf_find_annot
        page, a = pdf_find_annot(self.canvas.doc, xref)
        if a is None:
            raise RuntimeError("找不到这条批注")
        page.delete_annot(a)
        self._clear_pix_cache()
        self.save()
        return self.comment_list()

    def jump_comment(self, page: int, rect_pt):
        self.canvas.goto_page(int(page))
        self.canvas.flash(int(page) - 1, rect_pt)

    def save(self, path: str | None = None):
        doc = self.canvas.doc
        if doc is None:
            return
        if path and os.path.abspath(path) != os.path.abspath(self.canvas.path):
            doc.save(path, garbage=3, deflate=True)
            self.canvas.path = path
            return
        try:
            doc.saveIncr()
        except Exception:
            tmp = self.canvas.path + ".ovnote_tmp"
            doc.save(tmp, garbage=3, deflate=True)
            doc.close()
            os.replace(tmp, self.canvas.path)
            self.canvas.doc = fitz.open(self.canvas.path)
        self._clear_pix_cache()
