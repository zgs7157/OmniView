"""演示文稿视图（可编辑）：选中 / 拖动 / 缩放 / 双击改字 / 字体段落 / 插入 / 幻灯片操作 / 撤销 / 保存。

编辑模型直接作用在 python-pptx 的对象树上，因此保存就是一次 prs.save()，
不需要「转换」也不会丢结构。撤销用整包快照（演示文稿通常几十 KB，快照成本可忽略）。
"""
from __future__ import annotations

import copy
import io
import os
import time

from PySide6.QtCore import QPointF, QRectF, QSize, Qt, QTimer, Signal
from PySide6.QtGui import (QColor, QFont, QImage, QPainter, QPen, QPixmap, QTextCursor)
from PySide6.QtWidgets import (QFrame, QHBoxLayout, QListWidget, QListWidgetItem, QTextEdit,
                               QVBoxLayout, QWidget)

from .pptx_render import render_slide

EMU_IN = 914400
THUMB_W, THUMB_H = 220, 124
HANDLE = 5                      # 控制点半边长（px）
UNDO_LIMIT = 30


def _deepcopy_el(el):
    return copy.deepcopy(el)


def set_text_preserve(tf, text: str):
    """把文本写回文本框，尽量沿用原来第一段第一run 的字体设置。"""
    size = bold = italic = underline = None
    color = name = None
    align = None
    for p in tf.paragraphs:
        for r in p.runs:
            try:
                size = r.font.size
                bold = r.font.bold
                italic = r.font.italic
                underline = r.font.underline
                name = r.font.name
                if r.font.color is not None and r.font.color.type is not None:
                    color = r.font.color.rgb
            except Exception:
                pass
            align = p.alignment
            break
        if size or bold:
            break
    tf.clear()
    lines = text.split("\n") if text else [""]
    tf.text = lines[0]
    for line in lines[1:]:
        p = tf.add_paragraph()
        p.text = line
    for p in tf.paragraphs:
        if align is not None:
            try:
                p.alignment = align
            except Exception:
                pass
        for r in p.runs:
            f = r.font
            try:
                if size is not None:
                    f.size = size
                if bold is not None:
                    f.bold = bold
                if italic is not None:
                    f.italic = italic
                if underline is not None:
                    f.underline = underline
                if color is not None:
                    f.color.rgb = color
                if name:
                    f.name = name
            except Exception:
                pass


class SlideCanvas(QWidget):
    renderCost = Signal(float)
    selectionChanged = Signal(object)
    modified = Signal()
    message = Signal(str)

    def __init__(self, parent=None):
        super().__init__(parent)
        self.prs = None
        self.slides = []
        self.idx = 0
        self.zoom_extra = 1.0
        self.pan = QPointF(0, 0)
        self.sel = None
        self._drag = None
        self._undo: list[bytes] = []
        self._redo: list[bytes] = []
        self.modified_flag = False
        self.editor: QTextEdit | None = None
        self.setMinimumSize(260, 160)
        self.setFocusPolicy(Qt.StrongFocus)
        self.setMouseTracking(True)
        self.setAutoFillBackground(True)

    # ---------- 打开 / 保存 ----------
    def open(self, path: str):
        from pptx import Presentation
        self.prs = Presentation(path)
        self.slides = list(self.prs.slides)
        self.idx = 0
        self.zoom_extra = 1.0
        self.pan = QPointF(0, 0)
        self.sel = None
        self._undo.clear()
        self._redo.clear()
        self.modified_flag = False
        self.update()

    def save(self, path: str | None = None):
        self._commit_editor()
        self.prs.save(path or self._path)
        self.modified_flag = False

    def bind_path(self, path: str):
        self._path = path

    # ---------- 撤销 ----------
    def snapshot(self):
        try:
            buf = io.BytesIO()
            self.prs.save(buf)
            self._undo.append(buf.getvalue())
            if len(self._undo) > UNDO_LIMIT:
                self._undo.pop(0)
            self._redo.clear()
        except Exception:
            pass

    def _mark(self):
        self.modified_flag = True
        self.modified.emit()

    def _reload(self, data: bytes):
        from pptx import Presentation
        self.prs = Presentation(io.BytesIO(data))
        self.slides = list(self.prs.slides)
        self.idx = max(0, min(len(self.slides) - 1, self.idx)) if self.slides else 0
        self.sel = None
        self.selectionChanged.emit(None)
        self.update()

    def undo(self):
        self._commit_editor()
        if not self._undo:
            self.message.emit("没有可撤销的操作")
            return
        try:
            buf = io.BytesIO()
            self.prs.save(buf)
            self._redo.append(buf.getvalue())
        except Exception:
            pass
        self._reload(self._undo.pop())
        self._mark()

    def redo(self):
        if not self._redo:
            self.message.emit("没有可重做的操作")
            return
        try:
            buf = io.BytesIO()
            self.prs.save(buf)
            self._undo.append(buf.getvalue())
        except Exception:
            pass
        self._reload(self._redo.pop())
        self._mark()

    # ---------- 几何 ----------
    def _geom(self) -> tuple[QRectF, float]:
        if not self.prs:
            return QRectF(), 1.0
        sw = float(self.prs.slide_width or 12192000)
        sh = float(self.prs.slide_height or 6858000)
        avail_w = max(60, self.width() - 40)
        avail_h = max(60, self.height() - 40)
        s = min(avail_w / sw, avail_h / sh) * self.zoom_extra
        w, h = sw * s, sh * s
        x = (self.width() - w) / 2 + self.pan.x()
        y = (self.height() - h) / 2 + self.pan.y()
        return QRectF(x, y, w, h), s          # s = px per EMU

    def _shape_rect(self, shape, target: QRectF, s: float) -> QRectF:
        return QRectF(target.x() + (shape.left or 0) * s,
                      target.y() + (shape.top or 0) * s,
                      (shape.width or 0) * s,
                      (shape.height or 0) * s)

    def _handles(self) -> list[QRectF]:
        if self.sel is None:
            return []
        target, s = self._geom()
        r = self._shape_rect(self.sel, target, s)
        pts = [(r.left(), r.top()), (r.center().x(), r.top()), (r.right(), r.top()),
               (r.right(), r.center().y()), (r.right(), r.bottom()),
               (r.center().x(), r.bottom()), (r.left(), r.bottom()),
               (r.left(), r.center().y())]
        return [QRectF(x - HANDLE, y - HANDLE, HANDLE * 2, HANDLE * 2) for x, y in pts]

    # ---------- 绘制 ----------
    def paintEvent(self, ev):
        p = QPainter(self)
        p.fillRect(self.rect(), QColor("#1b1f27"))
        if not self.slides:
            return
        target, s = self._geom()
        p.setPen(Qt.NoPen)
        p.fillRect(target.adjusted(4, 5, 4, 5), QColor(0, 0, 0, 120))
        t0 = time.perf_counter()
        try:
            render_slide(self.prs, self.slides[self.idx], p, target)
        except Exception:
            pass
        self.renderCost.emit((time.perf_counter() - t0) * 1000)
        p.setPen(QColor(0, 0, 0, 60))
        p.setBrush(Qt.NoBrush)
        p.drawRect(target)
        if self.sel is not None:
            r = self._shape_rect(self.sel, target, s)
            pen = QPen(QColor("#4c8dff"), 1.6, Qt.DashLine)
            p.setPen(pen)
            p.setBrush(Qt.NoBrush)
            p.drawRect(r)
            p.setPen(QPen(QColor("#4c8dff"), 1))
            p.setBrush(QColor("#ffffff"))
            for h in self._handles():
                p.drawRect(h)

    # ---------- 命中 ----------
    def _hit(self, pos: QPointF):
        if not self.slides:
            return None
        target, s = self._geom()
        for shape in reversed(list(self.slides[self.idx].shapes)):
            try:
                r = self._shape_rect(shape, target, s)
            except Exception:
                continue
            if r.width() < 1 or r.height() < 1:
                continue
            if r.adjusted(-2, -2, 2, 2).contains(pos):
                return shape
        return None

    def _hit_handle(self, pos: QPointF) -> int:
        for i, h in enumerate(self._handles()):
            if h.adjusted(-3, -3, 3, 3).contains(pos):
                return i
        return -1

    def select(self, shape):
        if shape is self.sel:
            return
        self.sel = shape
        self.selectionChanged.emit(shape)
        self.update()

    # ---------- 鼠标 ----------
    def mousePressEvent(self, ev):
        self._commit_editor()
        pos = ev.position()
        if ev.button() == Qt.MiddleButton:
            self._drag = {"mode": "pan", "start": pos, "pan0": QPointF(self.pan)}
            self.setCursor(Qt.ClosedHandCursor)
            return
        if ev.button() != Qt.LeftButton:
            return
        self.setFocus()
        hi = self._hit_handle(pos)
        if hi >= 0 and self.sel is not None:
            self.snapshot()
            self._drag = {"mode": "resize", "handle": hi, "start": pos,
                          "l": self.sel.left, "t": self.sel.top,
                          "w": self.sel.width, "h": self.sel.height,
                          "changed": False}
            return
        shape = self._hit(pos)
        self.select(shape)
        if shape is not None:
            self.snapshot()
            self._drag = {"mode": "move", "start": pos, "l": shape.left,
                          "t": shape.top, "changed": False}

    def mouseMoveEvent(self, ev):
        pos = ev.position()
        d = self._drag
        if d is None:
            if self.sel is not None:
                hi = self._hit_handle(pos)
                cursors = [Qt.SizeFDiagCursor, Qt.SizeVerCursor, Qt.SizeBDiagCursor,
                           Qt.SizeHorCursor, Qt.SizeFDiagCursor, Qt.SizeVerCursor,
                           Qt.SizeBDiagCursor, Qt.SizeHorCursor]
                self.setCursor(cursors[hi] if hi >= 0 else Qt.ArrowCursor)
            else:
                self.setCursor(Qt.ArrowCursor)
            return
        target, s = self._geom()
        if d["mode"] == "pan":
            self.pan = d["pan0"] + (pos - d["start"])
            self.update()
            return
        dx = (pos.x() - d["start"].x()) / s
        dy = (pos.y() - d["start"].y()) / s
        if abs(dx) < 1 and abs(dy) < 1:
            return
        d["changed"] = True
        if d["mode"] == "move" and self.sel is not None:
            self.sel.left = int(d["l"] + dx)
            self.sel.top = int(d["t"] + dy)
        elif d["mode"] == "resize" and self.sel is not None:
            l, t, w, h = d["l"], d["t"], d["w"], d["h"]
            hi = d["handle"]
            if hi in (0, 6, 7):
                l, w = l + dx, w - dx
            if hi in (2, 3, 4):
                w = w + dx
            if hi in (0, 1, 2):
                t, h = t + dy, h - dy
            if hi in (4, 5, 6):
                h = h + dy
            if w < 20000:
                w = 20000
            if h < 20000:
                h = 20000
            self.sel.left, self.sel.top = int(l), int(t)
            self.sel.width, self.sel.height = int(w), int(h)
        self.update()

    def mouseReleaseEvent(self, ev):
        d = self._drag
        self._drag = None
        self.setCursor(Qt.ArrowCursor)
        if not d:
            return
        if d["mode"] in ("move", "resize"):
            if d.get("changed"):
                self._mark()
                self.selectionChanged.emit(self.sel)
            elif self._undo:
                self._undo.pop()

    def mouseDoubleClickEvent(self, ev):
        shape = self._hit(ev.position())
        if shape is None:
            return
        self.select(shape)
        try:
            if not shape.has_text_frame:
                return
        except Exception:
            return
        self._open_editor(shape)

    # ---------- 文字编辑 ----------
    def _open_editor(self, shape):
        target, s = self._geom()
        r = self._shape_rect(shape, target, s)
        pt = 18.0
        align = None
        try:
            for p in shape.text_frame.paragraphs:
                if p.alignment is not None:
                    align = p.alignment
                if p.font.size:
                    pt = p.font.size.pt
                    break
                hit = False
                for r0 in p.runs:
                    if r0.font.size:
                        pt = r0.font.size.pt
                        hit = True
                        break
                if hit:
                    break
        except Exception:
            pass
        px = pt * 12700 * s                    # 1pt = 12700 EMU
        ed = QTextEdit(self)
        ed.setPlainText(shape.text_frame.text)
        ed.setFrameShape(QFrame.NoFrame)
        ed.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        ed.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        f = QFont("Microsoft YaHei")
        f.setPointSizeF(max(6.0, min(200.0, px * 0.75)))
        ed.setFont(f)
        if align is not None:
            from pptx.enum.text import PP_ALIGN
            ed.setAlignment({PP_ALIGN.CENTER: Qt.AlignHCenter,
                             PP_ALIGN.RIGHT: Qt.AlignRight,
                             PP_ALIGN.JUSTIFY: Qt.AlignJustify}.get(align, Qt.AlignLeft))
        # 垂直居中：按行数估一下文本高度，换算成上内边距
        pad = 3
        try:
            from pptx.enum.text import MSO_ANCHOR
            va = shape.text_frame.vertical_anchor
            lines = max(1, len(shape.text_frame.text.split("\n")))
            text_h = lines * px * 1.32
            if va == MSO_ANCHOR.MIDDLE and r.height() > text_h:
                pad = int((r.height() - text_h) / 2)
        except Exception:
            pass
        ed.setGeometry(r.adjusted(1, 1, -1, -1).toRect())
        qpt = max(6.0, min(200.0, px * 0.75))
        ed.setStyleSheet(
            "QTextEdit{background:#ffffff;color:#111;border:1.5px solid #4c8dff;"
            f"font-family:'Microsoft YaHei';font-size:{qpt:.1f}pt;"
            f"padding:{pad}px 4px;}}")
        ed.show()
        ed.setFocus()
        ed.selectAll()
        ed.installEventFilter(self)
        self.editor = ed
        self._editing_shape = shape
        self.message.emit("编辑文字，Ctrl+Enter 或点击空白处完成，Esc 取消")

    def eventFilter(self, obj, ev):
        if self.editor is not None and obj is self.editor:
            from PySide6.QtCore import QEvent
            if ev.type() == QEvent.FocusOut:
                self._commit_editor()
            elif ev.type() == QEvent.KeyPress:
                if ev.key() == Qt.Key_Escape:
                    self._cancel_editor()
                    return True
                if ev.key() in (Qt.Key_Return, Qt.Key_Enter) and ev.modifiers() & Qt.ControlModifier:
                    self._commit_editor()
                    return True
        return super().eventFilter(obj, ev)

    def _commit_editor(self):
        ed = self.editor
        if ed is None:
            return
        shape = getattr(self, "_editing_shape", None)
        text = ed.toPlainText()
        self.editor = None
        self._editing_shape = None
        ed.removeEventFilter(self)
        ed.deleteLater()
        if shape is None:
            return
        old = ""
        try:
            old = shape.text_frame.text
        except Exception:
            pass
        if text == old:
            self.update()
            return
        self.snapshot()
        try:
            set_text_preserve(shape.text_frame, text)
            self._mark()
        except Exception as e:
            self.message.emit(f"改文字失败：{e}")
        self.selectionChanged.emit(self.sel)
        self.update()

    def _cancel_editor(self):
        ed = self.editor
        self.editor = None
        self._editing_shape = None
        if ed is not None:
            ed.removeEventFilter(self)
            ed.deleteLater()
        self.update()

    # ---------- 键盘 ----------
    def keyPressEvent(self, ev):
        if self.editor is not None:
            return super().keyPressEvent(ev)
        k = ev.key()
        if self.sel is not None:
            step = 10 if ev.modifiers() & Qt.ShiftModifier else 1
            dx = dy = 0
            if k == Qt.Key_Left:
                dx = -step
            elif k == Qt.Key_Right:
                dx = step
            elif k == Qt.Key_Up:
                dy = -step
            elif k == Qt.Key_Down:
                dy = step
            if dx or dy:
                self.snapshot()
                self.sel.left = int((self.sel.left or 0) + dx * 12700)
                self.sel.top = int((self.sel.top or 0) + dy * 12700)
                self._mark()
                self.update()
                return
            if k in (Qt.Key_Delete, Qt.Key_Backspace):
                self.delete_selected()
                return
        if k == Qt.Key_Escape:
            self.select(None)
            return
        super().keyPressEvent(ev)

    # ---------- 对象操作 ----------
    def delete_selected(self):
        if self.sel is None:
            return
        self.snapshot()
        try:
            el = self.sel._element
            el.getparent().remove(el)
        except Exception:
            pass
        self.sel = None
        self.selectionChanged.emit(None)
        self._mark()
        self.update()

    def _add(self, fn):
        if not self.slides:
            return None
        self.snapshot()
        try:
            shape = fn(self.slides[self.idx])
        except Exception as e:
            self.message.emit(f"插入失败：{e}")
            return None
        self._mark()
        self.select(shape)
        self.update()
        return shape

    def insert_textbox(self):
        from pptx.util import Inches
        sw = (self.prs.slide_width or 12192000) / EMU_IN
        sh = (self.prs.slide_height or 6858000) / EMU_IN

        def f(slide):
            tb = slide.shapes.add_textbox(Inches(sw * 0.25), Inches(sh * 0.35),
                                          Inches(sw * 0.5), Inches(1.2))
            tb.text_frame.word_wrap = True
            tb.text_frame.text = "双击编辑文字"
            return tb
        s = self._add(f)
        if s is not None:
            self._open_editor(s)
        return s

    def insert_shape(self, kind: str):
        from pptx.dml.color import RGBColor
        from pptx.enum.shapes import MSO_SHAPE
        from pptx.util import Emu, Inches
        mapping = {"rect": MSO_SHAPE.RECTANGLE, "oval": MSO_SHAPE.OVAL,
                   "arrow": MSO_SHAPE.RIGHT_ARROW, "line": MSO_SHAPE.RECTANGLE}
        sw = (self.prs.slide_width or 12192000) / EMU_IN
        sh = (self.prs.slide_height or 6858000) / EMU_IN

        def f(slide):
            if kind == "line":
                ln = slide.shapes.add_connector(1, Inches(sw * 0.3), Inches(sh * 0.5),
                                                Inches(sw * 0.7), Inches(sh * 0.5))
                ln.line.color.rgb = RGBColor(0x33, 0x3A, 0x45)
                ln.line.width = Emu(19050)
                return ln
            sp = slide.shapes.add_shape(mapping[kind], Inches(sw * 0.35), Inches(sh * 0.35),
                                        Inches(sw * 0.3), Inches(sh * 0.28))
            sp.fill.solid()
            sp.fill.fore_color.rgb = RGBColor(0x4C, 0x8D, 0xFF)
            sp.line.fill.background()
            try:
                sp.text_frame.text = ""
            except Exception:
                pass
            return sp
        return self._add(f)

    def insert_picture(self, path: str):
        from pptx.util import Inches
        sw = (self.prs.slide_width or 12192000) / EMU_IN
        sh = (self.prs.slide_height or 6858000) / EMU_IN

        def f(slide):
            return slide.shapes.add_picture(path, Inches(sw * 0.25), Inches(sh * 0.2),
                                            width=Inches(sw * 0.5))
        return self._add(f)

    def paste_shape(self):
        if self.sel is None:
            return
        self.snapshot()
        try:
            el = _deepcopy_el(self.sel._element)
            parent = self.sel._element.getparent()
            ids = []
            for e in parent.iter():
                if e.tag.endswith("}cNvPr") and e.get("id"):
                    try:
                        ids.append(int(e.get("id")))
                    except Exception:
                        pass
            new_id = (max(ids) + 1) if ids else 2
            for e in el.iter():
                if e.tag.endswith("}cNvPr"):
                    e.set("id", str(new_id))
                    break
            off = 180000
            for e in el.iter():
                if e.tag.endswith("}off"):
                    e.set("x", str(int(e.get("x", "0")) + off))
                    e.set("y", str(int(e.get("y", "0")) + off))
                    break
            parent.append(el)
            shapes = list(self.slides[self.idx].shapes)
            self._mark()
            self.select(shapes[-1] if shapes else None)
            self.update()
        except Exception as e:
            self.message.emit(f"复制失败：{e}")

    # ---------- 幻灯片操作 ----------
    def add_slide(self, layout_index: int = 6):
        if not self.slides:
            return
        self.snapshot()
        try:
            layouts = list(self.prs.slide_layouts)
            lay = layouts[min(layout_index, len(layouts) - 1)]
            self.prs.slides.add_slide(lay)
            self.slides = list(self.prs.slides)
            self.idx = len(self.slides) - 1
            self.sel = None
            self.selectionChanged.emit(None)
            self._mark()
            self.update()
        except Exception as e:
            self.message.emit(f"新建页失败：{e}")

    def delete_slide(self):
        if len(self.slides) <= 1:
            self.message.emit("至少保留一页")
            return
        self.snapshot()
        try:
            lst = self.prs.slides._sldIdLst
            items = list(lst)
            lst.remove(items[self.idx])
            self.slides = list(self.prs.slides)
            self.idx = min(self.idx, len(self.slides) - 1)
            self.sel = None
            self.selectionChanged.emit(None)
            self._mark()
            self.update()
        except Exception as e:
            self.message.emit(f"删除失败：{e}")

    def move_slide(self, delta: int):
        if not self.slides:
            return
        j = self.idx + delta
        if not (0 <= j < len(self.slides)):
            return
        self.snapshot()
        try:
            lst = self.prs.slides._sldIdLst
            items = list(lst)
            lst.remove(items[self.idx])
            lst.insert(j, items[self.idx])
            self.slides = list(self.prs.slides)
            self.idx = j
            self._mark()
            self.update()
            self.selectionChanged.emit(self.sel)
        except Exception as e:
            self.message.emit(f"移动失败：{e}")

    # ---------- 格式 ----------
    def fmt(self, **kw):
        if self.sel is None:
            return
        try:
            if not self.sel.has_text_frame:
                return
        except Exception:
            return
        self.snapshot()
        from pptx.util import Pt
        for p in self.sel.text_frame.paragraphs:
            if "align" in kw:
                try:
                    p.alignment = kw["align"]
                except Exception:
                    pass
            for r in p.runs:
                f = r.font
                try:
                    if "size" in kw:
                        f.size = Pt(kw["size"])
                    if "bold" in kw:
                        f.bold = kw["bold"]
                    if "italic" in kw:
                        f.italic = kw["italic"]
                    if "underline" in kw:
                        f.underline = kw["underline"]
                    if "color" in kw:
                        f.color.rgb = kw["color"]
                except Exception:
                    pass
        self._mark()
        self.update()
        self.selectionChanged.emit(self.sel)

    def current_fmt(self) -> dict:
        out = {"size": None, "bold": False, "italic": False, "underline": False,
               "has_text": False}
        if self.sel is None:
            return out
        try:
            if not self.sel.has_text_frame:
                return out
            out["has_text"] = True
            for p in self.sel.text_frame.paragraphs:
                if p.font.size:
                    out["size"] = round(p.font.size.pt, 1)
                    return out
                for r in p.runs:
                    if r.font.size:
                        out["size"] = round(r.font.size.pt, 1)
                    out["bold"] = bool(r.font.bold)
                    out["italic"] = bool(r.font.italic)
                    out["underline"] = bool(r.font.underline)
                    if out["size"] is not None:
                        return out
            return out
        except Exception:
            pass
        return out


class SlideView(QWidget):
    pageChanged = Signal(int, int)
    renderCost = Signal(float)
    selectionChanged = Signal(object)
    modified = Signal()
    message = Signal(str)

    can_edit = True

    def __init__(self, parent=None):
        super().__init__(parent)
        lay = QHBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(0)
        self.rail = QListWidget()
        self.rail.setFrameShape(QFrame.NoFrame)
        self.rail.setFixedWidth(152)
        self.rail.setIconSize(QSize(THUMB_W // 2, THUMB_H // 2))
        self.rail.setSpacing(4)
        self.canvas = SlideCanvas()
        lay.addWidget(self.rail)
        lay.addWidget(self.canvas, 1)
        self.rail.currentRowChanged.connect(self._on_rail)
        self.canvas.renderCost.connect(self.renderCost)
        self.canvas.selectionChanged.connect(self.selectionChanged)
        self.canvas.modified.connect(self.modified)
        self.canvas.message.connect(self.message)
        self.canvas.modified.connect(self._refresh_thumbs_later)
        self._thumb_timer = QTimer(self)
        self._thumb_timer.setInterval(16)
        self._thumb_timer.timeout.connect(self._next_thumb)
        self._thumb_i = 0
        self._prs = None
        self.path = ""

    def open(self, path: str):
        self.path = path
        self.canvas.open(path)
        self.canvas.bind_path(path)
        self._prs = self.canvas.prs
        self._rebuild_rail()
        self.rail.setCurrentRow(0)
        self.canvas.idx = 0
        self._thumb_i = 0
        QTimer.singleShot(140, self._thumb_timer.start)

    def _rebuild_rail(self):
        self.rail.blockSignals(True)
        self.rail.clear()
        for i in range(len(self.canvas.slides)):
            it = QListWidgetItem(str(i + 1))
            it.setSizeHint(QSize(138, 86))
            it.setTextAlignment(Qt.AlignHCenter | Qt.AlignBottom)
            self.rail.addItem(it)
        self.rail.blockSignals(False)
        self._thumb_i = 0

    def _refresh_thumbs_later(self):
        self._rebuild_rail()
        self.rail.blockSignals(True)
        self.rail.setCurrentRow(self.canvas.idx)
        self.rail.blockSignals(False)
        QTimer.singleShot(60, self._thumb_timer.start)

    def _next_thumb(self):
        if self._thumb_i >= len(self.canvas.slides):
            self._thumb_timer.stop()
            return
        i = self._thumb_i
        self._thumb_i += 1
        try:
            img = QImage(THUMB_W, THUMB_H, QImage.Format_RGB32)
            img.fill(QColor("#ffffff"))
            p = QPainter(img)
            render_slide(self.canvas.prs, self.canvas.slides[i], p,
                         QRectF(0, 0, THUMB_W, THUMB_H))
            p.end()
            it = self.rail.item(i)
            if it is not None:
                it.setIcon(QPixmap.fromImage(img))
        except Exception:
            pass

    def _on_rail(self, row: int):
        if row < 0:
            return
        self.canvas._commit_editor()
        self.canvas.idx = row
        self.canvas.sel = None
        self.canvas.selectionChanged.emit(None)
        self.canvas.update()
        self.pageChanged.emit(row + 1, len(self.canvas.slides))

    # 接口
    def zoom_in(self):
        self.canvas.zoom_extra = min(6.0, self.canvas.zoom_extra * 1.15)
        self.canvas.update()

    def zoom_out(self):
        self.canvas.zoom_extra = max(0.35, self.canvas.zoom_extra / 1.15)
        self.canvas.update()

    def zoom_reset(self):
        self.canvas.zoom_extra = 1.0
        self.canvas.pan = QPointF(0, 0)
        self.canvas.update()

    def fit_width(self):
        self.zoom_reset()

    def goto_page(self, n: int):
        n = max(1, min(len(self.canvas.slides), n))
        self.rail.setCurrentRow(n - 1)

    def current_page(self):
        return self.canvas.idx + 1

    def page_count(self):
        return len(self.canvas.slides)

    def search(self, needle, on_hit, on_done):
        if not needle:
            on_done(0)
            return
        hits = 0
        for s in self.canvas.slides:
            try:
                for sh in s.shapes:
                    if sh.has_text_frame and needle in sh.text_frame.text:
                        hits += 1
            except Exception:
                continue
        on_done(hits)

    def status_text(self):
        n = len(self.canvas.slides)
        return f"{n} 页 · 可编辑"

    # 编辑接口
    def save(self, path: str | None = None):
        target = path or self.path
        self.canvas.save(target)
        self.path = target
        self.canvas.bind_path(target)

    def undo(self):
        self.canvas.undo()
        self._after_structural()

    def redo(self):
        self.canvas.redo()
        self._after_structural()

    def _after_structural(self):
        if len(self.canvas.slides) != self.rail.count():
            self._rebuild_rail()
        self.rail.blockSignals(True)
        self.rail.setCurrentRow(self.canvas.idx)
        self.rail.blockSignals(False)
        self._thumb_i = 0
        self._thumb_timer.start()

    def add_slide(self, layout_index=6):
        self.canvas.add_slide(layout_index)
        self._after_structural()

    def delete_slide(self):
        self.canvas.delete_slide()
        self._after_structural()

    def move_slide(self, delta):
        self.canvas.move_slide(delta)
        self._after_structural()

    def insert_textbox(self):
        self.canvas.insert_textbox()

    def insert_shape(self, kind):
        self.canvas.insert_shape(kind)

    def insert_picture(self, path):
        self.canvas.insert_picture(path)

    def delete_selected(self):
        self.canvas.delete_selected()

    def paste_shape(self):
        self.canvas.paste_shape()
