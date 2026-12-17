"""PPTX 渲染：直接用 python-pptx 读形状树 + QPainter 绘制，不装 Office、不做转换。"""
from __future__ import annotations

import html

from PySide6.QtCore import QByteArray, QRectF, Qt
from PySide6.QtGui import QColor, QFont, QImage, QPainter, QPen, QTextDocument

EMU_PT = 12700.0


def _color(c, default=None) -> QColor | None:
    try:
        rgb = str(c.rgb)
        return QColor("#" + rgb)
    except Exception:
        return default


def _solid_fill(shape) -> QColor | None:
    try:
        f = shape.fill
        if f.type is not None and int(f.type) == 1:
            return _color(f.fore_color)
    except Exception:
        pass
    return None


def _line(shape) -> tuple[QColor, float]:
    col, w = QColor(0, 0, 0, 0), 0.0
    try:
        ln = shape.line
        if ln.fill.type is not None and int(ln.fill.type) == 1:
            c = _color(ln.color)
            if c:
                col = c
        if ln.width:
            w = ln.width / EMU_PT * 1.333
    except Exception:
        pass
    return col, w


def _text_html(tf, k: float = 1.0) -> str:
    out = []
    for para in tf.paragraphs:
        align = "left"
        try:
            a = int(para.alignment) if para.alignment is not None else 1
            align = {1: "left", 2: "center", 3: "right", 4: "justify"}.get(a, "left")
        except Exception:
            pass
        lvl = para.level or 0
        spans = []
        for run in para.runs:
            t = run.text
            if not t:
                continue
            css = []
            f = run.font
            size = 18.0
            try:
                if f.size is not None:
                    size = f.size.pt
                else:
                    size = 18.0
            except Exception:
                pass
            css.append(f"font-size:{size*k:.2f}pt")
            try:
                if f.bold:
                    css.append("font-weight:700")
                if f.italic:
                    css.append("font-style:italic")
                if f.underline:
                    css.append("text-decoration:underline")
            except Exception:
                pass
            col = None
            try:
                if f.color is not None and f.color.type is not None:
                    col = _color(f.color)
            except Exception:
                col = None
            if col:
                css.append(f"color:{col.name()}")
            try:
                if f.name:
                    css.append(f'font-family:"{f.name}"')
            except Exception:
                pass
            spans.append(f'<span style="{";".join(css)}">'
                         + html.escape(t).replace("\n", "<br>") + "</span>")
        if not spans:
            continue
        bullet = "· " if lvl else ""
        out.append(f'<p style="margin:0 0 {3*k:.2f}px 0;text-align:{align};'
                   f'margin-left:{lvl*18*k:.2f}px;text-indent:0">{bullet}{"".join(spans)}</p>')
    return "".join(out)


def _draw_text_frame(p: QPainter, tf, rect: QRectF, scale: float):
    if not tf or not tf.paragraphs:
        return
    k = scale * 9525.0
    src = _text_html(tf, k)
    if not src:
        return
    ml = (tf.margin_left or 91440) / EMU_PT * 1.333 * k
    mr = (tf.margin_right or 91440) / EMU_PT * 1.333 * k
    mt = (tf.margin_top or 45720) / EMU_PT * 1.333 * k
    mb = (tf.margin_bottom or 45720) / EMU_PT * 1.333 * k
    doc = QTextDocument()
    f = QFont("Microsoft YaHei")
    f.setPointSizeF(max(1.0, 18.0 * k))
    doc.setDefaultFont(f)
    doc.setDefaultStyleSheet("p{margin:0}")
    doc.setTextWidth(max(4.0, rect.width() - ml - mr))
    doc.setHtml(src)
    h = doc.size().height()
    anchor = 1
    try:
        anchor = int(tf.vertical_anchor) if tf.vertical_anchor is not None else 1
    except Exception:
        pass
    dy = 0.0
    if anchor == 3:
        dy = (rect.height() - mt - mb - h) / 2
    elif anchor == 4:
        dy = rect.height() - mb - h
    dy = max(0.0, dy)
    p.save()
    p.setClipRect(rect)
    p.translate(rect.x() + ml, rect.y() + mt + dy)
    p.setPen(QPen(QColor("#000000")))
    doc.drawContents(p, QRectF(0, 0, doc.textWidth(), max(h, 1)))
    p.restore()


def _draw_picture(p: QPainter, shape, rect: QRectF):
    try:
        blob = shape.image.blob
    except Exception:
        return
    img = QImage.fromData(QByteArray(blob))
    if img.isNull():
        return
    cl = max(0.0, float(getattr(shape, "crop_left", 0) or 0))
    cr = max(0.0, float(getattr(shape, "crop_right", 0) or 0))
    ct = max(0.0, float(getattr(shape, "crop_top", 0) or 0))
    cb = max(0.0, float(getattr(shape, "crop_bottom", 0) or 0))
    if cl or cr or ct or cb:
        w, h = img.width(), img.height()
        src = QRectF(w * cl, h * ct, w * max(0.02, 1 - cl - cr), h * max(0.02, 1 - ct - cb))
        img = img.copy(src.toRect())
    p.drawImage(rect, img)


def _draw_table(p: QPainter, shape, rect: QRectF, scale: float):
    tbl = shape.table
    rows = len(tbl.rows)
    cols = len(tbl.columns)
    if not rows or not cols:
        return
    widths = []
    for c in tbl.columns:
        widths.append((c.width or 0) / EMU_PT * 1.333 * scale)
    total = sum(widths) or rect.width()
    if abs(total - rect.width()) > 1:
        k = rect.width() / total
        widths = [w * k for w in widths]
    heights = []
    for r in tbl.rows:
        heights.append((r.height or 0) / EMU_PT * 1.333 * scale)
    th = sum(heights) or rect.height()
    if abs(th - rect.height()) > 1:
        k = rect.height() / th
        heights = [h * k for h in heights]
    y = rect.y()
    for ri in range(rows):
        x = rect.x()
        rh = heights[ri]
        for ci in range(cols):
            cw = widths[ci]
            cell = tbl.cell(ri, ci)
            crect = QRectF(x, y, cw, rh)
            fill = _solid_fill(cell)
            if fill is None:
                try:
                    if cell.fill.type is not None and int(cell.fill.type) == 1:
                        fill = _color(cell.fill.fore_color)
                except Exception:
                    pass
            if fill is not None:
                p.fillRect(crect, fill)
            p.setPen(QPen(QColor("#b9c0cc"), 1))
            p.setBrush(Qt.NoBrush)
            p.drawRect(crect)
            txt = cell.text.strip()
            if txt:
                _draw_text_frame(p, cell.text_frame,
                                 crect.adjusted(3 * scale * 9525, 1, -3 * scale * 9525, -1), scale)
            x += cw
        y += rh


def _draw_chart_placeholder(p: QPainter, rect: QRectF):
    p.fillRect(rect, QColor("#f4f6fa"))
    p.setPen(QPen(QColor("#c9cfda"), 1, Qt.DashLine))
    p.setBrush(Qt.NoBrush)
    p.drawRect(rect)
    p.setPen(QPen(QColor("#8b93a3")))
    f = QFont("Microsoft YaHei")
    f.setPointSizeF(11)
    p.setFont(f)
    p.drawText(rect, Qt.AlignCenter, "图表（原样保留，略缩略图）")


def _draw_shape(p: QPainter, shape, rect: QRectF, scale: float, depth: int = 0):
    if depth > 6:
        return
    st = None
    try:
        st = shape.shape_type
    except Exception:
        pass
    sti = int(st) if st is not None else -1

    # 组合
    if sti == 6:  # GROUP
        for s in shape.shapes:
            l = (s.left or 0)
            t = (s.top or 0)
            w = (s.width or 0)
            h = (s.height or 0)
            r = QRectF(rect.x() + l * scale, rect.y() + t * scale, w * scale, h * scale)
            _draw_shape(p, s, r, scale, depth + 1)
        return

    if sti == 13:  # PICTURE
        _draw_picture(p, shape, rect)
        return
    if sti == 19:  # TABLE
        _draw_table(p, shape, rect, scale)
        return
    if sti == 3:   # CHART
        _draw_chart_placeholder(p, rect)
        return
    if sti == 5:   # LINE / connector
        col, w = _line(shape)
        p.setPen(QPen(col if col.alpha() else QColor("#333"), max(1.0, w)))
        p.drawLine(rect.topLeft(), rect.bottomRight())
        return

    # 一般形状：底/边框/文字
    prst = None
    try:
        el = shape._element
        geom = el.xpath("./p:spPr/a:prstGeom/@prst")
        prst = geom[0] if geom else None
    except Exception:
        prst = None
    fill = _solid_fill(shape)
    col, lw = _line(shape)
    p.save()
    if fill is not None:
        p.setBrush(fill)
        p.setPen(Qt.NoPen)
        if prst in ("ellipse", "oval"):
            p.drawEllipse(rect)
        elif prst in ("roundRect", "round1Rect", "round2SameRect"):
            r = min(rect.width(), rect.height()) * 0.12
            p.drawRoundedRect(rect, r, r)
        else:
            p.drawRect(rect)
    if col.alpha() and lw > 0:
        p.setPen(QPen(col, lw))
        p.setBrush(Qt.NoBrush)
        if prst == "ellipse":
            p.drawEllipse(rect)
        elif prst in ("roundRect", "round1Rect", "round2SameRect"):
            r = min(rect.width(), rect.height()) * 0.12
            p.drawRoundedRect(rect, r, r)
        else:
            p.drawRect(rect)
    p.restore()
    try:
        if shape.has_text_frame:
            _draw_text_frame(p, shape.text_frame, rect, scale)
    except Exception:
        pass


def render_slide(prs, slide, p: QPainter, target: QRectF):
    """把一页幻灯片画到 target 矩形里。"""
    sw = float(prs.slide_width or 12192000)
    sh = float(prs.slide_height or 6858000)
    scale = target.width() / sw if sw else 1.0
    p.save()
    p.setRenderHint(QPainter.Antialiasing, True)
    p.setRenderHint(QPainter.SmoothPixmapTransform, True)
    p.setRenderHint(QPainter.TextAntialiasing, True)
    # 背景
    bg = QColor("#ffffff")
    try:
        f = slide.background.fill
        if f.type is not None and int(f.type) == 1:
            c = _color(f.fore_color)
            if c:
                bg = c
    except Exception:
        pass
    p.fillRect(target, bg)
    p.translate(target.topLeft())
    p.setClipRect(QRectF(0, 0, target.width(), target.height()))
    for shape in slide.shapes:
        try:
            l = float(shape.left or 0)
            t = float(shape.top or 0)
            w = float(shape.width or 0)
            h = float(shape.height or 0)
        except Exception:
            continue
        r = QRectF(l * scale, t * scale, w * scale, h * scale)
        if r.width() < 0.5 or r.height() < 0.5:
            continue
        if r.right() < -50 or r.bottom() < -50 or r.left() > target.width() + 50 \
                or r.top() > target.height() + 50:
            continue
        try:
            _draw_shape(p, shape, r, scale)
        except Exception:
            continue
    p.restore()
