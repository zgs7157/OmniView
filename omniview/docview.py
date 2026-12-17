"""文档视图：DOCX 解析成轻量块结构，按需分段灌入 QTextDocument（不一次性建全文）。"""
from __future__ import annotations

import base64
import html
import io
import os
import re

from PySide6.QtCore import Qt, QTimer, Signal
from PySide6.QtGui import QFont, QTextCursor, QTextCharFormat, QColor, QTextDocument
from PySide6.QtWidgets import QFrame, QTextEdit, QVBoxLayout, QWidget

CHUNK = 22                      # 每次灌入的块数
IMG_MAX_W = 1400                # 内嵌图片最大宽（超出的先缩，避免吃内存）
IMG_QUALITY = 78

BASE_CSS = """
body { font-family: "Microsoft YaHei", "Segoe UI"; font-size: 10.5pt; color: #1b1e24; }
p { margin: 0 0 6px 0; line-height: 150%; }
h1 { font-size: 20pt; margin: 14px 0 10px 0; }
h2 { font-size: 16pt; margin: 12px 0 8px 0; }
h3 { font-size: 13.5pt; margin: 10px 0 6px 0; }
h4, h5, h6 { font-size: 11.5pt; margin: 8px 0 4px 0; }
table { border-collapse: collapse; margin: 8px 0; }
td, th { border: 1px solid #c9cfda; padding: 4px 7px; font-size: 10pt; }
th { background: #eef1f6; }
code { background: #f1f3f7; font-family: Consolas, monospace; font-size: 9.8pt; }
pre { background: #f4f6fa; border: 1px solid #e0e5ee; padding: 8px; }
"""


def _esc(s: str) -> str:
    return html.escape(s, quote=False)


def _ns():
    from docx.oxml.ns import qn
    return qn("a:blip"), qn("r:embed")


BLIP = EMBED = None          # 首次使用时填充，避免模块导入即拉进 docx


class DocView(QWidget):
    pageChanged = Signal(int, int)
    renderCost = Signal(float)
    modified = Signal()
    message = Signal(str)

    can_edit = True

    def __init__(self, parent=None):
        super().__init__(parent)
        v = QVBoxLayout(self)
        v.setContentsMargins(0, 0, 0, 0)
        self.edit = QTextEdit()
        self.edit.setReadOnly(True)
        self.edit.setFrameShape(QFrame.NoFrame)
        self.edit.setLineWrapMode(QTextEdit.WidgetWidth)
        self.edit.document().setDocumentMargin(28)
        self.edit.document().setDefaultStyleSheet(BASE_CSS)
        self.edit.setVerticalScrollBarPolicy(Qt.ScrollBarAsNeeded)
        v.addWidget(self.edit)
        self._blocks: list[str] = []
        self._pos = 0
        self._img_cache: dict[str, str] = {}
        self._steps = 0
        self.edit.verticalScrollBar().valueChanged.connect(self._maybe_more)
        self._has_more = False
        self.path = ""
        self.modified_flag = False
        self._editing = False
        self._doc = None
        self._paras: list = []
        self._orig: list[str] = []
        self.edit.textChanged.connect(self._on_changed)

    def _on_changed(self):
        if self._editing:
            self.modified_flag = True
            self.modified.emit()

    # ---------- 打开 ----------
    def open(self, path: str):
        self.path = path
        self._editing = False
        self._doc = None
        self.modified_flag = False
        self.edit.setReadOnly(True)
        self.edit.blockSignals(True)
        self.edit.clear()
        self.edit.blockSignals(False)
        self._pos = 0
        self._steps = 0
        self._blocks = []
        self._img_cache.clear()
        ext = os.path.splitext(path)[1].lower()
        if ext in (".docx", ".docm"):
            self._blocks = self._parse_docx(path)
        elif ext in (".md", ".markdown"):
            self._blocks = self._parse_md(path)
        else:
            self._blocks = self._parse_text(path)
        self._load_chunk(first=True)

    # ---------- DOCX ----------
    def _parse_docx(self, path: str) -> list[str]:
        global BLIP, EMBED
        from docx import Document
        from docx.table import Table
        from docx.text.paragraph import Paragraph
        if BLIP is None:
            BLIP, EMBED = _ns()
        doc = Document(path)
        out: list[str] = []
        body = doc.element.body
        for child in body.iterchildren():
            tag = child.tag.rsplit("}", 1)[-1]
            if tag == "p":
                frag = self._para_html(Paragraph(child, doc), doc)
                if frag:
                    out.append(frag)
            elif tag == "tbl":
                out.append(self._table_html(Table(child, doc), doc))
        if not out:
            out.append("<p>（空文档）</p>")
        return out

    def _image_uri(self, rid: str, doc) -> str | None:
        if rid in self._img_cache:
            return self._img_cache[rid]
        try:
            part = doc.part.related_parts[rid]
            blob = part.blob
            from PIL import Image
            im = Image.open(io.BytesIO(blob))
            if im.width > IMG_MAX_W:
                h = int(im.height * IMG_MAX_W / im.width)
                im = im.convert("RGB").resize((IMG_MAX_W, h), Image.LANCZOS)
            buf = io.BytesIO()
            if im.mode in ("RGBA", "P", "LA"):
                im.save(buf, "PNG", optimize=True)
                mime = "image/png"
            else:
                im.convert("RGB").save(buf, "JPEG", quality=IMG_QUALITY, optimize=True)
                mime = "image/jpeg"
            uri = f"data:{mime};base64," + base64.b64encode(buf.getvalue()).decode()
        except Exception:
            return None
        self._img_cache[rid] = uri
        return uri

    def _para_html(self, p, doc) -> str:
        style = (p.style.name or "").lower()
        level = 0
        m = re.match(r"heading (\d)", style)
        if m:
            level = int(m.group(1))
        align = ""
        try:
            a = p.alignment
            if a is not None and int(a) == 1:
                align = "text-align:center;"
            elif a is not None and int(a) == 3:
                align = "text-align:justify;"
            elif a is not None and int(a) == 2:
                align = "text-align:right;"
        except Exception:
            pass

        parts, has_img = [], False
        for run in p.runs:
            rid = None
            for blip in run._element.iter(BLIP):
                rid = blip.get(EMBED)
                if rid:
                    break
            if rid:
                uri = self._image_uri(rid, doc)
                if uri:
                    parts.append(f'<img src="{uri}" width="{min(IMG_MAX_W, 620)}">')
                    has_img = True
                continue
            txt = run.text
            if not txt:
                continue
            t = _esc(txt)
            css = []
            try:
                if run.bold:
                    css.append("font-weight:bold")
                if run.italic:
                    css.append("font-style:italic")
                if run.underline:
                    css.append("text-decoration:underline")
                f = run.font
                if f.size is not None:
                    css.append(f"font-size:{f.size.pt:.1f}pt")
                col = None
                try:
                    if f.color is not None and f.color.rgb is not None:
                        col = f.color.rgb
                except Exception:
                    col = None
                if col is not None:
                    css.append(f"color:#{col}")
                if f.name:
                    css.append(f'font-family:"{f.name}"')
            except Exception:
                pass
            parts.append(f'<span style="{";".join(css)}">{t.replace(chr(10), "<br>")}</span>')
        inner = "".join(parts)
        if not inner.strip():
            return "" if not has_img else f'<p style="{align}">{inner}</p>'
        if level:
            return f'<h{level} style="{align}">{inner}</h{level}>'
        bullet = "• " if style.startswith("list") else ""
        return f'<p style="{align}">{bullet}{inner}</p>'

    def _table_html(self, table, doc) -> str:
        rows = []
        for row in table.rows:
            cells = []
            for cell in row.cells:
                texts = []
                for p in cell.paragraphs:
                    t = "".join(r.text for r in p.runs)
                    if t.strip():
                        texts.append(_esc(t))
                cells.append("<br>".join(texts) or "&nbsp;")
            rows.append("<tr>" + "".join(f"<td>{c}</td>" for c in cells) + "</tr>")
        return "<table>" + "".join(rows) + "</table>"

    # ---------- 纯文本 / Markdown ----------
    def _read_text(self, path: str) -> str:
        raw = open(path, "rb").read()
        for enc in ("utf-8-sig", "gb18030", "utf-16"):
            try:
                return raw.decode(enc)
            except Exception:
                continue
        return raw.decode("utf-8", "replace")

    def _parse_text(self, path: str) -> list[str]:
        txt = self._read_text(path).replace("\r\n", "\n")
        out = []
        for para in txt.split("\n"):
            if para.strip():
                out.append(f"<p>{_esc(para)}</p>")
            else:
                out.append("<p>&nbsp;</p>")
        return out or ["<p>（空文件）</p>"]

    def _parse_md(self, path: str) -> list[str]:
        txt = self._read_text(path).replace("\r\n", "\n")
        out, in_code = [], False
        for line in txt.split("\n"):
            if line.strip().startswith("```"):
                in_code = not in_code
                out.append("<pre>" if in_code else "</pre>")
                continue
            if in_code:
                out.append(_esc(line) + "<br>")
                continue
            m = re.match(r"^(#{1,6})\s+(.*)$", line)
            if m:
                lv = len(m.group(1))
                out.append(f"<h{lv}>{self._md_inline(m.group(2))}</h{lv}>")
            elif re.match(r"^\s*[-*+]\s+", line):
                out.append(f"<p>• {self._md_inline(re.sub(r'^\s*[-*+]\s+', '', line))}</p>")
            elif line.strip():
                out.append(f"<p>{self._md_inline(line)}</p>")
            else:
                out.append("<p>&nbsp;</p>")
        return out

    @staticmethod
    def _md_inline(s: str) -> str:
        s = _esc(s)
        s = re.sub(r"\*\*(.+?)\*\*", r"<b>\1</b>", s)
        s = re.sub(r"`(.+?)`", r"<code>\1</code>", s)
        s = re.sub(r"\[(.+?)\]\((.+?)\)", r'<a href="\2">\1</a>', s)
        return s

    # ---------- 分段灌入 ----------
    def _load_chunk(self, first: bool = False):
        if self._pos >= len(self._blocks):
            self._has_more = False
            return
        cur = self.edit.textCursor()
        cur.movePosition(QTextCursor.End)
        self.edit.setTextCursor(cur)
        chunk = self._blocks[self._pos:self._pos + CHUNK]
        self._pos += len(chunk)
        self.edit.append("".join(chunk))
        self._has_more = self._pos < len(self._blocks)
        if first:
            self.edit.moveCursor(QTextCursor.Start)

    def _maybe_more(self, _v):
        if not self._has_more:
            return
        sb = self.edit.verticalScrollBar()
        if sb.maximum() > 0 and sb.value() > sb.maximum() - sb.pageStep() * 1.6:
            # 空闲时再灌，避免滚动卡顿
            QTimer.singleShot(0, self._load_chunk)

    # ---------- 接口 ----------
    def zoom_in(self):
        self.edit.zoomIn(1)
        self._steps += 1

    def zoom_out(self):
        if self._steps <= 0:
            return
        self.edit.zoomOut(1)
        self._steps -= 1

    def zoom_reset(self):
        while self._steps > 0:
            self.edit.zoomOut(1)
            self._steps -= 1

    def fit_width(self):
        pass

    def goto_page(self, n: int):
        if n <= 1:
            self.edit.moveCursor(QTextCursor.Start)
        else:
            self.edit.moveCursor(QTextCursor.End)

    def current_page(self):
        return 1

    def page_count(self):
        return 0

    def search(self, needle: str, on_hit, on_done):
        self.edit.moveCursor(QTextCursor.Start)
        if not needle:
            on_done(0)
            return
        count = 0
        while count < 5000:
            if not self.edit.find(needle):
                break
            count += 1
        self.edit.moveCursor(QTextCursor.Start)
        on_done(count)

    def status_text(self):
        return "正在编辑（段落文本）" if self._editing else ("HTML 分段渲染" if self._blocks else "")

    # ---------- 编辑（段落文本模式） ----------
    def toggle_edit(self) -> bool:
        if self._editing:
            self.edit.setReadOnly(True)
            self.edit.setStyleSheet("")
            self._editing = False
            self.open(self.path)
            return False
        if not self.path.lower().endswith((".docx", ".docm")):
            self.message.emit("这个格式暂不支持编辑")
            return False
        from docx import Document
        try:
            self._doc = Document(self.path)
        except Exception as e:
            self.message.emit(f"打不开：{e}")
            return False
        self._paras = list(self._doc.paragraphs)
        self._orig = [p.text for p in self._paras]
        self.edit.blockSignals(True)
        self.edit.clear()
        self.edit.setReadOnly(False)
        ef = QFont("Microsoft YaHei")
        ef.setPointSizeF(10.5)
        self.edit.document().setDefaultFont(ef)
        self.edit.setFont(ef)
        self.edit.setStyleSheet(
            "QTextEdit{background:#ffffff;color:#1b1e24;"
            "font-family:'Microsoft YaHei','Segoe UI';font-size:10.5pt;font-weight:400;"
            "border:none;}")
        self.edit.setPlainText("\n".join(self._orig))
        self.edit.blockSignals(False)
        self._editing = True
        self.modified_flag = False
        self.message.emit("段落文本编辑模式：改完按 Ctrl+S 保存，段落样式和字体沿用原样")
        return True

    def _rewrite_para(self, p, text: str):
        runs = p.runs
        if not runs:
            p.add_run(text)
            return
        first = runs[0]
        for r in runs[1:]:
            try:
                r._element.getparent().remove(r._element)
            except Exception:
                pass
        first.text = text

    def save(self, path: str | None = None):
        if not self._editing or self._doc is None:
            return
        lines = self.edit.toPlainText().split("\n")
        for i, p in enumerate(self._paras):
            new = lines[i] if i < len(lines) else ""
            if new != self._orig[i]:
                self._rewrite_para(p, new)
        for extra in lines[len(self._paras):]:
            if extra.strip():
                self._doc.add_paragraph(extra)
        self._doc.save(path or self.path)
        self.path = path or self.path
        self._orig = [p.text for p in (self._doc.paragraphs)]
        self._paras = list(self._doc.paragraphs)
        self.modified_flag = False

    def undo(self):
        if self._editing:
            self.edit.undo()

    def redo(self):
        if self._editing:
            self.edit.redo()

    def delete_selected(self):
        pass
