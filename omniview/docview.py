"""文档视图：DOCX 解析成轻量块结构，按需分段灌入 QTextDocument（不一次性建全文）。"""
from __future__ import annotations

import base64
import html
import io
import os
import posixpath
import re
import urllib.parse
import zipfile
import xml.etree.ElementTree as ET

from PySide6.QtCore import Qt, QTimer, QUrl, Signal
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
        # HTML 里的相对路径图片按源文件目录解析；其它格式清掉基址
        if ext in (".html", ".htm", ".xhtml"):
            self.edit.document().setBaseUrl(
                QUrl.fromLocalFile(os.path.dirname(os.path.abspath(path)) + os.sep))
        else:
            self.edit.document().setBaseUrl(QUrl())
        if ext in (".docx", ".docm"):
            self._blocks = self._parse_docx(path)
        elif ext in (".md", ".markdown"):
            self._blocks = self._parse_md(path)
        elif ext in (".html", ".htm", ".xhtml"):
            self._blocks = self._parse_html(path)
        elif ext in (".odt", ".odp", ".odg", ".ods",
                     ".fodt", ".fodp", ".fodg", ".fods"):
            self._blocks = self._parse_odf(path)
        elif ext == ".epub":
            self._blocks = self._parse_epub(path)
        elif ext == ".rtf":
            self._blocks = self._parse_rtf(path)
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

    # ---------- HTML ----------
    def _parse_html(self, path: str) -> list[str]:
        txt = self._read_text(path)
        txt = re.sub(r"(?is)<script\b.*?</script\s*>", "", txt)
        txt = re.sub(r"(?is)<style\b.*?</style\s*>", "", txt)
        txt = re.sub(r"(?s)<!--.*?-->", "", txt)
        m = re.search(r"(?is)<body[^>]*>(.*)</body\s*>", txt)
        inner = m.group(1) if m else txt
        inner = re.sub(r"(?is)<(script|iframe|object|embed)\b.*?</\1\s*>", "", inner)
        if not inner.strip():
            return ["<p>（空页面）</p>"]
        return [inner]

    # ---------- OpenDocument (odt/ods/odp/odg 及 flat .fo*) ----------
    _ODF_NS = {
        "office": "urn:oasis:names:tc:opendocument:xmlns:office:1.0",
        "text": "urn:oasis:names:tc:opendocument:xmlns:text:1.0",
        "table": "urn:oasis:names:tc:opendocument:xmlns:table:1.0",
        "draw": "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0",
        "style": "urn:oasis:names:tc:opendocument:xmlns:style:1.0",
        "fo": "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0",
        "xlink": "http://www.w3.org/1999/xlink",
        "svg": "urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0",
    }

    @staticmethod
    def _ln(tag: str) -> str:
        return tag.rsplit("}", 1)[-1] if "}" in tag else tag

    @staticmethod
    def _ns_of(tag: str) -> str:
        return tag[1:].split("}", 1)[0] if tag.startswith("{") else ""

    def _odf_attrs(self, el, prefix: str, name: str):
        return el.get("{%s}%s" % (self._ODF_NS[prefix], name))

    def _odf_styles(self, root) -> dict:
        """收集样式名 → (bold, italic, align)。"""
        st = {}
        for el in root.iter():
            if self._ln(el.tag) != "style" or self._ns_of(el.tag) != self._ODF_NS["style"]:
                continue
            name = el.get("{%s}name" % self._ODF_NS["style"])
            if not name:
                continue
            b = i = None
            al = ""
            for sub in el.iter():
                t = self._ln(sub.tag)
                if t == "text-properties":
                    fw = sub.get("{%s}font-weight" % self._ODF_NS["fo"])
                    fs = sub.get("{%s}font-style" % self._ODF_NS["fo"])
                    if fw:
                        b = fw == "bold"
                    if fs:
                        i = fs == "italic"
                elif t == "paragraph-properties":
                    ta = sub.get("{%s}text-align" % self._ODF_NS["fo"])
                    if ta in ("center", "end", "right", "justify"):
                        al = "text-align:center;" if ta == "center" else (
                            "text-align:right;" if ta in ("end", "right") else "text-align:justify;")
            st[name] = (b, i, al)
        return st

    def _odf_inline(self, el, styles: dict) -> str:
        T = self._ODF_NS["text"]

        def inner(e, bold=False, ital=False) -> str:
            parts = []
            if e.text:
                parts.append(_esc(e.text))
            for ch in e:
                tag = self._ln(ch.tag)
                ns = self._ns_of(ch.tag)
                if ns == T and tag == "s":
                    try:
                        n = int(ch.get("{%s}c" % T) or 1)
                    except ValueError:
                        n = 1
                    parts.append("&nbsp;" * max(1, min(n, 40)))
                elif ns == T and tag == "tab":
                    parts.append("&nbsp;" * 4)
                elif ns == T and tag == "line-break":
                    parts.append("<br>")
                elif ns == T and tag == "a":
                    href = ch.get("{%s}href" % self._ODF_NS["xlink"]) or ""
                    txt = _esc("".join(ch.itertext()))
                    if href:
                        parts.append(f'<a href="{html.escape(href, quote=True)}">{txt}</a>')
                    else:
                        parts.append(txt)
                elif ns == T and tag == "note":
                    pass
                else:
                    b2, i2 = bold, ital
                    sn = ch.get("{%s}style-name" % T) if ns == T else None
                    if sn and sn in styles:
                        sb, si, _a = styles[sn]
                        if sb is True:
                            b2 = True
                        if si is True:
                            i2 = True
                    sub = inner(ch, b2, i2)
                    css = []
                    if b2 and not bold:
                        css.append("font-weight:bold")
                    if i2 and not ital:
                        css.append("font-style:italic")
                    if css:
                        sub = f'<span style="{";".join(css)}">{sub}</span>'
                    parts.append(sub)
                if ch.tail:
                    parts.append(_esc(ch.tail))
            return "".join(parts)

        return inner(el)

    def _odf_para(self, el, styles: dict, prefix: str = "", lvl: int = 0) -> str:
        txt = self._odf_inline(el, styles)
        if not txt.strip():
            return ""
        sn = el.get("{%s}style-name" % self._ODF_NS["text"])
        align = styles.get(sn, (None, None, ""))[2] if sn else ""
        if lvl:
            lv = max(1, min(6, lvl))
            return f'<h{lv} style="{align}">{txt}</h{lv}>'
        return f'<p style="{align}">{prefix}{txt}</p>'

    def _odf_table(self, tbl, styles: dict) -> str:
        TB = self._ODF_NS["table"]
        OFF = self._ODF_NS["office"]
        rows = []
        for tr in tbl:
            if self._ln(tr.tag) != "table-row" or self._ns_of(tr.tag) != TB:
                continue
            cells = []
            all_empty = True
            for tc in tr:
                tag = self._ln(tc.tag)
                if tag not in ("table-cell", "covered-table-cell"):
                    continue
                try:
                    rep = int(tc.get("{%s}number-columns-repeated" % TB) or 1)
                except ValueError:
                    rep = 1
                parts = []
                for ch in tc:
                    ct = self._ln(ch.tag)
                    if ct in ("p", "h") and self._ns_of(ch.tag) == self._ODF_NS["text"]:
                        s = self._odf_inline(ch, styles)
                        if s.strip():
                            parts.append(s)
                if not parts:
                    v = tc.get("{%s}value" % OFF)
                    if v is None:
                        v = tc.get("{%s}date-value" % OFF) or tc.get("{%s}string-value" % OFF)
                    if v is not None:
                        parts.append(_esc(str(v)))
                    elif tc.text and tc.text.strip():
                        parts.append(_esc(tc.text.strip()))
                cell_html = "<br>".join(parts) or "&nbsp;"
                if parts:
                    all_empty = False
                try:
                    span = int(tc.get("{%s}number-columns-spanned" % TB) or 1)
                except ValueError:
                    span = 1
                attr = f' colspan="{span}"' if span > 1 else ""
                n = min(rep, 64)
                for _ in range(n):
                    cells.append(f"<td{attr}>{cell_html}</td>")
            if all_empty:
                # 尾部空行（ODS 常用 repeats 占位）最多保留一行
                rows.append("<tr><td>&nbsp;</td></tr>")
                continue
            while cells and cells[-1].endswith(">&nbsp;</td>"):
                cells.pop()
            try:
                rrep = int(tr.get("{%s}number-rows-repeated" % TB) or 1)
            except ValueError:
                rrep = 1
            row_html = "<tr>" + "".join(cells) + "</tr>"
            for _ in range(min(rrep, 200)):
                rows.append(row_html)
        # 连续空行折叠成一行
        out_rows, prev_empty = [], False
        for r in rows:
            empty = ">&nbsp;</td>" in r
            if empty and prev_empty:
                continue
            out_rows.append(r)
            prev_empty = empty
        return "<table>" + "".join(out_rows) + "</table>"

    def _parse_odf(self, path: str) -> list[str]:
        ext = os.path.splitext(path)[1].lower()
        try:
            if ext.startswith(".fo"):
                with open(path, "rb") as fh:
                    root = ET.fromstring(fh.read())
            else:
                with zipfile.ZipFile(path) as z:
                    data = z.read("content.xml")
                root = ET.fromstring(data)
        except Exception as e:
            raise ValueError(f"OpenDocument 解析失败：{e}")
        styles = self._odf_styles(root)
        body = None
        for el in root.iter():
            if self._ln(el.tag) == "body" and self._ns_of(el.tag) == self._ODF_NS["office"]:
                body = el
                break
        if body is None:
            return ["<p>（空文档）</p>"]
        self._odf_pg = 0
        out: list[str] = []
        T = self._ODF_NS["text"]
        TB = self._ODF_NS["table"]
        DR = self._ODF_NS["draw"]
        OFF = self._ODF_NS["office"]
        self._odf_blocks(body, styles, out, 0)
        if not out:
            return ["<p>（空文档）</p>"]
        return out

    def _odf_blocks(self, el, styles: dict, out: list, depth: int):
        T = self._ODF_NS["text"]
        TB = self._ODF_NS["table"]
        DR = self._ODF_NS["draw"]
        OFF = self._ODF_NS["office"]
        for ch in el:
            tag = self._ln(ch.tag)
            ns = self._ns_of(ch.tag)
            if ns == OFF and tag in ("text", "spreadsheet", "presentation", "drawing"):
                self._odf_blocks(ch, styles, out, depth)
            elif ns == OFF and tag in ("annotation", "forms", "settings"):
                pass
            elif ns == T and tag == "h":
                try:
                    lvl = int(self._odf_attrs(ch, "text", "outline-level") or 1)
                except ValueError:
                    lvl = 1
                s = self._odf_para(ch, styles, lvl=lvl)
                if s:
                    out.append(s)
            elif ns == T and tag == "p":
                s = self._odf_para(ch, styles)
                if s:
                    out.append(s)
                elif depth == 0:
                    out.append("<p>&nbsp;</p>")
            elif ns == T and tag == "list":
                self._odf_list(ch, styles, out, depth + 1)
            elif ns == TB and tag == "table":
                name = self._odf_attrs(ch, "table", "name") or ""
                if name:
                    out.append(f"<p><b>{_esc(name)}</b></p>")
                out.append(self._odf_table(ch, styles))
            elif ns == T and tag in ("section", "list-item"):
                self._odf_blocks(ch, styles, out, depth)
            elif ns == DR and tag == "page":
                self._odf_page(ch, styles, out)
            elif ns == DR and tag == "frame":
                for box in ch:
                    if self._ln(box.tag) == "text-box":
                        self._odf_blocks(box, styles, out, depth)

    def _odf_list(self, el, styles: dict, out: list, depth: int):
        for item in el:
            if self._ln(item.tag) != "list-item" or self._ns_of(item.tag) != self._ODF_NS["text"]:
                continue
            for ch in item:
                tag = self._ln(ch.tag)
                if tag == "list":
                    self._odf_list(ch, styles, out, depth + 1)
                elif self._ns_of(ch.tag) == self._ODF_NS["text"]:
                    s = self._odf_para(ch, styles, prefix="&nbsp;" * (depth * 2 - 2) + "• ")
                    if s:
                        out.append(s)

    def _odf_page(self, page, styles: dict, out: list):
        """ODP / ODG 页：整页文字按顺序抽成段落。"""
        T = self._ODF_NS["text"]
        DR = self._ODF_NS["draw"]
        self._odf_pg = getattr(self, "_odf_pg", 0) + 1
        if self._odf_pg > 1:
            out.append("<hr>")
        name = page.get("{%s}name" % DR) or ""
        out.append(f'<p style="color:#7a8496"><i>— 第 {self._odf_pg} 页'
                   + (f" · {_esc(name)}" if name else "") + " —</i></p>")
        for el in page.iter():
            if el is page:
                continue
            tag = self._ln(el.tag)
            ns = self._ns_of(el.tag)
            if ns == T and tag == "p":
                s = self._odf_para(el, styles)
                if s:
                    out.append(s)
            elif ns == T and tag == "h":
                try:
                    lvl = int(self._odf_attrs(el, "text", "outline-level") or 1)
                except ValueError:
                    lvl = 1
                s = self._odf_para(el, styles, lvl=lvl)
                if s:
                    out.append(s)
            elif ns == DR and tag == "frame":
                name = el.get("{%s}name" % DR) or ""
                if name and not any(True for _ in el.iter() if self._ln(_.tag) in ("p", "h")):
                    out.append(f'<p style="color:#7a8496">〔{_esc(name)}〕</p>')

    # ---------- EPUB ----------
    def _parse_epub(self, path: str) -> list[str]:
        blocks: list[str] = []
        try:
            z = zipfile.ZipFile(path)
        except Exception as e:
            raise ValueError(f"EPUB 解析失败：{e}")
        try:
            cont = z.read("META-INF/container.xml").decode("utf-8", "replace")
            m = re.search(r'full-path="([^"]+)"', cont)
            if not m:
                raise ValueError("缺少 container.xml 根文件")
            opf_path = m.group(1)
            opf = ET.fromstring(z.read(opf_path))
            manifest = {}
            spine = []
            for el in opf.iter():
                t = self._ln(el.tag)
                if t == "item":
                    mid, href = el.get("id"), el.get("href")
                    if mid and href:
                        manifest[mid] = href
                elif t == "itemref":
                    idref = el.get("idref")
                    if idref:
                        spine.append(idref)
            base = posixpath.dirname(opf_path)
            for idref in spine[:600]:
                href = manifest.get(idref)
                if not href:
                    continue
                member = posixpath.normpath(
                    posixpath.join(base, urllib.parse.unquote(href.split("#")[0])))
                try:
                    raw = z.read(member)
                except KeyError:
                    continue
                txt = raw.decode("utf-8", "replace")
                txt = re.sub(r"(?is)<script\b.*?</script\s*>|<style\b.*?</style\s*>|<\?xml[^>]*\?>|<!DOCTYPE[^>]*>", "", txt)
                mb = re.search(r"(?is)<body[^>]*>(.*)</body\s*>", txt)
                inner = mb.group(1) if mb else txt
                inner = re.sub(r"(?is)<img\b[^>]*>", "〔图〕", inner)
                inner = re.sub(r"(?is)<(svg|math)\b.*?</\1\s*>", "", inner)
                if inner.strip():
                    blocks.append(inner)
        finally:
            z.close()
        return blocks or ["<p>（空电子书）</p>"]

    # ---------- RTF ----------
    _RTF_SKIP = {
        "fonttbl", "colortbl", "stylesheet", "info", "pict", "object",
        "header", "footer", "headerl", "headerr", "footerl", "footerr",
        "listtable", "listoverridetable", "revtbl", "filetbl", "gener",
        "xmlnstbl", "themedata", "colorschememapping", "latentstyles",
        "datastore", "mmathPr", "fldinst", "panose", "fchars", "lchars",
        "pgdsctbl", "rsidtbl", "operator", "author", "title", "subject",
        "keywords", "comment", "doccomm", "company", "category", "manager",
        "creationdate", "revisiontime", "lastprinted", "printim", "buptim",
        "bkmkstart", "bkmkend", "shppict", "nonshppict", "sp",
    }

    @classmethod
    def _rtf_to_text(cls, data: bytes) -> str:
        s = data.decode("latin-1")
        m = re.search(r"\\ansicpg(\d+)", s[:4000])
        cp = "cp1252"
        if m:
            cp = {936: "gb18030", 950: "big5", 932: "cp932", 949: "cp949",
                  1250: "cp1250", 1251: "cp1251", 1253: "cp1253", 1254: "cp1254",
                  1255: "cp1255", 1256: "cp1256", 1257: "cp1257", 1258: "cp1258",
                  874: "cp874", 65001: "utf-8"}.get(int(m.group(1)), "cp1252")
        out: list[str] = []
        buf = bytearray()
        stack = [False]
        uc = 1
        skip_chars = 0
        i, n = 0, len(s)

        def flush():
            if buf:
                out.append(buf.decode(cp, "replace"))
                buf.clear()

        while i < n:
            ch = s[i]
            if ch == "{":
                stack.append(stack[-1])
                i += 1
                continue
            if ch == "}":
                if len(stack) > 1:
                    stack.pop()
                i += 1
                continue
            skipping = stack[-1]
            if ch == "\\":
                i += 1
                if i >= n:
                    break
                c = s[i]
                if c == "'":
                    hx = s[i + 1:i + 3]
                    i += 3
                    if not skipping and len(hx) == 2:
                        try:
                            buf.append(int(hx, 16))
                        except ValueError:
                            pass
                    continue
                if c in "\\{}":
                    if not skipping:
                        flush()
                        out.append(c)
                    i += 1
                    continue
                if c == "*":
                    stack[-1] = True
                    i += 1
                    continue
                if c == "~":
                    if not skipping:
                        flush()
                        out.append(" ")
                    i += 1
                    continue
                if c in ":_":
                    i += 1
                    continue
                if c == "\n":
                    if not skipping:
                        flush()
                        out.append("\n")
                    i += 1
                    continue
                j = i
                while j < n and s[j].isalpha():
                    j += 1
                if j == i:
                    i += 1
                    continue
                word = s[i:j]
                k = j
                if k < n and (s[k] == "-" or s[k].isdigit()):
                    k += 1
                    while k < n and s[k].isdigit():
                        k += 1
                try:
                    param = int(s[j:k]) if k > j else None
                except ValueError:
                    param = None
                i = k
                if i < n and s[i] == " ":
                    i += 1
                if word in cls._RTF_SKIP:
                    stack[-1] = True
                    continue
                if skipping:
                    continue
                lw = word.lower()
                if lw in ("par", "line", "sect", "row"):
                    flush()
                    out.append("\n")
                elif lw == "tab":
                    flush()
                    out.append("\t")
                elif lw == "uc":
                    uc = param if param is not None else 1
                elif lw == "u":
                    if param is not None:
                        flush()
                        code = param if param >= 0 else param + 65536
                        out.append(chr(code))
                        skip_chars = uc
                elif lw == "emdash":
                    flush()
                    out.append("—")
                elif lw == "endash":
                    flush()
                    out.append("–")
                elif lw == "bullet":
                    flush()
                    out.append("•")
                elif lw == "lquote":
                    flush()
                    out.append("‘")
                elif lw == "rquote":
                    flush()
                    out.append("’")
                elif lw == "ldblquote":
                    flush()
                    out.append("“")
                elif lw == "rdblquote":
                    flush()
                    out.append("”")
                continue
            i += 1
            if skipping:
                continue
            if skip_chars > 0:
                skip_chars -= 1
                continue
            if ch in "\r\n":
                continue
            flush()
            out.append(ch)
        flush()
        return "".join(out)

    def _parse_rtf(self, path: str) -> list[str]:
        with open(path, "rb") as fh:
            txt = self._rtf_to_text(fh.read())
        out = []
        for line in txt.replace("\r\n", "\n").replace("\r", "\n").split("\n"):
            out.append(f"<p>{_esc(line)}</p>" if line.strip() else "<p>&nbsp;</p>")
        return out or ["<p>（空文档）</p>"]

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

    # ---------- Word 原生批注 ----------
    def is_commentable(self) -> bool:
        return self.path.lower().endswith((".docx", ".docm"))

    def _guard_unsaved(self):
        if self._editing and self.modified_flag:
            raise RuntimeError("有未保存的正文修改，请先 Ctrl+S 保存或点「完成」退出编辑模式，再操作批注")

    def comment_list(self):
        if not self.is_commentable():
            return []
        from .comments import docx_list
        return docx_list(self.path)

    def comment_paragraphs(self):
        from .comments import docx_paragraphs
        return docx_paragraphs(self.path)

    def comment_add(self, para_idx: int, text: str):
        self._guard_unsaved()
        from .comments import docx_add
        cid = docx_add(self.path, para_idx, text)
        self.open(self.path)
        return cid

    def comment_edit(self, cid: str, text: str):
        self._guard_unsaved()
        from .comments import docx_edit
        docx_edit(self.path, cid, text)
        self.open(self.path)

    def comment_delete(self, cid: str):
        self._guard_unsaved()
        from .comments import docx_delete
        docx_delete(self.path, cid)
        self.open(self.path)

    def jump_comment(self, key: str):
        items = self.comment_list()
        it = next((x for x in items if str(x["key"]) == str(key)), None)
        if not it:
            return
        snip = (it.get("anchor") or "").strip()[:24]
        if snip:
            self.edit.moveCursor(QTextCursor.Start)
            self.edit.find(snip)
            self.edit.setFocus()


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
