"""表格编辑：整表重建式写回 + 样式池。

为什么不是「逐格打补丁」：插入/删除行列、排序、合并、批量设格式都会让行号错位，
逐格定位必然出错。这里改成把工作表扫成 Grid（值 + 样式号），在内存里做结构变换，
再整块重写 <sheetData>；工作表里除 sheetData / cols / mergeCells / dimension 之外的
元素（条件格式、数据验证、图表、批注…）原样搬过去。

样式靠 StylePool：解析 styles.xml 的 fonts/fills/borders/cellXfs，按需追加新条目并去重，
所以设格式只是在 cellXfs 里加一个 xf，不会破坏原有的样式表。
"""
from __future__ import annotations

import re

NUMFMT_BUILTIN = {
    0: "General", 1: "0", 2: "0.00", 3: "#,##0", 4: "#,##0.00",
    9: "0%", 10: "0.00%", 11: "0.00E+00", 37: "#,##0 ;(#,##0)",
    38: "#,##0 ;[Red](#,##0)", 39: "#,##0.00;(#,##0.00)",
    40: "#,##0.00;[Red](#,##0.00)", 48: "##0.0E+0", 49: "@",
}
BUILTIN_BY_CODE = {v: k for k, v in NUMFMT_BUILTIN.items()}

_ALIGN_TAG = re.compile(r"<alignment\b([^>]*)/?>")


def _esc(s: str) -> str:
    return (str(s).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;"))


def col_letters(i: int) -> str:
    s = ""
    n = i + 1
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


# --------------------------------------------------------------------------- 样式
class StylePool:
    def __init__(self, xml: str):
        self.xml = xml or ""
        self.numfmts: dict[int, str] = {}
        self.fonts: list[str] = []
        self.fills: list[str] = []
        self.borders: list[str] = []
        self.xfs: list[dict] = []
        self.dxfs: list[str] = []
        self._fmt_next = 164
        self._new_numfmts: dict[str, int] = {}
        self._font_cache: dict[tuple, int] = {}
        self._fill_cache: dict[str, int] = {}
        self._border_cache: dict[tuple, int] = {}
        self._xf_cache: dict[tuple, int] = {}
        self._parse()

    # ---- 解析
    def _parse(self):
        x = self.xml
        m = re.search(r"<numFmts[^>]*>(.*?)</numFmts>", x, re.S)
        if m:
            for nm in re.finditer(r"<numFmt\b([^>]*)/>", m.group(1)):
                a = nm.group(1)
                fid = re.search(r'numFmtId="(\d+)"', a)
                code = re.search(r'formatCode="([^"]*)"', a)
                if fid and code:
                    self.numfmts[int(fid.group(1))] = code.group(1)
            if self.numfmts:
                self._fmt_next = max(163, max(self.numfmts)) + 1
        self.fonts = self._items("fonts", "font")
        self.fills = self._items("fills", "fill")
        self.borders = self._items("borders", "border")
        self.dxfs = self._items("dxfs", "dxf")
        m = re.search(r"<cellXfs[^>]*>(.*?)</cellXfs>", x, re.S)
        if m:
            for xm in re.finditer(r"<xf\b([^>]*?)(?:/>|>(.*?)</xf>)", m.group(1), re.S):
                attrs = xm.group(1)
                inner = xm.group(2) or ""
                am = _ALIGN_TAG.search(inner)
                self.xfs.append({
                    "attrs": dict(re.findall(r'(\w+)="([^"]*)"', attrs)),
                    "align": dict(re.findall(r'(\w+)="([^"]*)"', am.group(1))) if am else {},
                })
        if not self.xfs:
            self.xfs = [{"attrs": {}, "align": {}}]

    def _items(self, tag: str, item: str) -> list[str]:
        m = re.search(r"<%s[^>]*>(.*?)</%s>" % (tag, tag), self.xml, re.S)
        if not m:
            return []
        return re.findall(r"<%s\b.*?</%s>|<%s\b[^>]*/>" % (item, item, item),
                          m.group(1), re.S)

    # ---- 查询
    def font_xml(self, fid: int) -> str:
        return self.fonts[fid] if 0 <= fid < len(self.fonts) else ""

    def xf_attrs(self, xf: int) -> dict:
        if 0 <= xf < len(self.xfs):
            return self.xfs[xf]["attrs"]
        return {}

    def font_id_of(self, xf: int) -> int:
        try:
            return int(self.xf_attrs(xf).get("fontId", 0))
        except Exception:
            return 0

    def font_size(self, fid: int) -> float | None:
        m = re.search(r'<sz val="([\d.]+)"', self.font_xml(fid))
        return float(m.group(1)) if m else None

    def fill_id_of(self, xf: int) -> int:
        try:
            return int(self.xf_attrs(xf).get("fillId", 0))
        except Exception:
            return 0

    def is_bold(self, xf: int) -> bool:
        return "<b/>" in self.font_xml(self.font_id_of(xf)) or \
               bool(re.search(r"<b\b[^>]*val=\"(1|true)\"", self.font_xml(self.font_id_of(xf))))

    def fill_rgb(self, xf: int) -> str | None:
        f = self.fill_id_of(xf)
        if not (0 <= f < len(self.fills)):
            return None
        m = re.search(r'<fgColor rgb="([0-9A-Fa-f]{6,8})"', self.fills[f])
        if not m:
            return None
        v = m.group(1)
        return v[-6:].upper()

    def font_rgb(self, xf: int) -> str | None:
        m = re.search(r'<color rgb="([0-9A-Fa-f]{6,8})"', self.font_xml(self.font_id_of(xf)))
        return m.group(1)[-6:].upper() if m else None

    def halign(self, xf: int) -> str | None:
        return self.xfs[xf]["align"].get("horizontal") if 0 <= xf < len(self.xfs) else None

    def numfmt_code(self, xf: int) -> str | None:
        a = self.xf_attrs(xf)
        if "numFmtId" not in a:
            return None
        try:
            fid = int(a["numFmtId"])
        except Exception:
            return None
        if not fid:
            return None
        return self.numfmts.get(fid) or NUMFMT_BUILTIN.get(fid)

    # ---- 追加
    def ensure_numfmt(self, code: str) -> int:
        if code in BUILTIN_BY_CODE:
            return BUILTIN_BY_CODE[code]
        if code in self._new_numfmts:
            return self._new_numfmts[code]
        fid = self._fmt_next
        self._fmt_next += 1
        self.numfmts[fid] = code
        self._new_numfmts[code] = fid
        return fid

    def ensure_font(self, base: int, bold=None, italic=None, underline=None,
                    size=None, rgb=None, name=None) -> int:
        key = (base, bold, italic, underline, size, rgb, name)
        if key in self._font_cache:
            return self._font_cache[key]
        xml = self.font_xml(base) or "<font><sz val=\"11\"/><name val=\"等线\"/></font>"
        inner = re.sub(r"^<font[^>]*>|</font>$", "", xml)
        if bold is not None:
            inner = re.sub(r"<b\b[^>]*/>|<b\b[^>]*>.*?</b>", "", inner)
            if bold:
                inner += "<b/>"
        if italic is not None:
            inner = re.sub(r"<i\b[^>]*/>|<i\b[^>]*>.*?</i>", "", inner)
            if italic:
                inner += "<i/>"
        if underline is not None:
            inner = re.sub(r"<u\b[^>]*/>|<u\b[^>]*>.*?</u>", "", inner)
            if underline:
                inner += "<u/>"
        if size is not None:
            inner = re.sub(r"<sz\b[^>]*/>", "", inner)
            inner = f'<sz val="{size}"/>' + inner
        if rgb is not None:
            inner = re.sub(r"<color\b[^>]*/>", "", inner)
            inner += f'<color rgb="FF{rgb}"/>'
        if name:
            inner = re.sub(r"<name\b[^>]*/>", "", inner)
            inner += f'<name val="{_esc(name)}"/>'
        new = "<font>" + inner + "</font>"
        for i, f in enumerate(self.fonts):
            if f == new:
                self._font_cache[key] = i
                return i
        self.fonts.append(new)
        idx = len(self.fonts) - 1
        self._font_cache[key] = idx
        return idx

    def ensure_fill(self, rgb: str) -> int:
        rgb = rgb.upper()
        if rgb in self._fill_cache:
            return self._fill_cache[rgb]
        new = ('<fill><patternFill patternType="solid">'
               f'<fgColor rgb="FF{rgb}"/><bgColor indexed="64"/></patternFill></fill>')
        for i, f in enumerate(self.fills):
            if f == new:
                self._fill_cache[rgb] = i
                return i
        self.fills.append(new)
        idx = len(self.fills) - 1
        self._fill_cache[rgb] = idx
        return idx

    def ensure_fill_none(self) -> int:
        for i, f in enumerate(self.fills):
            if "patternType=\"none\"" in f or 'patternType="solid"' not in f and i < 2:
                if i == 0:
                    return i
        return 0

    # ---- 边框
    EDGES = ("left", "right", "top", "bottom")

    def ensure_border(self, style: str = "thin", rgb: str = "000000",
                      edges=("left", "right", "top", "bottom")) -> int:
        rgb = (rgb or "000000").upper()
        key = (style, rgb, tuple(sorted(edges)))
        if key in self._border_cache:
            return self._border_cache[key]
        parts = []
        for e in self.EDGES:
            if e in edges:
                parts.append(f'<{e} style="{style}"><color rgb="FF{rgb}"/></{e}>')
            else:
                parts.append(f"<{e}/>")
        new = "<border>" + "".join(parts) + "</border>"
        for i, b in enumerate(self.borders):
            if b == new:
                self._border_cache[key] = i
                return i
        self.borders.append(new)
        idx = len(self.borders) - 1
        self._border_cache[key] = idx
        return idx

    def border_id_of(self, xf: int) -> int:
        try:
            return int(self.xf_attrs(xf).get("borderId", 0))
        except Exception:
            return 0

    def border_xml(self, xf: int) -> str:
        bid = self.border_id_of(xf)
        return self.borders[bid] if 0 <= bid < len(self.borders) else ""

    def border_edges(self, xf: int) -> tuple:
        """返回 (edges, rgb)，edges 是四面中已画线的集合。"""
        b = self.border_xml(xf)
        if not b:
            return (), None
        found = []
        rgb = None
        for e in self.EDGES:
            m = re.search(r'<%s\s+style="([^"]+)"' % e, b)
            if m and m.group(1) not in ("none", ""):
                found.append(e)
                if rgb is None:
                    c = re.search(r'<%s\s+style="[^"]+"\s*>\s*<color rgb="([0-9A-Fa-f]{6,8})"' % e, b)
                    if c:
                        rgb = c.group(1)[-6:].upper()
        return tuple(found), rgb

    def xf(self, base: int, font=None, fill=None, numfmt=None, align=None,
           border=None) -> int:
        """以 base 为底派生一个新 xf（内容相同则复用）。"""
        akey = tuple(sorted((align or {}).items()))
        key = (base, font, fill, numfmt, border, akey)
        if key in self._xf_cache:
            return self._xf_cache[key]
        src = self.xfs[base] if 0 <= base < len(self.xfs) else {"attrs": {}, "align": {}}
        attrs = dict(src["attrs"])
        al = dict(src["align"])
        if font is not None:
            attrs["fontId"] = str(font)
            attrs["applyFont"] = "1"
        if fill is not None:
            attrs["fillId"] = str(fill)
            attrs["applyFill"] = "1"
        if numfmt is not None:
            attrs["numFmtId"] = str(numfmt)
            attrs["applyNumberFormat"] = "1"
        if border is not None:
            attrs["borderId"] = str(border)
            attrs["applyBorder"] = "1"
        if align:
            al.update(align)
            attrs["applyAlignment"] = "1"
        attrs.setdefault("numFmtId", "0")
        attrs.setdefault("fontId", "0")
        attrs.setdefault("fillId", "0")
        attrs.setdefault("borderId", "0")
        attrs.setdefault("xfId", "0")
        # 同内容去重
        for i, x in enumerate(self.xfs):
            if x["attrs"] == attrs and x["align"] == al:
                self._xf_cache[key] = i
                return i
        self.xfs.append({"attrs": attrs, "align": al})
        idx = len(self.xfs) - 1
        self._xf_cache[key] = idx
        return idx

    # ---- 输出
    def to_xml(self) -> str:
        x = self.xml
        if not x:
            return x
        if self.numfmts:
            block = "<numFmts count=\"%d\">%s</numFmts>" % (
                len(self.numfmts),
                "".join(f'<numFmt numFmtId="{k}" formatCode="{v}"/>'
                        for k, v in sorted(self.numfmts.items())))
            if "<numFmts" in x:
                x = re.sub(r"<numFmts[^>]*>.*?</numFmts>", block, x, flags=re.S)
            else:
                x = re.sub(r"(<styleSheet[^>]*>)", r"\1" + block, x, count=1)
        for tag, items in (("fonts", self.fonts), ("fills", self.fills),
                           ("borders", self.borders)):
            block = '<%s count="%d">%s</%s>' % (tag, len(items), "".join(items), tag)
            if "<%s" % tag in x:
                x = re.sub(r"<%s[^>]*>.*?</%s>" % (tag, tag), block, x, flags=re.S)
        parts = []
        for xf in self.xfs:
            attrs = " ".join(f'{k}="{v}"' for k, v in xf["attrs"].items())
            inner = ""
            if xf["align"]:
                inner = "<alignment " + " ".join(f'{k}="{v}"'
                                                 for k, v in xf["align"].items()) + "/>"
            parts.append(f"<xf {attrs}>{inner}</xf>" if inner else f"<xf {attrs}/>")
        block = '<cellXfs count="%d">%s</cellXfs>' % (len(self.xfs), "".join(parts))
        if "<cellXfs" in x:
            x = re.sub(r"<cellXfs[^>]*>.*?</cellXfs>", block, x, flags=re.S)
        # dxfs 必须排在 cellXfs 之后
        if self.dxfs:
            dblock = '<dxfs count="%d">%s</dxfs>' % (len(self.dxfs), "".join(self.dxfs))
            if "<dxfs" in x:
                x = re.sub(r"<dxfs[^>]*>.*?</dxfs>", dblock, x, flags=re.S)
            else:
                x = re.sub(r"(</cellXfs>)", r"\1" + dblock, x, count=1)
        return x

    def ensure_dxf(self, fill_rgb=None, font_rgb=None, bold=False) -> int:
        parts = []
        font = ""
        if bold:
            font += "<b/>"
        if font_rgb:
            font += f'<color rgb="FF{font_rgb}"/>'
        if font:
            parts.append("<font>" + font + "</font>")
        if fill_rgb:
            parts.append('<fill><patternFill><bgColor rgb="FF%s"/></patternFill></fill>'
                         % fill_rgb.upper())
        new = "<dxf>" + "".join(parts) + "</dxf>"
        for i, d in enumerate(self.dxfs):
            if d == new:
                return i
        self.dxfs.append(new)
        return len(self.dxfs) - 1

    def dxf_fill(self, idx: int) -> str | None:
        if not (0 <= idx < len(self.dxfs)):
            return None
        m = re.search(r'<bgColor rgb="([0-9A-Fa-f]{6,8})"', self.dxfs[idx])
        return m.group(1)[-6:].upper() if m else None


# --------------------------------------------------------------------------- 网格
class Grid:
    def __init__(self, ncols: int = 1):
        self.rows: list[list] = []
        self.ncols = max(1, ncols)
        self.merges: list[tuple] = []
        self.widths: list[float] = []
        self.heights: dict[int, float] = {}
        self.cond: list[dict] = []
        self.autofilter: str | None = None

    # ---- 构建
    @classmethod
    def from_sheet(cls, sheet) -> "Grid":
        g = cls(sheet.col_count)
        n = sheet.row_count
        for r in range(n):
            cells = sheet.row_raw(r)
            row = [None] * g.ncols
            for c, cell in cells.items():
                if c >= g.ncols:
                    g.ncols = c + 1
                    for rr in g.rows:
                        rr.extend([None] * (g.ncols - len(rr)))
                    row = row + [None] * (g.ncols - len(row))
                row[c] = cell
            g.rows.append(row)
        g.widths = list(sheet.col_widths) + [0] * max(0, g.ncols - len(sheet.col_widths))
        g.widths = g.widths[:max(g.ncols, len(g.widths))]
        return g

    def _grow(self, c: int):
        if c < self.ncols:
            return
        add = c + 1 - self.ncols
        self.ncols = c + 1
        for row in self.rows:
            row.extend([None] * add)

    def cell(self, r: int, c: int):
        if 0 <= r < len(self.rows) and 0 <= c < len(self.rows[r]):
            return self.rows[r][c]
        return None

    def value_of(self, r: int, c: int):
        cell = self.cell(r, c)
        if not cell or cell[0] is None:
            return None
        kind, raw = cell[0], cell[1]
        if kind == "f":
            return "=" + str(raw[0])
        if kind == "b":
            return raw == "1"
        if kind == "n":
            try:
                f = float(raw)
                return int(f) if f.is_integer() else f
            except Exception:
                return raw
        return raw

    def xf_of(self, r: int, c: int) -> int:
        cell = self.cell(r, c)
        try:
            return int(cell[2] or 0) if cell else 0
        except Exception:
            return 0

    # ---- 改值
    def set_value(self, r: int, c: int, value):
        self._grow(c)
        while r >= len(self.rows):
            self.rows.append([None] * self.ncols)
        old = self.rows[r][c]
        xf = old[2] if old else 0
        if value is None or value == "":
            self.rows[r][c] = [None, None, xf] if xf else None
            return
        if isinstance(value, bool):
            self.rows[r][c] = ["b", "1" if value else "0", xf]
            return
        if isinstance(value, (int, float)):
            self.rows[r][c] = ["n", repr(float(value)) if isinstance(value, float)
                               else str(value), xf]
            return
        s = str(value)
        if s.startswith("="):
            self.rows[r][c] = ["f", (s[1:], None), xf]
        else:
            try:
                num = float(s)
                self.rows[r][c] = ["n", s, xf]
            except ValueError:
                self.rows[r][c] = ["s", s, xf]

    def set_xf(self, r: int, c: int, xf: int):
        self._grow(c)
        while r >= len(self.rows):
            self.rows.append([None] * self.ncols)
        cell = self.rows[r][c]
        if cell is None:
            self.rows[r][c] = [None, None, xf]
        else:
            cell[2] = xf

    # ---- 结构
    def insert_row(self, at: int, n: int = 1):
        at = max(0, min(at, len(self.rows)))
        for _ in range(n):
            self.rows.insert(at, [None] * self.ncols)
        if self.heights:
            self.heights = {k + n if k >= at else k: v for k, v in self.heights.items()}

    def delete_row(self, at: int, n: int = 1):
        for _ in range(n):
            if 0 <= at < len(self.rows):
                self.rows.pop(at)
        if self.heights:
            self.heights = {k - n if k >= at + n else k: v
                            for k, v in self.heights.items() if k < at or k >= at + n}

    def insert_col(self, at: int, n: int = 1):
        at = max(0, min(at, self.ncols))
        for row in self.rows:
            for _ in range(n):
                row.insert(at, None)
        self.ncols += n
        for _ in range(n):
            self.widths.insert(at, 0.0)

    def delete_col(self, at: int, n: int = 1):
        for _ in range(n):
            if 0 <= at < self.ncols:
                for row in self.rows:
                    if at < len(row):
                        row.pop(at)
                self.ncols -= 1
                if at < len(self.widths):
                    self.widths.pop(at)

    def sort(self, col: int, asc: bool = True, start: int = 0):
        head = self.rows[:start]
        body = self.rows[start:]
        filled = [r for r in body if any(c and c[0] is not None for c in r)]
        blank = [r for r in body if not any(c and c[0] is not None for c in r)]

        def key(row):
            v = None
            if col < len(row) and row[col]:
                cell = row[col]
                kind, raw = cell[0], cell[1]
                if kind == "n":
                    try:
                        v = float(raw)
                    except Exception:
                        v = 0.0
                elif kind == "b":
                    v = 1.0 if raw == "1" else 0.0
                else:
                    v = str(raw if kind != "f" else raw[0])
            if v is None:
                return (2, 0.0, "")
            if isinstance(v, (int, float)):
                return (0, float(v), "")
            return (1, 0.0, str(v))

        filled.sort(key=key, reverse=not asc)
        for r in filled:
            if any(isinstance(c, list) and c[0] == "f" for c in r if c):
                pass          # 公式不重算，交给 Excel/WPS 打开时算
        self.rows = head + filled + blank

    def merge(self, r1: int, c1: int, r2: int, c2: int):
        if r1 > r2:
            r1, r2 = r2, r1
        if c1 > c2:
            c1, c2 = c2, c1
        if (r1, c1, r2, c2) in self.merges or (r1, c1) == (r2, c2):
            return
        self.merges.append((r1, c1, r2, c2))

    def unmerge_at(self, r: int, c: int):
        self.merges = [m for m in self.merges
                       if not (m[0] <= r <= m[2] and m[1] <= c <= m[3])]

    def merge_of(self, r: int, c: int):
        for m in self.merges:
            if m[0] <= r <= m[2] and m[1] <= c <= m[3]:
                return m
        return None

    # ---- 输出
    def to_sheet_data(self) -> bytes:
        out = [b"<sheetData>"]
        for i, row in enumerate(self.rows):
            ref_r = i + 1
            attr = b' r="%d"' % ref_r
            ht = self.heights.get(i)
            if ht:
                attr += (' ht="%s" customHeight="1"' % ht).encode()
            cells = []
            for c, cell in enumerate(row):
                if cell is None:
                    continue
                cells.append(_cell_xml(f"{col_letters(c)}{ref_r}", cell))
            if cells:
                out.append(b"<row" + attr + b">" + "".join(cells).encode() + b"</row>")
            else:
                out.append(b"<row" + attr + b"/>")
        out.append(b"</sheetData>")
        return b"".join(out)

    def to_cols(self) -> bytes:
        if not self.widths or not any(self.widths):
            return b""
        parts = []
        for i, w in enumerate(self.widths):
            if w:
                parts.append('<col min="%d" max="%d" width="%.2f" customWidth="1"/>'
                             % (i + 1, i + 1, w))
        return ("<cols>" + "".join(parts) + "</cols>").encode() if parts else b""

    def to_merges(self) -> bytes:
        if not self.merges:
            return b""
        items = "".join('<mergeCell ref="%s%d:%s%d"/>'
                        % (col_letters(c1), r1 + 1, col_letters(c2), r2 + 1)
                        for r1, c1, r2, c2 in self.merges)
        return ('<mergeCells count="%d">%s</mergeCells>'
                % (len(self.merges), items)).encode()


def _cell_xml(ref: str, cell) -> str:
    kind, raw, xf = cell
    s = (' s="%d"' % xf) if xf else ""
    if kind is None:
        return f'<c r="{ref}"{s}/>'
    if kind == "n":
        return f'<c r="{ref}"{s}><v>{raw}</v></c>'
    if kind == "b":
        return f'<c r="{ref}"{s} t="b"><v>{raw}</v></c>'
    if kind == "f":
        fml, cached = raw
        body = "<f>" + _esc(fml) + "</f>"
        if cached not in (None, ""):
            body += f"<v>{cached}</v>"
        return f'<c r="{ref}"{s}>{body}</c>'
    return ('<c r="%s"%s t="inlineStr"><is><t xml:space="preserve">%s</t></is></c>'
            % (ref, s, _esc(raw)))


# --------------------------------------------------------------------------- 组装
_MERGE_ANCHORS = (b"<conditionalFormatting", b"<dataValidations", b"<hyperlinks",
                  b"<printOptions", b"<pageMargins", b"<pageSetup", b"<headerFooter",
                  b"<drawing", b"<legacyDrawing", b"<extLst", b"</worksheet>")


def parse_merges(raw: bytes) -> list[tuple]:
    out = []
    for m in re.finditer(rb'<mergeCell ref="([A-Z]+)(\d+):([A-Z]+)(\d+)"/>', raw):
        c1 = _col_index(m.group(1))
        r1 = int(m.group(2)) - 1
        c2 = _col_index(m.group(3))
        r2 = int(m.group(4)) - 1
        out.append((r1, c1, r2, c2))
    return out


def _col_index(letters: bytes) -> int:
    n = 0
    for ch in letters:
        n = n * 26 + (ch - 64)
    return n - 1


def write_package(src: str, out: str, replace: dict[str, bytes]):
    """按成员替换重打包 xlsx；同时让 Excel 打开时重算公式。"""
    import shutil
    import zipfile
    tmp = out + ".omniview.tmp"
    with zipfile.ZipFile(src) as zin, \
            zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = replace.get(item.filename)
            if data is None:
                data = zin.read(item.filename)
                if item.filename == "xl/workbook.xml":
                    data = _force_recalc(data)
            zout.writestr(item, data)
    shutil.move(tmp, out)


def _force_recalc(data: bytes) -> bytes:
    if b"fullCalcOnLoad" in data:
        return data
    m = re.search(rb"<calcPr\b[^>]*?/?>", data)
    if m:
        tag = m.group(0)
        new = (tag[:-2] + b' fullCalcOnLoad="1"/>') if tag.endswith(b"/>") \
            else (tag[:-1] + b' fullCalcOnLoad="1">')
        return data[:m.start()] + new + data[m.end():]
    return data


def rebuild_sheet_xml(orig: bytes, grid: Grid) -> bytes:
    a = orig.find(b"<sheetData")
    b = orig.find(b"</sheetData>")
    if a < 0 or b < 0:
        raise ValueError("工作表结构异常（找不到 sheetData）")
    head = bytearray(orig[:a])
    tail = orig[b + len(b"</sheetData>"):]

    # dimension
    ref = ("A1:%s%d" % (col_letters(max(0, grid.ncols - 1)), max(1, len(grid.rows)))).encode()
    head = bytearray(re.sub(rb'<dimension ref="[^"]*"/>',
                            b'<dimension ref="' + ref + b'"/>', bytes(head)))

    # cols：先删旧的，再塞新的（cols 必须在 sheetData 前面）
    cols = grid.to_cols()
    head = bytearray(re.sub(rb"<cols\b.*?</cols>", b"", bytes(head), flags=re.S))
    if cols:
        head = head + cols

    # 合并单元格：先删旧的
    if b"<mergeCells" in tail:
        tail = re.sub(rb"<mergeCells\b.*?</mergeCells>", b"", tail, flags=re.S)
    merges = grid.to_merges()
    if merges:
        pos = -1
        for anchor in _MERGE_ANCHORS:
            i = tail.find(anchor)
            if i >= 0 and (pos < 0 or i < pos):
                pos = i
        tail = (tail + merges) if pos < 0 else (tail[:pos] + merges + tail[pos:])

    # 自动筛选
    if grid.autofilter:
        tail = re.sub(rb"<autoFilter\b[^>]*/>|<autoFilter\b.*?</autoFilter>", b"",
                      tail, flags=re.S)
        af = b'<autoFilter ref="' + grid.autofilter.encode() + b'"/>'
        tail = af + tail

    # 条件格式：同区域的旧规则先删掉，再插入新规则
    if grid.cond:
        for rule in grid.cond:
            sq = rule["sqref"].encode()
            tail = re.sub(rb'<conditionalFormatting\b[^>]*sqref="' + re.escape(sq) +
                          rb'"[^>]*>.*?</conditionalFormatting>', b"",
                          tail, flags=re.S)
        prio = 1
        for m in re.finditer(rb'priority="(\d+)"', tail):
            prio = max(prio, int(m.group(1)) + 1)
        blocks = b""
        for rule in grid.cond:
            blocks += _cf_block(rule, prio)
            prio += 1
        pos = -1
        for anchor in _CF_ANCHORS:
            i = tail.find(anchor)
            if i >= 0 and (pos < 0 or i < pos):
                pos = i
        tail = (tail + blocks) if pos < 0 else (tail[:pos] + blocks + tail[pos:])

    return bytes(head) + grid.to_sheet_data() + tail


_CF_ANCHORS = (b"<dataValidations", b"<hyperlinks", b"<printOptions",
               b"<pageMargins", b"<pageSetup", b"<drawing", b"<legacyDrawing",
               b"<tableParts", b"</worksheet>")


def _cf_block(rule: dict, priority: int) -> bytes:
    sq = rule["sqref"]
    dxf = rule.get("dxfId", 0)
    op = rule.get("op", "greaterThan")
    val = rule.get("value", 0)
    if rule.get("type") == "contains":
        return ('<conditionalFormatting sqref="%s"><cfRule type="containsText" '
                'dxfId="%d" priority="%d" operator="containsText" text="%s">'
                '<formula>NOT(ISERROR(SEARCH("%s",%s)))</formula></cfRule>'
                '</conditionalFormatting>'
                % (sq, dxf, priority, _esc(str(val)),
                   _esc(str(val)), sq.split(":")[0])).encode()
    return ('<conditionalFormatting sqref="%s"><cfRule type="cellIs" dxfId="%d" '
            'priority="%d" operator="%s"><formula>%s</formula></cfRule>'
            '</conditionalFormatting>' % (sq, dxf, priority, op, val)).encode()
