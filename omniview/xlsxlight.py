"""极轻量 XLSX/XLSM 读取器。

思路：把工作表 XML 解压到临时文件 → mmap → 扫描一遍记录每一行的字节偏移 →
之后取任意一行就是 mm[offset:next_offset] 的一小段正则解析。

好处：
  * 打开成本 ≈ 解压 + 一次顺序扫描，不构建整表对象；
  * 随机跳行是 O(1)，100 万行的表跳到第 90 万行也是毫秒级；
  * 内存只跟「当前可视行 + 共享字符串表」有关，mmap 页面由系统按需换入。
"""
from __future__ import annotations

import datetime as _dt
import mmap
import os
import re
import shutil
import tempfile
import zipfile

ROW_TAG = b"<row "
CELL_RE = re.compile(rb"<c\b([^>]*?)(?:/>|>(.*?)</c>)", re.S)
ATTR_R = re.compile(rb'\br="([A-Z]{1,3})(\d+)"')
ROW_R = re.compile(rb'<row\b[^>]*?\br="(\d+)"')
ATTR_T = re.compile(rb'\bt="([a-zA-Z]+)"')
VAL_RE = re.compile(rb"<v[^>]*>(.*?)</v>", re.S)
F_RE = re.compile(rb"<f[^>]*>(.*?)</f>", re.S)
T_RE = re.compile(rb"<t[^>]*>(.*?)</t>", re.S)
DIM_RE = re.compile(rb'<dimension ref="([A-Z]+\d+)(?::([A-Z]+\d+))?"')

DATE_FMT_IDS = set(range(14, 23)) | set(range(27, 37)) | set(range(45, 48)) | \
    set(range(50, 59))
DATE_HINT = re.compile(r"(?<!\\)[ymdhs]", re.I)


def _un(b: bytes) -> str:
    s = b.decode("utf-8", "replace")
    if "&" in s:
        import html as _html
        s = _html.unescape(s)
    return s


def _col_index(letters: bytes) -> int:
    n = 0
    for ch in letters:
        n = n * 26 + (ch - 64)
    return n - 1


def _serial_to_dt(v: float) -> str:
    try:
        base = _dt.datetime(1899, 12, 30)
        days = int(v)
        frac = v - days
        if frac > 0:
            secs = int(round(frac * 86400))
            dt = base + _dt.timedelta(days=days, seconds=secs)
            if secs % 60 == 0:
                return dt.strftime("%Y-%m-%d %H:%M")
            return dt.strftime("%Y-%m-%d %H:%M:%S")
        return (base + _dt.timedelta(days=days)).strftime("%Y-%m-%d")
    except Exception:
        return str(v)


class Sheet:
    """单个工作表的 mmap + 行索引。"""

    def __init__(self, zf: zipfile.ZipFile, member: str, name: str, sst: list):
        self.name = name
        self.sst = sst
        self._tmp = tempfile.NamedTemporaryFile(
            prefix="omniview_", suffix=".xml", delete=False)
        with zf.open(member) as src:
            shutil.copyfileobj(src, self._tmp, 1 << 20)
        self._tmp.close()
        self._f = open(self._tmp.name, "rb")
        self.size = os.path.getsize(self._tmp.name)
        self.mm = mmap.mmap(self._f.fileno(), 0, access=mmap.ACCESS_READ)
        self.offsets: list[int] = []
        self.row_count = 0
        self.col_count = 1
        self._dense = True
        self.col_widths: list[float] = []
        self.last_bold: set = set()
        self.bold_styles: set = set()
        self._index()
        self._parse_cols()
        self._guess_cols()

    def _index(self):
        m = self.mm
        pos, n = 0, self.size
        offs = self.offsets
        while pos < n:
            i = m.find(ROW_TAG, pos)
            if i < 0:
                break
            offs.append(i)
            pos = i + 5
        self.row_count = len(offs)
        # 列数
        d = DIM_RE.search(m[:4096])
        if d and d.group(2):
            self.col_count = max(1, _col_index(re.sub(rb"\d", b"", d.group(2))))
        # 稀疏行检测：抽查前 20 行与末行
        if self.row_count:
            for k in (0, 1, 2, self.row_count - 1):
                if k < 0 or k >= self.row_count:
                    continue
                off = offs[k]
                a = ROW_R.search(m[off:off + 160])
                if not a or int(a.group(1)) != k + 1:
                    self._dense = False
                    break

    def _parse_cols(self):
        m = self.mm
        head = m[:min(self.size, 200000)]
        for c in re.finditer(rb'<col\b([^>]*)/>', head):
            a = c.group(1)
            mn = re.search(rb'min="(\d+)"', a)
            mx = re.search(rb'max="(\d+)"', a)
            wd = re.search(rb'width="([\d.]+)"', a)
            if not (mx and wd):
                continue
            lo = int(mn.group(1)) if mn else int(mx.group(1))
            hi = int(mx.group(1))
            w = float(wd.group(1))
            while len(self.col_widths) < hi:
                self.col_widths.append(0.0)
            for i in range(lo - 1, hi):
                self.col_widths[i] = w

    def _guess_cols(self):
        """用首/中/尾若干行估算列数，避免只有 dimension 时列数失真。"""
        n = self.row_count
        if not n:
            return
        best = self.col_count
        for k in (0, 1, 2, n // 2, n - 2, n - 1):
            if k < 0:
                continue
            data = self._slice(k)
            if not data:
                continue
            for ra in ATTR_R.finditer(data):
                best = max(best, _col_index(ra.group(1)) + 1)
        self.col_count = max(1, best)

    def close(self):
        try:
            self.mm.close()
        except Exception:
            pass
        try:
            self._f.close()
        except Exception:
            pass
        try:
            os.unlink(self._tmp.name)
        except Exception:
            pass

    def _slice(self, r: int) -> bytes | None:
        if r < 0 or r >= len(self.offsets):
            return None
        off = self.offsets[r]
        end = self.offsets[r + 1] if r + 1 < len(self.offsets) else self.size
        return self.mm[off:end]

    def raw_bytes(self) -> bytes:
        with open(self._tmp.name, "rb") as f:
            return f.read()

    def row_raw(self, r: int) -> dict:
        """原始值 + 样式，不做日期转换（写回时要用原样）。
        返回 {列号: [kind, raw, xf]}，kind ∈ n/b/s/f。"""
        data = self._slice(r)
        if data is None:
            return {}
        out: dict[int, list] = {}
        for m in CELL_RE.finditer(data):
            attrs, body = m.group(1), m.group(2)
            ra = ATTR_R.search(attrs)
            if not ra:
                continue
            ci = _col_index(ra.group(1))
            sm = re.search(rb'\bs="(\d+)"', attrs)
            xf = int(sm.group(1)) if sm else 0
            t = ATTR_T.search(attrs)
            tt = t.group(1) if t else b"n"
            if body is None:
                out[ci] = [None, None, xf]
                continue
            fm = F_RE.search(body)
            v = VAL_RE.search(body)
            if fm:
                out[ci] = ["f", (_un(fm.group(1)),
                                 _un(v.group(1)) if v else None), xf]
                continue
            if tt == b"s":
                try:
                    out[ci] = ["s", self.sst[int(v.group(1))], xf]
                except Exception:
                    out[ci] = ["s", "", xf]
            elif tt == b"inlineStr":
                out[ci] = ["s", "".join(_un(x) for x in T_RE.findall(body)), xf]
            elif tt in (b"b",):
                out[ci] = ["b", (v.group(1).strip().decode() if v else "0"), xf]
            elif tt in (b"str", b"e", b"d"):
                out[ci] = ["s", _un(v.group(1)) if v else "", xf]
            else:
                out[ci] = ["n", (v.group(1).strip().decode() if v else "0"), xf]
        return out

    def row(self, r: int, date_styles: set) -> list:
        if not self._dense:
            r = min(r, len(self.offsets) - 1)
        data = self._slice(r)
        if data is None:
            return []
        out: dict[int, object] = {}
        self.last_bold = set()
        for m in CELL_RE.finditer(data):
            attrs, body = m.group(1), m.group(2)
            ra = ATTR_R.search(attrs)
            if not ra:
                continue
            ci = _col_index(ra.group(1))
            sm = re.search(rb'\bs="(\d+)"', attrs)
            if sm and int(sm.group(1)) in self.bold_styles:
                self.last_bold.add(ci)
            t = ATTR_T.search(attrs)
            tt = t.group(1) if t else b"n"
            if body is None:
                out[ci] = None
                continue
            if tt == b"inlineStr":
                txt = "".join(_un(x) for x in T_RE.findall(body))
                out[ci] = txt or None
                continue
            v = VAL_RE.search(body)
            if not v:
                fm = F_RE.search(body)
                if fm:
                    out[ci] = "=" + _un(fm.group(1))
                    continue
                txt = "".join(_un(x) for x in T_RE.findall(body))
                out[ci] = txt or None
                continue
            raw = v.group(1)
            if tt == b"s":
                try:
                    out[ci] = self.sst[int(raw)]
                except Exception:
                    out[ci] = ""
            elif tt == b"str":
                out[ci] = _un(raw)
            elif tt == b"b":
                out[ci] = raw.strip() == b"1"
            elif tt == b"e":
                out[ci] = _un(raw)
            elif tt == b"d":
                out[ci] = _un(raw)
            else:
                try:
                    num = float(raw)
                except Exception:
                    out[ci] = _un(raw)
                    continue
                sm = re.search(rb'\bs="(\d+)"', attrs)
                if sm and int(sm.group(1)) in date_styles and num > 0:
                    out[ci] = _serial_to_dt(num)
                elif num.is_integer() and abs(num) < 1e15:
                    out[ci] = int(num)
                else:
                    out[ci] = num
        if not out:
            return []
        n = max(max(out) + 1, 1)
        if n > self.col_count:
            self.col_count = n
        row = [None] * n
        for k, val in out.items():
            row[k] = val
        return row


class XlsxBook:
    def __init__(self, path: str):
        self.path = path
        self.zf = zipfile.ZipFile(path)
        self.sheets: list[tuple[str, str]] = self._sheet_list()
        self.sst: list[str] = self._shared_strings()
        self.styles_xml: str = ""
        try:
            if "xl/styles.xml" in self.zf.namelist():
                self.styles_xml = self.zf.read("xl/styles.xml").decode("utf-8", "replace")
        except Exception:
            self.styles_xml = ""
        self.date_styles = self._date_styles()
        self.bold_styles = self._bold_styles()
        self._cur: Sheet | None = None
        self.select(0)

    # ---------- 包结构 ----------
    def _sheet_list(self):
        names = self.zf.namelist()
        rels = {}
        if "xl/_rels/workbook.xml.rels" in names:
            xml = self.zf.read("xl/_rels/workbook.xml.rels").decode("utf-8", "replace")
            for m in re.finditer(r"<Relationship\b([^>]*)/?>", xml):
                attrs = m.group(1)
                rid = re.search(r'Id="([^"]+)"', attrs)
                tgt = re.search(r'Target="([^"]+)"', attrs)
                if rid and tgt:
                    rels[rid.group(1)] = tgt.group(1)
        out = []
        pending_names = []
        if "xl/workbook.xml" in names:
            xml = self.zf.read("xl/workbook.xml").decode("utf-8", "replace")
            for m in re.finditer(r"<sheet\b([^>]*)/>", xml):
                attrs = m.group(1)
                nm = re.search(r'name="([^"]*)"', attrs)
                rid = re.search(r'r:id="([^"]+)"', attrs)
                if not nm:
                    continue
                name = _un(nm.group(1).encode())
                target = rels.get(rid.group(1)) if rid else None
                if not target:
                    pending_names.append(name)
                    continue
                if target.startswith("/"):
                    member = target.lstrip("/")
                else:
                    member = "xl/" + target
                member = member.replace("xl/worksheets/../", "xl/")
                if member in names:
                    out.append((name, member))
        # 关系文件缺失/异常时按顺序回落，但保留真实表名
        if not out:
            sheets = sorted(n for n in names if n.startswith("xl/worksheets/sheet"))
            for i, n in enumerate(sheets):
                nm = pending_names[i] if i < len(pending_names) else os.path.basename(n)
                out.append((nm, n))
        return out

    def _shared_strings(self) -> list:
        if "xl/sharedStrings.xml" not in self.zf.namelist():
            return []
        raw = self.zf.read("xl/sharedStrings.xml")
        out = []
        for si in re.finditer(rb"<si>(.*?)</si>", raw, re.S):
            body = si.group(1)
            # 富文本：拼接所有 <t>；跳过 <rPh> 注音
            body = re.sub(rb"<rPh\b.*?</rPh>", b"", body, flags=re.S)
            out.append("".join(_un(t) for t in T_RE.findall(body)))
        return out

    def _date_styles(self) -> set:
        names = self.zf.namelist()
        if "xl/styles.xml" not in names:
            return set()
        xml = self.zf.read("xl/styles.xml").decode("utf-8", "replace")
        custom = {}
        for m in re.finditer(r'<numFmt[^>]*numFmtId="(\d+)"[^>]*formatCode="([^"]*)"', xml):
            custom[int(m.group(1))] = m.group(2).replace("&quot;", '"')
        date_ids = set(DATE_FMT_IDS)
        for fid, code in custom.items():
            stripped = re.sub(r'"[^"]*"|\[[^\]]*\]', "", code)
            if DATE_HINT.search(stripped):
                date_ids.add(fid)
        out = set()
        m = re.search(r"<cellXfs[^>]*>(.*?)</cellXfs>", xml, re.S)
        if m:
            for i, xf in enumerate(re.finditer(r"<xf\b([^>]*)", m.group(1))):
                f = re.search(r'numFmtId="(\d+)"', xf.group(1))
                if f and int(f.group(1)) in date_ids:
                    out.add(i)
        return out

    # ---------- 访问 ----------
    def _bold_styles(self) -> set:
        names = self.zf.namelist()
        if "xl/styles.xml" not in names:
            return set()
        xml = self.zf.read("xl/styles.xml").decode("utf-8", "replace")
        bold_ids = set()
        fm = re.search(r"<fonts[^>]*>(.*?)</fonts>", xml, re.S)
        if fm:
            for i, f in enumerate(re.finditer(r"<font\b.*?</font>", fm.group(1), re.S)):
                if re.search(r"<b\s*/>|<b\s[^>]*>", f.group(0)):
                    bold_ids.add(i)
        out = set()
        xm = re.search(r"<cellXfs[^>]*>(.*?)</cellXfs>", xml, re.S)
        if xm:
            for i, xf in enumerate(re.finditer(r"<xf\b([^>]*)", xm.group(1))):
                f = re.search(r'fontId="(\d+)"', xf.group(1))
                if f and int(f.group(1)) in bold_ids:
                    out.add(i)
        return out

    def select(self, i: int):
        if self._cur is not None:
            self._cur.close()
            self._cur = None
        name, member = self.sheets[i]
        self._cur = Sheet(self.zf, member, name, self.sst)
        self._cur.bold_styles = self.bold_styles
        self.sel = i

    @property
    def cur(self) -> Sheet:
        return self._cur

    def row(self, r: int) -> list:
        return self._cur.row(r, self.date_styles)

    def close(self):
        if self._cur is not None:
            self._cur.close()
            self._cur = None
        try:
            self.zf.close()
        except Exception:
            pass

    # ---------- 写回（单元格级补丁，保留原样式/其它内容） ----------
    def save_patches(self, out_path: str, patches: dict):
        """patches: {(行, 列) 0 基: 新值}，只改这些格子，其余字节原样保留。"""
        if not patches:
            return
        member = self.sheets[self.sel][1]
        with open(self._cur._tmp.name, "rb") as f:
            raw = f.read()
        offs = list(self._cur.offsets)
        by_row: dict[int, dict[int, object]] = {}
        for (r, c), v in patches.items():
            by_row.setdefault(r, {})[c] = v

        # 超出现有行数的补丁：先追加空行占位
        extra = [r for r in by_row if r >= len(offs)]
        if extra:
            add = []
            for r in sorted(extra):
                cells = b"".join(_cell_xml(f"{_col_letters(c)}{r + 1}".encode(), b"", v)
                                 for c, v in sorted(by_row[r].items()))
                add.append(b'<row r="%d">' % (r + 1) + cells + b"</row>")
            k = raw.find(b"</sheetData>")
            if k >= 0:
                raw = raw[:k] + b"".join(add) + raw[k:]

        for r in sorted((r for r in by_row if r < len(offs)), reverse=True):
            off = offs[r]
            end = offs[r + 1] if r + 1 < len(offs) else len(raw)
            seg = raw[off:end]
            raw = raw[:off] + _patch_row_seg(seg, by_row[r], r + 1) + raw[end:]

        src = self.zf.filename
        tmp = out_path + ".omniview.tmp"
        with zipfile.ZipFile(src) as zin, \
                zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename == member:
                    data = raw
                elif item.filename == "xl/workbook.xml":
                    data = _force_recalc(data)
                zout.writestr(item, data)
        shutil.move(tmp, out_path)


def _col_letters(i: int) -> str:
    s = ""
    i += 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


def _esc(s: str) -> bytes:
    return (s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
            .encode("utf-8"))


def _cell_xml(ref: bytes, style: bytes, val) -> bytes:
    if val is None or val == "":
        return b'<c r="' + ref + b'"' + style + b"/>"
    if isinstance(val, bool):
        return (b'<c r="' + ref + b'"' + style + b' t="b"><v>'
                + (b"1" if val else b"0") + b"</v></c>")
    if isinstance(val, (int, float)):
        num = str(int(val)) if isinstance(val, int) else repr(float(val))
        return b'<c r="' + ref + b'"' + style + b"><v>" + num.encode() + b"</v></c>"
    s = str(val)
    if s.startswith("="):
        return b'<c r="' + ref + b'"' + style + b"><f>" + _esc(s[1:]) + b"</f></c>"
    return (b'<c r="' + ref + b'"' + style + b' t="inlineStr"><is><t xml:space="preserve">'
            + _esc(s) + b"</t></is></c>")


def _patch_row_seg(seg: bytes, cells: dict, row_no: int) -> bytes:
    gt = seg.find(b">")
    if gt < 0:
        return seg
    open_tag = seg[:gt + 1]
    if open_tag.rstrip().endswith(b"/>"):
        head_open = open_tag.rstrip()[:-2].rstrip() + b">"
        inner = b""
        tail = seg[gt + 1:]
    else:
        close = seg.find(b"</row>")
        if close < 0:
            head_open, inner, tail = open_tag, seg[gt + 1:], b""
        else:
            head_open = open_tag
            inner = seg[gt + 1:close]
            tail = seg[close + len(b"</row>"):]
    for c in sorted(cells, reverse=True):
        val = cells[c]
        ref = f"{_col_letters(c)}{row_no}".encode()
        pat = re.compile(rb'<c\b[^>]*\br="' + ref + rb'"[^>]*(?:/>|>.*?</c>)', re.S)
        m = pat.search(inner)
        style = b""
        if m:
            sm = re.search(rb'\bs="(\d+)"', m.group(0))
            if sm:
                style = b' s="' + sm.group(1) + b'"'
            inner = inner[:m.start()] + _cell_xml(ref, style, val) + inner[m.end():]
        else:
            pos = None
            for cm in re.finditer(rb'<c\b[^>]*?\br="([A-Z]{1,3})\d+"', inner):
                if _col_index(cm.group(1)) > c:
                    pos = cm.start()
                    break
            xml = _cell_xml(ref, b"", val)
            inner = (inner + xml) if pos is None else (inner[:pos] + xml + inner[pos:])
    return head_open + inner + b"</row>" + tail


def _force_recalc(data: bytes) -> bytes:
    """让 Excel/WPS 打开时重算公式，避免读到旧缓存值。"""
    if b"fullCalcOnLoad" in data:
        return data
    m = re.search(rb"<calcPr\b[^>]*?/?>", data)
    if m:
        tag = m.group(0)
        if tag.endswith(b"/>"):
            new = tag[:-2] + b' fullCalcOnLoad="1"/>'
        else:
            new = tag[:-1] + b' fullCalcOnLoad="1">'
        return data[:m.start()] + new + data[m.end():]
    return data
