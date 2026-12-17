"""表格视图：CSV/TSV 建行偏移索引 + XLSX 流式读取，模型虚拟化，只取可见行。

编辑分两条路：
  * 只改值 —— 走单元格级补丁（xlsxlight.save_patches / CSV 整表重写），最省资源；
  * 改结构或格式（插删行列、排序、合并、字体与数字格式）—— 把工作表扫成 Grid 后整块重写
    <sheetData>，样式走 StylePool（见 xlsedit.py）。
"""
from __future__ import annotations

import csv
import io
import os
import re
import threading

from PySide6.QtCore import (QAbstractTableModel, QItemSelection, QPoint,
                            QItemSelectionModel, QModelIndex, Qt, QTimer, Signal)
from PySide6.QtGui import QColor, QFont, QFontMetrics
from PySide6.QtWidgets import (QApplication, QFrame, QHBoxLayout, QLabel,
                               QStyledItemDelegate, QTabBar, QTableView,
                               QVBoxLayout, QWidget)
from .common import column_letter, human_size
from .xlsedit import Grid, StylePool, parse_merges, rebuild_sheet_xml, write_package

PREVIEW_ROWS = 200
CACHE_ROWS = 500
BORDER_ROLE = Qt.UserRole + 11


class _BorderDelegate(QStyledItemDelegate):
    """在默认绘制之上补画单元格边框（只画可视区，开销极小）。"""

    def paint(self, painter, option, index):
        super().paint(painter, option, index)
        info = index.data(BORDER_ROLE)
        if not info:
            return
        edges, rgb = info
        if not edges:
            return
        painter.save()
        pen = painter.pen()
        pen.setColor(QColor("#" + (rgb or "9AA5B1")))
        pen.setWidth(1)
        painter.setPen(pen)
        r = option.rect
        if "left" in edges:
            painter.drawLine(r.topLeft(), r.bottomLeft())
        if "right" in edges:
            painter.drawLine(r.topRight(), r.bottomRight())
        if "top" in edges:
            painter.drawLine(r.topLeft(), r.topRight())
        if "bottom" in edges:
            painter.drawLine(r.bottomLeft(), r.bottomRight())
        painter.restore()


def _fmt(v) -> str:
    if v is None:
        return ""
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, float):
        if v.is_integer():
            return str(int(v))
        return f"{v:.10g}"
    return str(v)


def _sqref_box(ref: str):
    """把 'B2:D9' 拆成 0 基的 (r0, c0, r1, c1)。"""
    def one(s):
        s = s.replace("$", "")
        m = re.match(r"([A-Z]+)(\d+)", s)
        if not m:
            return 0, 0
        col = 0
        for ch in m.group(1):
            col = col * 26 + (ord(ch) - 64)
        return int(m.group(2)) - 1, col - 1
    if ":" in ref:
        a, b = ref.split(":", 1)
        r0, c0 = one(a)
        r1, c1 = one(b)
        return r0, c0, r1, c1
    r0, c0 = one(ref)
    return r0, c0, r0, c0


def _num_text(v, code):
    """按数字格式把值格式化成显示文本（只覆盖常用格式）。"""
    if not isinstance(v, (int, float)) or isinstance(v, bool) or not code:
        return None
    c = code.replace("\\", "").strip()
    low = c.lower()
    if low in ("general", "@", ""):
        return None
    try:
        if low.endswith("%"):
            dec = len(c.split(".")[1].rstrip("%")) if "." in c else 0
            return f"{v * 100:.{dec}f}%"
        if "#,##" in c:
            dec = len(c.split(".")[1]) if "." in c else 0
            return f"{v:,.{dec}f}"
        if "." in c and set(c) <= set("0.#,eE+-"):
            dec = len(c.split(".")[1])
            return f"{v:.{dec}f}"
        if c in ("0",):
            return str(int(round(v)))
        m = re.search(r"0\.0+", c)
        if m:
            dec = len(m.group(0)) - 2
            return f"{v:.{dec}f}"
    except Exception:
        return None
    return None


def _coerce(v):
    s = str(v).strip()
    if s == "":
        return None
    if s.startswith("="):
        return s
    try:
        if s.lstrip("-").isdigit():
            return int(s)
        return float(s)
    except ValueError:
        return s


class _CsvSource:
    kind = "csv"

    def __init__(self, path: str):
        self.path = path
        self.name = os.path.basename(path)
        self.delimiter = "\t" if path.lower().endswith(".tsv") else ","
        raw = open(path, "rb").read(65536)
        for enc in ("utf-8-sig", "gb18030", "utf-16", "latin-1"):
            try:
                raw.decode(enc)
                self.encoding = enc
                break
            except Exception:
                continue
        else:
            self.encoding = "utf-8"
        self.size = os.path.getsize(path)
        self.offsets = [0]
        self.row_count = 0
        self.col_count = 1
        self._lock = threading.Lock()
        self._stop = False
        self._fh = open(path, "rb")
        self._preview()

    def _preview(self):
        pos, n = 0, 0
        with open(self.path, "rb") as f:
            while n < PREVIEW_ROWS:
                line = f.readline()
                if not line:
                    break
                pos += len(line)
                txt = line.decode(self.encoding, "replace")
                fields = next(csv.reader(io.StringIO(txt), delimiter=self.delimiter), [])
                self.col_count = max(self.col_count, len(fields))
                self.offsets.append(pos)
                n += 1
        self.row_count = len(self.offsets) - 1

    def start_indexing(self, on_progress):
        def run():
            pos = self.offsets[-1]
            buf_carry = b""
            with open(self.path, "rb") as f:
                f.seek(pos)
                while not self._stop:
                    chunk = f.read(1 << 20)
                    if not chunk:
                        break
                    data = buf_carry + chunk
                    start = 0
                    while True:
                        i = data.find(b"\n", start)
                        if i < 0:
                            break
                        with self._lock:
                            self.offsets.append(pos + i + 1)
                        start = i + 1
                    buf_carry = data[start:]
                    pos += len(chunk)
                    with self._lock:
                        self.row_count = len(self.offsets) - 1
                    on_progress(self.row_count, pos / max(1, self.size))
                if buf_carry:
                    with self._lock:
                        self.offsets.append(pos)
                    self.row_count = len(self.offsets) - 1
                    on_progress(self.row_count, 1.0)

        t = threading.Thread(target=run, daemon=True)
        t.start()

    def stop(self):
        self._stop = True

    def row_values(self, r: int) -> list:
        with self._lock:
            if r >= len(self.offsets):
                return []
            off = self.offsets[r]
            end = self.offsets[r + 1] if r + 1 < len(self.offsets) else self.size
        length = max(0, end - off)
        self._fh.seek(off)
        data = self._fh.read(length).decode(self.encoding, "replace")
        try:
            row = next(csv.reader(io.StringIO(data), delimiter=self.delimiter))
        except Exception:
            row = data.rstrip("\r\n").split(self.delimiter)
        if len(row) > self.col_count:
            self.col_count = len(row)
        return row


class _XlsxSource:
    kind = "xlsx"

    def __init__(self, path: str):
        from .xlsxlight import XlsxBook
        self.path = path
        self.name = os.path.basename(path)
        self.book = XlsxBook(path)
        self.sheets = [n for n, _m in self.book.sheets]
        self.size = os.path.getsize(path)
        self.sel = 0
        self._sync()

    def _sync(self):
        s = self.book.cur
        # 空表也给一块可编辑的空白网格，否则只有 1×1 无处落笔
        self.row_count = max(s.row_count, 500)
        self.col_count = max(1, s.col_count, 20)
        self.col_widths = list(s.col_widths)

    def select_sheet(self, i: int):
        self.book.select(i)
        self.sel = i
        self._sync()

    def row_values(self, r: int) -> list:
        row = self.book.row(r)
        self.last_bold = self.book.cur.last_bold
        if len(row) < self.col_count:
            row.extend([None] * (self.col_count - len(row)))
        return row

    def stop(self):
        self.book.close()


class _Model(QAbstractTableModel):
    grew = Signal()
    edited = Signal()

    def __init__(self, src, view=None):
        super().__init__()
        self.src = src
        self.view = view
        self._last_r = -1
        self._last_v: list = []
        self._last_bold: set = set()
        self._bold_font = QFont()
        self._bold_font.setBold(True)
        self.patches: dict[tuple, object] = {}
        self._undo: list[tuple] = []
        self._redo: list[tuple] = []

    @property
    def grid(self):
        return getattr(self.view, "grid", None) if self.view is not None else None

    @property
    def pool(self):
        return getattr(self.view, "pool", None) if self.view is not None else None

    def _row(self, r: int) -> list:
        if r != self._last_r:
            self._last_r = r
            self._last_v = self.src.row_values(r)
            self._last_bold = getattr(self.src, "last_bold", set())
        return self._last_v

    def value(self, r: int, c: int):
        g = self.grid
        if g is not None:
            return g.value_of(r, c)
        if (r, c) in self.patches:
            return self.patches[(r, c)]
        row = self._row(r)
        return row[c] if c < len(row) else None

    def rowCount(self, parent=QModelIndex()):
        if parent.isValid():
            return 0
        g = self.grid
        return len(g.rows) if g is not None else self.src.row_count

    def columnCount(self, parent=QModelIndex()):
        if parent.isValid():
            return 0
        g = self.grid
        return g.ncols if g is not None else self.src.col_count

    def flags(self, idx):
        if not idx.isValid():
            return Qt.NoItemFlags
        return Qt.ItemIsEnabled | Qt.ItemIsSelectable | Qt.ItemIsEditable

    def data(self, idx, role=Qt.DisplayRole):
        if not idx.isValid():
            return None
        r, c = idx.row(), idx.column()
        g, pool = self.grid, self.pool
        if role in (Qt.DisplayRole, Qt.EditRole):
            v = self.value(r, c)
            if role == Qt.DisplayRole and g is not None and pool is not None:
                txt = _num_text(v, pool.numfmt_code(g.xf_of(r, c)))
                if txt is not None:
                    return txt
            return _fmt(v)
        if role == Qt.TextAlignmentRole:
            if g is not None and pool is not None:
                ha = pool.halign(g.xf_of(r, c))
                if ha == "center":
                    return int(Qt.AlignHCenter | Qt.AlignVCenter)
                if ha == "right":
                    return int(Qt.AlignRight | Qt.AlignVCenter)
                if ha == "left":
                    return int(Qt.AlignLeft | Qt.AlignVCenter)
            v = self.value(r, c)
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                return int(Qt.AlignRight | Qt.AlignVCenter)
            return int(Qt.AlignLeft | Qt.AlignVCenter)
        if role == Qt.FontRole:
            if g is not None and pool is not None:
                return self._bold_font if pool.is_bold(g.xf_of(r, c)) else None
            self._row(r)
            return self._bold_font if c in self._last_bold else None
        if role == Qt.BackgroundRole:
            if g is not None and pool is not None:
                xf = g.xf_of(r, c)
                rgb = pool.fill_rgb(xf)
                if rgb:
                    return QColor("#" + rgb)
                cr = self._cond_color(g, pool, r, c)
                if cr:
                    return QColor("#" + cr)
            return None
        if role == Qt.ForegroundRole:
            if g is not None and pool is not None:
                rgb = pool.font_rgb(g.xf_of(r, c))
                if rgb and rgb not in ("000000", "1B1E24"):
                    return QColor("#" + rgb)
            v = self.value(r, c)
            if isinstance(v, str) and v.startswith("="):
                return QColor("#8a8f99")
            return None
        if role == BORDER_ROLE:
            if g is not None and pool is not None:
                info = pool.border_edges(g.xf_of(r, c))
                if info[0]:
                    return info
            return None
        return None

    def _cond_color(self, g, pool, r, c):
        for rule in getattr(g, "cond", ()):
            r0, c0, r1, c1 = _sqref_box(rule["sqref"])
            if not (r0 <= r <= r1 and c0 <= c <= c1):
                continue
            v = g.value_of(r, c)
            try:
                if rule.get("type") == "contains":
                    txt = _fmt(v)
                    if str(rule.get("value", "")) in txt:
                        return pool.dxf_fill(rule.get("dxfId", 0))
                    continue
                num = float(v) if v is not None and str(v).strip() != "" else None
                if num is None:
                    continue
                tv = float(rule.get("value", 0))
                op = rule.get("op")
                hit = ((op == "greaterThan" and num > tv) or
                       (op == "lessThan" and num < tv) or
                       (op == "greaterThanOrEqual" and num >= tv) or
                       (op == "lessThanOrEqual" and num <= tv) or
                       (op == "equal" and num == tv) or
                       (op == "notEqual" and num != tv))
                if hit:
                    return pool.dxf_fill(rule.get("dxfId", 0))
            except Exception:
                continue
        return None

    def setData(self, idx, value, role=Qt.EditRole):
        if not idx.isValid() or role != Qt.EditRole:
            return False
        r, c = idx.row(), idx.column()
        old = self.value(r, c)
        if str(value) == _fmt(old):
            return False
        new = _coerce(value)
        g = self.grid
        if g is not None:
            g.set_value(r, c, new)
        else:
            self.patches[(r, c)] = new
        self._undo.append((r, c, old, new))
        self._redo.clear()
        self.dataChanged.emit(idx, idx)
        self.edited.emit()
        return True

    def _restore(self, r, c, v):
        g = self.grid
        if g is not None:
            g.set_value(r, c, v)
        elif v is None:
            self.patches.pop((r, c), None)
        else:
            self.patches[(r, c)] = v
        idx = self.index(r, c)
        self.dataChanged.emit(idx, idx)
        self.edited.emit()

    def undo(self):
        if not self._undo:
            return False
        r, c, old, new = self._undo.pop()
        self._redo.append((r, c, old, new))
        self._restore(r, c, old)
        return True

    def redo(self):
        if not self._redo:
            return False
        r, c, old, new = self._redo.pop()
        self._undo.append((r, c, old, new))
        self._restore(r, c, new)
        return True

    def headerData(self, sect, orient, role=Qt.DisplayRole):
        if role != Qt.DisplayRole:
            return None
        if orient == Qt.Horizontal:
            return column_letter(sect)
        return str(sect + 1)

    def refresh(self):
        self.beginResetModel()
        self.endResetModel()


class SheetView(QWidget):
    pageChanged = Signal(int, int)
    renderCost = Signal(float)
    modified = Signal()
    message = Signal(str)

    can_edit = True
    edit_kind = "sheet"

    def __init__(self, parent=None):
        super().__init__(parent)
        v = QVBoxLayout(self)
        v.setContentsMargins(0, 0, 0, 0)
        v.setSpacing(0)
        self.bar = QFrame()
        self.bar.setObjectName("Bar")
        h = QHBoxLayout(self.bar)
        h.setContentsMargins(8, 3, 8, 3)
        h.setSpacing(6)
        self.tabs = QTabBar()
        self.tabs.setDrawBase(False)
        self.tabs.setExpanding(False)
        self.tabs.currentChanged.connect(self._switch_sheet)
        self.info = QLabel("")
        self.info.setObjectName("Badge")
        h.addWidget(self.tabs, 1)
        h.addWidget(self.info, 0, Qt.AlignRight)
        self.table = QTableView()
        self.table.setShowGrid(True)
        self.table.horizontalHeader().setDefaultSectionSize(108)
        self.table.horizontalHeader().setMinimumSectionSize(26)
        self.table.verticalHeader().setDefaultSectionSize(22)
        self.table.verticalHeader().setMinimumWidth(48)
        self.table.setVerticalScrollMode(QTableView.ScrollPerPixel)
        self.table.setHorizontalScrollMode(QTableView.ScrollPerPixel)
        self.table.setWordWrap(False)
        self.table.setAlternatingRowColors(False)
        self.table.setItemDelegate(_BorderDelegate(self.table))
        self.table.verticalHeader().setSectionsClickable(True)
        self.table.clicked.connect(self._brush_click)

        # 冻结行：主表上方另挂一个只显示冻结行的表，二者共用模型
        self.f_top = QTableView()
        self.f_top.setShowGrid(True)
        self.f_top.setWordWrap(False)
        self.f_top.setVerticalScrollMode(QTableView.ScrollPerPixel)
        self.f_top.setHorizontalScrollMode(QTableView.ScrollPerPixel)
        self.f_top.setItemDelegate(_BorderDelegate(self.f_top))
        self.f_top.verticalHeader().setDefaultSectionSize(22)
        self.f_top.verticalHeader().setMinimumWidth(48)
        self.f_top.verticalHeader().hide()
        self.f_top.horizontalScrollBar().hide()
        self.f_top.verticalScrollBar().setDisabled(True)
        self.f_top.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.f_top.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.f_top.horizontalHeader().setDefaultSectionSize(108)
        self.f_top.horizontalHeader().setMinimumSectionSize(26)
        self.f_top.setFocusPolicy(Qt.StrongFocus)
        self.f_top.hide()

        box = QWidget()
        bl = QVBoxLayout(box)
        bl.setContentsMargins(0, 0, 0, 0)
        bl.setSpacing(0)
        bl.addWidget(self.f_top)
        bl.addWidget(self.table, 1)
        v.addWidget(self.bar)
        v.addWidget(box, 1)
        self.src = None
        self.model = None
        self.path = ""
        self.modified_flag = False
        self.grid = None
        self.pool = None
        self._brush = None
        self.freeze_count = 0
        self.table.horizontalScrollBar().valueChanged.connect(self._sync_freeze)
        self._grow_timer = QTimer(self)
        self._grow_timer.setInterval(1200)
        self._grow_timer.timeout.connect(self._grow_check)

    # ---------- 打开 ----------
    def open(self, path: str):
        self.path = path
        self.modified_flag = False
        self.grid = None
        self.pool = None
        self._brush = None
        if path.lower().endswith((".csv", ".tsv")):
            self.src = _CsvSource(path)
            self.tabs.hide()
            self.src.start_indexing(self._on_index)
            self._grow_timer.start()
        else:
            self.src = _XlsxSource(path)
            self.tabs.show()
            self.tabs.blockSignals(True)
            while self.tabs.count():
                self.tabs.removeTab(0)
            for n in self.src.sheets:
                self.tabs.addTab(n)
            self.tabs.blockSignals(False)
        self._install()
        self._update_info()

    def _install(self):
        self.model = _Model(self.src, self)
        self.model.edited.connect(self._on_edited)
        self.table.setModel(self.model)
        self._apply_widths()
        self._sync_freeze()

    def _on_edited(self):
        self.modified_flag = True
        self.modified.emit()

    def _apply_widths(self):
        widths = getattr(self.src, "col_widths", None) or []
        for i, w in enumerate(widths):
            if w:
                self.table.setColumnWidth(i, max(40, min(600, int(w * 7.2 + 10))))
        self._sync_freeze()

    # ---------- 冻结行 ----------
    def freeze(self, rows: int = 0, cols: int = 0):
        """冻结前 rows 行（列冻结暂不支持，cols 会被忽略）。"""
        n = max(0, int(rows))
        if n and self.model is not None:
            n = min(n, max(0, self.model.rowCount() - 1))
        self.freeze_count = n
        self._sync_freeze()
        self.message.emit("已冻结 %d 行" % n if n else "已取消冻结")

    def freeze_at_selection(self):
        r, _ = self._row_col()
        self.freeze(r + 1)

    def _sync_freeze(self, *_):
        n = getattr(self, "freeze_count", 0)
        mdl = self.table.model()
        # 先还原上次隐藏的行与表头，保证能取到真实行高、表头高
        for r in range(getattr(self, "_f_hidden", 0)):
            if self.table.isRowHidden(r):
                self.table.setRowHidden(r, False)
        self._f_hidden = 0
        if not self.table.horizontalHeader().isVisible():
            self.table.horizontalHeader().show()
        if not n or self.model is None:
            if self.f_top.isVisible():
                self.f_top.hide()
            return

        rows_h = [self.table.rowHeight(r) for r in range(n)]
        hdr = self.table.horizontalHeader().height()
        if hdr < 16:
            hdr = self.f_top.horizontalHeader().sizeHint().height() or 24

        self.f_top.setModel(self.model)
        self._f_bound = self.model
        self.f_top.verticalHeader().show()
        self.f_top.verticalHeader().setMinimumWidth(self.table.verticalHeader().width())
        self.f_top.setMinimumWidth(1)
        self.f_top.scrollToTop()
        self.f_top.verticalScrollBar().setValue(0)
        self.f_top.setCurrentIndex(self.model.index(0, 0))
        for c in range(min(self.model.columnCount(), 200)):
            self.f_top.setColumnWidth(c, self.table.columnWidth(c))
            if self.table.isColumnHidden(c):
                self.f_top.setColumnHidden(c, True)
        for r in range(n):
            self.f_top.setRowHeight(r, rows_h[r])
            self.table.setRowHidden(r, True)
        self._f_hidden = n
        self.f_top.setFixedHeight(hdr + sum(rows_h))
        self.f_top.horizontalHeader().show()
        self.f_top.show()
        self.table.horizontalHeader().hide()
        self.f_top.horizontalScrollBar().setValue(
            self.table.horizontalScrollBar().value())

    def _on_index(self, rows: int, progress: float):
        self._pending_rows = rows
        self._pending_progress = progress

    def _grow_check(self):
        if self.model is None or self.grid is not None:
            return
        rows = getattr(self, "_pending_rows", 0)
        cur = self.model.rowCount()
        if rows and rows > cur:
            self.model.beginInsertRows(QModelIndex(), cur, rows - 1)
            self.model.endInsertRows()
            self._update_info()
        if self.src and self.src.col_count > self.model.columnCount():
            self.model.beginResetModel()
            self.model.endResetModel()
            self._update_info()

    def _switch_sheet(self, i: int):
        if self.src and self.src.kind == "xlsx" and i >= 0:
            self.grid = None
            self.pool = None
            self.src.select_sheet(i)
            self.model.refresh()
            self._apply_widths()
            self._update_info()

    def _update_info(self):
        if not self.src:
            return
        m, c = self.model.rowCount(), self.model.columnCount()
        extra = ""
        if self.grid is not None:
            extra = " · 编辑中"
        else:
            p = getattr(self, "_pending_progress", None)
            if self.src.kind == "csv" and p is not None and p < 1.0:
                extra = f" · 索引中 {p*100:.0f}%"
        self.info.setText(f"{m:,} 行 × {c} 列 · {human_size(self.src.size)}{extra} · 双击编辑")

    # ---------- 网格 ----------
    def _ensure_grid(self) -> bool:
        if self.grid is not None:
            return True
        if self.src is None:
            return False
        QApplication.setOverrideCursor(Qt.WaitCursor)
        snap = self._snapshot_sel()
        try:
            if self.src.kind == "xlsx":
                sheet = self.src.book.cur
                if not getattr(sheet, "_dense", True):
                    self.message.emit("这个工作表的行是稀疏存储的，暂不支持结构编辑")
                    return False
                self.pool = StylePool(self.src.book.styles_xml)
                g = Grid.from_sheet(sheet)
                g.merges = parse_merges(sheet.raw_bytes())
            else:
                g = Grid(self.src.col_count)
                for r in range(self.src.row_count):
                    vals = self.src.row_values(r)
                    if len(vals) > g.ncols:
                        g.ncols = len(vals)
                        for rr in g.rows:
                            rr.extend([None] * (g.ncols - len(rr)))
                    row = [None] * g.ncols
                    for i, v in enumerate(vals):
                        if v not in (None, ""):
                            row[i] = ["s", v, 0]
                    g.rows.append(row)
                self.pool = None
            self.grid = g
            self.model.beginResetModel()
            self.model.endResetModel()
            self._restore_sel(snap)
            self._update_info()
            return True
        except Exception as e:
            self.message.emit(f"准备编辑失败：{e}")
            return False
        finally:
            QApplication.restoreOverrideCursor()

    def _snapshot_sel(self):
        cur = self.table.currentIndex()
        cells = [(i.row(), i.column())
                 for i in self.table.selectionModel().selectedIndexes()]
        return (cur.row() if cur.isValid() else -1,
                cur.column() if cur.isValid() else -1, cells)

    def _restore_sel(self, snap):
        if not snap:
            return
        r, c, cells = snap
        rows, cols = self.model.rowCount(), self.model.columnCount()
        ok = [(rr, cc) for rr, cc in cells if rr < rows and cc < cols]
        if not ok:
            if 0 <= r < rows and 0 <= c < cols:
                self.table.setCurrentIndex(self.model.index(r, c))
            return
        r0 = min(x[0] for x in ok)
        r1 = max(x[0] for x in ok)
        c0 = min(x[1] for x in ok)
        c1 = max(x[1] for x in ok)
        sm = self.table.selectionModel()
        sm.select(QItemSelection(self.model.index(r0, c0), self.model.index(r1, c1)),
                  QItemSelectionModel.ClearAndSelect)
        # 用 NoUpdate 设当前格，避免把刚恢复的选区清掉
        if 0 <= r < rows and 0 <= c < cols:
            sm.setCurrentIndex(self.model.index(r, c), QItemSelectionModel.NoUpdate)

    def _sel_cells(self) -> list[tuple]:
        idxs = self.table.selectionModel().selectedIndexes()
        if not idxs:
            cur = self.table.currentIndex()
            return [(cur.row(), cur.column())] if cur.isValid() else []
        return [(i.row(), i.column()) for i in idxs]

    def _refresh_all(self):
        keep_r, keep_c = self._row_col()
        self.model.beginResetModel()
        self.model.endResetModel()
        # 结构变化后尽量把焦点留在原来的位置
        if 0 <= keep_r < self.model.rowCount() and 0 <= keep_c < self.model.columnCount():
            idx = self.model.index(keep_r, keep_c)
            self.table.setCurrentIndex(idx)
        self._update_info()
        self._touch()

    def _mark_cells(self, cells):
        if not cells:
            return
        r0 = min(c[0] for c in cells)
        r1 = max(c[0] for c in cells)
        c0 = min(c[1] for c in cells)
        c1 = max(c[1] for c in cells)
        self.model.dataChanged.emit(self.model.index(r0, c0), self.model.index(r1, c1))

    def _touch(self):
        self.modified_flag = True
        self.modified.emit()

    # ---------- 格式 ----------
    def apply_font(self, **kw):
        if not self._ensure_grid():
            return
        cells = self._sel_cells()
        if not cells:
            return
        if self.pool is None:
            self.message.emit("CSV 不支持字体格式，另存为 xlsx 后再设")
            return
        for r, c in cells:
            base = self.grid.xf_of(r, c)
            font = self.pool.ensure_font(
                self.pool.font_id_of(base),
                bold=kw.get("bold"), italic=kw.get("italic"),
                underline=kw.get("underline"), size=kw.get("size"),
                rgb=kw.get("rgb"), name=kw.get("name"))
            self.grid.set_xf(r, c, self.pool.xf(base, font=font))
        self._touch()
        self.model.dataChanged.emit(self.model.index(cells[0][0], cells[0][1]),
                                    self.model.index(cells[-1][0], cells[-1][1]))

    def toggle_bold(self):
        if not self._ensure_grid() or self.pool is None:
            return
        cells = self._sel_cells()
        if not cells:
            return
        cur = self.pool.is_bold(self.grid.xf_of(*cells[0]))
        self.apply_font(bold=not cur)

    def set_fill(self, rgb: str | None):
        if not self._ensure_grid():
            return
        cells = self._sel_cells()
        if not cells:
            return
        if self.pool is None:
            self.message.emit("CSV 不支持填充色，另存为 xlsx 后再设")
            return
        for r, c in cells:
            base = self.grid.xf_of(r, c)
            fid = self.pool.ensure_fill(rgb) if rgb else 0
            self.grid.set_xf(r, c, self.pool.xf(base, fill=fid))
        self._touch()
        self._mark_cells(cells)

    def set_align(self, horizontal=None, vertical=None, wrap=None):
        if not self._ensure_grid() or self.pool is None:
            return
        cells = self._sel_cells()
        if not cells:
            return
        al = {}
        if horizontal:
            al["horizontal"] = horizontal
        if vertical:
            al["vertical"] = vertical
        if wrap is not None:
            al["wrapText"] = "1" if wrap else "0"
        for r, c in cells:
            base = self.grid.xf_of(r, c)
            self.grid.set_xf(r, c, self.pool.xf(base, align=al))
        self._touch()
        self._mark_cells(cells)

    def set_number(self, kind: str):
        if not self._ensure_grid() or self.pool is None:
            return
        cells = self._sel_cells()
        if not cells:
            return
        code = {"general": "General", "percent": "0.00%", "thousand": "#,##0.00",
                "dec_plus": "0.00", "dec_minus": "0"}.get(kind)
        if code is None:
            return
        fid = self.pool.ensure_numfmt(code)
        for r, c in cells:
            base = self.grid.xf_of(r, c)
            self.grid.set_xf(r, c, self.pool.xf(base, numfmt=fid))
        self._touch()
        self._mark_cells(cells)

    def set_border(self, kind: str, rgb: str = "404040"):
        """kind: all（全部框线）/ outline（外框线）/ bottom（下框线）/ thick（粗外框）/ none"""
        if not self._ensure_grid() or self.pool is None:
            return
        cells = self._sel_cells()
        if not cells:
            return
        if kind == "none":
            bid = self.pool.ensure_border("thin", rgb, ())
            for r, c in cells:
                self.grid.set_xf(r, c, self.pool.xf(self.grid.xf_of(r, c), border=bid))
        elif kind == "bottom":
            bid = self.pool.ensure_border("thin", rgb, ("bottom",))
            for r, c in cells:
                self.grid.set_xf(r, c, self.pool.xf(self.grid.xf_of(r, c), border=bid))
        elif kind == "thick":
            bid = self.pool.ensure_border("medium", rgb, ("left", "right", "top", "bottom"))
            for r, c in cells:
                self.grid.set_xf(r, c, self.pool.xf(self.grid.xf_of(r, c), border=bid))
        else:
            r0 = min(x[0] for x in cells)
            r1 = max(x[0] for x in cells)
            c0 = min(x[1] for x in cells)
            c1 = max(x[1] for x in cells)
            full = self.pool.ensure_border("thin", rgb, ("left", "right", "top", "bottom"))
            for r, c in cells:
                if kind != "outline":
                    self.grid.set_xf(r, c, self.pool.xf(self.grid.xf_of(r, c), border=full))
                    continue
                edges = []
                if c == c0:
                    edges.append("left")
                if c == c1:
                    edges.append("right")
                if r == r0:
                    edges.append("top")
                if r == r1:
                    edges.append("bottom")
                bid = self.pool.ensure_border("thin", rgb, tuple(edges))
                self.grid.set_xf(r, c, self.pool.xf(self.grid.xf_of(r, c), border=bid))
        self._touch()
        self._mark_cells(cells)

    def set_row_height(self, h: float | None):
        if not self._ensure_grid():
            return
        r, _ = self._row_col()
        if h is None:
            self.grid.heights.pop(r, None)
            self.table.setRowHeight(r, 22)
        else:
            self.grid.heights[r] = float(h)
            self.table.setRowHeight(r, max(12, int(float(h) * 1.0)))
        self._touch()

    def set_col_width(self, w: float):
        if not self._ensure_grid():
            return
        _, c = self._row_col()
        while len(self.grid.widths) <= c:
            self.grid.widths.append(0.0)
        self.grid.widths[c] = float(w)
        self.table.setColumnWidth(c, max(30, int(float(w) * 7.2 + 10)))
        self._touch()

    # ---------- 结构 ----------
    def _row_col(self):
        cur = self.table.currentIndex()
        if not cur.isValid():
            return 0, 0
        return cur.row(), cur.column()

    def insert_rows(self, n: int = 1):
        if not self._ensure_grid():
            return
        r, _ = self._row_col()
        self.grid.insert_row(r, n)
        self._refresh_all()

    def delete_rows(self, n: int = 1):
        if not self._ensure_grid():
            return
        r, _ = self._row_col()
        self.grid.delete_row(r, n)
        self._refresh_all()

    def insert_cols(self, n: int = 1):
        if not self._ensure_grid():
            return
        _, c = self._row_col()
        self.grid.insert_col(c, n)
        self._refresh_all()

    def delete_cols(self, n: int = 1):
        if not self._ensure_grid():
            return
        _, c = self._row_col()
        self.grid.delete_col(c, n)
        self._refresh_all()

    def autofit_cols(self):
        if not self._ensure_grid():
            return
        fm = QFontMetrics(self.table.font())
        cols = sorted({c for _, c in self._sel_cells()})
        if not cols:
            cols = list(range(min(self.grid.ncols, 30)))
        for c in cols:
            width = 60
            for i, row in enumerate(self.grid.rows[:400]):
                if c < len(row) and row[c] is not None:
                    txt = _fmt(self.grid.value_of(i, c))
                    width = max(width, fm.horizontalAdvance(txt) + 20)
            width = min(560, width)
            self.table.setColumnWidth(c, width)
            while len(self.grid.widths) <= c:
                self.grid.widths.append(0.0)
            self.grid.widths[c] = round(width / 7.2, 2)
        self._touch()

    # ---------- 表格样式 / 单元格样式 ----------
    TABLE_PRESETS = {
        "blue": ("1F3A5F", "DCE6F1", "FFFFFF"),
        "green": ("2E6B4F", "E2EFDA", "FFFFFF"),
        "gray": ("434B57", "EDEFF2", "FFFFFF"),
        "orange": ("A6531C", "FCE4D6", "FFFFFF"),
        "purple": ("4B3A72", "E6E0F0", "FFFFFF"),
    }

    def apply_table_style(self, key: str = "blue"):
        """给选区套表格式：首行深色表头 + 隔行浅色带 + 细框线。"""
        if not self._ensure_grid() or self.pool is None:
            return
        cells = self._sel_cells()
        if not cells:
            return
        head_rgb, band_rgb, head_fg = self.TABLE_PRESETS.get(key, self.TABLE_PRESETS["blue"])
        r0 = min(x[0] for x in cells)
        r1 = max(x[0] for x in cells)
        c0 = min(x[1] for x in cells)
        c1 = max(x[1] for x in cells)
        head_fill = self.pool.ensure_fill(head_rgb)
        band_fill = self.pool.ensure_fill(band_rgb)
        full = self.pool.ensure_border("thin", "BFBFBF")
        for r in range(r0, r1 + 1):
            for c in range(c0, c1 + 1):
                base = self.grid.xf_of(r, c)
                if r == r0:
                    font = self.pool.ensure_font(self.pool.font_id_of(base),
                                                 bold=True, rgb=head_fg)
                    base = self.pool.xf(base, font=font, fill=head_fill, border=full)
                    self.grid.set_xf(r, c, self.pool.xf(base,
                                                       align={"horizontal": "center"}))
                elif (r - r0) % 2 == 0:
                    self.grid.set_xf(r, c, self.pool.xf(base, fill=band_fill, border=full))
                else:
                    self.grid.set_xf(r, c, self.pool.xf(base, border=full))
        self._touch()
        self._mark_cells([(r0, c0), (r1, c1)])

    CELL_STYLES = {
        "常规": {},
        "标题": {"bold": True, "size": 14, "rgb": "1F3A5F", "fill": "DCE6F1"},
        "强调": {"bold": True, "rgb": "C00000"},
        "好": {"fill": "C6EFCE", "rgb": "006100"},
        "差": {"fill": "FFC7CE", "rgb": "9C0006"},
        "计算": {"fill": "F2F2F2", "bold": True, "numfmt": "0.00"},
        "货币": {"numfmt": "¥#,##0.00"},
        "百分比": {"numfmt": "0.00%"},
    }

    def apply_cell_style(self, name: str):
        if not self._ensure_grid() or self.pool is None:
            return
        cells = self._sel_cells()
        if not cells:
            return
        st = self.CELL_STYLES.get(name)
        if st is None:
            return
        for r, c in cells:
            base = self.grid.xf_of(r, c)
            font = fid = numfmt = fill = None
            if st.get("bold") or st.get("size") or st.get("rgb"):
                font = self.pool.ensure_font(self.pool.font_id_of(base),
                                             bold=True if st.get("bold") else None,
                                             size=st.get("size"), rgb=st.get("rgb"))
            if st.get("fill"):
                fill = self.pool.ensure_fill(st["fill"])
            if st.get("numfmt"):
                numfmt = self.pool.ensure_numfmt(st["numfmt"])
            self.grid.set_xf(r, c, self.pool.xf(base, font=font, fill=fill, numfmt=numfmt))
        self._touch()
        self._mark_cells(cells)

    # ---------- 格式刷 ----------
    def pick_format(self):
        if not self._ensure_grid() or self.pool is None:
            return
        cells = self._sel_cells()
        if not cells:
            return
        self._brush = self.grid.xf_of(*cells[0])
        self.message.emit("格式刷：点一个格子或拖选区域刷格式（Esc 取消）")

    def cancel_brush(self):
        self._brush = None

    def _brush_click(self, idx):
        if self._brush is not None and idx.isValid():
            self._apply_brush_at(idx.row(), idx.column())


    def _apply_brush_at(self, r: int, c: int):
        if self._brush is None or self.grid is None:
            return
        cells = self._sel_cells() or [(r, c)]
        for rr, cc in cells:
            self.grid.set_xf(rr, cc, self._brush)
        self._brush = None
        self._touch()
        self._mark_cells(cells)

    # ---------- 条件格式 ----------
    def set_cond(self, op: str, value="", rgb: str = "FFC7CE"):
        if not self._ensure_grid() or self.pool is None:
            return
        cells = self._sel_cells()
        if not cells:
            return
        r0 = min(x[0] for x in cells)
        r1 = max(x[0] for x in cells)
        c0 = min(x[1] for x in cells)
        c1 = max(x[1] for x in cells)
        sq = "%s%d:%s%d" % (column_letter(c0), r0 + 1, column_letter(c1), r1 + 1)
        dxf = self.pool.ensure_dxf(fill_rgb=rgb)
        typ = "contains" if op == "contains" else "cellIs"
        self.grid.cond = [x for x in self.grid.cond if x["sqref"] != sq]
        self.grid.cond.append({"sqref": sq, "op": op, "value": value,
                               "dxfId": dxf, "type": typ})
        self._touch()
        self._mark_cells([(r0, c0), (r1, c1)])

    def clear_cond(self):
        if self.grid is None:
            return
        self.grid.cond = []
        self._touch()
        self._mark_cells([(0, 0), (max(0, len(self.grid.rows) - 1),
                                   max(0, self.grid.ncols - 1))])

    # ---------- 筛选 ----------
    def toggle_filter(self):
        if not self._ensure_grid():
            return
        if self.grid.autofilter:
            self.grid.autofilter = None
            for r in range(len(self.grid.rows)):
                self.table.setRowHidden(r, False)
            self.message.emit("已取消筛选")
        else:
            r0, c0 = self._row_col()
            last_r = max(0, len(self.grid.rows) - 1)
            last_c = max(0, self.grid.ncols - 1)
            self.grid.autofilter = "%s%d:%s%d" % (column_letter(c0), r0 + 1,
                                                  column_letter(last_c), last_r + 1)
            head = r0
            for r in range(head + 1, last_r + 1):
                self.table.setRowHidden(r, True)
            self.table.setRowHidden(head, False)
            self.message.emit("已在该表头下建立筛选（点列标题旁的筛选按钮按值过滤）")
        self._touch()

    def filter_by_header(self, col: int, keep):
        """keep：该列要保留的值集合；None 表示全选。"""
        if self.grid is None or not self.grid.autofilter:
            return
        head = int(self.grid.autofilter.split(":")[0].lstrip("ABCDEFGHIJKLMNOPQRSTUVWXYZ")) - 1
        for r in range(len(self.grid.rows)):
            if r <= head:
                continue
            v = _fmt(self.grid.value_of(r, col))
            self.table.setRowHidden(r, keep is not None and v not in keep)

    # ---------- 查找替换 ----------
    def replace_all(self, old: str, new: str) -> int:
        if not old:
            return 0
        if not self._ensure_grid():
            return 0
        n = 0
        for r, row in enumerate(self.grid.rows):
            for c, cell in enumerate(row):
                if not cell:
                    continue
                txt = _fmt(self.grid.value_of(r, c))
                if old in txt:
                    self.grid.set_value(r, c, _coerce(txt.replace(old, new)))
                    n += 1
        if n:
            self._touch()
            self.model.beginResetModel()
            self.model.endResetModel()
        return n

    # ---------- 数据命令 ----------
    def clear_selected(self):
        cells = self._sel_cells()
        if not cells or not self._ensure_grid():
            return
        for r, c in cells:
            self.grid.set_value(r, c, None)
        self._refresh_all()

    def fill_down(self):
        cells = self._sel_cells()
        if len(cells) < 2 or not self._ensure_grid():
            self.message.emit("先选中「源格 + 要填充的格子」再点填充")
            return
        rows = sorted({r for r, _ in cells})
        cols = sorted({c for _, c in cells})
        for c in cols:
            if not self.grid.cell(rows[0], c):
                continue
            src = self.grid.value_of(rows[0], c)
            for r in rows[1:]:
                self.grid.set_value(r, c, src)
        self._refresh_all()

    def autosum(self):
        cells = self._sel_cells()
        if not cells or not self._ensure_grid():
            return
        rows = sorted({r for r, _ in cells})
        cols = sorted({c for _, c in cells})
        if len(cols) == 1:
            c = cols[0]
            ref = f"SUM({column_letter(c)}{rows[0] + 1}:{column_letter(c)}{rows[-1] + 1})"
            self.grid.set_value(rows[-1] + 1, c, "=" + ref)
        elif len(rows) == 1:
            r = rows[0]
            ref = (f"SUM({column_letter(cols[0])}{r + 1}:"
                   f"{column_letter(cols[-1])}{r + 1})")
            self.grid.set_value(r, cols[-1] + 1, "=" + ref)
        else:
            self.message.emit("先选中一列或一行数值")
            return
        self._refresh_all()

    def sort_rows(self, asc: bool = True):
        cells = self._sel_cells()
        col = cells[0][1] if cells else 0
        if not self._ensure_grid():
            return
        start = 0
        if self.grid.rows:
            head = self.grid.rows[0]
            has_text = any(c and c[0] == "s" for c in head if c)
            body_num = any(c and c[0] in ("n", "b")
                           for row in self.grid.rows[1:6] for c in row if c)
            if has_text and body_num:
                start = 1
        self.grid.sort(col, asc, start)
        self._refresh_all()

    def merge_selected(self):
        cells = self._sel_cells()
        if not self._ensure_grid():
            return
        if len(cells) < 2:
            self.message.emit("先框选要合并的单元格")
            return
        rows = [r for r, _ in cells]
        cols = [c for _, c in cells]
        r1, r2, c1, c2 = min(rows), max(rows), min(cols), max(cols)
        if (r1, c1, r2, c2) in self.grid.merges:
            self.grid.unmerge_at(r1, c1)
        else:
            self.grid.merge(r1, c1, r2, c2)
            for r in range(r1, r2 + 1):
                for c in range(c1, c2 + 1):
                    if (r, c) != (r1, c1):
                        self.grid.set_value(r, c, None)
        self._refresh_all()

    # ---------- 保存 / 撤销 ----------
    def save(self, path: str | None = None):
        if self.model is None:
            return
        path = path or self.path
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            if self.grid is not None:
                if self.src.kind == "xlsx":
                    self._save_grid_xlsx(path)
                else:
                    self._save_grid_csv(path)
            elif self.model.patches:
                if self.src.kind == "csv":
                    self._save_csv(path)
                else:
                    self.src.book.save_patches(path, dict(self.model.patches))
                    self.model.patches.clear()
            self.path = path
            self.modified_flag = False
        finally:
            QApplication.restoreOverrideCursor()

    def _save_grid_xlsx(self, path: str):
        book = self.src.book
        member = book.sheets[book.sel][1]
        orig = book.cur.raw_bytes()
        new_sheet = rebuild_sheet_xml(orig, self.grid)
        replace = {member: new_sheet}
        if self.pool is not None:
            styles = self.pool.to_xml()
            if styles and styles != book.styles_xml:
                replace["xl/styles.xml"] = styles.encode()
        write_package(book.path, path, replace)
        self._reopen_source()

    def _save_grid_csv(self, path: str):
        tmp = path + ".omniview.tmp"
        with open(tmp, "w", newline="", encoding=self.src.encoding,
                  errors="replace") as f:
            w = csv.writer(f, delimiter=self.src.delimiter, lineterminator="\n")
            for r in range(len(self.grid.rows)):
                w.writerow([_fmt(self.grid.value_of(r, c))
                            for c in range(self.grid.ncols)])
        import shutil
        shutil.move(tmp, path)

    def _save_csv(self, path: str):
        rows = self.model.rowCount()
        cols = self.model.columnCount()
        tmp = path + ".omniview.tmp"
        with open(tmp, "w", newline="", encoding=self.src.encoding,
                  errors="replace") as f:
            w = csv.writer(f, delimiter=self.src.delimiter, lineterminator="\n")
            for r in range(rows):
                w.writerow([_fmt(self.model.value(r, c)) for c in range(cols)])
        import shutil
        shutil.move(tmp, path)

    def _reopen_source(self):
        keep = self.table.currentIndex()
        sheet_i = getattr(self.src, "sel", 0)
        self.src.stop()
        self.src = _XlsxSource(self.path)
        self.grid = None
        self.pool = None
        if 0 <= sheet_i < len(self.src.sheets):
            self.src.select_sheet(sheet_i)
            self.tabs.blockSignals(True)
            self.tabs.setCurrentIndex(sheet_i)
            self.tabs.blockSignals(False)
        self.model = _Model(self.src, self)
        self.model.edited.connect(self._on_edited)
        self.table.setModel(self.model)
        self._apply_widths()
        if keep.isValid():
            self.table.setCurrentIndex(
                self.model.index(keep.row(), keep.column()))
        self._update_info()

    def undo(self):
        if self.model is not None and self.model.undo():
            self.message.emit("已撤销")

    def redo(self):
        if self.model is not None and self.model.redo():
            self.message.emit("已重做")

    # ---------- 接口 ----------
    def zoom_in(self):
        self.table.verticalHeader().setDefaultSectionSize(
            min(56, self.table.verticalHeader().defaultSectionSize() + 2))
        self.table.horizontalHeader().setDefaultSectionSize(
            min(320, self.table.horizontalHeader().defaultSectionSize() + 12))

    def zoom_out(self):
        self.table.verticalHeader().setDefaultSectionSize(
            max(14, self.table.verticalHeader().defaultSectionSize() - 2))
        self.table.horizontalHeader().setDefaultSectionSize(
            max(40, self.table.horizontalHeader().defaultSectionSize() - 12))

    def zoom_reset(self):
        self.table.verticalHeader().setDefaultSectionSize(22)
        self.table.horizontalHeader().setDefaultSectionSize(108)

    def fit_width(self):
        cols = self.model.columnCount() if self.model else 0
        if cols:
            w = max(60, (self.table.viewport().width() - 6) // min(cols, 40))
            self.table.horizontalHeader().setDefaultSectionSize(w)

    def goto_page(self, n: int):
        self.table.scrollTo(self.model.index(max(0, n - 1), 0))

    def current_page(self):
        return self.table.rowAt(0) + 1 if self.table.rowAt(0) >= 0 else 1

    def page_count(self):
        return self.model.rowCount() if self.model else 0

    def search(self, needle, on_hit, on_done):
        if not needle or self.model is None:
            on_done(0)
            return
        ncols = max(1, self.model.columnCount())
        total = self.model.rowCount() * ncols
        cur = self.table.currentIndex()
        start = (cur.row() * ncols + cur.column() + 1) if cur.isValid() else 0
        for k in range(start, min(total, start + 300000)):
            r, c = divmod(k, ncols)
            v = self.model.value(r, c)
            if isinstance(v, str) and needle in v:
                self.table.setCurrentIndex(self.model.index(r, c))
                self.table.scrollTo(self.model.index(r, c))
                on_done(1)
                return
        on_done(0)

    def status_text(self):
        if not self.model:
            return ""
        return f"{self.model.rowCount():,} 行"
