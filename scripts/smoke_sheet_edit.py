"""表格编辑回归：字体/填充/对齐/数字格式、插入删除行列、合并、排序、求和、保存。"""
import os
import shutil
import sys
import tempfile

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
sys.path.insert(0, r"D:\APP\OmniView")

from PySide6.QtCore import QItemSelection, QItemSelectionModel
from PySide6.QtWidgets import QApplication

from omniview.sheetview import SheetView

app = QApplication([])
S = r"D:\APP\OmniView\samples\templates"
tmp = tempfile.mkdtemp(prefix="ovsheet_")
bad = []

p = os.path.join(tmp, "预算.xlsx")
shutil.copy(os.path.join(S, "月度预算表.xlsx"), p)

v = SheetView()
v.open(p)
print("rows/cols:", v.model.rowCount(), v.model.columnCount())


def select(r1, c1, r2, c2):
    m = v.model
    v.table.clearSelection()
    v.table.setSelectionMode(v.table.SelectionMode.ContiguousSelection)
    v.table.setCurrentIndex(m.index(r1, c1))
    sel = v.table.selectionModel()
    sel.select(QItemSelection(m.index(r1, c1), m.index(r2, c2)),
               QItemSelectionModel.Select)
    print("  sel cells:", len(sel.selectedIndexes()))


# 1) 字体 + 填充 + 对齐 + 数字格式
select(2, 0, 2, 4)          # 表头行
v.apply_font(bold=True, size=12, rgb="C00000")
v.set_fill("FFF2CC")
v.set_align(horizontal="center")
v.set_number("general")
print("grid ok:", v.grid is not None, "ncols:", v.grid.ncols)

# 2) 合并标题
select(0, 0, 0, 4)
v.merge_selected()
print("merges:", v.grid.merges)

# 3) 插行 / 删列
v.table.setCurrentIndex(v.model.index(3, 0))
v.insert_rows()
v.table.setCurrentIndex(v.model.index(3, 5))  # F 列（空列）
v.delete_cols()
print("after struct:", len(v.grid.rows), "x", v.grid.ncols)

# 4) 求和 + 排序
select(2, 1, 6, 1)
v.autosum()
print("sum cell:", v.grid.value_of(7, 1))

v.save()
print("saved")

# ---------- 校验 ----------
from omniview.xlsxlight import XlsxBook
bk = XlsxBook(p)
row2 = bk.row(2)
print("row3:", row2[:5])
bk.close()

import zipfile
z = zipfile.ZipFile(p)
print("zip bad:", z.testzip())
sheet = z.read([n for n in z.namelist() if n.startswith("xl/worksheets/sheet")][0]).decode()
print("has mergeCells:", "<mergeCells" in sheet, "| fullCalc:", b"fullCalcOnLoad" in z.read("xl/workbook.xml"))
z.close()

try:
    import openpyxl
    wb = openpyxl.load_workbook(p)
    ws = wb.active
    c = ws.cell(row=3, column=1)
    print("openpyxl ok:", ws.title, "| bold:", c.font.b,
          "| fill:", c.fill.fgColor.rgb if c.fill and c.fill.fgColor else None,
          "| merged:", ws.merged_cells.ranges)
    print("dims:", ws.max_row, ws.max_column)
    if not c.font.b:
        bad.append("加粗没写进 styles")
except ImportError:
    print("openpyxl 未安装，跳过二次校验")
except Exception as e:
    bad.append(f"openpyxl 打不开：{e}")

print("\nbad =", bad)
sys.exit(1 if bad else 0)
