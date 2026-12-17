"""编辑能力回归：改文字 / 新建页 / 撤销 / 插入文本框 / 表格改单元格 / CSV 回写。"""
import os
import shutil
import sys
import tempfile

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
sys.path.insert(0, r"D:\APP\OmniView")

from PySide6.QtWidgets import QApplication

from omniview.slideview import SlideView
from omniview.sheetview import SheetView

app = QApplication([])
S = r"D:\APP\OmniView\samples"
tmp = tempfile.mkdtemp(prefix="ovtest_")
bad = []

# ---------- PPTX ----------
p = os.path.join(tmp, "t.pptx")
shutil.copy(os.path.join(S, "deck_20p.pptx"), p)
sv = SlideView()
sv.open(p)
print("slides:", len(sv.canvas.slides))

shape = None
for sh in sv.canvas.slides[0].shapes:
    if getattr(sh, "has_text_frame", False) and sh.text_frame.text.strip():
        shape = sh
        break
print("picked shape:", shape is not None, repr(shape.text_frame.text)[:40] if shape else "")
if shape is not None:
    from omniview.slideview import set_text_preserve
    set_text_preserve(shape.text_frame, "编辑后的一行字\n第二行")
    sv.canvas.sel = shape
    sv.save()
    from pptx import Presentation
    prs2 = Presentation(p)
    txts = [sh.text_frame.text for sh in prs2.slides[0].shapes if getattr(sh, "has_text_frame", False)]
    if not any("编辑后的一行字" in t for t in txts):
        bad.append("pptx 文字没保存进去")
    print("saved text ok:", any("编辑后的一行字" in t for t in txts))

# 新建页 + 撤销
n0 = len(sv.canvas.slides)
sv.add_slide(6)
print("after add:", len(sv.canvas.slides), "rail:", sv.rail.count())
if len(sv.canvas.slides) != n0 + 1:
    bad.append("新建页失败")
sv.undo()
print("after undo:", len(sv.canvas.slides))
if len(sv.canvas.slides) != n0:
    bad.append(f"撤销没回到 {n0}（实际 {len(sv.canvas.slides)}）")

# 插入文本框
sv.goto_page(1)
tb = sv.canvas.insert_textbox()
sv.canvas._commit_editor()
print("textbox inserted:", tb is not None)
sv.save()
from pptx import Presentation
prs3 = Presentation(p)
if not any(getattr(sh, "has_text_frame", False) and "双击编辑文字" in sh.text_frame.text
           for sh in prs3.slides[0].shapes):
    bad.append("插入的文本框没保存")

# ---------- XLSX ----------
xp = os.path.join(tmp, "t.xlsx")
shutil.copy(os.path.join(S, "data_20k.xlsx"), xp)
shv = SheetView()
shv.open(xp)
print("xlsx:", shv.model.rowCount(), "x", shv.model.columnCount())
idx = shv.model.index(1, 1)
print("before:", shv.model.data(idx), "style-bold row0:", shv.model.data(shv.model.index(0, 0)))
shv.model.setData(idx, "99999")
shv.save()
from omniview.xlsxlight import XlsxBook
bk = XlsxBook(xp)
row = bk.row(1)
print("after reopen row1:", row[:4])
if row[1] != 99999:
    bad.append(f"单元格没写回（得到 {row[1]!r}）")
if bk.cur.last_bold:
    print("bold row0:", sorted(bk.cur.last_bold))
bk.close()

# ---------- CSV ----------
cp = os.path.join(tmp, "t.csv")
shutil.copy(os.path.join(S, "data_100k.csv"), cp)
cv = SheetView()
cv.open(cp)
cv.model.setData(cv.model.index(0, 0), "改过了")
cv.save()
head = open(cp, encoding="utf-8").readline()
print("csv head:", head[:40].strip())
if "改过了" not in head:
    bad.append("CSV 没写回")

print("\n# DOCX 段落编辑")
dp = os.path.join(tmp, "t.docx")
shutil.copy(os.path.join(S, "notes.docx"), dp)
from omniview.docview import DocView
dv = DocView()
dv.open(dp)
print("enter edit:", dv.toggle_edit())
lines = dv.edit.toPlainText().split("\n")
lines[0] = "第一段被改成了这句"
dv.edit.setPlainText("\n".join(lines))
dv.save()
from docx import Document
d2 = Document(dp)
print("docx p0:", d2.paragraphs[0].text)
if d2.paragraphs[0].text != "第一段被改成了这句":
    bad.append("DOCX 没写回")

print("\nbad =", bad)
sys.exit(1 if bad else 0)
