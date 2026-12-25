"""批注功能冒烟测试：PDF 原生批注增删改定位、Word 原生批注增删改定位、放映画笔。"""
import os
import sys
import tempfile

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
sys.path.insert(0, r"D:\APP\OmniView")

import pymupdf as fitz
from docx import Document
from pptx import Presentation
from PySide6.QtCore import QPointF, Qt, QEvent
from PySide6.QtGui import QMouseEvent
from PySide6.QtWidgets import QApplication

from omniview.app import MainWindow

app = QApplication.instance() or QApplication([])
tmp = tempfile.mkdtemp(prefix="ov_notes_")

# 1. PDF 原生批注
pdf_path = os.path.join(tmp, "test.pdf")
d = fitz.open()
for i in range(3):
    pg = d.new_page(width=595, height=842)
    pg.insert_text(fitz.Point(60, 80), f"Page {i+1} content here")
d.save(pdf_path)
d.close()

win = MainWindow()
win.resize(1400, 900)
win.open_path(pdf_path)
app.processEvents()
v = win._viewer()
assert v is not None and v.__class__.__name__ == "PdfView"
assert win.act_note.isVisible(), "PDF 下批注工具按钮应可见"
win._toggle_note_panel()
assert win.note_dock.isVisibleTo(win)

lst = v.add_comment_at(1, 150.0, 200.0, "这是第二条批注：数据需要核对")
assert len(lst) == 1 and lst[0]["page"] == 2
chk = fitz.open(pdf_path)
anns = [a for pg in chk for a in pg.annots()]
assert len(anns) == 1 and "数据需要核对" in anns[0].info["content"]
chk.close()

v.edit_comment(lst[0]["key"], "已核对，无误")
chk = fitz.open(pdf_path)
anns = [a for pg in chk for a in pg.annots()]
assert len(anns) == 1 and anns[0].info["content"] == "已核对，无误"
chk.close()

win._refresh_notes()
win.note_list.setCurrentRow(0)
win._note_jump()
app.processEvents()
assert v.current_page() == 2
assert v.canvas._flash is not None

# 完整走 _note_add 流程（mock 文本输入弹窗），再在 viewport 点击放置
from PySide6.QtWidgets import QInputDialog
QInputDialog.getMultiLineText = staticmethod(lambda *a, **k: ("鼠标点击新增的批注", True))
win._note_add()
assert v.canvas.placing_note, "_note_add 后应进入点击放置模式"
v.canvas.goto_page(2)
app.processEvents()
cx = v.canvas.viewport().width() // 2
cy = v.canvas.viewport().height() // 2
ev2 = QMouseEvent(QEvent.MouseButtonPress, QPointF(cx, cy), QPointF(cx, cy), Qt.LeftButton, Qt.LeftButton, Qt.NoModifier)
v.canvas.mousePressEvent(ev2)
app.processEvents()
assert not v.canvas.placing_note, "点击放置后应退出放置模式"
cur_notes = v.comment_list()
print("notes after click-to-place:", len(cur_notes))
assert len(cur_notes) == 2

v.delete_comment(lst[0]["key"])
chk = fitz.open(pdf_path)
remaining = [a for pg in chk for a in pg.annots()]
chk.close()
print("PDF annots after 1 delete (1 click-added may remain):", len(remaining))
assert len(remaining) == 1, f"expected 1 remaining click-added note, got {len(remaining)}"

# 2. Word 原生批注
docx_path = os.path.join(tmp, "test.docx")
doc = Document()
doc.add_paragraph("引言部分：OmniView 是一个多格式查看与编辑器。")
doc.add_paragraph("核心功能包括代码高亮、表格编辑与全屏放映。")
doc.save(docx_path)
win.open_path(docx_path)
app.processEvents()
dv = win._viewer()
assert dv.__class__.__name__ == "DocView" and dv.is_commentable()
assert win.act_note.isVisible()

cid = dv.comment_add(1, "这一段建议再补充快捷键说明")
lst2 = dv.comment_list()
assert len(lst2) == 1 and "快捷键说明" in lst2[0]["content"] and "核心功能" in lst2[0]["anchor"]
dv.comment_edit(cid, "补充完成")
assert dv.comment_list()[0]["content"] == "补充完成"
dv.jump_comment(cid)
# 定位后重新读取评论（open 后 Document 重载）
dv.comment_delete(cid)
chkdoc = Document(docx_path)
assert len(list(chkdoc.comments)) == 0
print("DOCX comment add/edit/jump/delete OK")

# 3. 放映画笔批注
pptx_path = os.path.join(tmp, "test.pptx")
prs = Presentation()
s1 = prs.slides.add_slide(prs.slide_layouts[0])
s1.shapes.title.text = "批注测试封面"
prs.slides.add_slide(prs.slide_layouts[1])
prs.save(pptx_path)
win.open_path(pptx_path)
app.processEvents()
sv = win._viewer()
win._start_slideshow(False)
app.processEvents()
sw = win._show_win
assert sw is not None
sw._toggle_pen(True)
class _Unused:
    def __init__(self, x, y):
        self._x, self._y = x, y
    def button(self):
        return Qt.LeftButton
    def position(self):
        return QPointF(self._x, self._y)
    def buttons(self):
        return Qt.LeftButton

r_sl = sw._target_rect()
from PySide6.QtGui import QMouseEvent as _QME
from PySide6.QtCore import QPoint as _QP
def mev(x,y,kind=QEvent.MouseButtonPress):
    return _QME(kind, QPointF(x,y), QPointF(x,y), Qt.LeftButton, Qt.LeftButton, Qt.NoModifier)
sw.mousePressEvent(mev(r_sl.x() + 80, r_sl.y() + 80))
for k in range(1, 8):
    sw.mouseMoveEvent(mev(r_sl.x() + 80 + k * 30, r_sl.y() + 80 + k * 15, QEvent.MouseMove))
sw.mouseReleaseEvent(mev(r_sl.x() + 290, r_sl.y() + 185, QEvent.MouseButtonRelease))
assert sw.idx == 0, "画笔模式下左键不应翻页"
assert len(sw._strokes.get(0, [])) == 1 and len(sw._strokes[0][0]) == 8
sw.grab().save(r"D:\APP\OmniView\shots\23_show_pen_test.png")
sw._clear_ink()
assert not sw._strokes.get(0)
sw._toggle_pen(False)
sw._finish()
app.processEvents()

win.close()
app.processEvents()
os._exit(0)
