"""编辑态界面截图：选中对象 + 编辑条 + 文字编辑框 + 表格编辑。"""
import os
import sys
import time

sys.path.insert(0, r"D:\APP\OmniView")

from PySide6.QtGui import QFont
from PySide6.QtWidgets import QApplication

app = QApplication([sys.argv[0]])
app.setStyle("Fusion")
f = QFont("Microsoft YaHei UI")
f.setPointSize(9)
app.setFont(f)
from omniview.theme import QSS
app.setStyleSheet(QSS)

from omniview.app import MainWindow

SHOT = r"D:\APP\OmniView\shots"
os.makedirs(SHOT, exist_ok=True)
T = r"D:\APP\OmniView\samples\templates"

win = MainWindow()
win.resize(1300, 860)
win.show()
for _ in range(50):
    app.processEvents()
time.sleep(0.5)
app.processEvents()

# 1) 演示文稿：选中标题占位符
win.open_path(os.path.join(T, "商业提案.pptx"))
for _ in range(60):
    app.processEvents()
    time.sleep(0.01)
v = win._viewer()
shapes = list(v.canvas.slides[0].shapes)
target = None
for sh in shapes:
    if getattr(sh, "has_text_frame", False) and sh.text_frame.text.strip():
        target = sh
        break
if target is not None:
    v.canvas.select(target)
for _ in range(30):
    app.processEvents()
win.grab().save(os.path.join(SHOT, "11_edit_select.png"))

# 2) 双击进入文字编辑
if target is not None:
    v.canvas._open_editor(target)
    for _ in range(30):
        app.processEvents()
    win.grab().save(os.path.join(SHOT, "12_edit_text.png"))
    v.canvas._cancel_editor()

# 3) 表格可编辑：选中一个格子
win.open_path(os.path.join(T, "月度预算表.xlsx"))
for _ in range(60):
    app.processEvents()
    time.sleep(0.01)
sv = win._viewer()
sv.table.setCurrentIndex(sv.model.index(3, 2))
for _ in range(20):
    app.processEvents()
win.grab().save(os.path.join(SHOT, "13_edit_sheet.png"))

# 4) 文档编辑模式
win.open_path(os.path.join(T, "会议纪要.docx"))
for _ in range(60):
    app.processEvents()
    time.sleep(0.01)
dv = win._viewer()
win._toggle_edit()
for _ in range(30):
    app.processEvents()
win.grab().save(os.path.join(SHOT, "14_edit_doc.png"))

print("ok")
