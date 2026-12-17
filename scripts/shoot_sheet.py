"""表格编辑条截图：选中区域 + 加粗/填色/边框/居中 后的效果。"""
import os
import sys
import time

sys.path.insert(0, r"D:\APP\OmniView")

from PySide6.QtCore import QItemSelection, QItemSelectionModel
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
win.resize(1360, 880)
win.show()
for _ in range(40):
    app.processEvents()
time.sleep(0.4)
app.processEvents()

win.open_path(os.path.join(T, "月度预算表.xlsx"))
for _ in range(80):
    app.processEvents()
    time.sleep(0.01)

sv = win._viewer()
sv._ensure_grid()
sm = sv.table.selectionModel()
# 表头 A3:E3：加粗、填色、居中、全部框线
sv.table.setCurrentIndex(sv.model.index(2, 0))
sm.select(QItemSelection(sv.model.index(2, 0), sv.model.index(2, 4)),
          QItemSelectionModel.Select)
sv.apply_font(bold=True, size=11, rgb="FFFFFF")
sv.set_fill("1F3A5F")
sv.set_align(horizontal="center")
sv.set_border("all")

# 数据区 B4:E16 加千分位 + 外框
sv.table.setCurrentIndex(sv.model.index(3, 1))
sm.select(QItemSelection(sv.model.index(3, 1), sv.model.index(15, 4)),
          QItemSelectionModel.Select)
sv.set_number("thousand")
sv.set_border("outline")

# 停留在数据区，展示编辑条
sv.table.setCurrentIndex(sv.model.index(4, 1))
for _ in range(30):
    app.processEvents()
win._sheet_sync()
for _ in range(20):
    app.processEvents()
time.sleep(0.3)
app.processEvents()
win.grab().save(os.path.join(SHOT, "15_sheet_edit.png"))
print("ok")
