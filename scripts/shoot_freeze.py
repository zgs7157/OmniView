"""冻结窗格截图：20k 行样本，冻结首行 + 首列后滚到中段。"""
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

win = MainWindow()
win.resize(1200, 760)
win.show()
for _ in range(40):
    app.processEvents()
time.sleep(0.4)

win.open_path(r"D:\APP\OmniView\samples\data_20k.xlsx")
for _ in range(80):
    app.processEvents()
    time.sleep(0.01)

sv = win._viewer()
sv.table.setCurrentIndex(sv.model.index(500, 0))
sv.freeze(1, 1)
for _ in range(20):
    app.processEvents()
sv.table.horizontalScrollBar().setValue(420)
for _ in range(20):
    app.processEvents()
sv.table.verticalScrollBar().setValue(2500)
for _ in range(30):
    app.processEvents()
time.sleep(0.3)
app.processEvents()
win.grab().save(r"D:\APP\OmniView\shots\16_freeze.png")
print("ok")
