"""把界面渲染成 PNG，供人工核对排版。"""
import os
import sys

sys.path.insert(0, r"D:\APP\OmniView")

from PySide6.QtCore import QTimer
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
from omniview.common import kind_of

SHOT = r"D:\APP\OmniView\shots"
os.makedirs(SHOT, exist_ok=True)
T = r"D:\APP\OmniView\samples\templates"

win = MainWindow()
win.resize(1300, 860)
win.show()
for _ in range(40):
    app.processEvents()
import time
time.sleep(0.6)
app.processEvents()

win.grab().save(os.path.join(SHOT, "01_welcome.png"))

jobs = [
    ("02_pptx_proposal", "商业提案.pptx", 0),
    ("03_pptx_defense", "毕业答辩.pptx", 0),
    ("04_docx_resume", "简约简历.docx", 0),
    ("05_docx_minutes", "会议纪要.docx", 0),
    ("06_xlsx_budget", "月度预算表.xlsx", 0),
    ("07_pdf_resume", "一页纸简历.pdf", 0),
    ("08_pdf_report", r"D:\APP\OmniView\samples\report_60p.pdf", 0),
    ("09_csv", r"D:\APP\OmniView\samples\data_100k.csv", 0),
]
for name, fn, page in jobs:
    p = fn if os.path.isabs(fn) else os.path.join(T, fn)
    win.open_path(p)
    for _ in range(60):
        app.processEvents()
        time.sleep(0.01)
    app.processEvents()
    win.grab().save(os.path.join(SHOT, name + ".png"))
    idx = win.tabs.currentIndex()
    win._close_tab(idx)
    app.processEvents()

from omniview.newdialog import NewDialog
d = NewDialog(win)
d.show()
for _ in range(60):
    app.processEvents()
    time.sleep(0.01)
d.grab().save(os.path.join(SHOT, "10_newdialog.png"))
print("shots done", os.listdir(SHOT))
