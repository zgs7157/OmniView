"""不开窗口地逐个打开样本，把真实异常打出来。"""
import os
import sys
import time
import traceback

sys.path.insert(0, r"D:\APP\OmniView")

from PySide6.QtWidgets import QApplication
from PySide6.QtGui import QFont

app = QApplication([sys.argv[0]])
app.setStyle("Fusion")
f = QFont("Microsoft YaHei UI")
f.setPointSize(9)
app.setFont(f)

from omniview.app import MainWindow

win = MainWindow()
win.show()
app.processEvents()

# 模拟「窗口静置一会儿后用户才点开文件」：让后台预热跑完
for _ in range(60):
    app.processEvents()
    time.sleep(0.05)

S = r"D:\APP\OmniView\samples"
files = ["report_60p.pdf", "deck_20p.pptx", "notes.docx", "data_20k.xlsx", "data_100k.csv"]

for fn in files:
    p = os.path.join(S, fn)
    t0 = time.perf_counter()
    try:
        v = win._make_viewer(__import__("omniview.common", fromlist=["kind_of"]).kind_of(p))
        v.open(p)
        t1 = time.perf_counter()
        v.resize(1200, 800)
        v.repaint()
        t2 = time.perf_counter()
        print(f"OK   {fn:20s} open {(t1-t0)*1000:7.1f} ms  paint {(t2-t1)*1000:7.1f} ms  "
              f"pages={getattr(v,'page_count',lambda:0)()}")
        print("     tip:", (v.status_text() if hasattr(v, "status_text") else ""))
        v.deleteLater()
    except Exception:
        print(f"FAIL {fn}")
        traceback.print_exc()
    app.processEvents()
