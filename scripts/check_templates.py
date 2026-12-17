"""把 14 套模板 + 4 个空白文件全部生成一遍，再逐个用查看器打开验证。"""
import os
import sys
import time
import traceback

sys.path.insert(0, r"D:\APP\OmniView")
OUT = r"D:\APP\OmniView\samples\templates"
os.makedirs(OUT, exist_ok=True)

from omniview.templates import TEMPLATES
from omniview import newdoc
from omniview.newdialog import BLANKS

files = []
for b in BLANKS:
    p = os.path.join(OUT, b["name"] + b["ext"])
    t0 = time.perf_counter()
    newdoc.create(b["kind"], p)
    print(f"blank {b['name']:8s} {(time.perf_counter()-t0)*1000:7.1f} ms  "
          f"{os.path.getsize(p)/1024:7.1f} KB")
    files.append(p)

for tpl in TEMPLATES:
    p = os.path.join(OUT, tpl["name"] + tpl["ext"])
    t0 = time.perf_counter()
    try:
        tpl["build"](p)
        print(f"tpl   {tpl['name']:10s} {(time.perf_counter()-t0)*1000:7.1f} ms  "
              f"{os.path.getsize(p)/1024:7.1f} KB")
        files.append(p)
    except Exception:
        print(f"tpl   {tpl['name']} FAILED")
        traceback.print_exc()

print("\n--- 用查看器打开 ---")
from PySide6.QtWidgets import QApplication
app = QApplication([sys.argv[0]])
from omniview.app import MainWindow
from omniview.common import kind_of

win = MainWindow()
win.show()
app.processEvents()
bad = 0
for p in files:
    try:
        v = win._make_viewer(kind_of(p))
        t0 = time.perf_counter()
        v.open(p)
        v.resize(1100, 760)
        img = v.grab()
        print(f"OK  {os.path.basename(p):28s} open {(time.perf_counter()-t0)*1000:6.1f} ms "
              f"pix {img.width()}x{img.height()}")
        v.deleteLater()
    except Exception:
        bad += 1
        print(f"FAIL {os.path.basename(p)}")
        traceback.print_exc()
    app.processEvents()
print("bad =", bad)
