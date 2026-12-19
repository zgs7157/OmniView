"""1.4.0 代码/文本编辑界面截图。"""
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
S = r"D:\APP\OmniView\samples"
os.makedirs(S, exist_ok=True)
demo_py = os.path.join(S, "code_demo.py")
if not os.path.exists(demo_py):
    open(demo_py, "w", encoding="utf-8").write(
        '"""OmniView 代码视图示例：数据清洗小工具。"""\n'
        'import csv\n'
        'import sys\n'
        'from collections import Counter\n'
        '\n'
        'def load_rows(path: str):\n'
        '    """读取 CSV，返回字典列表。"""\n'
        '    with open(path, newline="", encoding="utf-8") as fh:\n'
        '        return [row for row in csv.DictReader(fh) if row.get("amount")]\n'
        '\n'
        'def top_cities(rows, n=5):\n'
        '    # 统计订单最多的城市\n'
        '    counter = Counter(r["city"] for r in rows)\n'
        '    return counter.most_common(n)\n'
        '\n'
        'if __name__ == "__main__":\n'
        '    data = load_rows(sys.argv[1])\n'
        '    for city, cnt in top_cities(data):\n'
        '        print(f"{city}: {cnt}")\n')

win = MainWindow()
win.resize(1300, 860)
win.show()
for _ in range(50):
    app.processEvents()
time.sleep(0.4)
app.processEvents()

win.open_path(demo_py)
for _ in range(60):
    app.processEvents()
    time.sleep(0.01)
v = win._viewer()
win.act_edit.trigger()
for _ in range(10):
    app.processEvents()
win.code_goto.setText("12")
win._code_goto()
win.search.setText("city")
win._do_search()
for _ in range(20):
    app.processEvents()
time.sleep(0.3)

p1 = os.path.join(SHOT, "17_code_edit.png")
win.grab().save(p1)
print("saved", p1)

win.code_wrap.blockSignals(True)
win.code_wrap.setChecked(False)
win.code_wrap.blockSignals(False)
v.set_wrap(False)
v.goto_line(1)
for _ in range(20):
    app.processEvents()
time.sleep(0.2)
p2 = os.path.join(SHOT, "18_code_noline.png")
win.grab().save(p2)
print("saved", p2)
win.close()