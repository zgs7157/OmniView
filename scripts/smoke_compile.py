"""冒烟测试：.cpp 打开即可编辑 + 内置终端编译运行 C++（含 stdin）与 Python。"""
import os
import sys
import tempfile
import time

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
sys.path.insert(0, r"D:\APP\OmniView")

from PySide6.QtCore import QTimer, QEventLoop
from PySide6.QtWidgets import QApplication
from omniview.app import MainWindow

app = QApplication.instance() or QApplication([])
tmp = tempfile.mkdtemp(prefix="ov_run_")

# 1) .cpp 打开直接可编辑
cpp = os.path.join(tmp, "main.cpp")
with open(cpp, "w", encoding="utf-8") as f:
    f.write('#include <iostream>\nint main(){ int n; std::cout << "input: "; std::cin >> n; std::cout << "result: " << n*2 << "\\n"; return 0; }\n')

win = MainWindow()
win.resize(1400, 900)
win.open_path(cpp)
app.processEvents()
v = win._viewer()
assert v.__class__.__name__ == "TextView"
assert v._editing and not v.edit.isReadOnly(), ".cpp 应直接处于可编辑状态"
assert win.act_run.isVisible(), "C++ 文件应显示编译运行按钮"
assert not win.codebar.isHidden()

# 在代码中插入内容（模拟直接打字）
cur = v.edit.textCursor()
cur.movePosition(cur.MoveOperation.End)
cur.insertText("\n// edited directly\n")
v.edit.setTextCursor(cur)
assert "// edited directly" in v.edit.toPlainText()
print("direct .cpp editing OK")

# 2) 编译并运行 C++
win._run_current_code()
tp = win.term_panel
assert win.term_dock.isVisibleTo(win)


def pump_until(cond, timeout=120):
    deadline = time.time() + timeout
    loop = QEventLoop()
    QTimer.singleShot(int(timeout * 1000), loop.quit)
    timer = QTimer()
    timer.setInterval(200)
    timer.timeout.connect(lambda: loop.quit() if cond() else None)
    timer.start()
    loop.exec()
    timer.stop()
    return cond()


# 等编译结束并进入 run（编译中 lbl_state=编译中…，之后变 运行中…），看到 input: 提示后输入 21
seen_input = pump_until(lambda: "input: " in tp.out.toPlainText(), timeout=90)
assert seen_input, "未看到程序运行输出提示: " + tp.out.toPlainText()[-800:]
tp.stdin_box.setText("21")
tp.send_stdin()
done = pump_until(lambda: ("result: 42" in tp.out.toPlainText() and not tp.is_running()), timeout=30)
assert done, "未得到正确运行结果:\n" + tp.out.toPlainText()[-1200:]
txt = tp.out.toPlainText()
print("C++ terminal output tail:\n", txt[-500:])
# 检查直接编辑插入的注释也被保存进磁盘
with open(cpp, encoding="utf-8") as f:
    assert "// edited directly" in f.read()

# 3) Python 运行
pyf = os.path.join(tmp, "hello.py")
with open(pyf, "w", encoding="utf-8") as f:
    f.write('name = input("name? ")\nprint("hi," + name)\n')
win.open_path(pyf)
app.processEvents()
assert win.act_run.isVisible()
win._run_current_code()
ok2 = pump_until(lambda: "name? " in tp.out.toPlainText(), timeout=20)
assert ok2
tp.stdin_box.setText("Omni")
tp.send_stdin()
ok3 = pump_until(lambda: ("hi,Omni" in tp.out.toPlainText() and not tp.is_running()), timeout=20)
assert ok3, tp.out.toPlainText()[-600:]
print("Python terminal run OK")

win.close()
app.processEvents()
os._exit(0)
