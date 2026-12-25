"""生成官网编译运行截图（窗口移到屏幕外，保证中文字体正常渲染）。"""
import os
import sys
import tempfile
import time

sys.path.insert(0, r"D:\APP\OmniView")
from PySide6.QtCore import QTimer, QEventLoop
from PySide6.QtWidgets import QApplication
from omniview.app import MainWindow

app = QApplication([])
tmp = tempfile.mkdtemp()
cpp = os.path.join(tmp, "hello.cpp")
with open(cpp, "w", encoding="utf-8") as f:
    f.write('''#include <iostream>
#include <string>

int main() {
    std::string name;
    std::cout << "请问你叫什么名字？" << std::endl;
    std::cin >> name;
    std::cout << "你好，" << name << "！欢迎来到 OmniView。" << std::endl;
    std::cout << "2 + 3 = " << (2 + 3) << std::endl;
    return 0;
}
''')

win = MainWindow()
win.resize(1440, 900)
win.move(-5000, -5000)
win.show()
win.open_path(cpp)
app.processEvents()
win._run_current_code()
win.term_panel.out.clear() if False else None
win.term_panel.stdin_box.setText("小明")

t0 = time.time()
def check():
    if "请问你叫什么名字？" in win.term_panel.out.toPlainText() or time.time() - t0 > 30:
        win.term_panel.stdin_box.setText("小明")
        win.term_panel.send_stdin()
        QTimer.singleShot(1200, finish)
        return
    QTimer.singleShot(300, check)

def finish():
    win.grab().save(r"D:\APP\OmniView\shots\24_compile.png")
    print("saved 24_compile.png")
    os._exit(0)

QTimer.singleShot(300, check)
app.exec()
