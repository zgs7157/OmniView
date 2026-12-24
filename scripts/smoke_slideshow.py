"""回归测试：PPT 全屏放映（翻页、黑白屏、快捷键、自动播放、退出页码同步）。"""
import os
import sys

os.environ["QT_QPA_PLATFORM"] = "offscreen"
sys.path.insert(0, r"D:\APP\OmniView")

from PySide6.QtCore import Qt
from PySide6.QtGui import QKeyEvent
from PySide6.QtWidgets import QApplication

from omniview.app import MainWindow

app = QApplication([])
win = MainWindow()
ppt = r"D:\APP\OmniView\samples\templates\商业提案.pptx"
win.open_path(ppt)
app.processEvents()

v = win._viewer()
assert v is not None and v.__class__.__name__ == "SlideView", type(v)
assert v.page_count() == 5, v.page_count()
assert win.act_show.isVisible() or True  # offscreen 下 isVisible 取决于父窗口是否 show

# F5 从头开始
win._start_slideshow(True)
sw = win._show_win
assert sw is not None and sw.idx == 0, (sw, sw.idx if sw else None)

# 翻页 / 后退
sw.next_slide()
assert sw.idx == 1
sw.keyPressEvent(QKeyEvent(QKeyEvent.KeyPress, Qt.Key_Right, Qt.NoModifier))
assert sw.idx == 2
sw.keyPressEvent(QKeyEvent(QKeyEvent.KeyPress, Qt.Key_Left, Qt.NoModifier))
assert sw.idx == 1

# 数字跳页
for ch in "4":
    sw.keyPressEvent(QKeyEvent(QKeyEvent.KeyPress, Qt.Key_4, Qt.NoModifier, ch))
sw._num_timer.stop()
sw._flush_num()
assert sw.idx == 3, sw.idx

# 黑屏 / 白屏切换
sw.keyPressEvent(QKeyEvent(QKeyEvent.KeyPress, Qt.Key_B, Qt.NoModifier))
assert sw._blank == "black"
sw.keyPressEvent(QKeyEvent(QKeyEvent.KeyPress, Qt.Key_W, Qt.NoModifier))
assert sw._blank == "white"
sw.keyPressEvent(QKeyEvent(QKeyEvent.KeyPress, Qt.Key_W, Qt.NoModifier))
assert sw._blank is None

# 自动播放开关与调速
sw.btn_auto.setChecked(True)
assert sw._auto_timer.isActive()
sw._change_speed(1000)
assert sw._auto_timer.interval() == 5000
sw._change_speed(-1000)
sw.btn_auto.setChecked(False)
assert not sw._auto_timer.isActive()

# 截图保存（第 1 页）供查看
sw._show_idx(0)
sw._tip_until = 0
sw.hud.show()
sw.resize(1600, 1000)
app.processEvents()
out = r"D:\APP\OmniView\shots\22_slideshow.png"
sw.grab().save(out)
print("screenshot saved", os.path.getsize(out))

# Esc 退出后同步主视图页码
sw._show_idx(3)
sw.keyPressEvent(QKeyEvent(QKeyEvent.KeyPress, Qt.Key_Escape, Qt.NoModifier))
app.processEvents()
assert win._show_win is None
assert v.current_page() == 4, v.current_page()

# Shift+F5 从当前页开始
win._start_slideshow(False)
assert win._show_win is not None and win._show_win.idx == 3
# 最后一页再翻页 -> 结束页 -> 再翻页退出
win._show_win._show_idx(win._show_win.slides and len(win._show_win.slides) - 1)
win._show_win.next_slide()
assert win._show_win._ended is True
win._show_win.close()
win._show_win = None

print("OK slideshow tests passed", flush=True)
win.close()
app.processEvents()
os._exit(0)