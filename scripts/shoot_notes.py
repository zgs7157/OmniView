"""生成官网批注功能截图（窗口移到屏幕外，保证中文字体正常渲染且不打扰用户）。"""
import os
import sys
import tempfile

sys.path.insert(0, r"D:\APP\OmniView")
import pymupdf as fitz
from PySide6.QtCore import QTimer
from PySide6.QtWidgets import QApplication
from omniview.app import MainWindow

app = QApplication([])
tmp = tempfile.mkdtemp()
pdf = os.path.join(tmp, "产品方案评审.pdf")
d = fitz.open()
p1 = d.new_page(width=595, height=842)
p1.insert_font(fontname="china", fontbuffer=None) if False else None
# 用内置 CJK 字体写中文正文
p1.insert_text(fitz.Point(72, 110), "OmniView 1.4 产品方案评审", fontsize=22, fontname="china-s")
p1.insert_text(fitz.Point(72, 160), "1. 支持 PDF / Word 原生批注，实时写回原文件", fontsize=12, fontname="china-s")
p1.insert_text(fitz.Point(72, 190), "2. 代码高亮编辑、表格公式、PPT 全屏放映", fontsize=12, fontname="china-s")
p1.insert_text(fitz.Point(72, 220), "3. 新增 20+ 编程语言安装时自由勾选", fontsize=12, fontname="china-s")
a1 = p1.add_text_annot(fitz.Point(480, 145), "这里建议补充快捷键对照表", "Note")
a1.set_info(content="这里建议补充快捷键对照表", title="zgs7157")
a1.update()
a2 = p1.add_text_annot(fitz.Point(480, 205), "安装时勾选语言这个设计很棒", "Note")
a2.set_info(content="安装时勾选语言这个设计很棒", title="zgs7157")
a2.update()
d.new_page(width=595, height=842).insert_text(fitz.Point(72, 110), "Page 2", fontname="china-s")
d.save(pdf)
d.close()

win = MainWindow()
win.resize(1440, 900)
win.move(-5000, -5000)
win.show()
win.open_path(pdf)
app.processEvents()
win._toggle_note_panel()
win._refresh_notes()
win.note_list.setCurrentRow(0)
win._note_jump()

def shot():
    win.grab().save(r"D:\APP\OmniView\shots\23_notes.png")
    print("saved 23_notes.png")
    os._exit(0)

QTimer.singleShot(1500, shot)
app.exec()
