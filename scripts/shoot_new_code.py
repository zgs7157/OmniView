"""截取「新建 / 模板库」的代码分类页。"""
import os
import sys


sys.path.insert(0, r"D:\APP\OmniView")

from PySide6.QtWidgets import QApplication
from PySide6.QtCore import QTimer

app = QApplication([])
try:
    from omniview import theme
    if hasattr(theme, "apply"):
        theme.apply(app)
except Exception as e:
    print("theme skip", e)

from omniview.newdialog import NewDialog

d = NewDialog()
cats = [d.cats.item(i).text() for i in range(d.cats.count())]
d.cats.setCurrentRow(cats.index("代码"))
d.move(-4000, -4000)
d.show()
app.processEvents()
out = r"D:\APP\OmniView\shots\21_new_code.png"
d.grab().save(out)
print("saved", out, os.path.getsize(out))
