"""回归：新建/模板库对话框里的「代码」分类与代码模板生成。"""
import os
import sys
import tempfile

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
sys.path.insert(0, r"D:\APP\OmniView")

from PySide6.QtWidgets import QApplication

from omniview.newdialog import CODE_TEMPLATES, NewDialog
from omniview import common, textview

app = QApplication([])
d = NewDialog()
assert [d.cats.item(i).text() for i in range(d.cats.count())][:4] == ["全部", "空白", "代码", "文档"]
idx = [d.cats.item(i).text() for i in range(d.cats.count())].index("代码")
d.cats.setCurrentRow(idx)
assert d.grid.count() == len(CODE_TEMPLATES), d.grid.count()

tmp = tempfile.mkdtemp(prefix="ov_code_")
for tpl in CODE_TEMPLATES:
    p = os.path.join(tmp, "t" + tpl["ext"])
    tpl["build"](p)
    raw = open(p, "rb").read()
    if tpl["id"] != "code_txt":
        assert raw, tpl["id"]
    kind = common.kind_of(p)
    assert kind == "text", (tpl["id"], kind)
    lang = textview.lang_of(p)
    print(f"{tpl['id']:9s} {tpl['ext']:6s} kind={kind} lang={lang}")
print("OK", len(CODE_TEMPLATES), "code templates")