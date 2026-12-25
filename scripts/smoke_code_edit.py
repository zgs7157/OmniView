"""代码/文本编辑器回归：打开、着色、编辑、保存（编码/换行保持）、行操作。"""
import os
import sys
import tempfile

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtWidgets import QApplication
from PySide6.QtCore import QTimer

app = QApplication.instance() or QApplication([])

from omniview.textview import TextView, lang_of  # noqa: E402

tmp = tempfile.mkdtemp(prefix="omni_code_")

# 1) py 文件（UTF-8, LF）
p_py = os.path.join(tmp, "demo.py")
src_py = ('def hello(name):\n'
          '    # 招呼\n'
          '    msg = f"hi {name}"\n'
          '    return msg\n'
          '\n'
          'print(hello("world"))\n')
open(p_py, "w", encoding="utf-8", newline="").write(src_py)

t = TextView()
t.open(p_py)
assert t._lang == "python", t._lang
assert t.edit.toPlainText() == src_py
assert not t.edit.isReadOnly()  # 打开即可编辑

# 编辑开关：可来回切换只读/编辑
assert t.toggle_edit() is False
assert t.edit.isReadOnly()
assert t.toggle_edit() is True
assert not t.edit.isReadOnly()

# 注释切换（选第 1、2 行）
c = t.edit.textCursor()
c.setPosition(0)
c.setPosition(len("def hello(name):\n    # 招呼"), c.MoveMode.KeepAnchor)
t.edit.setTextCursor(c)
t.toggle_comment()
txt = t.edit.toPlainText()
assert txt.startswith("# def hello(name):\n    # # 招呼") or txt.startswith("# def hello(name):\n    #"), txt[:80]
t.toggle_comment()
assert t.edit.toPlainText() == src_py, t.edit.toPlainText()

# 跳转
t.goto_line(4)
assert t.edit.textCursor().blockNumber() == 3

# 复制行 / 下移 / 删除行
t.goto_line(1)
n0 = t.edit.blockCount()
t.duplicate_line()
assert t.edit.blockCount() == n0 + 1
t.delete_line()
assert t.edit.blockCount() == n0

t.goto_line(2)
before = [b.text() for b in [t.edit.document().findBlockByNumber(i) for i in range(4)]]
t.move_line(-1)
mid = [b.text() for b in [t.edit.document().findBlockByNumber(i) for i in range(4)]]
assert mid[0] == before[1] and mid[1] == before[0], (before, mid)
assert t.edit.textCursor().blockNumber() == 0
t.move_line(1)
after = [b.text() for b in [t.edit.document().findBlockByNumber(i) for i in range(4)]]
assert after[:2] == before[:2], (before, after)

# 缩进 / 反缩进
t.goto_line(2)
t._indent_lines(True)
assert t.edit.document().findBlockByNumber(1).text() == "        # 招呼"
t._indent_lines(False)
assert t.edit.document().findBlockByNumber(1).text() == "    # 招呼"

# 替换
assert t.replace_one("world", "豆包") is True
assert "豆包" in t.edit.toPlainText()
assert t.replace_all("hi", "hey") == 1
assert "hey {name}" in t.edit.toPlainText() and 'hello("豆包")' in t.edit.toPlainText(), t.edit.toPlainText()

# 查找
hits = []
t.search("def", lambda p, n: None, lambda n: hits.append(n))
assert hits == [1], hits

# 保存
t.save()
back = open(p_py, "r", encoding="utf-8", newline="").read()
assert 'hello("豆包")' in back and "hey {name}" in back and "world" not in back, back

# 2) GB18030 + CRLF 保持
p_gb = os.path.join(tmp, "legacy.txt")
open(p_gb, "wb").write("你好，世界\r\n第二行\r\n".encode("gb18030"))
t2 = TextView()
t2.open(p_gb)
assert t2._encoding.upper().replace("-", "") in ("GB18030", "GBK"), t2._encoding
assert t2._newline == "\r\n"
if not t2.editing:
    assert t2.toggle_edit()
c = t2.edit.textCursor()
c.movePosition(c.MoveOperation.End)
c.insertText("第三行")
t2.save()
raw = open(p_gb, "rb").read()
assert raw == "你好，世界\r\n第二行\r\n第三行".encode("gb18030"), raw

# 3) cpp / json / md / yaml 打开
for name, content, lang in (
    ("a.cpp", '#include <cstdio>\nint main() {\n    printf("hi\\n"); // c\n    return 0;\n}\n', "cpp"),
    ("a.json", '{"a": 1, "b": [true, null, "x"]}\n', "json"),
    ("a.md", "# 标题\n**加粗** `code`\n[链接](https://a.b)\n", "markdown"),
    ("a.yaml", "name: omni\nver: 1\n", "yaml"),
    ("Makefile", "all:\n\techo hi\n", "make"),
):
    p = os.path.join(tmp, name)
    open(p, "w", encoding="utf-8").write(content)
    tv = TextView()
    tv.open(p)
    tv.goto_line(2)
    assert tv.edit.blockCount() >= 1
    print("ok", name, "lang=", tv._lang)

print("lang checks:", lang_of("x.py"), lang_of("x.hpp"), lang_of("Dockerfile"), lang_of("x.unknown"))

# 4) 主窗口装配 + 工具条显隐
from omniview.app import MainWindow  # noqa: E402
w = MainWindow()
w.resize(1200, 760)
w.show()
w.open_path(p_py)
app.processEvents()
v = w._viewer()
assert getattr(v, "edit_kind", "") == "text"
assert w.codebar.isVisible() and not w.sheetbar.isVisible() and not w.editbar.isVisible()
w.act_edit.trigger()
app.processEvents()
assert not v.editing
w.act_edit.trigger()
app.processEvents()
assert v.editing, "toggle_edit failed"
w.code_goto.setText("3")
w._code_goto()
assert v.edit.textCursor().blockNumber() == 2
w.code_old.setText("hey")
w.code_new.setText("yo")
w._code_replace_all()
assert "yo {name}" in v.edit.toPlainText()
w.code_wrap.setChecked(True)
assert v.edit._wrap is True
w.close()
print("SMOKE CODE EDIT PASS")