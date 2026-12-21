"""新建 / 模板库对话框。"""
from __future__ import annotations

import os
import shutil

from PySide6.QtCore import QRect, QSize, Qt, QThread, QUrl, Signal
from PySide6.QtGui import QColor, QDesktopServices, QFont, QIcon, QPainter, QPixmap
from PySide6.QtWidgets import (QAbstractItemView, QDialog, QFileDialog, QFrame, QGridLayout,
                               QHBoxLayout, QLabel, QLineEdit, QListView, QListWidget,
                               QListWidgetItem, QMessageBox, QPushButton, QVBoxLayout, QWidget)

from . import newdoc
from .templates import ONLINE_SOURCES, TEMPLATES

BLANKS = [
    {"id": "blank_doc", "kind": "doc", "cat": "空白", "name": "空白文档",
     "desc": "A4 · 微软雅黑 10.5pt", "color": "#64748B", "ext": ".docx"},
    {"id": "blank_slide", "kind": "slide", "cat": "空白", "name": "空白演示文稿",
     "desc": "16:9 · 一页空白", "color": "#64748B", "ext": ".pptx"},
    {"id": "blank_sheet", "kind": "sheet", "cat": "空白", "name": "空白表格",
     "desc": "单工作表 · 即开即用", "color": "#64748B", "ext": ".xlsx"},
    {"id": "blank_pdf", "kind": "pdf", "cat": "空白", "name": "空白 PDF",
     "desc": "A4 单页", "color": "#64748B", "ext": ".pdf"},
]

GLYPH = {"doc": "W", "slide": "P", "sheet": "X", "pdf": "PDF"}


def _code_tpl(tid: str, name: str, desc: str, ext: str, stem: str, glyph: str, content: str) -> dict:
    def build(path: str, _c: str = content) -> str:
        with open(path, "w", encoding="utf-8", newline="\n") as f:
            f.write(_c)
        return path

    return {"id": "code_" + tid, "kind": "code", "cat": "代码", "name": name, "desc": desc,
            "color": "#2F6FED", "ext": ext, "stem": stem, "glyph": glyph, "build": build}


CODE_TEMPLATES = [
    _code_tpl("py", "Python 脚本", "可编辑 · 语法着色", ".py", "main", "PY",
              '#!/usr/bin/env python3\n# -*- coding: utf-8 -*-\n"""新建 Python 脚本。"""\n\n\n'
              'def main():\n    print("Hello, OmniView!")\n\n\n'
              'if __name__ == "__main__":\n    main()\n'),
    _code_tpl("c", "C 源文件", "标准 C · gcc/clang", ".c", "main", "C",
              '#include <stdio.h>\n\nint main(void) {\n    printf("Hello, OmniView!\\n");\n    return 0;\n}\n'),
    _code_tpl("cpp", "C++ 源文件", "main.cpp · g++/MSVC", ".cpp", "main", "C++",
              '#include <iostream>\n\nint main() {\n    std::cout << "Hello, OmniView!" << std::endl;\n    return 0;\n}\n'),
    _code_tpl("h", "C/C++ 头文件", "header.h · 含保护宏", ".h", "header", "H",
              '#pragma once\n\n#ifdef __cplusplus\nextern "C" {\n#endif\n\n\n#ifdef __cplusplus\n}\n#endif\n'),
    _code_tpl("hpp", "C++ 头文件", "header.hpp · 仅头文件", ".hpp", "header", "H++",
              '#pragma once\n\nnamespace app {\n\n}  // namespace app\n'),
    _code_tpl("java", "Java 源文件", "类模板 · JDK", ".java", "Main", "JV",
              'public class Main {\n    public static void main(String[] args) {\n'
              '        System.out.println("Hello, OmniView!");\n    }\n}\n'),
    _code_tpl("cs", "C# 源文件", ".NET 控制台程序", ".cs", "Program", "C#",
              'using System;\n\nclass Program {\n    static void Main(string[] args) {\n'
              '        Console.WriteLine("Hello, OmniView!");\n    }\n}\n'),
    _code_tpl("js", "JavaScript 脚本", "Node / 浏览器", ".js", "main", "JS",
              '// 新建 JavaScript 脚本\n\nfunction main() {\n  console.log("Hello, OmniView!");\n}\n\nmain();\n'),
    _code_tpl("ts", "TypeScript 脚本", "类型注解", ".ts", "main", "TS",
              '// 新建 TypeScript 脚本\n\nfunction main(): void {\n  console.log("Hello, OmniView!");\n}\n\nmain();\n'),
    _code_tpl("css", "CSS 样式表", "样式表模板", ".css", "style", "CSS",
              '/* 新建样式表 */\n\nbody {\n  margin: 0;\n  font-family: "Microsoft YaHei", sans-serif;\n}\n'),
    _code_tpl("json", "JSON 文件", "UTF-8 空对象", ".json", "data", "{}",
              '{\n  \n}\n'),
    _code_tpl("yml", "YAML 配置", "YAML 模板", ".yml", "config", "YML",
              '# 新建 YAML 配置\n\nname: example\nitems:\n  - one\n  - two\n'),
    _code_tpl("xml", "XML 文件", "XML 骨架", ".xml", "data", "XML",
              '<?xml version="1.0" encoding="UTF-8"?>\n<root>\n\n</root>\n'),
    _code_tpl("go", "Go 源文件", "Go 程序", ".go", "main", "GO",
              'package main\n\nimport "fmt"\n\nfunc main() {\n\tfmt.Println("Hello, OmniView!")\n}\n'),
    _code_tpl("rs", "Rust 源文件", "Rust 程序", ".rs", "main", "RS",
              'fn main() {\n    println!("Hello, OmniView!");\n}\n'),
    _code_tpl("kt", "Kotlin 源文件", "Kotlin 程序", ".kt", "Main", "KT",
              'fun main() {\n    println("Hello, OmniView!")\n}\n'),
    _code_tpl("php", "PHP 脚本", "PHP 模板", ".php", "index", "PHP",
              '<?php\n\necho "Hello, OmniView!\\n";\n'),
    _code_tpl("rb", "Ruby 脚本", "Ruby 程序", ".rb", "main", "RB",
              '# 新建 Ruby 脚本\n\nputs "Hello, OmniView!"\n'),
    _code_tpl("sh", "Shell 脚本", "Bash / sh", ".sh", "script", "SH",
              '#!/usr/bin/env bash\nset -euo pipefail\n\necho "Hello, OmniView!"\n'),
    _code_tpl("ps1", "PowerShell 脚本", "Windows PowerShell", ".ps1", "script", "PS1",
              '# 新建 PowerShell 脚本\n\nWrite-Host "Hello, OmniView!"\n'),
    _code_tpl("bat", "批处理脚本", "Windows CMD", ".bat", "script", "BAT",
              '@echo off\nchcp 65001 >nul\necho Hello, OmniView!\npause\n'),
    _code_tpl("sql", "SQL 脚本", "SQL 模板", ".sql", "query", "SQL",
              '-- 新建 SQL 脚本\n\nSELECT 1 AS ok;\n'),
]

_CATS = ("全部", "空白", "代码", "文档", "演示", "表格", "PDF")


def _icon(color: str, kind: str, glyph: str | None = None) -> QIcon:
    pm = QPixmap(112, 72)
    pm.fill(Qt.transparent)
    p = QPainter(pm)
    p.setRenderHint(QPainter.Antialiasing)
    p.setBrush(QColor(color))
    p.setPen(Qt.NoPen)
    p.drawRoundedRect(4, 4, 104, 64, 10, 10)
    p.setBrush(QColor(255, 255, 255, 236))
    p.drawRoundedRect(26, 12, 60, 48, 5, 5)
    p.setPen(QColor(color))
    f = QFont("Microsoft YaHei UI")
    g = glyph if glyph else GLYPH.get(kind, "?")
    f.setPointSize(10 if kind not in ("pdf", "code") else 8)
    f.setBold(True)
    p.setFont(f)
    p.drawText(QRect(26, 12, 60, 48), Qt.AlignCenter, g)
    p.end()
    return QIcon(pm)


class _Downloader(QThread):
    done = Signal(str, str)          # (本地路径, 错误信息)

    def __init__(self, url: str, dest: str, parent=None):
        super().__init__(parent)
        self.url, self.dest = url, dest

    def run(self):
        import urllib.request
        try:
            req = urllib.request.Request(self.url, headers={
                "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) OmniView/1.0"})
            with urllib.request.urlopen(req, timeout=25) as r:
                data = r.read(80 * 1024 * 1024)
            with open(self.dest, "wb") as f:
                f.write(data)
            self.done.emit(self.dest, "")
        except Exception as e:
            self.done.emit("", str(e))


class NewDialog(QDialog):
    def __init__(self, parent=None, start_cat: str = "全部"):
        super().__init__(parent)
        self.setWindowTitle("新建 / 模板库")
        self.resize(980, 660)
        self.created: str | None = None
        self._last_dir = os.path.expanduser("~")
        self._items = BLANKS + CODE_TEMPLATES + TEMPLATES

        root = QVBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)

        head = QFrame()
        head.setObjectName("Bar")
        hl = QHBoxLayout(head)
        hl.setContentsMargins(14, 8, 14, 8)
        t = QLabel("新建")
        t.setStyleSheet("font-size:15px;font-weight:600;")
        sub = QLabel("空白文件、代码模板，或从内置模板一键生成成稿")
        sub.setStyleSheet("color:#8b93a3;")
        hl.addWidget(t)
        hl.addSpacing(10)
        hl.addWidget(sub)
        hl.addStretch(1)
        root.addWidget(head)

        body = QHBoxLayout()
        body.setContentsMargins(12, 12, 12, 0)
        body.setSpacing(10)

        self.cats = QListWidget()
        self.cats.setFixedWidth(120)
        for c in _CATS:
            it = QListWidgetItem(c)
            it.setSizeHint(QSize(100, 30))
            self.cats.addItem(it)
        self.cats.setCurrentRow(max(0, _CATS.index(start_cat) if start_cat in _CATS else 0))
        self.cats.currentItemChanged.connect(lambda *_: self._filter())
        body.addWidget(self.cats)

        right = QVBoxLayout()
        right.setSpacing(8)
        self.grid = QListWidget()
        self.grid.setViewMode(QListView.IconMode)
        self.grid.setIconSize(QSize(112, 72))
        self.grid.setGridSize(QSize(148, 122))
        self.grid.setResizeMode(QListView.Adjust)
        self.grid.setMovement(QListView.Static)
        self.grid.setWordWrap(True)
        self.grid.setSpacing(4)
        self.grid.setSelectionMode(QAbstractItemView.SingleSelection)
        self.grid.itemActivated.connect(lambda it: self._create(it))
        self.grid.itemDoubleClicked.connect(lambda it: self._create(it))
        right.addWidget(self.grid, 1)

        # 在线来源
        on = QFrame()
        on.setObjectName("Bar")
        ol = QVBoxLayout(on)
        ol.setContentsMargins(10, 8, 10, 8)
        ol.setSpacing(6)
        rowl = QHBoxLayout()
        lab = QLabel("在线模板来源")
        lab.setStyleSheet("color:#8b93a3;")
        rowl.addWidget(lab)
        rowl.addStretch(1)
        btn_import = QPushButton("从本机导入模板…")
        btn_import.clicked.connect(self._import_local)
        rowl.addWidget(btn_import)
        ol.addLayout(rowl)

        srow = QHBoxLayout()
        srow.setSpacing(6)
        for name, tip, url in ONLINE_SOURCES:
            b = QPushButton(name)
            b.setToolTip(tip)
            b.clicked.connect(lambda _=False, u=url: QDesktopServices.openUrl(QUrl(u)))
            srow.addWidget(b)
        srow.addStretch(1)
        ol.addLayout(srow)

        lrow = QHBoxLayout()
        lrow.setSpacing(6)
        self.url_box = QLineEdit()
        self.url_box.setPlaceholderText("粘贴模板文件直链（.docx/.pptx/.xlsx/.pdf），回车下载并打开")
        self.url_box.returnPressed.connect(self._download)
        b_dl = QPushButton("下载并打开")
        b_dl.clicked.connect(self._download)
        lrow.addWidget(self.url_box, 1)
        lrow.addWidget(b_dl)
        ol.addLayout(lrow)
        self.hint = QLabel("微软官方模板在网页端下载后是 .dotx/.potx/.xltx 格式，"
                           "点「从本机导入模板」即可直接用；下载好的普通文件直接拖进主窗口也能看。")
        self.hint.setStyleSheet("color:#5d6472;font-size:11px;")
        self.hint.setWordWrap(True)
        ol.addWidget(self.hint)

        right.addWidget(on)
        body.addLayout(right, 1)
        root.addLayout(body, 1)

        foot = QHBoxLayout()
        foot.setContentsMargins(14, 6, 14, 12)
        self.sel = QLabel("")
        self.sel.setStyleSheet("color:#8b93a3;")
        foot.addWidget(self.sel, 1)
        b_cancel = QPushButton("取消")
        b_cancel.clicked.connect(self.reject)
        b_ok = QPushButton("创建")
        b_ok.setDefault(True)
        b_ok.setStyleSheet("padding:5px 18px;")
        b_ok.clicked.connect(self._create)
        foot.addWidget(b_cancel)
        foot.addWidget(b_ok)
        root.addLayout(foot)

        self._populate()

    # ---------- 列表 ----------
    def _populate(self):
        self.grid.clear()
        cat = self.cats.currentItem().text()
        for tpl in self._items:
            if cat not in ("全部", tpl["cat"]):
                continue
            it = QListWidgetItem(_icon(tpl["color"], tpl["kind"], tpl.get("glyph")),
                                 f"{tpl['name']}\n{tpl['desc']}")
            it.setData(Qt.UserRole, tpl)
            it.setTextAlignment(Qt.AlignHCenter)
            it.setToolTip(f"{tpl['name']} · {tpl['desc']}")
            self.grid.addItem(it)
        if self.grid.count():
            self.grid.setCurrentRow(0)
        self.grid.currentItemChanged.connect(
            lambda cur, _p: self.sel.setText(
                f"将创建：{cur.data(Qt.UserRole)['name']}{cur.data(Qt.UserRole)['ext']}"
                if cur else ""))

    def _filter(self):
        self._populate()

    # ---------- 创建 ----------
    def _create(self, it=None):
        it = it or self.grid.currentItem()
        if it is None:
            return
        tpl = it.data(Qt.UserRole)
        ext = tpl["ext"]
        default = os.path.join(self._last_dir, (tpl.get("stem") or tpl["name"]) + ext)
        path, _ = QFileDialog.getSaveFileName(self, "保存为", default,
                                              f"{ext.lstrip('.').upper()} (*{ext})")
        if not path:
            return
        if not path.lower().endswith(ext.lower()):
            path += ext
        self._last_dir = os.path.dirname(path)
        try:
            if tpl["id"].startswith("blank_"):
                newdoc.create(tpl["kind"], path)
            else:
                tpl["build"](path)
        except Exception as e:
            QMessageBox.warning(self, "生成失败", f"{e}")
            return
        self.created = path
        self.accept()

    # ---------- 导入 / 下载 ----------
    def _import_local(self):
        files, _ = QFileDialog.getOpenFileNames(
            self, "选择模板文件", os.path.expanduser("~"),
            "Office 模板 (*.dotx *.dotm *.potx *.potm *.xltx *.xltm);;所有文件 (*.*)")
        if not files:
            return
        ext_map = {".dotx": ".docx", ".dotm": ".docx", ".potx": ".pptx",
                   ".potm": ".pptx", ".xltx": ".xlsx", ".xltm": ".xlsx"}
        for src in files:
            e = os.path.splitext(src)[1].lower()
            target_ext = ext_map.get(e, e)
            base = os.path.splitext(os.path.basename(src))[0]
            default = os.path.join(self._last_dir, base + target_ext)
            path, _ = QFileDialog.getSaveFileName(
                self, f"用模板「{base}」新建", default, f"*{target_ext}")
            if not path:
                continue
            try:
                shutil.copyfile(src, path)
                if e in ext_map:
                    newdoc.normalize_ooxml(path, target_ext)
            except Exception as ex:
                QMessageBox.warning(self, "导入失败", str(ex))
                continue
            self._last_dir = os.path.dirname(path)
            self.created = path
            self.accept()
            return

    def _download(self):
        url = self.url_box.text().strip()
        if not url.startswith(("http://", "https://")):
            QMessageBox.information(self, "地址无效", "请粘贴以 http(s):// 开头的直链。")
            return
        name = url.split("?")[0].rstrip("/").split("/")[-1] or "template"
        if "." not in name:
            name += ".bin"
        dest = os.path.join(os.environ.get("TEMP", "."), "omniview_dl_" + name)
        self.hint.setText("正在下载…")
        self._dl = _Downloader(url, dest, self)
        self._dl.done.connect(self._dl_done)
        self._dl.start()

    def _dl_done(self, path: str, err: str):
        if err or not path:
            self.hint.setText(f"下载失败：{err}")
            return
        ext = os.path.splitext(path)[1].lower()
        if ext in (".dotx", ".dotm", ".potx", ".potm", ".xltx", ".xltm"):
            self.hint.setText("下载到的是 Office 模板，请点「从本机导入模板」选择它。")
            return
        self.created = path
        self.accept()
