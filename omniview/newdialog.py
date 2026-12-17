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


def _icon(color: str, kind: str) -> QIcon:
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
    f.setPointSize(10 if kind != "pdf" else 8)
    f.setBold(True)
    p.setFont(f)
    p.drawText(QRect(26, 12, 60, 48), Qt.AlignCenter, GLYPH.get(kind, "?"))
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
        self._items = BLANKS + TEMPLATES

        root = QVBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)

        head = QFrame()
        head.setObjectName("Bar")
        hl = QHBoxLayout(head)
        hl.setContentsMargins(14, 8, 14, 8)
        t = QLabel("新建")
        t.setStyleSheet("font-size:15px;font-weight:600;")
        sub = QLabel("空白文件，或从内置模板一键生成成稿")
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
        for c in ("全部", "空白", "文档", "演示", "表格", "PDF"):
            it = QListWidgetItem(c)
            it.setSizeHint(QSize(100, 30))
            self.cats.addItem(it)
        self.cats.setCurrentRow(max(0, ["全部", "空白", "文档", "演示", "表格", "PDF"].index(start_cat)))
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
        self.grid.itemActivated.connect(lambda _it: self._create())
        self.grid.itemDoubleClicked.connect(lambda _it: self._create())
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
            it = QListWidgetItem(_icon(tpl["color"], tpl["kind"]),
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
    def _create(self):
        it = self.grid.currentItem()
        if it is None:
            return
        tpl = it.data(Qt.UserRole)
        ext = tpl["ext"]
        default = os.path.join(self._last_dir, tpl["name"] + ext)
        path, _ = QFileDialog.getSaveFileName(self, "保存为", default,
                                              f"{ext.lstrip('.').upper()} (*{ext})")
        if not path:
            return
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
