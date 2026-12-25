"""主窗口：标签页容器 + 工具栏 + 内存/耗时状态栏。"""
from __future__ import annotations

import os
import time

from PySide6.QtCore import QSize, Qt, QThread, QTimer
from PySide6.QtGui import QAction, QColor, QGuiApplication, QIcon, QKeySequence, QPainter, QPixmap
from PySide6.QtWidgets import (QApplication, QColorDialog, QComboBox, QFileDialog,
                               QHBoxLayout, QLabel, QLineEdit, QMainWindow, QMenu,
                               QMessageBox,
                               QPushButton, QSizePolicy, QTabBar, QTabWidget, QToolBar,
                               QToolButton, QVBoxLayout, QWidget)

from .common import KIND_NAME, OPEN_FILTER, human_size, kind_of, mem_mb, unsupported_hint
from .theme import QSS

# 表格工具条：收紧内边距，保证 1200 px 宽也能放下两组按钮
_SHEETBAR_QSS = ("QToolBar{border-bottom:1px solid #272c37;spacing:1px;}"
                 "QToolBar QToolButton{padding:3px 5px;margin:0;}"
                 "QToolBar QLabel{padding:0 3px 0 5px;}")


def make_icon() -> QIcon:
    pm = QPixmap(64, 64)
    pm.fill(Qt.transparent)
    p = QPainter(pm)
    p.setRenderHint(QPainter.Antialiasing)
    p.setBrush(QColor("#4c8dff"))
    p.setPen(Qt.NoPen)
    p.drawRoundedRect(4, 4, 56, 56, 14, 14)
    p.setPen(QColor("#ffffff"))
    f = p.font()
    f.setPointSize(30)
    f.setBold(True)
    p.setFont(f)
    p.drawText(pm.rect(), Qt.AlignCenter, "O")
    p.end()
    return QIcon(pm)


class _Preloader(QThread):
    """后台把格式引擎的首次 import 成本吃掉（按需，不一次全上）。"""

    def __init__(self, mods, parent=None):
        super().__init__(parent)
        self.mods = list(mods)

    def run(self):
        import importlib
        for mod in self.mods:
            try:
                importlib.import_module(mod)
            except Exception:
                pass


class Welcome(QWidget):
    openRequested = None

    def __init__(self, on_open):
        super().__init__()
        self._on_open = on_open
        v = QVBoxLayout(self)
        v.addStretch(1)
        t = QLabel("OmniView")
        t.setAlignment(Qt.AlignCenter)
        t.setStyleSheet("font-size:30px;font-weight:600;color:#dfe4ec;")
        s = QLabel("PDF · 图片 · XLSX/CSV · DOCX · PPTX · HTML/ODT/EPUB · 代码/日志  —— 直接解析，不经过 Office 转换")
        s.setAlignment(Qt.AlignCenter)
        s.setStyleSheet("color:#8b93a3;font-size:13px;margin-top:4px;")
        k = QLabel("把文件拖进来，或 Ctrl+O 打开　|　Ctrl+滚轮缩放　|　PageUp/PageDown 翻页")
        k.setAlignment(Qt.AlignCenter)
        k.setStyleSheet("color:#5d6472;font-size:12px;margin-top:14px;")
        b = QPushButton("打开文件")
        b.setFixedWidth(140)
        b.setStyleSheet("padding:8px 0;font-size:13px;")
        b.clicked.connect(self._on_open)
        row = QHBoxLayout()
        row.addStretch(1)
        row.addWidget(b)
        row.addStretch(1)
        v.addWidget(t)
        v.addWidget(s)
        v.addSpacing(18)
        v.addLayout(row)
        v.addWidget(k)
        v.addStretch(2)


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("OmniView")
        self.setWindowIcon(make_icon())
        self.resize(1280, 820)
        self.setAcceptDrops(True)
        self.setStyleSheet(QSS)

        self.tabs = QTabWidget()
        self.tabs.setTabsClosable(True)
        self.tabs.setMovable(True)
        self.tabs.setDocumentMode(True)
        self.tabs.tabCloseRequested.connect(self._close_tab)
        self.tabs.currentChanged.connect(self._current_changed)
        self.welcome = Welcome(self._pick_file)
        self.tabs.addTab(self.welcome, "开始")
        self.tabs.tabBar().setTabButton(0, QTabBar.RightSide, None)
        self.setCentralWidget(self.tabs)

        self._build_toolbar()
        self._build_editbar()
        self._build_sheetbar()
        self._build_codebar()
        self._build_status()
        self._build_note_dock()
        self._build_term_dock()
        self._mem_timer = QTimer(self)
        self._mem_timer.setInterval(1000)
        self._mem_timer.timeout.connect(self._update_mem)
        self._mem_timer.start()
        self._update_mem()

        self._pending: list[str] = []
        self._preloaded = False
        self._pl = None
        self._warm_pending: set[str] = set()
        # 只预热最常用的 PDF 引擎（约 27 MB / 200 ms），其余按实际打开的格式再补
        QTimer.singleShot(600, lambda: self._preload(("pymupdf",)))
        # 如果用户停在起始页没动作，再悄悄把另外两个引擎补热（不抢首帧）
        QTimer.singleShot(1200, lambda: self._preload(("docx", "pptx", "lxml.etree")))

    def _preload(self, mods):
        self._warm_pending |= set(mods)
        if self._pl is not None and self._pl.isRunning():
            return
        todo = sorted(self._warm_pending)
        self._warm_pending = set()
        if not todo:
            return
        self._pl = _Preloader(todo, self)
        self._pl.start()

    def showEvent(self, ev):
        super().showEvent(ev)
        if not self._preloaded:
            self._preloaded = True

    # ---------- 界面 ----------
    def _build_toolbar(self):
        tb = QToolBar("main")
        tb.setMovable(False)
        tb.setIconSize(QSize(16, 16))
        tb.setToolButtonStyle(Qt.ToolButtonTextOnly)
        self.addToolBar(tb)

        def act(text, slot, tip, key=None):
            a = QAction(text, self)
            a.setToolTip(tip)
            if key:
                a.setShortcut(QKeySequence(key))
            a.triggered.connect(slot)
            tb.addAction(a)
            return a

        act("新建", self._new_dialog, "新建空白文件或从模板创建 (Ctrl+N)", "Ctrl+N")
        act("打开", self._pick_file, "打开文件 (Ctrl+O)", "Ctrl+O")
        self.act_save = act("保存", self._save, "保存 (Ctrl+S)", "Ctrl+S")
        act("另存为", self._save_as, "另存为新文件 (Ctrl+Shift+S)", "Ctrl+Shift+S")
        self.act_edit = act("编辑", self._toggle_edit, "切换到编辑模式 / 回到排版视图")
        self.act_edit.setVisible(False)
        tb.addSeparator()
        act("撤销", lambda: self._do("undo"), "撤销 (Ctrl+Z)", "Ctrl+Z")
        act("重做", lambda: self._do("redo"), "重做 (Ctrl+Y)", "Ctrl+Y")
        tb.addSeparator()
        self.act_prev = act("◀", lambda: self._nav(-1), "上一页 (PageUp)")
        self.page_box = QLineEdit()
        self.page_box.setFixedWidth(52)
        self.page_box.setAlignment(Qt.AlignCenter)
        self.page_box.returnPressed.connect(self._goto_typed)
        tb.addWidget(self.page_box)
        self.page_total = QLabel("/ 0")
        tb.addWidget(self.page_total)
        self.act_next = act("▶", lambda: self._nav(1), "下一页 (PageDown)")
        tb.addSeparator()
        act("－", lambda: self._do("zoom_out"), "缩小 (Ctrl+-)", "Ctrl+-")
        act("＋", lambda: self._do("zoom_in"), "放大 (Ctrl+=)", "Ctrl+=")
        act("适应宽度", lambda: self._do("fit_width"), "适应宽度 (Ctrl+1)", "Ctrl+1")
        act("100%", lambda: self._do("zoom_reset"), "实际大小 (Ctrl+0)", "Ctrl+0")
        self.act_show = act("放映", lambda: self._start_slideshow(False),
                            "全屏放映：本按钮 / Shift+F5 从当前页开始，F5 从头开始")
        self.act_show.setVisible(False)
        self.act_note = QAction("批注", self)
        self.act_note.setToolTip("PDF / Word 原生批注：新增、编辑、删除、定位（自动写回文件）")
        self.act_note.setVisible(False)
        self.act_note.triggered.connect(self._toggle_note_panel)
        tb.addAction(self.act_note)
        self.act_run = QAction("▶ 编译运行", self)
        self.act_run.setToolTip("保存并编译运行当前代码，输出显示在下方内置终端 (F9)。支持 C/C++、Python、JS、Go")
        self.act_run.setShortcut("F9")
        self.act_run.setShortcutContext(Qt.WindowShortcut)
        self.act_run.setVisible(False)
        self.act_run.triggered.connect(self._run_current_code)
        tb.addAction(self.act_run)
        tb.addSeparator()
        self.search = QLineEdit()
        self.search.setPlaceholderText("搜索…")
        self.search.setFixedWidth(180)
        self.search.returnPressed.connect(self._do_search)
        tb.addWidget(self.search)
        self.btn_find = QToolButton()
        self.btn_find.setText("查找")
        self.btn_find.clicked.connect(self._do_search)
        tb.addWidget(self.btn_find)

        sp = QWidget()
        sp.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Preferred)
        tb.addWidget(sp)
        self.mem_label = QLabel("内存 —")
        self.mem_label.setObjectName("Badge")
        tb.addWidget(self.mem_label)

        # 快捷键（不放到工具栏里的）
        sc = QAction(self)
        sc.setShortcut(QKeySequence("Ctrl+W"))
        sc.triggered.connect(lambda: self._close_tab(self.tabs.currentIndex()))
        self.addAction(sc)
        for k, d in (("PageUp", -1), ("PageDown", 1)):
            a = QAction(self)
            a.setShortcut(QKeySequence(k))
            a.triggered.connect(lambda _=False, d=d: self._nav(d))
            self.addAction(a)
        a = QAction(self)
        a.setShortcut(QKeySequence("Ctrl+F"))
        a.triggered.connect(lambda: self.search.setFocus())
        self.addAction(a)
        for seq, fs in (("F5", True), ("Shift+F5", False)):
            a = QAction(self)
            a.setShortcut(QKeySequence(seq))
            a.triggered.connect(lambda _=False, fs=fs: self._start_slideshow(fs))
            self.addAction(a)
        self._show_win = None

    def _build_editbar(self):
        """编辑条：只在可编辑（演示文稿）时出现。"""
        eb = QToolBar("edit")
        eb.setMovable(False)
        eb.setToolButtonStyle(Qt.ToolButtonTextOnly)
        eb.setStyleSheet("QToolBar{border-bottom:1px solid #272c37;}")
        self.addToolBarBreak()
        self.addToolBar(eb)
        self.editbar = eb

        def btn(text, slot, tip, checkable=False, width=None):
            w = QToolButton()
            w.setText(text)
            w.setToolTip(tip)
            w.setCheckable(checkable)
            if width:
                w.setFixedWidth(width)
            if checkable:
                w.toggled.connect(slot)
            else:
                w.clicked.connect(slot)
            eb.addWidget(w)
            return w

        def lab(t):
            l = QLabel(t)
            l.setStyleSheet("color:#8b93a3;padding:0 4px 0 8px;")
            eb.addWidget(l)

        lab("插入")
        btn("文本框", lambda: self._do("insert_textbox"), "插入文本框")
        btn("矩形", lambda: self._do_k("insert_shape", "rect"), "插入矩形")
        btn("椭圆", lambda: self._do_k("insert_shape", "oval"), "插入椭圆")
        btn("箭头", lambda: self._do_k("insert_shape", "arrow"), "插入箭头")
        btn("直线", lambda: self._do_k("insert_shape", "line"), "插入直线")
        btn("图片", self._insert_picture, "插入图片")
        eb.addSeparator()

        lab("幻灯片")
        btn("新建页", lambda: self._do_k("add_slide", 6), "在当前文档的版式里新建一页")
        btn("删除页", lambda: self._do("delete_slide"), "删除当前页")
        btn("↑", lambda: self._do_k("move_slide", -1), "上移当前页", width=28)
        btn("↓", lambda: self._do_k("move_slide", 1), "下移当前页", width=28)
        btn("▶ 放映", lambda: self._start_slideshow(False), "从当前页开始全屏放映 (Shift+F5)")
        eb.addSeparator()

        lab("字号")
        self.size_box = QComboBox()
        self.size_box.setEditable(True)
        self.size_box.setFixedWidth(62)
        self.size_box.addItems([str(x) for x in
                                (8, 9, 10, 10.5, 12, 14, 16, 18, 20, 24, 28, 32, 40, 48, 60, 72, 96)])
        self.size_box.activated.connect(self._size_changed)
        self.size_box.lineEdit().returnPressed.connect(self._size_changed)
        self.size_box.setCurrentText("")
        eb.addWidget(self.size_box)
        self.b_bold = btn("B", lambda v: self._apply_fmt(bold=v), "加粗", True, 26)
        self.b_bold.setStyleSheet("font-weight:700;")
        self.b_ital = btn("I", lambda v: self._apply_fmt(italic=v), "倾斜", True, 26)
        self.b_under = btn("U", lambda v: self._apply_fmt(underline=v), "下划线", True, 26)
        self.b_under.setStyleSheet("text-decoration:underline;")
        btn("颜色", self._pick_color, "字体颜色")
        eb.addSeparator()

        lab("段落")
        btn("左", lambda: self._apply_fmt(align=1), "左对齐")
        btn("中", lambda: self._apply_fmt(align=2), "居中")
        btn("右", lambda: self._apply_fmt(align=3), "右对齐")
        eb.addSeparator()
        btn("删除对象", lambda: self._do("delete_selected"), "删除选中对象 (Delete)")
        btn("复制对象", lambda: self._do("paste_shape"), "复制一份选中对象 (Ctrl+D)")

        sp = QWidget()
        sp.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Preferred)
        eb.addWidget(sp)
        hint = QLabel("拖动移动 · 拖角缩放 · 双击改字 · Ctrl+Z 撤销")
        hint.setStyleSheet("color:#5d6472;padding-right:10px;")
        eb.addWidget(hint)

        a = QAction(self)
        a.setShortcut(QKeySequence("Ctrl+D"))
        a.triggered.connect(lambda: self._do("paste_shape"))
        self.addAction(a)
        eb.setVisible(False)

    def _do_k(self, name: str, arg):
        v = self._viewer()
        fn = getattr(v, name, None) if v is not None else None
        if fn:
            fn(arg)

    def _insert_picture(self):
        v = self._viewer()
        if v is None or not hasattr(v, "insert_picture"):
            return
        path, _ = QFileDialog.getOpenFileName(
            self, "插入图片", "", "图片 (*.png *.jpg *.jpeg *.bmp *.gif *.webp)")
        if path:
            v.insert_picture(path)

    def _apply_fmt(self, **kw):
        v = self._viewer()
        if v is not None and hasattr(v, "canvas"):
            v.canvas.fmt(**kw)

    def _size_changed(self, *_a):
        txt = self.size_box.currentText().strip()
        try:
            size = float(txt)
        except ValueError:
            return
        self._apply_fmt(size=size)

    def _pick_color(self):
        from PySide6.QtGui import QColor
        from pptx.dml.color import RGBColor
        c = QColorDialog.getColor(QColor("#1f3a5f"), self, "字体颜色")
        if c.isValid():
            self._apply_fmt(color=RGBColor(c.red(), c.green(), c.blue()))

    def _sync_fmt(self, _shape=None):
        v = self._viewer()
        if v is None or not hasattr(v, "canvas"):
            return
        f = v.canvas.current_fmt()
        if f.get("size"):
            self.size_box.setCurrentText(str(f["size"]).rstrip("0").rstrip("."))
        for btn_w, key in ((self.b_bold, "bold"), (self.b_ital, "italic"),
                           (self.b_under, "underline")):
            btn_w.blockSignals(True)
            btn_w.setChecked(bool(f.get(key)))
            btn_w.blockSignals(False)

    # ---------- 保存 ----------
    def _save(self):
        v = self._viewer()
        if v is None or not hasattr(v, "save"):
            return
        QGuiApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            v.save()
            self.st_info.setText("已保存")
            self._set_modified(False)
        except Exception as e:
            QGuiApplication.restoreOverrideCursor()
            QMessageBox.warning(self, "保存失败", str(e))
            return
        finally:
            QGuiApplication.restoreOverrideCursor()

    def _save_as(self):
        v = self._viewer()
        if v is None or not hasattr(v, "save"):
            return
        cur = getattr(v, "path", "")
        ext = os.path.splitext(cur)[1] or ".bin"
        path, _ = QFileDialog.getSaveFileName(self, "另存为",
                                              cur or ("未命名" + ext), f"*{ext}")
        if not path:
            return
        try:
            v.save(path)
            v.path = path
            self._set_modified(False)
            self.st_info.setText(f"已另存为 {os.path.basename(path)}")
        except Exception as e:
            QMessageBox.warning(self, "另存为失败", str(e))

    def _set_modified(self, flag: bool):
        i = self.tabs.currentIndex()
        if i < 0:
            return
        name = self.tabs.tabText(i).rstrip(" *")
        self.tabs.setTabText(i, (name + " *") if flag else name)
        self.act_save.setEnabled(flag or True)

    def _toggle_edit(self):
        v = self._viewer()
        if v is None or not hasattr(v, "toggle_edit"):
            return
        editing = v.toggle_edit()
        self.act_edit.setText("完成" if editing else "编辑")
        self.st_info.setText("编辑模式：改完按 Ctrl+S 保存" if editing else "已回到排版视图")
        self._set_modified(bool(getattr(v, "modified_flag", False)))
        if getattr(v, "edit_kind", "") == "text":
            self._code_sync()

    def _build_sheetbar(self):
        """表格编辑条：字体/对齐/数字/单元格/编辑，只在打开表格时出现。"""
        sb = QToolBar("sheet")
        sb.setMovable(False)
        sb.setToolButtonStyle(Qt.ToolButtonTextOnly)
        sb.setStyleSheet(_SHEETBAR_QSS)
        self.addToolBarBreak()
        self.addToolBar(sb)
        self.sheetbar = sb

        def btn(text, slot, tip, width=None, checkable=False):
            w = QToolButton()
            w.setText(text)
            w.setToolTip(tip)
            w.setCheckable(checkable)
            if width:
                w.setFixedWidth(width)
            if checkable:
                w.toggled.connect(slot)
            else:
                w.clicked.connect(slot)
            sb.addWidget(w)
            return w

        def lab(t):
            l = QLabel(t)
            l.setStyleSheet("color:#8b93a3;padding:0 4px 0 8px;")
            sb.addWidget(l)

        lab("字体")
        self.sheet_size = QComboBox()
        self.sheet_size.setEditable(True)
        self.sheet_size.setFixedWidth(56)
        self.sheet_size.addItems([str(x) for x in (9, 10, 10.5, 11, 12, 14, 16, 18, 20, 24, 28)])
        self.sheet_size.setCurrentText("")
        self.sheet_size.activated.connect(self._sheet_size)
        self.sheet_size.lineEdit().returnPressed.connect(self._sheet_size)
        sb.addWidget(self.sheet_size)
        self.sb_bold = btn("B", lambda v: self._sheet_font(bold=v), "加粗", 26, True)
        self.sb_bold.setStyleSheet("font-weight:700;")
        self.sb_ital = btn("I", lambda v: self._sheet_font(italic=v), "倾斜", 26, True)
        self.sb_under = btn("U", lambda v: self._sheet_font(underline=v), "下划线", 26, True)
        btn("字色", self._sheet_font_color, "字体颜色")
        btn("填色", self._sheet_fill_color, "单元格填充色")

        bd = QToolButton()
        bd.setText("边框")
        bd.setToolTip("单元格框线")
        bd.setPopupMode(QToolButton.InstantPopup)
        menu = QMenu(bd)
        for txt, kind in (("全部框线", "all"), ("外框线", "outline"),
                          ("下框线", "bottom"), ("粗外框线", "thick"),
                          ("无框线", "none")):
            act = menu.addAction(txt)
            act.triggered.connect(lambda _=False, k=kind: self._sheet("set_border", k))
        bd.setMenu(menu)
        sb.addWidget(bd)
        sb.addSeparator()

        lab("对齐")
        for label, args, tip in (("左", "left", "左对齐"), ("中", "center", "居中"),
                                 ("右", "right", "右对齐")):
            btn(label, lambda _=False, h=args: self._sheet("set_align", {"horizontal": h}), tip)
        btn("换行", lambda: self._sheet("set_align", {"wrap": True}), "自动换行")
        btn("合并", lambda: self._sheet("merge_selected"), "合并居中 / 取消合并")
        sb.addSeparator()

        lab("数字")
        btn("常规", lambda: self._sheet("set_number", "general"), "常规格式")
        btn("%", lambda: self._sheet("set_number", "percent"), "百分比", 30)
        btn("千分", lambda: self._sheet("set_number", "thousand"), "千分位")
        btn(".00", lambda: self._sheet("set_number", "dec_plus"), "增加小数位", 40)
        btn(".0", lambda: self._sheet("set_number", "dec_minus"), "减少小数位", 34)
        sb.addSeparator()

        lab("样式")
        ts = QToolButton()
        ts.setText("表样式")
        ts.setToolTip("给选区套一组表头+隔行底色的表样式")
        ts.setPopupMode(QToolButton.InstantPopup)
        m1 = QMenu(ts)
        for txt, key in (("蓝色", "blue"), ("绿色", "green"), ("灰色", "gray"),
                         ("橙色", "orange"), ("紫色", "purple")):
            m1.addAction(txt).triggered.connect(
                lambda _=False, k=key: self._sheet("apply_table_style", k))
        ts.setMenu(m1)
        sb.addWidget(ts)

        cs = QToolButton()
        cs.setText("格样式")
        cs.setToolTip("标题 / 强调 / 好 / 差 / 计算 / 货币 / 百分比")
        cs.setPopupMode(QToolButton.InstantPopup)
        m2 = QMenu(cs)
        for name in ("常规", "标题", "强调", "好", "差", "计算", "货币", "百分比"):
            m2.addAction(name).triggered.connect(
                lambda _=False, n=name: self._sheet("apply_cell_style", n))
        cs.setMenu(m2)
        sb.addWidget(cs)

        cf = QToolButton()
        cf.setText("条件格式")
        cf.setToolTip("高亮满足条件的单元格（写入 xlsx，Excel 也认）")
        cf.setPopupMode(QToolButton.InstantPopup)
        m3 = QMenu(cf)
        for txt, op, colr in (("大于…", "greaterThan", "FFC7CE"),
                              ("小于…", "lessThan", "FFEB9C"),
                              ("等于…", "equal", "C6EFCE"),
                              ("包含文本…", "contains", "DDEBF7")):
            m3.addAction(txt).triggered.connect(
                lambda _=False, o=op, c=colr: self._sheet_cond(o, c))
        m3.addSeparator()
        m3.addAction("清除条件格式").triggered.connect(
            lambda: self._sheet("clear_cond"))
        cf.setMenu(m3)
        sb.addWidget(cf)

        btn("格式刷", lambda: self._sheet("pick_format"), "复制当前格格式，点目标格应用")

        fz = QToolButton()
        fz.setText("冻结")
        fz.setToolTip("冻结窗格（滚动时保持表头/首列不动）")
        fz.setPopupMode(QToolButton.InstantPopup)
        m4 = QMenu(fz)
        m4.addAction("冻结首行").triggered.connect(lambda: self._sheet("freeze", 1))
        m4.addAction("冻结前两行").triggered.connect(lambda: self._sheet("freeze", 2))
        m4.addSeparator()
        m4.addAction("冻结到当前行").triggered.connect(
            lambda: self._sheet("freeze_at_selection"))
        m4.addAction("取消冻结").triggered.connect(lambda: self._sheet("freeze", 0))
        fz.setMenu(m4)
        sb.addWidget(fz)
        sb.addSeparator()

        # 第二排：单元格结构 + 编辑操作，避免窄窗口下按钮被挤出屏幕
        sb2 = QToolBar("sheet2")
        sb2.setMovable(False)
        sb2.setToolButtonStyle(Qt.ToolButtonTextOnly)
        sb2.setStyleSheet(_SHEETBAR_QSS)
        self.addToolBarBreak()
        self.addToolBar(sb2)
        self.sheetbar2 = sb2
        sb = sb2

        lab("单元格")
        btn("插行", lambda: self._sheet("insert_rows", 1), "在当前行上方插入一行")
        btn("删行", lambda: self._sheet("delete_rows", 1), "删除当前行")
        btn("插列", lambda: self._sheet("insert_cols", 1), "在当前列左侧插入一列")
        btn("删列", lambda: self._sheet("delete_cols", 1), "删除当前列")
        btn("列宽", lambda: self._sheet("autofit_cols"), "按内容自适应列宽")
        btn("行高", self._sheet_row_height, "设置当前行高（0 恢复默认）")
        sb.addSeparator()

        lab("编辑")
        btn("求和", lambda: self._sheet("autosum"), "自动求和（选区下方写入 SUM）")
        btn("填充", lambda: self._sheet("fill_down"), "把首格内容填充到选中区域")
        btn("清除", lambda: self._sheet("clear_selected"), "清除选中内容")
        btn("升序", lambda: self._sheet("sort_rows", True), "按当前列升序")
        btn("降序", lambda: self._sheet("sort_rows", False), "按当前列降序")
        btn("筛选", lambda: self._sheet("toggle_filter"), "在当前行为表头建立/取消自动筛选")
        btn("按值筛选", self._sheet_filter_values, "勾选该列要显示的值")
        btn("查找", self._focus_search, "查找单元格内容")
        btn("替换", self._sheet_replace, "整表查找替换")

        sp = QWidget()
        sp.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Preferred)
        sb.addWidget(sp)
        hint = QLabel("双击改值 · 拖选可批量设格式")
        hint.setStyleSheet("color:#5d6472;padding-right:10px;")
        sb.addWidget(hint)
        sb.setVisible(False)

    def _sheet(self, name, *args):
        v = self._viewer()
        fn = getattr(v, name, None) if v is not None else None
        if fn is None:
            return
        try:
            fn(*args)
        except Exception as e:
            self.st_info.setText(f"操作失败：{e}")
        self._sheet_sync()

    def _sheet_font(self, **kw):
        v = self._viewer()
        if v is not None and hasattr(v, "apply_font"):
            v.apply_font(**kw)
            self._sheet_sync()

    def _sheet_size(self, *_a):
        txt = self.sheet_size.currentText().strip()
        try:
            size = float(txt)
        except ValueError:
            return
        self._sheet_font(size=size)

    def _sheet_font_color(self):
        from PySide6.QtGui import QColor
        c = QColorDialog.getColor(QColor("#c00000"), self, "字体颜色")
        if c.isValid():
            self._sheet_font(rgb="%02X%02X%02X" % (c.red(), c.green(), c.blue()))

    def _sheet_fill_color(self):
        from PySide6.QtGui import QColor
        c = QColorDialog.getColor(QColor("#FFF2CC"), self, "填充颜色")
        if c.isValid():
            self._sheet("set_fill", "%02X%02X%02X" % (c.red(), c.green(), c.blue()))

    def _sheet_cond(self, op, rgb):
        from PySide6.QtWidgets import QInputDialog
        v = self._viewer()
        if v is None or not hasattr(v, "set_cond"):
            return
        title = {"greaterThan": "大于", "lessThan": "小于",
                 "equal": "等于", "contains": "包含文本"}.get(op, "条件")
        val, ok = QInputDialog.getText(self, "条件格式", f"{title}：")
        if not ok or val == "":
            return
        v.set_cond(op, val, rgb)
        self._sheet_sync()

    def _sheet_filter_values(self):
        from PySide6.QtWidgets import QInputDialog
        v = self._viewer()
        if v is None or not hasattr(v, "filter_by_header"):
            return
        if v.grid is None or not getattr(v.grid, "autofilter", None):
            self.st_info.setText("先在表头行点「筛选」")
            return
        r, c = v._row_col()
        vals = []
        for i in range(r + 1, len(v.grid.rows)):
            t = str(v.grid.value_of(i, c) if v.grid.value_of(i, c) is not None else "")
            if t not in vals:
                vals.append(t)
        if not vals or len(vals) > 40:
            self.st_info.setText("该列取值过多或为空，改用查找")
            return
        items = vals[:40]
        pick, ok = QInputDialog.getItem(self, "按值筛选", "要显示的值（* 表示全部）：",
                                        ["*"] + items, 0, False)
        if not ok:
            return
        v.filter_by_header(c, None if pick == "*" else {pick})

    def _sheet_replace(self):
        from PySide6.QtWidgets import QInputDialog
        v = self._viewer()
        if v is None or not hasattr(v, "replace_all"):
            return
        old, ok = QInputDialog.getText(self, "替换", "查找内容：")
        if not ok or not old:
            return
        new, ok = QInputDialog.getText(self, "替换", "替换为：")
        if not ok:
            return
        n = v.replace_all(old, new)
        self.st_info.setText(f"已替换 {n} 处")
        self._sheet_sync()

    def _sheet_row_height(self):
        from PySide6.QtWidgets import QInputDialog
        v = self._viewer()
        if v is None or not hasattr(v, "set_row_height"):
            return
        cur = getattr(v, "grid", None)
        dflt = 22
        if cur is not None:
            r = v.table.currentIndex().row()
            dflt = int(cur.heights.get(r, 22))
        val, ok = QInputDialog.getDouble(self, "行高", "行高（磅，0 恢复默认）：",
                                         dflt, 0, 200, 0)
        if ok:
            v.set_row_height(None if val <= 0 else val)
            self._sheet_sync()

    def _sheet_sync(self):
        v = self._viewer()
        if v is None or not hasattr(v, "pool") or v.pool is None or v.grid is None:
            for w in (self.sb_bold, self.sb_ital, self.sb_under):
                w.blockSignals(True)
                w.setChecked(False)
                w.blockSignals(False)
            return
        cells = v._sel_cells()
        if not cells:
            return
        xf = v.grid.xf_of(*cells[0])
        for w, fn in ((self.sb_bold, v.pool.is_bold),):
            w.blockSignals(True)
            w.setChecked(bool(fn(xf)))
            w.blockSignals(False)
        # 字号框跟随当前格
        try:
            size = v.pool.font_size(v.pool.font_id_of(xf))
            self.sheet_size.blockSignals(True)
            self.sheet_size.setCurrentText(f"{size:g}" if size else "")
            self.sheet_size.blockSignals(False)
        except Exception:
            pass

    # ---------- 代码 / 文本 工具条 ----------
    def _build_codebar(self):
        """代码编辑条：只在打开代码/文本文件时出现。"""
        cb = QToolBar("code")
        cb.setMovable(False)
        cb.setToolButtonStyle(Qt.ToolButtonTextOnly)
        cb.setStyleSheet(_SHEETBAR_QSS)
        self.addToolBarBreak()
        self.addToolBar(cb)
        self.codebar = cb

        def btn(text, slot, tip, width=None, checkable=False):
            w = QToolButton()
            w.setText(text)
            w.setToolTip(tip)
            w.setCheckable(checkable)
            if width:
                w.setFixedWidth(width)
            if checkable:
                w.toggled.connect(slot)
            else:
                w.clicked.connect(slot)
            cb.addWidget(w)
            return w

        def lab(t):
            l = QLabel(t)
            l.setStyleSheet("color:#8b93a3;padding:0 4px 0 8px;")
            cb.addWidget(l)
            return l

        self.btn_run_code = btn("▶ 编译运行", self._run_current_code,
                                "保存并编译运行当前代码 (F9)，结果实时显示在下方终端")
        cb.addSeparator()
        self.code_lang = lab("语言 —")
        self.code_enc = lab("UTF-8")
        cb.addSeparator()

        lab("编辑")
        btn("注释", lambda: self._code("toggle_comment"),
            "切换行注释 (Ctrl+/)")
        btn("缩进", lambda: self._code("_indent_lines", True), "Tab：缩进选中行 / 插入 4 空格")
        btn("反缩进", lambda: self._code("_indent_lines", False), "Shift+Tab：选中行左移 4 格")
        btn("复制行", lambda: self._code("duplicate_line"), "复制当前行到下一行 (Ctrl+D)")
        btn("删行", lambda: self._code("delete_line"), "删除当前行 (Ctrl+Shift+K)")
        btn("上移行", lambda: self._code("move_line", -1), "当前行上移 (Alt+↑)")
        btn("下移行", lambda: self._code("move_line", 1), "当前行下移 (Alt+↓)")
        cb.addSeparator()

        lab("跳转")
        self.code_goto = QLineEdit()
        self.code_goto.setPlaceholderText("行号")
        self.code_goto.setFixedWidth(56)
        self.code_goto.setAlignment(Qt.AlignCenter)
        self.code_goto.returnPressed.connect(self._code_goto)
        cb.addWidget(self.code_goto)
        btn("跳转", self._code_goto, "跳到指定行 (Ctrl+G)")
        self.code_wrap = btn("自动换行", self._code_wrap, "切换自动换行", checkable=True)
        act = QAction(self)
        act.setShortcut(QKeySequence("Ctrl+G"))
        act.triggered.connect(lambda: (self.code_goto.setFocus(), self.code_goto.selectAll()))
        self.addAction(act)
        cb.addSeparator()

        lab("替换")
        self.code_old = QLineEdit()
        self.code_old.setPlaceholderText("查找内容")
        self.code_old.setFixedWidth(104)
        self.code_old.returnPressed.connect(self._code_replace_one)
        cb.addWidget(self.code_old)
        self.code_new = QLineEdit()
        self.code_new.setPlaceholderText("替换为")
        self.code_new.setFixedWidth(104)
        self.code_new.returnPressed.connect(self._code_replace_one)
        cb.addWidget(self.code_new)
        btn("替换", self._code_replace_one, "替换当前选中的下一处匹配")
        btn("全部替换", self._code_replace_all, "替换全部匹配项")
        cb.addSeparator()

        btn("保存", self._save, "保存 (Ctrl+S)")
        sp = QWidget()
        sp.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Preferred)
        cb.addWidget(sp)
        hint = QLabel("可编辑 · 语法着色")
        hint.setStyleSheet("color:#5d6472;padding-right:10px;")
        cb.addWidget(hint)
        cb.setVisible(False)

    def _code(self, name, *args):
        v = self._viewer()
        fn = getattr(v, name, None) if v is not None else None
        if fn is None:
            return
        try:
            fn(*args)
        except Exception as e:
            self.st_info.setText(f"操作失败：{e}")

    def _code_goto(self):
        v = self._viewer()
        if v is None or not hasattr(v, "goto_line"):
            return
        try:
            n = int(self.code_goto.text().strip())
        except ValueError:
            return
        v.goto_line(n)
        self.code_goto.clear()
        self.st_info.setText(f"已跳到第 {n} 行")

    def _code_wrap(self, on):
        v = self._viewer()
        if v is not None and hasattr(v, "set_wrap"):
            v.set_wrap(bool(on))

    def _code_replace_one(self):
        v = self._viewer()
        if v is None or not hasattr(v, "replace_one"):
            return
        old, new = self.code_old.text(), self.code_new.text()
        if not old:
            return
        ok = v.replace_one(old, new)
        self.st_info.setText("已替换 1 处" if ok else "未找到更多匹配")

    def _code_replace_all(self):
        v = self._viewer()
        if v is None or not hasattr(v, "replace_all"):
            return
        old, new = self.code_old.text(), self.code_new.text()
        if not old:
            return
        n = v.replace_all(old, new)
        self.st_info.setText(f"已替换 {n} 处")

    def _code_sync(self):
        v = self._viewer()
        if v is None:
            return
        lang = getattr(v, "_lang", "") or ""
        self.code_lang.setText(f"语言 {lang}" if lang else "语言 纯文本")
        enc = getattr(v, "_encoding", "") or ""
        self.code_enc.setText(enc or "—")
        self.code_wrap.blockSignals(True)
        self.code_wrap.setChecked(bool(getattr(v, "_wrap_pref", False)))
        self.code_wrap.blockSignals(False)

    # ---------- 内置终端与编译运行 ----------
    def _build_term_dock(self):
        from PySide6.QtWidgets import QDockWidget
        from .runner import TerminalPanel
        self.term_panel = TerminalPanel()
        self.term_dock = QDockWidget("终端", self)
        self.term_dock.setAllowedAreas(Qt.BottomDockWidgetArea | Qt.TopDockWidgetArea)
        self.term_dock.setFeatures(QDockWidget.DockWidgetClosable | QDockWidget.DockWidgetMovable)
        self.term_dock.setWidget(self.term_panel)
        self.term_dock.hide()
        self.addDockWidget(Qt.BottomDockWidgetArea, self.term_dock)
        self.term_panel.btn_hide.clicked.connect(self.term_dock.hide)
        self._mingw_inst = None

    def _run_current_code(self):
        v = self._viewer()
        if v is None or getattr(v, "edit_kind", "") != "text":
            self.st_info.setText("请先打开代码文件（如 .cpp / .c / .py）再点编译运行")
            return
        self.term_dock.show()
        self.term_panel.show()
        try:
            res = self.term_panel.run_code(v)
        except Exception as e:
            self.term_panel.write("保存或启动失败：" + str(e))
            return
        if res == "no_compiler":
            ans = QMessageBox.question(
                self, "缺少 C++ 编译器",
                "当前电脑没有找到 g++ / clang++ 编译器。\n\n"
                "要现在自动下载并安装内置 C++ 编译工具链吗（zig c++，带完整 clang）？\n"
                "· 安装位置：D:\\APP\\ziglang_env\n"
                "· 走国内清华镜像下载约 102 MB，纯解压、无需管理员权限、不创建快捷方式\n"
                "· 安装完成后会自动继续编译运行你当前这份代码")
            if ans == QMessageBox.Yes:
                self._install_mingw_then_run()
        elif res == "ok":
            self.st_info.setText("代码已自动保存，正在编译运行（输出见下方终端）")

    def _install_mingw_then_run(self):
        if self._mingw_inst is not None and self._mingw_inst.isRunning():
            self.term_panel.write("C++ 工具链已在后台安装中，请稍候…")
            return
        from .runner import CppCompilerInstaller
        self.term_panel.write("正在准备安装 C++ 编译工具链（任务在后台执行，界面不会卡住）…")
        th = CppCompilerInstaller(self)
        th.log.connect(self.term_panel.write)
        th.done.connect(self._on_mingw_installed)
        self._mingw_inst = th
        th.start()

    def _on_mingw_installed(self, ok: bool, msg: str):
        if ok:
            self.term_panel.write("g++ 已就绪，开始重新编译当前文件…")
            v = self._viewer()
            if v is not None and getattr(v, "edit_kind", "") == "text":
                self.term_panel.run_code(v)
        else:
            QMessageBox.warning(self, "MinGW 安装失败", msg)

    # ---------- 批注面板 ----------
    def _note_target(self):
        v = self._viewer()
        if v is None or not hasattr(v, "comment_list"):
            return None
        ok = (v.__class__.__name__ == "PdfView") or (
            hasattr(v, "is_commentable") and v.is_commentable())
        return v if ok else None

    def _build_note_dock(self):
        from PySide6.QtWidgets import QDockWidget, QListWidget
        self.note_dock = QDockWidget("批注", self)
        self.note_dock.setAllowedAreas(Qt.LeftDockWidgetArea | Qt.RightDockWidgetArea)
        self.note_dock.setFeatures(QDockWidget.DockWidgetClosable | QDockWidget.DockWidgetMovable)
        w = QWidget()
        lay = QVBoxLayout(w)
        lay.setContentsMargins(8, 8, 8, 8)
        lay.setSpacing(6)
        row = QHBoxLayout()
        for label, fn, tip in (("＋ 添加", self._note_add, "新增批注"),
                               ("编辑", self._note_edit, "修改选中批注的内容"),
                               ("删除", self._note_delete, "删除选中批注")):
            b = QPushButton(label)
            b.setToolTip(tip)
            b.clicked.connect(fn)
            row.addWidget(b)
        lay.addLayout(row)
        self.note_list = QListWidget()
        self.note_list.itemDoubleClicked.connect(lambda _it: self._note_jump())
        lay.addWidget(self.note_list, 1)
        tip = QLabel("双击批注跳转到正文位置\nPDF / Word 批注实时写回原文件")
        tip.setStyleSheet("color:#8b95a7;font-size:11px;")
        lay.addWidget(tip)
        self.note_dock.setWidget(w)
        self.note_dock.hide()
        self.addDockWidget(Qt.RightDockWidgetArea, self.note_dock)

    def _toggle_note_panel(self):
        v = self._note_target()
        if v is None:
            return
        if self.note_dock.isVisible():
            self.note_dock.hide()
        else:
            self.note_dock.show()
            self._refresh_notes()

    def _refresh_notes(self):
        v = self._note_target()
        self.note_list.clear()
        if v is None:
            return
        try:
            items = v.comment_list()
        except Exception as e:
            self.st_info.setText(f"读取批注失败：{e}")
            return
        from PySide6.QtCore import Qt as _Qt
        from PySide6.QtWidgets import QListWidgetItem
        for it in items:
            if it["kind"] == "pdf":
                head = f"第 {it['page']} 页 · {it['author']}"
            else:
                head = f"段落：{(it.get('anchor') or '')[:26] or '（未定位段落）'}"
            body = (it.get("content") or "").strip().replace("\n", " ")
            w = QListWidgetItem(f"{head}\n{body[:80] or '（空批注）'}")
            w.setData(_Qt.UserRole, it)
            self.note_list.addItem(w)
        self.note_dock.setWindowTitle(f"批注（{len(items)} 条）")
        if not items:
            self.st_info.setText("暂无批注，点「＋ 添加」新增一条吧")

    def _note_add(self):
        v = self._note_target()
        if v is None:
            return
        if v.__class__.__name__ == "PdfView":
            from PySide6.QtWidgets import QInputDialog
            text, ok = QInputDialog.getMultiLineText(self, "新建 PDF 批注", "批注内容（确定后在页面上点击放置位置）：")
            if not ok or not text.strip():
                return
            self.note_dock.show()
            self._note_pending_text = text.strip()
            cv = v.canvas
            if getattr(self, "_note_bound_cv", None) is not cv:
                cv.notePlaced.connect(self._on_pdf_note_placed)
                self._note_bound_cv = cv
            cv.placing_note = True
            cv.setCursor(Qt.CrossCursor)
            self.st_info.setText("请点击 PDF 页面放置批注（Esc 取消放置）")
        else:
            self._docx_add_dialog(v)

    def _on_pdf_note_placed(self, page_idx, x_pt, y_pt):
        v = self._note_target()
        if v is None:
            return
        try:
            v.add_comment_at(page_idx, x_pt, y_pt, self._note_pending_text)
            self._refresh_notes()
            self.st_info.setText(f"已在第 {page_idx + 1} 页写入 PDF 批注并保存")
        except Exception as e:
            QMessageBox.warning(self, "批注失败", str(e))

    def _docx_add_dialog(self, v):
        from PySide6.QtWidgets import QDialog, QDialogButtonBox, QPlainTextEdit
        paras = v.comment_paragraphs()
        if not paras:
            QMessageBox.information(self, "无法批注", "文档里没有可锚定的非空段落。")
            return
        dlg = QDialog(self)
        dlg.setWindowTitle("新建 Word 批注")
        dlg.resize(480, 320)
        lay = QVBoxLayout(dlg)
        lay.addWidget(QLabel("批注锚定段落（批注会挂在该段文字上）："))
        cb = QComboBox()
        for idx, preview in paras:
            cb.addItem(f"第 {idx + 1} 段：{preview}", idx)
        lay.addWidget(cb)
        lay.addWidget(QLabel("批注内容："))
        te = QPlainTextEdit()
        lay.addWidget(te, 1)
        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.accepted.connect(dlg.accept)
        bb.rejected.connect(dlg.reject)
        lay.addWidget(bb)
        if dlg.exec() == QDialog.Accepted and te.toPlainText().strip():
            try:
                v.comment_add(cb.currentData(), te.toPlainText().strip())
                self._refresh_notes()
                self.st_info.setText("Word 批注已写入文档")
            except Exception as e:
                QMessageBox.warning(self, "批注失败", str(e))

    def _selected_note(self):
        it = self.note_list.currentItem()
        return it.data(Qt.UserRole) if it is not None else None

    def _note_edit(self):
        v = self._note_target()
        data = self._selected_note()
        if v is None or not data:
            self.st_info.setText("请先选中一条批注再点「编辑」")
            return
        from PySide6.QtWidgets import QInputDialog
        text, ok = QInputDialog.getMultiLineText(self, "编辑批注", "批注内容：", text=data.get("content", ""))
        if not ok or not text.strip():
            return
        try:
            if data["kind"] == "pdf":
                v.edit_comment(data["key"], text.strip())
            else:
                v.comment_edit(data["cid"], text.strip())
            self._refresh_notes()
            self.st_info.setText("批注已更新并保存")
        except Exception as e:
            QMessageBox.warning(self, "修改失败", str(e))

    def _note_delete(self):
        v = self._note_target()
        data = self._selected_note()
        if v is None or not data:
            self.st_info.setText("请先选中一条批注再点「删除」")
            return
        if QMessageBox.question(self, "删除批注", "确定删除这条批注吗？") != QMessageBox.Yes:
            return
        try:
            if data["kind"] == "pdf":
                v.delete_comment(data["key"])
            else:
                v.comment_delete(data["cid"])
            self._refresh_notes()
            self.st_info.setText("批注已删除")
        except Exception as e:
            QMessageBox.warning(self, "删除失败", str(e))

    def _note_jump(self):
        v = self._note_target()
        data = self._selected_note()
        if v is None or not data:
            return
        try:
            if data["kind"] == "pdf":
                v.jump_comment(data["page"], data["rect"])
                self.st_info.setText(f"已定位到第 {data['page']} 页批注")
            else:
                v.jump_comment(data["key"])
        except Exception as e:
            self.st_info.setText(f"定位失败：{e}")

    def _build_status(self):
        sb = self.statusBar()
        self.st_info = QLabel("就绪")
        self.st_perf = QLabel("")
        sb.addWidget(self.st_info, 1)
        sb.addPermanentWidget(self.st_perf)
        sb.setSizeGripEnabled(False)

    # ---------- 打开 ----------
    def _pick_file(self):
        path, _ = QFileDialog.getOpenFileName(self, "打开文件", "", OPEN_FILTER)
        if path:
            self.open_path(path)

    def _new_dialog(self):
        from .newdialog import NewDialog
        d = NewDialog(self)
        if d.exec() and d.created:
            self.open_path(d.created)

    def open_path(self, path: str):
        path = os.path.abspath(path)
        kind = kind_of(path)
        if kind is None:
            hint = unsupported_hint(path)
            QMessageBox.information(self, "暂不支持", hint or "这个格式还不支持。")
            return
        t0 = time.perf_counter()
        QGuiApplication.setOverrideCursor(Qt.WaitCursor)
        self.st_info.setText(f"正在打开 {os.path.basename(path)} …")
        QApplication.processEvents()
        try:
            viewer = self._make_viewer(kind)
            viewer.open(path)
        except Exception as e:
            QGuiApplication.restoreOverrideCursor()
            QMessageBox.warning(self, "打不开", f"{os.path.basename(path)}\n\n{e}")
            return
        finally:
            QGuiApplication.restoreOverrideCursor()
        dt = (time.perf_counter() - t0) * 1000
        name = os.path.basename(path)
        idx = self.tabs.addTab(viewer, name)
        self.tabs.setTabToolTip(idx, f"{path}\n{human_size(os.path.getsize(path))}")
        viewer.pageChanged.connect(self._on_page_changed)
        viewer.renderCost.connect(self._on_render_cost)
        if hasattr(viewer, "modified"):
            viewer.modified.connect(lambda: self._set_modified(True))
        if hasattr(viewer, "selectionChanged"):
            viewer.selectionChanged.connect(self._sync_fmt)
        if hasattr(viewer, "message"):
            viewer.message.connect(lambda m: self.st_info.setText(m))
        self.tabs.setCurrentIndex(idx)
        self.st_info.setText(
            f"{KIND_NAME.get(kind, kind)} · {human_size(os.path.getsize(path))} · "
            f"打开耗时 {dt:.0f} ms")
        self._on_page_changed(viewer.current_page(), viewer.page_count())
        self._update_mem()
        # 用过哪种格式，就在后台把另外几种引擎补热，下一次打开免 import 等待
        others = {"pdf": "pymupdf", "slide": "pptx", "doc": "docx",
                  "sheet": "lxml.etree", "image": "PySide6.QtSvg"}
        others.pop(kind, None)
        QTimer.singleShot(900, lambda: self._preload(tuple(others.values())))

    def _make_viewer(self, kind: str):
        if kind == "pdf":
            from .pdfview import PdfView
            return PdfView()
        if kind == "sheet":
            from .sheetview import SheetView
            return SheetView()
        if kind == "doc":
            from .docview import DocView
            return DocView()
        if kind == "image":
            from .imageview import ImageView
            return ImageView()
        if kind == "text":
            from .textview import TextView
            return TextView()
        from .slideview import SlideView
        return SlideView()

    def _close_tab(self, idx: int):
        w = self.tabs.widget(idx)
        if w is self.welcome:
            return
        if hasattr(w, "src") and getattr(w, "src", None) is not None:
            try:
                w.src.stop()
            except Exception:
                pass
        self.tabs.removeTab(idx)
        w.deleteLater()
        if self.tabs.count() == 1:
            self.page_total.setText("/ 0")
            self.st_info.setText("就绪")

    # ---------- 当前视图 ----------
    def _viewer(self):
        w = self.tabs.currentWidget()
        return w if w is not self.welcome else None

    def _current_changed(self, _i):
        if not hasattr(self, "page_box"):
            return
        v = self._viewer()
        if v is None:
            self.page_box.setText("")
            self.page_total.setText("/ 0")
            self.search.clear()
            if hasattr(self, "act_show"):
                self.act_show.setVisible(False)
            if hasattr(self, "act_note"):
                self.act_note.setVisible(False)
            if hasattr(self, "act_run"):
                self.act_run.setVisible(False)
            return
        self._on_page_changed(v.current_page(), v.page_count())
        editable = bool(getattr(v, "can_edit", False)) and v.__class__.__name__ == "SlideView"
        self.editbar.setVisible(editable)
        is_sheet = getattr(v, "edit_kind", "") == "sheet"
        self.sheetbar.setVisible(is_sheet)
        self.sheetbar2.setVisible(is_sheet)
        if is_sheet:
            self._sheet_sync()
        is_text = getattr(v, "edit_kind", "") == "text"
        self.codebar.setVisible(is_text)
        if is_text:
            self._code_sync()
        run_ok = bool(is_text and os.path.splitext(getattr(v, "path", "") or "")[1].lower()
                      in (".c", ".cpp", ".cc", ".cxx", ".c++", ".py", ".js", ".go"))
        self.act_run.setVisible(run_ok)
        if not is_text and getattr(self, "term_dock", None) is not None and not self.term_panel.is_running():
            self.term_dock.hide()
        if editable:
            self._sync_fmt()
        else:
            for w in (self.b_bold, self.b_ital, self.b_under):
                w.blockSignals(True)
                w.setChecked(False)
                w.blockSignals(False)
        self._set_modified(bool(getattr(v, "modified_flag", False)))
        self.act_edit.setVisible(hasattr(v, "toggle_edit"))
        self.act_edit.setText("完成" if getattr(v, "_editing", False) else "编辑")
        has_pages = v.page_count() > 0
        self.page_box.setEnabled(has_pages)
        self.act_prev.setEnabled(has_pages)
        self.act_next.setEnabled(has_pages)
        if hasattr(self, "act_show"):
            self.act_show.setVisible(
                has_pages and v.__class__.__name__ == "SlideView")
        note_ok = hasattr(v, "comment_list") and (
            v.__class__.__name__ == "PdfView" or
            (hasattr(v, "is_commentable") and v.is_commentable()))
        self.act_note.setVisible(bool(note_ok))
        if not note_ok and getattr(self, "note_dock", None) is not None:
            self.note_dock.hide()

    def _on_page_changed(self, page: int, total: int):
        self.page_box.setText(str(page) if total else "")
        self.page_total.setText(f"/ {total:,}" if total else "/ —")

    def _on_render_cost(self, ms: float):
        self.st_perf.setText(f"单页渲染 {ms:.1f} ms")

    def _do(self, name: str):
        v = self._viewer()
        if v is not None:
            getattr(v, name, lambda: None)()

    def _start_slideshow(self, from_start: bool = True):
        if self._show_win is not None:
            try:
                if self._show_win.isVisible():
                    self._show_win.raise_()
                    self._show_win.activateWindow()
                    return
            except RuntimeError:
                self._show_win = None
        v = self._viewer()
        if v is None or v.__class__.__name__ != "SlideView" or not v.canvas.slides:
            return
        try:
            v.canvas._commit_editor()
        except Exception:
            pass
        start_idx = 0 if from_start else v.canvas.idx
        from .slideshow import SlideshowWindow
        win = SlideshowWindow(v.canvas.prs, v.canvas.slides, start_idx)
        win.closed.connect(lambda idx, view=v: self._on_show_closed(idx, view))
        self._show_win = win
        win.start()

    def _on_show_closed(self, idx: int, view):
        self._show_win = None
        try:
            if view.canvas.slides:
                view.goto_page(idx + 1)
        except Exception:
            pass

    def _nav(self, d: int):
        v = self._viewer()
        if v is None or v.page_count() == 0:
            return
        v.goto_page(v.current_page() + d)

    def _goto_typed(self):
        v = self._viewer()
        if v is None:
            return
        try:
            n = int(self.page_box.text().strip())
        except ValueError:
            return
        v.goto_page(n)

    def _focus_search(self):
        self.search.setFocus()
        self.search.selectAll()

    def _do_search(self):
        v = self._viewer()
        needle = self.search.text().strip()
        if v is None or not needle:
            return
        self.st_info.setText(f"正在搜索「{needle}」…")
        v.search(needle, lambda p, n: None,
                 lambda total: self.st_info.setText(
                     f"「{needle}」命中 {total} 处" if total else f"没有找到「{needle}」"))

    def _update_mem(self):
        cur, peak = mem_mb()
        self.mem_label.setText(f"内存 {cur:.0f} MB")

    # ---------- 拖放 ----------
    def dragEnterEvent(self, ev):
        if ev.mimeData().hasUrls():
            ev.acceptProposedAction()

    def dropEvent(self, ev):
        for u in ev.mimeData().urls():
            p = u.toLocalFile()
            if p and os.path.isfile(p):
                self.open_path(p)
        ev.acceptProposedAction()
