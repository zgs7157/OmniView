"""内置终端与编译运行：支持 C/C++ (g++/clang++)、Python、Node.js、Go。

不经过 cmd / bat：直接用 QProcess 启动编译器与程序，合并捕获 stdout/stderr，
底部输入框可把 stdin 发给正在运行的程序。找不到 g++ 时可后台自动下载
便携版 MinGW-w64 解压到 D:\\APP\\mingw64（纯解压、无快捷方式、无需管理员）。
"""
from __future__ import annotations

import html
import os
import shutil
import sys
import tempfile
import time
import urllib.request
import zipfile

from PySide6.QtCore import QProcess, QThread, QTimer, Qt, Signal
from PySide6.QtGui import QFont
from PySide6.QtWidgets import (QHBoxLayout, QLabel, QLineEdit, QPlainTextEdit,
                              QPushButton, QVBoxLayout, QWidget)

CPP_EXTS = {".cpp", ".cc", ".cxx", ".c++", ".c"}
RUN_EXTS = CPP_EXTS | {".py", ".js", ".go"}

WINLIBS_URL = (
    "https://github.com/brechtsanders/winlibs_mingw/releases/download/"
    "16.2.0posix-23.1.3-14.0.0-ucrt-r3/"
    "winlibs-x86_64-posix-seh-gcc-16.2.0-mingw-w64ucrt-14.0.0-r3.zip"
)
MINGW_ROOT = r"D:\APP\mingw64"
MINGW_GPP = os.path.join(MINGW_ROOT, "bin", "g++.exe")


ZIG_EXE = r"D:\APP\ziglang_env\ziglang\zig.exe"


def find_cpp_toolchain() -> tuple[list[str], str] | None:
    """返回 (编译前缀命令, 标签)。优先系统 g++/clang++，其次本机便携 MinGW，最后内置 zig c++。"""
    g = shutil.which("g++")
    if g and os.path.isfile(g):
        return [g], "g++"
    cl = shutil.which("clang++")
    if cl and os.path.isfile(cl):
        return [cl], "clang++"
    for cand in (MINGW_GPP, r"C:\msys64\mingw64\bin\g++.exe",
                 r"C:\msys64\ucrt64\bin\g++.exe", r"C:\mingw64\bin\g++.exe"):
        if os.path.isfile(cand):
            return [cand], "g++"
    zp = shutil.which("zig")
    if zp and os.path.isfile(zp):
        return [zp, "c++"], "zig c++"
    if os.path.isfile(ZIG_EXE):
        return [ZIG_EXE, "c++"], "zig c++"
    return None


def find_cpp_compiler() -> str | None:
    for name in ("g++", "clang++", "c++"):
        p = shutil.which(name)
        if p and os.path.isfile(p):
            return p
    candidates = [
        MINGW_GPP,
        r"D:\APP\mingw64\bin\clang++.exe",
        r"C:\msys64\mingw64\bin\g++.exe",
        r"C:\msys64\ucrt64\bin\g++.exe",
        r"C:\mingw64\bin\g++.exe",
        r"C:\MinGW\bin\g++.exe",
        r"D:\APP\msys64\mingw64\bin\g++.exe",
        r"D:\APP\msys64\ucrt64\bin\g++.exe",
    ]
    for c in candidates:
        if os.path.isfile(c):
            return c
    return None


def _find_python() -> list[str]:
    for name in ("python", "python3"):
        p = shutil.which(name)
        if p and "WindowsApps" not in p and os.path.isfile(p):
            return [p]
    py = shutil.which("py")
    if py:
        return [py, "-3"]
    for cand in (r"C:\Python314\python.exe", r"C:\Python312\python.exe",
                 r"C:\Python311\python.exe"):
        if os.path.isfile(cand):
            return [cand]
    return []


def decode_chunk(raw: bytes) -> str:
    try:
        return raw.decode("utf-8")
    except UnicodeDecodeError:
        return raw.decode("gbk", "replace")


class CppCompilerInstaller(QThread):
    """自动下载解压 C++ 编译工具链到 D:\\APP\\ziglang_env（清华 PyPI 镜像，纯解压无快捷方式）。"""
    log = Signal(str)
    done = Signal(bool, str)

    def run(self):
        import re
        from urllib.parse import urljoin
        zip_path = r"D:\APP\zig_pkg_tmp.whl"
        try:
            os.makedirs("D:/APP", exist_ok=True)
            index_url = "https://pypi.tuna.tsinghua.edu.cn/simple/ziglang/"
            self.log.emit("正在从清华 PyPI 镜像获取 C++ 编译工具包信息（ziglang，约 102 MB）…")
            html_txt = urllib.request.urlopen(index_url, timeout=20).read().decode("utf-8", "ignore")
            m = re.findall(r'href="([^"]*ziglang-[^"]*py3-none-win_amd64\.whl[^"]*)"', html_txt)
            if not m:
                raise RuntimeError("镜像页未找到 Windows 64 位 wheel 包")
            wheel_url = urljoin(index_url, m[-1]).split("#")[0]
            opener_direct = urllib.request.build_opener(urllib.request.ProxyHandler({}))
            self.log.emit(f"开始下载：{wheel_url.split('/')[-1]}")
            req = urllib.request.Request(wheel_url, headers={"User-Agent": "pip/25"})
            with opener_direct.open(req, timeout=40) as resp, open(zip_path, "wb") as fh:
                total = int(resp.headers.get("Content-Length") or 102000000)
                got, next_pct = 0, 10
                while True:
                    chunk = resp.read(512 * 1024)
                    if not chunk:
                        break
                    fh.write(chunk)
                    got += len(chunk)
                    pct = int(got * 100 / max(1, total))
                    if pct >= next_pct:
                        next_pct = pct + 10
                        self.log.emit(f"下载进度 {min(100, pct)}%（{got // 1048576} MB / {total // 1048576} MB）")
            self.log.emit("下载完成，正在解压到 D:/APP/ziglang_env …")
            dest = "D:/APP/ziglang_env"
            with zipfile.ZipFile(zip_path) as z:
                z.extractall(dest)
            try:
                os.remove(zip_path)
            except OSError:
                pass
            if not os.path.isfile(ZIG_EXE):
                raise RuntimeError("解压后未找到 zig.exe")
            self.log.emit("C++ 编译工具链安装完成：" + ZIG_EXE)
            self.done.emit(True, ZIG_EXE)
        except Exception as e:
            try:
                if os.path.exists(zip_path):
                    os.remove(zip_path)
            except OSError:
                pass
            self.log.emit("安装失败：" + str(e))
            self.done.emit(False, str(e))


class TerminalPanel(QWidget):
    """底部内置终端：显示编译/运行命令与实时输出，可交互输入 stdin。"""

    def __init__(self, parent=None):
        super().__init__(parent)
        self._proc: QProcess | None = None
        self._buf = bytearray()
        self._ptimer = QTimer(self)
        self._ptimer.setSingleShot(True)
        self._ptimer.timeout.connect(self._flush_partial)
        self._phase = ""
        self._t0 = 0.0
        self._after_compile: list[str] | None = None
        self._run_cwd = ""

        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(0)

        bar = QWidget()
        bar.setStyleSheet("background:#171a22;border-top:1px solid #262b36;")
        bh = QHBoxLayout(bar)
        bh.setContentsMargins(10, 4, 8, 4)
        title = QLabel("终端  ·  编译运行输出")
        title.setStyleSheet("color:#9fb0c9;font-weight:bold;font-size:12px;border:none;")
        bh.addWidget(title)
        self.lbl_state = QLabel("")
        self.lbl_state.setStyleSheet("color:#7f8a9e;font-size:11px;border:none;")
        bh.addWidget(self.lbl_state)
        bh.addStretch(1)
        for text, fn, tip in (("清空", self.clear, "清空终端内容"),
                              ("停止", self.stop, "终止正在编译/运行的进程")):
            b = QPushButton(text)
            b.setToolTip(tip)
            b.clicked.connect(fn)
            b.setStyleSheet("padding:2px 10px;font-size:11px;")
            bh.addWidget(b)
        self.btn_hide = QPushButton("收起")
        self.btn_hide.setStyleSheet("padding:2px 10px;font-size:11px;")
        bh.addWidget(self.btn_hide)
        lay.addWidget(bar)

        self.out = QPlainTextEdit()
        self.out.setReadOnly(True)
        self.out.setMaximumBlockCount(8000)
        self.out.setFont(QFont("Consolas", 10))
        self.out.setStyleSheet(
            "QPlainTextEdit{background:#0c0e13;color:#d6e0f0;border:none;"
            "border-top:1px solid #1d222c;padding:6px 10px;}"
            "QScrollBar:vertical{background:#12151c;width:10px;}"
            "QScrollBar::handle:vertical{background:#2c3342;border-radius:4px;}")
        lay.addWidget(self.out, 1)

        inbar = QWidget()
        inbar.setStyleSheet("background:#12151c;border-top:1px solid #222834;")
        ih = QHBoxLayout(inbar)
        ih.setContentsMargins(10, 4, 10, 5)
        tag = QLabel("stdin >")
        tag.setStyleSheet("color:#34d399;font-family:Consolas;font-size:12px;")
        ih.addWidget(tag)
        self.stdin_box = QLineEdit()
        self.stdin_box.setPlaceholderText(
            "程序等待输入时（如 cin / input()），在这里打字并按回车发送…")
        self.stdin_box.setStyleSheet(
            "QLineEdit{background:#0c0e13;color:#e5edf8;border:1px solid #2a3140;"
            "border-radius:4px;padding:4px 8px;font-family:Consolas;}")
        self.stdin_box.returnPressed.connect(self.send_stdin)
        ih.addWidget(self.stdin_box, 1)
        lay.addWidget(inbar)

    # ---------- 输出 ----------
    def _insert(self, text: str):
        from PySide6.QtGui import QTextCursor
        c = self.out.textCursor()
        c.movePosition(QTextCursor.End)
        c.insertText(text)
        self.out.setTextCursor(c)
        self.out.ensureCursorVisible()

    def write(self, text: str):
        text = text.rstrip("\r\n")
        self._insert(text + "\n")

    def clear(self):
        self.out.clear()
        self._buf.clear()

    def _flush_buf(self):
        wrote = False
        while True:
            nl = self._buf.find(b"\n")
            if nl < 0:
                break
            line = bytes(self._buf[:nl]).rstrip(b"\r")
            del self._buf[:nl + 1]
            self._insert(decode_chunk(line) + "\n")
            wrote = True
        if self._buf:
            # 无换行的提示（如 cin / input() 前的输出）80ms 内联刷出，实时可见
            self._ptimer.start(80)

    def _flush_partial(self):
        if self._buf:
            part = decode_chunk(bytes(self._buf))
            self._buf.clear()
            self._insert(part)

    def _read_output(self):
        if self._proc is None:
            return
        data = bytes(self._proc.readAllStandardOutput())
        if data:
            self._buf.extend(data)
            self._flush_buf()

    # ---------- 进程控制 ----------
    def _start(self, args: list[str], cwd: str, phase: str, after: list[str] | None = None):
        self.stop(silent=True)
        p = QProcess(self)
        p.setProcessChannelMode(QProcess.MergedChannels)
        p.setWorkingDirectory(cwd)
        p.setProgram(args[0])
        p.setArguments(args[1:])
        p.readyReadStandardOutput.connect(self._read_output)
        p.finished.connect(self._on_finished)
        p.errorOccurred.connect(self._on_error)
        self._proc = p
        self._phase = phase
        self._after_compile = after
        self._run_cwd = cwd
        self._t0 = time.monotonic()
        self.lbl_state.setText("编译中…" if phase == "compile" else "运行中…")
        self.write(f"\n$ {' '.join(args)}")
        p.start()

    def stop(self, silent: bool = False):
        p = self._proc
        self._proc = None
        if p is not None:
            try:
                p.kill()
                p.waitForFinished(800)
            except Exception:
                pass
            p.deleteLater()
        if not silent:
            self._flush_buf()
            self._flush_partial()
            self.write("[已手动停止]")
            self.lbl_state.setText("已停止")

    def _on_error(self, err):
        self.write(f"[启动进程失败] {self._proc.errorString() if self._proc else err}")
        self._proc = None
        self.lbl_state.setText("启动失败")

    def _on_finished(self, code: int, _status):
        p = self._proc
        self._proc = None
        self._read_rest(p)
        if p is not None:
            p.deleteLater()
        dt_ms = (time.monotonic() - self._t0) * 1000
        if self._phase == "compile":
            if code == 0 and self._after_compile:
                self.write(f"[编译成功 · {dt_ms:.0f} ms] 开始运行：")
                self._start(self._after_compile, self._run_cwd, "run")
            else:
                self.write(f"[编译失败 · 退出码 {code}] 请检查上方报错信息")
                self.lbl_state.setText("编译失败")
        else:
            self.write(f"\n[程序结束 · 退出码 {code} · 用时 {dt_ms / 1000:.2f} 秒]")
            self.lbl_state.setText("运行结束")

    def _read_rest(self, p: QProcess | None):
        if p is not None:
            data = bytes(p.readAllStandardOutput())
            if data:
                self._buf.extend(data)
            self._flush_buf()
            self._flush_partial()

    def is_running(self) -> bool:
        return self._proc is not None

    def send_stdin(self):
        if self._proc is None:
            return
        txt = self.stdin_box.text()
        self._proc.write((txt + "\n").encode("utf-8"))
        self.write(f"stdin> {txt}")
        self.stdin_box.clear()

    # ---------- 编译并运行 ----------
    def run_code(self, v) -> str:
        """返回 'ok' / 'no_compiler' / 'unsupported'。"""
        path = v.path
        ext = os.path.splitext(path)[1].lower()
        if ext not in RUN_EXTS:
            self.show_panel()
            self.write(f"当前文件类型 {ext or '(无后缀)'} 暂不支持一键编译运行；"
                       "支持 C/C++ (.c/.cpp/.cc/.cxx)、Python (.py)、Node (.js)、Go (.go)。")
            return "unsupported"

        # 编译前先把编辑器里的内容写回磁盘
        v.save()
        cwd = os.path.dirname(os.path.abspath(path))
        self.show_panel()

        if ext in CPP_EXTS:
            tc = find_cpp_toolchain()
            if not tc:
                return "no_compiler"
            prefix, label = tc
            build_dir = os.path.join(tempfile.gettempdir(), "OmniViewBuild",
                                     f"{abs(hash(os.path.abspath(path))) % 999999}")
            os.makedirs(build_dir, exist_ok=True)
            stem = os.path.splitext(os.path.basename(path))[0] or "main"
            out_exe = os.path.join(build_dir, stem + ".exe")
            args = prefix + [path, "-o", out_exe, "-std=c++17", "-O2"]
            if label == "g++":
                args += ["-finput-charset=UTF-8", "-static"]
            if "zig" in label:
                self.write("[编译器] 使用内置工具链 zig c++（首次编译若未预热缓存会稍慢，之后约 1–3 秒）")
            self._start(args, cwd, "compile", after=[out_exe])
        elif ext == ".py":
            py = _find_python()
            if not py:
                self.write("未找到 Python 解释器，无法运行。")
                return "unsupported"
            self._start(py + ["-u", path], cwd, "run")
        elif ext == ".js":
            node = shutil.which("node")
            if not node:
                self.write("未找到 Node.js（node），无法运行。")
                return "unsupported"
            self._start([node, path], cwd, "run")
        else:
            go = shutil.which("go")
            if not go:
                self.write("未找到 Go（go），无法运行。")
                return "unsupported"
            self._start([go, "run", path], cwd, "run")
        return "ok"

    def show_panel(self):
        self.show()
