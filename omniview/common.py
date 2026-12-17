"""公共工具：进程内存、类型分派、格式化。"""
from __future__ import annotations

import ctypes
import ctypes.wintypes as wt
import os

KINDS = {
    ".pdf": "pdf",
    ".xlsx": "sheet", ".xlsm": "sheet", ".csv": "sheet", ".tsv": "sheet",
    ".docx": "doc", ".docm": "doc", ".txt": "doc", ".md": "doc", ".markdown": "doc",
    ".pptx": "slide", ".pptm": "slide",
}

KIND_NAME = {"pdf": "PDF 文档", "sheet": "表格", "doc": "文档", "slide": "演示文稿"}

OPEN_FILTER = (
    "所有支持的文件 (*.pdf *.xlsx *.xlsm *.csv *.tsv *.docx *.docm *.pptx *.pptm *.txt *.md);;"
    "PDF (*.pdf);;表格 (*.xlsx *.xlsm *.csv *.tsv);;"
    "文档 (*.docx *.docm *.txt *.md);;演示文稿 (*.pptx *.pptm);;所有文件 (*.*)"
)

_UNSUPPORTED = {".doc": "旧版 .doc 请在 Word 中另存为 .docx", ".xls": "旧版 .xls 请另存为 .xlsx",
                ".ppt": "旧版 .ppt 请另存为 .pptx"}


class _PMC(ctypes.Structure):
    _fields_ = [("cb", wt.DWORD), ("PageFaultCount", wt.DWORD),
                ("PeakWorkingSetSize", ctypes.c_size_t), ("WorkingSetSize", ctypes.c_size_t),
                ("QuotaPeakPagedPoolUsage", ctypes.c_size_t), ("QuotaPagedPoolUsage", ctypes.c_size_t),
                ("QuotaPeakNonPagedPoolUsage", ctypes.c_size_t),
                ("QuotaNonPagedPoolUsage", ctypes.c_size_t),
                ("PagefileUsage", ctypes.c_size_t), ("PeakPagefileUsage", ctypes.c_size_t)]


def kind_of(path: str) -> str | None:
    return KINDS.get(os.path.splitext(path)[1].lower())


def unsupported_hint(path: str) -> str | None:
    return _UNSUPPORTED.get(os.path.splitext(path)[1].lower())


def human_size(n: float) -> str:
    for unit in ("B", "KB", "MB", "GB"):
        if n < 1024 or unit == "GB":
            return f"{n:.0f} {unit}" if unit == "B" else f"{n:.1f} {unit}"
        n /= 1024
    return f"{n:.1f} GB"


_k32 = ctypes.WinDLL("kernel32", use_last_error=True)
try:
    _get_mem = _k32.K32GetProcessMemoryInfo
except AttributeError:                                   # 老系统回落 psapi
    _get_mem = ctypes.WinDLL("psapi", use_last_error=True).GetProcessMemoryInfo
_get_mem.argtypes = [wt.HANDLE, ctypes.POINTER(_PMC), wt.DWORD]
_get_mem.restype = wt.BOOL
_get_proc = _k32.GetCurrentProcess
_get_proc.restype = wt.HANDLE


def mem_mb() -> tuple[float, float]:
    """返回 (当前工作集 MB, 峰值工作集 MB)。"""
    c = _PMC()
    c.cb = ctypes.sizeof(c)
    try:
        if not _get_mem(_get_proc(), ctypes.byref(c), c.cb):
            return 0.0, 0.0
        return c.WorkingSetSize / 1048576, c.PeakWorkingSetSize / 1048576
    except Exception:
        return 0.0, 0.0


def column_letter(i: int) -> str:
    """0 -> A, 26 -> AA"""
    s = ""
    i += 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s
