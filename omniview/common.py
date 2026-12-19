"""公共工具：进程内存、类型分派、格式化。"""
from __future__ import annotations

import ctypes
import ctypes.wintypes as wt
import os

KINDS = {
    ".pdf": "pdf",
    ".xlsx": "sheet", ".xlsm": "sheet", ".csv": "sheet", ".tsv": "sheet",
    ".docx": "doc", ".docm": "doc", ".txt": "doc", ".md": "doc", ".markdown": "doc",
    ".rtf": "doc", ".html": "doc", ".htm": "doc", ".xhtml": "doc",
    ".odt": "doc", ".odp": "doc", ".odg": "doc", ".ods": "doc",
    ".fodt": "doc", ".fodp": "doc", ".fodg": "doc", ".fods": "doc",
    ".epub": "doc",
    ".pptx": "slide", ".pptm": "slide",
    # 图片
    ".png": "image", ".jpg": "image", ".jpeg": "image", ".jpe": "image", ".jfif": "image",
    ".bmp": "image", ".gif": "image", ".webp": "image", ".ico": "image", ".cur": "image",
    ".tif": "image", ".tiff": "image", ".svg": "image", ".svgz": "image",
    ".tga": "image", ".ppm": "image", ".pgm": "image", ".pbm": "image", ".icns": "image", ".xpm": "image",
    # 文本 / 代码 / 配置 / 日志
    ".json": "text", ".jsonc": "text", ".json5": "text", ".ndjson": "text", ".jsonl": "text",
    ".ipynb": "text", ".geojson": "text", ".webmanifest": "text", ".avsc": "text",
    ".xml": "text", ".xaml": "text", ".xsl": "text", ".xslt": "text", ".xsd": "text",
    ".plist": "text", ".csproj": "text", ".vbproj": "text", ".fsproj": "text",
    ".vcxproj": "text", ".props": "text", ".targets": "text", ".xhtml": "text",
    ".yaml": "text", ".yml": "text", ".toml": "text", ".ini": "text", ".cfg": "text",
    ".conf": "text", ".cnf": "text", ".properties": "text", ".reg": "text", ".inf": "text",
    ".log": "text", ".out": "text", ".env": "text", ".htaccess": "text",
    ".py": "text", ".pyw": "text", ".pyi": "text", ".pyx": "text", ".pxd": "text",
    ".js": "text", ".mjs": "text", ".cjs": "text", ".ts": "text",
    ".jsx": "text", ".tsx": "text", ".vue": "text", ".svelte": "text",
    ".css": "text", ".scss": "text", ".sass": "text", ".less": "text", ".styl": "text",
    ".c": "text", ".h": "text", ".cpp": "text", ".hpp": "text", ".cc": "text", ".cxx": "text",
    ".hh": "text", ".hxx": "text", ".inl": "text", ".ipp": "text", ".tpp": "text",
    ".cu": "text", ".cuh": "text", ".cs": "text", ".csx": "text", ".vb": "text",
    ".java": "text", ".kt": "text", ".kts": "text", ".scala": "text", ".sc": "text",
    ".groovy": "text", ".gradle": "text", ".go": "text", ".rs": "text", ".rb": "text",
    ".rake": "text", ".gemspec": "text", ".php": "text", ".phtml": "text",
    ".lua": "text", ".swift": "text", ".dart": "text", ".r": "text", ".rmd": "text",
    ".m": "text", ".mm": "text", ".pl": "text", ".pm": "text", ".jl": "text",
    ".hs": "text", ".lhs": "text", ".ml": "text", ".mli": "text", ".erl": "text", ".hrl": "text",
    ".ex": "text", ".exs": "text", ".clj": "text", ".cljs": "text", ".edn": "text",
    ".fs": "text", ".fsx": "text", ".zig": "text", ".nim": "text", ".sol": "text",
    ".asm": "text", ".s": "text", ".nasm": "text",
    ".sh": "text", ".bash": "text", ".zsh": "text", ".fish": "text", ".ksh": "text",
    ".csh": "text", ".bat": "text", ".cmd": "text", ".vbs": "text", ".vbe": "text",
    ".wsf": "text", ".ps1": "text", ".psm1": "text", ".psd1": "text", ".sql": "text",
    ".cmake": "text", ".mk": "text", ".mak": "text", ".make": "text",
    ".dockerfile": "text", ".proto": "text", ".thrift": "text",
    ".graphql": "text", ".gql": "text",
    ".srt": "text", ".vtt": "text", ".ass": "text", ".ssa": "text", ".nfo": "text",
    ".diff": "text", ".patch": "text", ".tex": "text", ".latex": "text",
    ".bib": "text", ".sty": "text", ".cls": "text", ".rst": "text", ".adoc": "text",
    ".asciidoc": "text", ".org": "text", ".textile": "text", ".tex2": "text",
}
# 没有扩展名的常见文本文件（按文件名识别）
_TEXT_NAMES = {"makefile", "gnumakefile", "cmakelists.txt", "dockerfile", "containerfile",
               "jenkinsfile", "vagrantfile", "gemfile", "rakefile", "brewfile", "procfile",
               "license", "licence", "readme", "changelog", "authors", "notice", "copying",
               ".env", ".env.local", ".env.example", ".gitignore", ".gitattributes",
               ".editorconfig", ".dockerignore", ".gitconfig", ".npmrc", ".npmignore",
               ".prettierrc", ".prettierignore", ".eslintrc", ".eslintignore", ".babelrc",
               ".flake8", ".pylintrc", ".htaccess", ".bashrc", ".zshrc", ".profile",
               ".vimrc", ".tmux.conf"}

KIND_NAME = {"pdf": "PDF 文档", "sheet": "表格", "doc": "文档", "slide": "演示文稿",
             "image": "图片", "text": "代码 / 文本"}

OPEN_FILTER = (
    "所有支持的文件 ("
    "*.pdf *.xlsx *.xlsm *.csv *.tsv *.docx *.docm *.pptx *.pptm "
    "*.txt *.md *.rtf *.html *.htm *.odt *.ods *.odp *.epub "
    "*.png *.jpg *.jpeg *.gif *.bmp *.webp *.svg *.ico *.tif *.tiff "
    "*.json *.xml *.yaml *.yml *.toml *.ini *.log *.py *.pyi *.js *.ts *.jsx *.tsx *.css *.scss "
    "*.c *.h *.cpp *.hpp *.cc *.cxx *.cs *.java *.kt *.go *.rs *.rb *.php *.lua *.swift *.dart "
    "*.sh *.bat *.cmd *.ps1 *.sql *.asm *.zig *.nim *.jl *.hs *.ml *.erl *.ex *.clj *.sol *.vue "
    "*.proto *.graphql *.cmake *.mk *.diff *.patch *.tex *.bib *.ipynb);;"
    "PDF (*.pdf);;"
    "表格 (*.xlsx *.xlsm *.csv *.tsv);;"
    "文档 (*.docx *.docm *.txt *.md *.rtf *.html *.htm *.odt *.ods *.odp *.epub);;"
    "演示文稿 (*.pptx *.pptm);;"
    "图片 (*.png *.jpg *.jpeg *.gif *.bmp *.webp *.svg *.ico *.tif *.tiff);;"
    "代码/文本 (*.py *.pyi *.js *.ts *.jsx *.tsx *.css *.scss *.c *.h *.cpp *.hpp *.cc *.cxx "
    "*.cs *.java *.kt *.go *.rs *.rb *.php *.lua *.swift *.dart *.sh *.bat *.ps1 *.sql *.asm "
    "*.zig *.hs *.jl *.vue *.json *.xml *.yaml *.yml *.toml *.ini *.log *.md *.txt);;"
    "所有文件 (*.*)"
)

_UNSUPPORTED = {".doc": "旧版 .doc 请在 Word 中另存为 .docx（或用「另存为」选 .docx）",
                ".xls": "旧版 .xls 请另存为 .xlsx",
                ".ppt": "旧版 .ppt 请另存为 .pptx",
                ".wps": "旧版 WPS 文字格式，请另存为 .docx 或 .odt",
                ".et": "旧版 WPS 表格格式，请另存为 .xlsx 或 .ods",
                ".dps": "旧版 WPS 演示格式，请另存为 .pptx 或 .odp",
                ".pages": "苹果 Pages 格式，请导出为 .docx 或 PDF",
                ".numbers": "苹果 Numbers 格式，请导出为 .xlsx 或 PDF",
                ".key": "苹果 Keynote 格式，请导出为 .pptx 或 PDF",
                ".heic": "HEIC 图片请先转成 JPG / PNG",
                ".psd": "PSD 请先导出为 PNG / JPG",
                ".xlsb": "二进制工作簿 .xlsb 请另存为 .xlsx"}


class _PMC(ctypes.Structure):
    _fields_ = [("cb", wt.DWORD), ("PageFaultCount", wt.DWORD),
                ("PeakWorkingSetSize", ctypes.c_size_t), ("WorkingSetSize", ctypes.c_size_t),
                ("QuotaPeakPagedPoolUsage", ctypes.c_size_t), ("QuotaPagedPoolUsage", ctypes.c_size_t),
                ("QuotaPeakNonPagedPoolUsage", ctypes.c_size_t),
                ("QuotaNonPagedPoolUsage", ctypes.c_size_t),
                ("PagefileUsage", ctypes.c_size_t), ("PeakPagefileUsage", ctypes.c_size_t)]


def kind_of(path: str) -> str | None:
    base = os.path.basename(path).lower()
    if base in _TEXT_NAMES:
        return "text"
    return KINDS.get(os.path.splitext(base)[1])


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
