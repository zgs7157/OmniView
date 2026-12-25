"""文本 / 代码 / 配置 / 日志视图：等宽字体 + 行号 + 语法着色，可切换为编辑模式。

大文件只读前 MAX_BYTES 字节，避免把几百 MB 的日志整份拉进内存（超过则只读查看）。
保存时沿用原文件的编码与换行符（UTF-8 / UTF-8 BOM / UTF-16 / GB18030，CRLF / LF / CR）。
"""
from __future__ import annotations

import codecs
import json
import os
import re
import sys
import time

from PySide6.QtCore import QRect, QRegularExpression, QSize, Qt, Signal
from PySide6.QtGui import (QColor, QFont, QPainter,
                           QSyntaxHighlighter, QTextCharFormat, QTextCursor)
from PySide6.QtWidgets import QPlainTextEdit, QTextEdit, QVBoxLayout, QWidget

from .common import human_size

MAX_BYTES = 4 * 1024 * 1024
MAX_PRETTY = 1_500_000
HILITE_LIMIT = 800_000          # 超过这个字符数就不上色，保证打开不卡
BASE_PT = 10
WRAP_EXTS = {".log", ".out", ".srt", ".vtt", ".ass", ".ssa", ".nfo",
             ".tex", ".rst", ".diff", ".patch", ".md", ".markdown", ".txt"}


def decode_auto(raw: bytes) -> tuple[str, str]:
    """按 BOM → UTF-8 → GB18030 的顺序解码，返回 (文本, 编码名)。"""
    if raw.startswith(b"\xff\xfe") or raw.startswith(b"\xfe\xff"):
        return raw.decode("utf-16", "replace"), "UTF-16"
    if raw.startswith(b"\xef\xbb\xbf"):
        return raw.decode("utf-8-sig", "replace"), "UTF-8 BOM"
    for enc, name in (("utf-8", "UTF-8"), ("gb18030", "GB18030")):
        try:
            return raw.decode(enc), name
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", "replace"), "UTF-8(容错)"


def _decode_full(raw: bytes) -> tuple[str, str, bytes, str]:
    """返回 (文本, 编码名, codec, bom)；编码能原样写回。"""
    if raw.startswith(codecs.BOM_UTF8):
        return raw.decode("utf-8-sig", "replace"), "UTF-8 BOM", "utf-8", codecs.BOM_UTF8
    if raw.startswith(codecs.BOM_UTF16_LE):
        return raw.decode("utf-16-le", "replace"), "UTF-16 LE", "utf-16-le", codecs.BOM_UTF16_LE
    if raw.startswith(codecs.BOM_UTF16_BE):
        return raw.decode("utf-16-be", "replace"), "UTF-16 BE", "utf-16-be", codecs.BOM_UTF16_BE
    for enc, name in (("utf-8", "UTF-8"), ("gb18030", "GB18030")):
        try:
            return raw.decode(enc), name, enc, b""
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", "replace"), "UTF-8(容错)", "utf-8", b""


def _detect_newline(raw: bytes) -> str:
    if b"\r\n" in raw:
        return "\r\n"
    if b"\r" in raw and b"\n" not in raw:
        return "\r"
    return "\n"


# ---------------------------------------------------------------- 语法着色
def _spec(kw: str = "", line=(), block=None, triple=None, quotes="\"'",
          deco=False, ci=False, types: str = ""):
    return {"kw": set(kw.split()) | set(types.split()),
            "line": tuple(line), "block": block, "triple": triple,
            "quotes": quotes, "deco": deco, "ci": ci,
            "cline": (line[0] if line else ("#" if not block else "//"))}


_KW_PY = ("False None True and as assert async await break class continue def del elif else "
          "except finally for from global if import in is lambda nonlocal not or pass raise "
          "return try while with yield match case")
_TY_PY = ("self cls print len range str int float list dict set tuple bool open type "
          "isinstance enumerate zip map filter super Exception ValueError TypeError "
          "KeyError IndexError object bytes frozenset sorted reversed abs min max sum any all")
_KW_C = ("auto break case char const continue default do double else enum extern float for "
         "goto if inline int long register return short signed sizeof static struct switch "
         "typedef union unsigned void volatile while class namespace template typename "
         "public private protected virtual override new delete this true false nullptr "
         "using operator friend explicit constexpr include define ifdef ifndef endif pragma "
         "ifdef elif undef")
_TY_C = ("size_t int8_t int16_t int32_t int64_t uint8_t uint16_t uint32_t uint64_t "
         "bool string vector map set pair NULL std wchar_t")
_KW_CS = ("abstract as base bool break byte case catch char checked class const continue "
          "decimal default delegate do double else enum event explicit extern false finally "
          "fixed float for foreach goto if implicit in int interface internal is lock long "
          "namespace new null object operator out override params private protected public "
          "readonly ref return sbyte sealed short sizeof stackalloc static string struct "
          "switch this throw true try typeof uint ulong unchecked unsafe ushort using var "
          "virtual void volatile while async await get set yield record init required")
_KW_JAVA = ("abstract assert boolean break byte case catch char class const continue default "
            "do double else enum extends final finally float for goto if implements import "
            "instanceof int interface long native new package private protected public return "
            "short static strictfp super switch synchronized this throw throws transient try "
            "void volatile while var record sealed permits yield true false null")
_KW_JS = ("var let const function return if else for while do switch case break continue new "
          "this class extends import export default async await try catch finally throw "
          "typeof instanceof in of null undefined true false yield delete void static get set "
          "super interface type enum implements namespace declare readonly public private "
          "protected as from require module exports")
_KW_GO = ("package import func var const type struct interface map chan go defer if else "
          "for range switch case default break continue return nil true false make new len "
          "cap append copy delete panic recover string int int8 int16 int32 int64 uint "
          "uint8 uint16 uint32 uint64 float32 float64 bool byte rune error any")
_KW_RS = ("fn let mut const static struct enum trait impl for while loop if else match return "
          "pub use mod crate self super as ref move where unsafe async await dyn type Some "
          "None Ok Err true false i8 i16 i32 i64 u8 u16 u32 u64 usize isize f32 f64 String "
          "str Vec Option Result Box")
_KW_SWIFT = ("func var let class struct enum protocol extension import guard defer if else "
             "switch case return for while repeat in where nil true false self init deinit "
             "public private internal fileprivate static weak override final throws throw "
             "try catch as is some any typealias mutating subscript")
_KW_KT = ("fun val var class object interface when if else for while do return package import "
          "override open data sealed companion suspend lateinit by in is as try catch finally "
          "throw true false null this super enum annotation private protected public internal "
          "abstract const constructor init get set")
_KW_DART = ("void var final const class extends implements mixin import export library part "
            "if else for while do switch return new this super async await try catch finally "
            "throw true false null int double num bool String List Map dynamic static abstract "
            "get set late required")
_KW_PHP = ("function class public private protected static return if else elseif foreach as "
           "echo print new this try catch finally array use namespace extends implements "
           "interface abstract final const var isset empty unset true false null fn match "
           "while for switch case break continue require include")
_KW_RB = ("def end class module if elsif else unless while until for in do return yield self "
          "nil true false and or not require include attr_accessor attr_reader then begin "
          "rescue ensure raise puts")
_KW_LUA = ("function local end if then else elseif for in do while repeat until return break "
           "nil true false and or not goto self")
_KW_R = ("function if else repeat while for in next break TRUE FALSE NULL NA Inf NaN library "
         "require return")
_KW_SH = ("if then fi else elif for do done while until case esac function in return exit "
          "echo export local readonly set unset source alias cd printf test true false && ||")
_KW_PS = ("function param begin process end if else elseif foreach for while do switch return "
          "break continue try catch finally throw class enum filter $true $false $null "
          "Write-Host Write-Output Get-ChildItem Get-Content Set-Content New-Item Remove-Item "
          "-eq -ne -lt -gt -le -ge -and -or -not")
_KW_BAT = ("echo set setlocal endlocal if else goto call for in do exit rem pause start shift "
           "not exist defined errorlevel off on pushd popd cd dir copy xcopy del mkdir rmdir "
           "type find findstr choice timeout")
_KW_SQL = ("select from where and or not insert into values update set delete create table "
           "drop alter add index primary key foreign references join left right inner outer "
           "full on group by order having limit distinct as null is in like between case when "
           "then else end union all exists count sum avg min max default varchar int integer "
           "text date datetime primary unique check view trigger procedure begin commit "
           "rollback index")
_KW_ASM = ("mov add sub mul div imul idiv inc dec and or xor not shl shr sal sar cmp test jmp "
           "je jne jz jnz jg jl jge jle call ret push pop lea nop db dw dd dq section global "
           "extern")
_KW_ZIG = ("const var fn pub export struct enum union if else switch while for inline "
           "comptime return break continue defer errdefer try catch orelse null undefined "
           "true false and or void bool i32 i64 u32 u64 usize f32 f64 anytype")
_KW_NIM = ("proc func method iterator template macro type var let const import export from "
           "if elif else case of for while return break continue nil true false and or not "
           "xor echo new result object enum distinct ref ptr")
_KW_JL = ("function end if elseif else for in while begin let local global const struct "
          "mutable module using import export return true false nothing nothing missing")
_KW_HS = ("module import where let in case of if then else do data type newtype class "
          "instance deriving default forall infix infixl infixr")
_KW_ML = ("let rec in match with fun function type module struct sig end if then else begin "
          "end true false None Some")
_KW_ERL = ("after begin case catch cond end fun if let of query receive try when and or not "
           "rem xor bnot div band bor bxor bsl bsr true false module export import")
_KW_EX = ("defmodule defp def do end defmacro import alias use require if else case cond "
          "with fn for while nil true false when then and or not in raise try rescue after")
_KW_CLJ = ("def defn defn- let fn if when cond case loop recur do doseq for map filter "
           "reduce str int first rest cons nil true false and or not require import")
_KW_FS = ("let mut function if then else elif match with type module namespace open do done "
          "for while return true false null async begin end class struct interface member "
          "override new")
_KW_VB = ("dim as if then else elseif end for to step next while wend do loop until select "
          "case function sub byref byval return set let const true false nothing me new class "
          "module public private shared")
_KW_SOL = ("pragma solidity contract interface library function modifier event mapping "
           "struct enum address uint uint256 int bool string bytes memory calldata storage "
           "public private internal external view pure payable returns return if else for while "
           "require revert emit new import using is constructor immutable")
_KW_PROTO = ("syntax package import option message enum service rpc returns optional repeated "
             "string int32 int64 uint32 uint64 bool bytes double float map true false")
_KW_TEX = ("begin end documentclass usepackage section subsection chapter item itemize "
           "enumerate figure table equation align label ref cite textbf emph footnote title "
           "author date maketitle")
_KW_GRAPHQL = ("query mutation subscription fragment type interface enum union input scalar "
               "schema directive extend implements on true false null")
_KW_MAKE = ("all clean install build run default .PHONY include ifeq ifneq endif define endef "
            "export")

_LANGS: dict[str, dict] = {
    "python": _spec(_KW_PY, line=("#",), triple=('"""', "'''"), deco=True, types=_TY_PY),
    "cpp": _spec(_KW_C, line=("//",), block=("/*", "*/"), types=_TY_C),
    "csharp": _spec(_KW_CS, line=("//",), block=("/*", "*/")),
    "java": _spec(_KW_JAVA, line=("//",), block=("/*", "*/")),
    "js": _spec(_KW_JS, line=("//",), block=("/*", "*/"), quotes="\"'`"),
    "go": _spec(_KW_GO, line=("//",), block=("/*", "*/"), quotes='"\'`'),
    "rust": _spec(_KW_RS, line=("//",), block=("/*", "*/")),
    "swift": _spec(_KW_SWIFT, line=("//",), block=("/*", "*/")),
    "kotlin": _spec(_KW_KT, line=("//",), block=("/*", "*/")),
    "dart": _spec(_KW_DART, line=("//",), block=("/*", "*/")),
    "scala": _spec(_KW_JAVA + " " + _KW_KT, line=("//",), block=("/*", "*/")),
    "groovy": _spec(_KW_JAVA + " def ", line=("//",), block=("/*", "*/")),
    "php": _spec(_KW_PHP, line=("//", "#"), block=("/*", "*/")),
    "ruby": _spec(_KW_RB, line=("#",)),
    "lua": _spec(_KW_LUA, line=("--",), block=("--[[", "]]")),
    "r": _spec(_KW_R, line=("#",)),
    "perl": _spec(_KW_RB + " my our sub use ", line=("#",)),
    "shell": _spec(_KW_SH, line=("#",)),
    "powershell": _spec(_KW_PS, line=("#",), block=("<#", "#>"), ci=True),
    "batch": _spec(_KW_BAT, line=("rem ", "::"), ci=True),
    "sql": _spec(_KW_SQL, line=("--",), block=("/*", "*/"), ci=True, quotes="'\"`"),
    "asm": _spec(_KW_ASM, line=(";",)),
    "zig": _spec(_KW_ZIG, line=("//",)),
    "nim": _spec(_KW_NIM, line=("#",)),
    "julia": _spec(_KW_JL, line=("#",)),
    "haskell": _spec(_KW_HS, line=("--",), block=("{-", "-}")),
    "ocaml": _spec(_KW_ML, line=("(*",), block=("(*", "*)")),
    "erlang": _spec(_KW_ERL, line=("%",)),
    "elixir": _spec(_KW_EX, line=("#",)),
    "clojure": _spec(_KW_CLJ, line=(";",)),
    "fsharp": _spec(_KW_FS, line=("//",), block=("(*", "*)")),
    "vb": _spec(_KW_VB, line=("'",), ci=True),
    "solidity": _spec(_KW_SOL, line=("//",), block=("/*", "*/")),
    "proto": _spec(_KW_PROTO, line=("//",), block=("/*", "*/")),
    "graphql": _spec(_KW_GRAPHQL + " query mutation ", line=("#",)),
    "tex": _spec(_KW_TEX, line=("%",)),
    "make": _spec(_KW_MAKE, line=("#",)),
    "css": _spec(line=("/*",), block=("/*", "*/"), quotes="\"'", types=""),
    "yaml": _spec("true false null yes no on off", line=("#",), quotes="\"'"),
    "toml": _spec("true false", line=("#",)),
    "ini": _spec("true false yes no on off", line=("#", ";")),
    "diff": _spec(line=()),
    "plain": _spec(line=()),
}

# 扩展名 → 语言
_EXT_LANG = {
    ".py": "python", ".pyw": "python", ".pyi": "python", ".pyx": "python", ".pxd": "python",
    ".c": "cpp", ".h": "cpp", ".cpp": "cpp", ".hpp": "cpp", ".cc": "cpp", ".cxx": "cpp",
    ".hh": "cpp", ".hxx": "cpp", ".inl": "cpp", ".ipp": "cpp", ".tpp": "cpp",
    ".m": "cpp", ".mm": "cpp", ".cu": "cpp", ".cuh": "cpp",
    ".cs": "csharp", ".csx": "csharp",
    ".java": "java", ".kt": "kotlin", ".kts": "kotlin", ".scala": "scala", ".sc": "scala",
    ".groovy": "groovy", ".gradle": "groovy",
    ".js": "js", ".mjs": "js", ".cjs": "js", ".jsx": "js", ".ts": "js", ".tsx": "js",
    ".vue": "js", ".svelte": "js",
    ".go": "go", ".rs": "rust", ".swift": "swift", ".dart": "dart",
    ".php": "php", ".phtml": "php", ".rb": "ruby", ".rake": "ruby", ".gemspec": "ruby",
    ".lua": "lua", ".r": "r", ".rmd": "r", ".pl": "perl", ".pm": "perl",
    ".sh": "shell", ".bash": "shell", ".zsh": "shell", ".fish": "shell",
    ".ksh": "shell", ".csh": "shell",
    ".ps1": "powershell", ".psm1": "powershell", ".psd1": "powershell",
    ".bat": "batch", ".cmd": "batch", ".vbs": "batch", ".vbe": "batch", ".wsf": "batch",
    ".sql": "sql", ".asm": "asm", ".s": "asm", ".nasm": "asm",
    ".zig": "zig", ".nim": "nim", ".jl": "julia", ".hs": "haskell", ".lhs": "haskell",
    ".ml": "ocaml", ".mli": "ocaml", ".erl": "erlang", ".hrl": "erlang",
    ".ex": "elixir", ".exs": "elixir", ".clj": "clojure", ".cljs": "clojure", ".edn": "clojure",
    ".fs": "fsharp", ".fsx": "fsharp", ".vb": "vb", ".sol": "solidity",
    ".proto": "proto", ".thrift": "proto", ".graphql": "graphql", ".gql": "graphql",
    ".tex": "tex", ".latex": "tex", ".bib": "tex", ".sty": "tex", ".cls": "tex",
    ".mk": "make", ".mak": "make", ".make": "make", ".cmake": "make",
    ".css": "css", ".scss": "css", ".sass": "css", ".less": "css", ".styl": "css",
    ".yaml": "yaml", ".yml": "yaml", ".toml": "toml",
    ".ini": "ini", ".cfg": "ini", ".conf": "ini", ".cnf": "ini", ".properties": "ini",
    ".editorconfig": "ini", ".gitconfig": "ini", ".npmrc": "ini", ".flake8": "ini",
    ".pylintrc": "ini", ".env": "ini", ".env.local": "ini", ".htaccess": "ini",
    ".reg": "ini", ".inf": "ini",
    ".diff": "diff", ".patch": "diff",
    ".json": "json", ".jsonc": "json", ".json5": "json", ".ndjson": "json",
    ".jsonl": "json", ".ipynb": "json", ".geojson": "json", ".webmanifest": "json",
    ".xml": "xml", ".xaml": "xml", ".xsl": "xml", ".xslt": "xml", ".xsd": "xml",
    ".plist": "xml", ".csproj": "xml", ".vbproj": "xml", ".fsproj": "xml",
    ".vcxproj": "xml", ".props": "xml", ".targets": "xml", ".xhtml": "xml",
    ".html": "html", ".htm": "html", ".shtml": "html",
    ".md": "markdown", ".markdown": "markdown", ".mdown": "markdown", ".mkd": "markdown",
    ".rst": "markdown", ".adoc": "markdown", ".asciidoc": "markdown",
    ".org": "markdown", ".textile": "markdown",
}

# 文件名 → 语言
_NAME_LANG = {
    "dockerfile": "shell", "containerfile": "shell", "makefile": "make",
    "gnumakefile": "make", "cmakelists.txt": "make", "jenkinsfile": "groovy",
    "vagrantfile": "ruby", "gemfile": "ruby", "rakefile": "ruby", "brewfile": "ruby",
    "procfile": "yaml", ".bashrc": "shell", ".zshrc": "shell", ".profile": "shell",
    ".vimrc": "ini", ".tmux.conf": "ini", ".gitignore": "plain", ".gitattributes": "plain",
    ".dockerignore": "plain", "license": "plain", "licence": "plain", "readme": "plain",
    "changelog": "plain", "authors": "plain", "notice": "plain", "copying": "plain",
}


# ---------------------------------------------------------------- 已安装的语言包
# 安装器会在 <程序目录>\languages\enabled.txt 写入用户勾选的语言 id（每行一个）。
# 文件不存在（绿色版 / 开发模式）或内容为 ALL 时表示全部启用；
# 文件存在但为空（用户选择不安装编程语言）则代码文件一律按纯文本打开（仍可编辑）。
_INSTALLED_LANGS: set[str] | None = None
_INSTALLED_LOADED = False


def _app_dir() -> str:
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def installed_languages() -> set[str] | None:
    global _INSTALLED_LANGS, _INSTALLED_LOADED
    if _INSTALLED_LOADED:
        return _INSTALLED_LANGS
    _INSTALLED_LOADED = True
    if not getattr(sys, "frozen", False):
        # 开发 / 源码模式不读取安装器的语言清单，默认全部启用
        _INSTALLED_LANGS = None
        return _INSTALLED_LANGS
    p = os.path.join(_app_dir(), "languages", "enabled.txt")
    try:
        if os.path.isfile(p):
            with open(p, "r", encoding="utf-8-sig") as fh:
                raw = fh.read().strip()
            if raw.upper() == "ALL":
                _INSTALLED_LANGS = None
            else:
                _INSTALLED_LANGS = {x.strip().lower() for x in raw.replace(",", "\n").splitlines()
                                    if x.strip()}
    except OSError:
        _INSTALLED_LANGS = None
    return _INSTALLED_LANGS


def language_available(lang: str | None) -> bool:
    if not lang or lang == "plain":
        return True
    inst = installed_languages()
    return inst is None or lang in inst


def reload_installed_languages():
    global _INSTALLED_LOADED
    _INSTALLED_LOADED = False
    return installed_languages()


def lang_of(path: str) -> str | None:
    base = os.path.basename(path).lower()
    lang = None
    if base in _NAME_LANG:
        lang = _NAME_LANG[base]
    else:
        ext = os.path.splitext(base)[1]
        lang = _EXT_LANG.get(ext)
    if not lang or not language_available(lang):
        return None
    return lang


def _build_highlighter(doc, lang: str) -> QSyntaxHighlighter | None:
    if lang in ("json", "xml", "html", "markdown", "css"):
        return _MarkupHighlighter(doc, lang)
    spec = _LANGS.get(lang)
    if spec is None:
        return None
    return _CodeHighlighter(doc, spec)


def _fmt(color: str, italic=False, bold=False) -> QTextCharFormat:
    f = QTextCharFormat()
    f.setForeground(QColor(color))
    if italic:
        f.setFontItalic(True)
    if bold:
        f.setFontWeight(QFont.Bold)
    return f


_F_KW = _fmt("#0033b3", bold=True)
_F_TYPE = _fmt("#0033b3")
_F_STR = _fmt("#067d17")
_F_NUM = _fmt("#1750eb")
_F_COM = _fmt("#8c8c8c", italic=True)
_F_DECO = _fmt("#9e880d")
_F_TAG = _fmt("#0033b3")
_F_ATTR = _fmt("#871094")
_F_KEY = _fmt("#871094")


class _CodeHighlighter(QSyntaxHighlighter):
    """通用语言着色：块注释 / 三引号字符串用 block state 跨行延续。"""

    def __init__(self, doc, spec: dict):
        super().__init__(doc)
        self.spec = spec
        parts = []
        if spec["block"]:
            parts.append("(?P<bc>" + re.escape(spec["block"][0]) + ")")
        if spec["triple"]:
            for i, d in enumerate(spec["triple"]):
                parts.append("(?P<tq%d>%s)" % (i, re.escape(d)))
        if spec["line"]:
            pf = "|".join(re.escape(x) for x in spec["line"])
            parts.append("(?P<lc>(?:%s).*)" % pf)
        qs = spec["quotes"]
        str_alts = []
        for q in qs:
            e = re.escape(q)
            str_alts.append(e + r"(?:\\.|[^" + e + r"\\\n])*" + e)
        if str_alts:
            parts.append("(?P<str>" + "|".join(str_alts) + ")")
        if spec["deco"]:
            parts.append(r"(?P<deco>@[A-Za-z_][\w.]*)")
        parts.append(r"(?P<num>\b(?:0[xX][0-9a-fA-F_]+|0[bB][01_]+|\d[\d_]*(?:\.\d[\d_]*)?(?:[eE][+-]?\d+)?)\b)")
        kws = sorted(spec["kw"], key=len, reverse=True)
        if kws:
            parts.append(r"(?P<kw>\b(?:" + "|".join(re.escape(k) for k in kws) + r")\b)")
        self.rx = QRegularExpression("|".join(parts))
        if spec["ci"]:
            self.rx.setPatternOptions(QRegularExpression.CaseInsensitiveOption)
        self.has_bc = bool(spec["block"])
        self.has_tq = bool(spec["triple"])
        self.names = set()
        for nm in ("bc", "lc", "str", "num", "kw", "deco"):
            if "(?P<%s>" % nm in self.rx.pattern():
                self.names.add(nm)
        if self.has_tq:
            self.names.add("tq0")
            if len(spec["triple"]) > 1:
                self.names.add("tq1")

    def highlightBlock(self, text: str):
        n = len(text)
        spec = self.spec
        names = self.names
        state = self.previousBlockState()
        pos = 0
        new_state = 0
        # 延续上一行的块注释 / 三引号字符串
        if state == 1 and spec["block"]:
            end = text.find(spec["block"][1])
            if end < 0:
                self.setFormat(0, n, _F_COM)
                self.setCurrentBlockState(1)
                return
            end += len(spec["block"][1])
            self.setFormat(0, end, _F_COM)
            pos = end
        elif state >= 2 and spec["triple"]:
            idx = state - 2
            if idx < len(spec["triple"]):
                delim = spec["triple"][idx]
                end = text.find(delim)
                if end < 0:
                    self.setFormat(0, n, _F_STR)
                    self.setCurrentBlockState(state)
                    return
                end += len(delim)
                self.setFormat(0, end, _F_STR)
                pos = end

        blocked = -1
        it = self.rx.globalMatch(text, pos)
        while it.hasNext():
            m = it.next()
            s = m.capturedStart()
            if s < blocked:
                continue
            e = m.capturedEnd()
            if "bc" in names and m.capturedLength("bc") > 0:
                blk = spec["block"]
                end = text.find(blk[1], e)
                if end < 0:
                    self.setFormat(s, n - s, _F_COM)
                    blocked = n
                    new_state = 1
                    break
                end += len(blk[1])
                self.setFormat(s, end - s, _F_COM)
                blocked = end
                continue
            if self.has_tq and (m.capturedLength("tq0") > 0 or
                                ("tq1" in names and m.capturedLength("tq1") > 0)):
                ti = 0 if m.capturedLength("tq0") > 0 else 1
                delim = spec["triple"][ti]
                end = text.find(delim, e)
                if end < 0:
                    self.setFormat(s, n - s, _F_STR)
                    blocked = n
                    new_state = 2 + ti
                    break
                end += len(delim)
                self.setFormat(s, end - s, _F_STR)
                blocked = end
                continue
            if "lc" in names and m.capturedLength("lc") > 0:
                self.setFormat(s, n - s, _F_COM)
                break
            if "str" in names and m.capturedLength("str") > 0:
                self.setFormat(s, e - s, _F_STR)
            elif "num" in names and m.capturedLength("num") > 0:
                self.setFormat(s, e - s, _F_NUM)
            elif "kw" in names and m.capturedLength("kw") > 0:
                self.setFormat(s, e - s, _F_KW)
            elif "deco" in names and m.capturedLength("deco") > 0:
                self.setFormat(s, e - s, _F_DECO)
        self.setCurrentBlockState(new_state if new_state else 0)


class _MarkupHighlighter(QSyntaxHighlighter):
    """JSON / XML / HTML / CSS / Markdown 的着色。"""

    def __init__(self, doc, lang: str):
        super().__init__(doc)
        self.lang = lang
        self._ml_comment = False
        if lang == "json":
            self.rx = QRegularExpression(
                r'(?P<key>"(?:\\.|[^"\\])*"(?=\s*:))|'
                r'(?P<str>"(?:\\.|[^"\\])*")|'
                r'(?P<num>-?\b\d+(?:\.\d+)?(?:[eE][+-]?\d+)?\b)|'
                r'(?P<kw>\b(?:true|false|null)\b)')
        elif lang in ("xml", "html"):
            self.rx = QRegularExpression(
                r'(?P<com><!--.*?-->)|'
                r'(?P<str>"[^"]*"|\'[^\']*\')|'
                r'(?P<tag></?[A-Za-z_][\w:.-]*|/?>)|'
                r'(?P<attr>\b[A-Za-z_][\w:.-]*(?=\s*=))')
        elif lang == "css":
            self.rx = QRegularExpression(
                r'(?P<com>/\*.*?\*/)|'
                r'(?P<str>"[^"]*"|\'[^\']*\')|'
                r'(?P<key>[\w-]+(?=\s*:))|'
                r'(?P<num>-?\b\d+(?:\.\d+)?(?:px|em|rem|%|vh|vw|pt|s|ms|deg)?\b)|'
                r'(?P<tag>@[\w-]+|[.#][\w-]+)')
        else:  # markdown
            self.rx = QRegularExpression(
                r'(?P<com>^#{1,6}\s.*$)|'
                r'(?P<str>```.*|`[^`]+`)|'
                r'(?P<key>\*\*[^*]+\*\*|__[^_]+__)|'
                r'(?P<tag>\[[^\]]*\]\([^)]*\))|'
                r'(?P<num>^\s*(?:[-*+]|\d+\.)\s)')
        fmt_map = {"com": _F_COM, "key": _F_KEY, "str": _F_STR, "tag": _F_TAG,
                   "attr": _F_ATTR, "num": _F_NUM, "kw": _F_KW}
        pat = self.rx.pattern()
        self._groups = [(g, fmt_map[g]) for g in ("com", "key", "str", "tag", "attr", "num", "kw")
                        if ("(?P<%s>" % g) in pat]

    def highlightBlock(self, text: str):
        lang = self.lang
        n = len(text)
        if lang in ("xml", "html", "css", "json"):
            if self.previousBlockState() == 1:
                end = text.find("-->")
                if end < 0:
                    self.setFormat(0, n, _F_COM)
                    self.setCurrentBlockState(1)
                    return
                self.setFormat(0, end + 3, _F_COM)
                self.setCurrentBlockState(0)
                return
            # 跨行的 <!-- 注释
            p = text.find("<!--")
            while p >= 0:
                q = text.find("-->", p + 4)
                if q < 0:
                    self.setFormat(p, n - p, _F_COM)
                    self.setCurrentBlockState(1)
                    return
                self.setFormat(p, q + 3 - p, _F_COM)
                p = text.find("<!--", q + 3)
        if lang == "markdown" and text.lstrip().startswith("```"):
            self.setFormat(0, n, _F_COM)
            return
        it = self.rx.globalMatch(text)
        while it.hasNext():
            m = it.next()
            s, e = m.capturedStart(), m.capturedEnd()
            for gname, gfmt in self._groups:
                if m.capturedLength(gname) > 0:
                    self.setFormat(s, e - s, gfmt)
                    break


# ---------------------------------------------------------------- 编辑器控件
class _LineNo(QWidget):
    def __init__(self, ed: "_CodeEdit"):
        super().__init__(ed)
        self.ed = ed

    def sizeHint(self) -> QSize:
        return QSize(self.ed._ln_width(), 0)

    def paintEvent(self, ev):
        self.ed._paint_lineno(ev)


class _CodeEdit(QPlainTextEdit):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.view = parent
        self.setReadOnly(True)
        self.setFrameShape(QPlainTextEdit.NoFrame)
        self.setLineWrapMode(QPlainTextEdit.NoWrap)
        self.setStyleSheet(
            "QPlainTextEdit{background:#ffffff;color:#1b1e24;"
            "selection-background-color:#b9d9ff;selection-color:#1b1e24;}")
        self._pt = BASE_PT
        self._wrap = False
        f = QFont("Consolas")
        f.setStyleHint(QFont.Monospace)
        f.setPointSize(self._pt)
        self.setFont(f)
        self._apply_tab()
        self._ln = _LineNo(self)
        self.blockCountChanged.connect(self._upd_margin)
        self.updateRequest.connect(self._upd_ln)
        self._upd_margin()

    def _apply_tab(self):
        self.setTabStopDistance(self.fontMetrics().horizontalAdvance(" ") * 4)

    def _ln_width(self) -> int:
        d = len(str(max(1, self.blockCount())))
        return 16 + self.fontMetrics().horizontalAdvance("9") * max(3, d)

    def _upd_margin(self, *_):
        self.setViewportMargins(self._ln_width() if not self._wrap else 0, 0, 0, 0)

    def _upd_ln(self, rect, dy):
        if self._wrap:
            return
        if dy:
            self._ln.scroll(0, dy)
        else:
            self._ln.update(0, rect.y(), self._ln.width(), rect.height())

    def resizeEvent(self, ev):
        super().resizeEvent(ev)
        cr = self.contentsRect()
        self._ln.setGeometry(QRect(cr.left(), cr.top(), self._ln_width(), cr.height()))

    def _paint_lineno(self, ev):
        p = QPainter(self._ln)
        p.fillRect(ev.rect(), QColor("#f3f5f8"))
        p.setPen(QColor("#9aa3b2"))
        p.setFont(self.font())
        blk = self.firstVisibleBlock()
        num = blk.blockNumber()
        top = round(self.blockBoundingGeometry(blk).translated(self.contentOffset()).top())
        bottom = top + round(self.blockBoundingRect(blk).height())
        h = self.fontMetrics().height()
        while blk.isValid() and top <= ev.rect().bottom():
            if blk.isVisible() and bottom >= ev.rect().top():
                p.drawText(0, top, self._ln.width() - 6, h, Qt.AlignRight, str(num + 1))
            blk = blk.next()
            top = bottom
            bottom = top + round(self.blockBoundingRect(blk).height())
            num += 1
        p.end()

    def set_wrap(self, on: bool):
        self._wrap = bool(on)
        self.setLineWrapMode(QPlainTextEdit.WidgetWidth if on else QPlainTextEdit.NoWrap)
        self._ln.setVisible(not on)
        self._upd_margin()

    def set_pt(self, pt: int):
        self._pt = max(6, min(40, pt))
        f = self.font()
        f.setPointSize(self._pt)
        self.setFont(f)
        self._apply_tab()
        self._upd_margin()
        self._ln.update()

    # ---------- 编辑增强：自动缩进 / Tab 缩进块 / Shift+Tab 反缩进 / Ctrl+/ 注释 ----------
    def keyPressEvent(self, ev):
        if self.isReadOnly():
            return super().keyPressEvent(ev)
        k = ev.key()
        mods = ev.modifiers()
        if k in (Qt.Key_Return, Qt.Key_Enter) and not (mods & (Qt.ControlModifier | Qt.AltModifier)):
            cur = self.textCursor()
            blk_text = cur.block().text()
            upto = blk_text[:cur.positionInBlock()]
            ind = len(upto) - len(upto.lstrip(" \t"))
            extra = ""
            st = upto.rstrip()
            if st.endswith(":") or st.endswith("{"):
                extra = "    "
            cur.beginEditBlock()
            cur.insertText("\n" + upto[:ind] + extra)
            cur.endEditBlock()
            self.setTextCursor(cur)
            self.ensureCursorVisible()
            return
        if k == Qt.Key_Tab and not (mods & Qt.ControlModifier):
            cur = self.textCursor()
            if cur.hasSelection():
                self.view._indent_lines(True)
            else:
                cur.insertText("    ")
            return
        if k == Qt.Key_Backtab:
            self.view._indent_lines(False)
            return
        if k == Qt.Key_Slash and (mods & Qt.ControlModifier):
            self.view.toggle_comment()
            return
        super().keyPressEvent(ev)


class TextView(QWidget):
    pageChanged = Signal(int, int)
    renderCost = Signal(float)
    message = Signal(str)
    modified = Signal()

    can_edit = True
    edit_kind = "text"

    def __init__(self, parent=None):
        super().__init__(parent)
        self.path = ""
        self.modified_flag = False
        self._editing = False
        self._loading = False
        self._truncated = False
        self._encoding = "UTF-8"
        self._codec = "utf-8"
        self._bom = b""
        self._newline = "\n"
        self._lang = None
        self._wrap_pref = False
        self._hl = None
        self._hl_name = None
        self.edit = _CodeEdit(self)
        self.edit.textChanged.connect(self._on_text_changed)
        v = QVBoxLayout(self)
        v.setContentsMargins(0, 0, 0, 0)
        v.addWidget(self.edit)

    # ---------- 打开 ----------
    def open(self, path: str):
        self.path = path
        t0 = time.perf_counter()
        ext = os.path.splitext(path)[1].lower()
        size = os.path.getsize(path)
        self._truncated = size > MAX_BYTES
        with open(path, "rb") as fh:
            raw = fh.read(MAX_BYTES)
        self._newline = _detect_newline(raw)
        text, enc_name, codec, bom = _decode_full(raw)
        self._encoding, self._codec, self._bom = enc_name, codec, bom

        if ext in (".json", ".jsonc") and not self._truncated and size <= MAX_PRETTY:
            # JSON 先做一次美化（解析失败就按原文显示）
            try:
                text = json.dumps(json.loads(text), indent=2, ensure_ascii=False)
            except Exception:
                pass
        elif ext == ".xml" and not self._truncated and size <= MAX_PRETTY and raw.count(b"\n") <= 2:
            # 压成一行的 XML 才做缩进，已经是多行的原样显示
            try:
                import xml.dom.minidom as md
                pretty = md.parseString(raw).toprettyxml(indent="  ")
                text = "\n".join(l for l in pretty.splitlines() if l.strip())
            except Exception:
                pass

        self._lang = lang_of(path)
        self._loading = True
        self._install_highlighter(None)
        self._wrap_pref = (ext in WRAP_EXTS) or (self._lang == "markdown")
        self.edit.set_wrap(self._wrap_pref)
        self.edit.setPlainText(text)
        self.edit.moveCursor(QTextCursor.Start)
        if len(text) <= HILITE_LIMIT:
            self._install_highlighter(self._lang)
        self._loading = False
        self.modified_flag = False
        # 代码/文本文件（不超过 4 MB 限制）打开即进入可编辑状态，点进去就能打字
        self._editing = not self._truncated
        self.edit.setReadOnly(self._truncated)
        dt = (time.perf_counter() - t0) * 1000
        self.renderCost.emit(dt)
        lines = self.edit.blockCount()
        extra = ""
        if self._truncated:
            extra = f" · 仅显示前 {MAX_BYTES // 1048576} MB（原文件 {human_size(size)}，只读）"
        elif self._editing:
            extra = " · 编辑模式"
        self.message.emit(f"{lines:,} 行 · {enc_name}{extra}")

    def _install_highlighter(self, lang: str | None):
        if self._hl is not None:
            try:
                self._hl.setDocument(None)
            except Exception:
                pass
            self._hl = None
        self._hl_name = lang
        if lang:
            self._hl = _build_highlighter(self.edit.document(), lang)

    def _on_text_changed(self):
        if self._loading or not self._editing:
            return
        if not self.modified_flag:
            self.modified_flag = True
        self.modified.emit()

    # ---------- 编辑模式 ----------
    def toggle_edit(self) -> bool:
        if not self._editing:
            if self._truncated:
                self.message.emit("文件超过 4 MB，仅只读查看")
                return False
            self._editing = True
            self.edit.setReadOnly(False)
            self.edit.setFocus()
            self.message.emit("编辑模式：改完按 Ctrl+S 保存")
            return True
        self._editing = False
        self.edit.setReadOnly(True)
        self.message.emit("已退出编辑")
        return False

    @property
    def editing(self) -> bool:
        return self._editing

    def undo(self):
        if self._editing:
            self.edit.undo()

    def redo(self):
        if self._editing:
            self.edit.redo()

    def save(self, path: str | None = None):
        if self._truncated:
            raise RuntimeError("文件过大，仅只读查看，不能保存")
        target = os.path.abspath(path or self.path)
        text = self.edit.toPlainText()
        nl = self._newline or "\n"
        if nl != "\n":
            text = text.replace("\n", nl)
        try:
            data = self._bom + text.encode(self._codec)
        except UnicodeEncodeError:
            # 新写入的字符超出原编码范围：退回 UTF-8 保存
            self._codec, self._encoding, self._bom = "utf-8", "UTF-8", b""
            data = text.encode("utf-8")
        tmp = target + ".omnitmp~"
        with open(tmp, "wb") as fh:
            fh.write(data)
        os.replace(tmp, target)
        if path:
            self.path = target
        self.modified_flag = False

    # ---------- 查找 / 替换 ----------
    def _clear_marks(self):
        self.edit.setExtraSelections([])

    def search(self, needle: str, on_hit, on_done):
        if not needle:
            self._clear_marks()
            on_done(0)
            return
        doc = self.edit.document()
        sels = []
        first_after = None
        cnt = 0
        start = self.edit.textCursor().selectionEnd() if self.edit.textCursor().hasSelection() else self.edit.textCursor().position()
        cur = QTextCursor(doc)
        cur.setPosition(start)
        # 先找光标之后，再从头回绕
        for phase in (0, 1):
            pos = start if phase == 0 else 0
            c = QTextCursor(doc)
            c.setPosition(pos)
            while cnt < 5000:
                c = doc.find(needle, c)
                if c.isNull():
                    break
                if phase == 1 and c.selectionStart() >= start:
                    break
                cnt += 1
                sel = QTextEdit.ExtraSelection()
                sel.cursor = QTextCursor(c)
                sel.format.setBackground(QColor("#ffe066"))
                sel.format.setForeground(QColor("#1b1e24"))
                sels.append(sel)
                if first_after is None:
                    first_after = QTextCursor(c)
        self.edit.setExtraSelections(sels)
        if first_after is not None:
            self.edit.setTextCursor(first_after)
            self.edit.ensureCursorVisible()
        on_done(cnt)

    def replace_all(self, old: str, new: str) -> int:
        if not self._editing or not old:
            return 0
        text = self.edit.toPlainText()
        cnt = text.count(old)
        if not cnt:
            return 0
        cur = QTextCursor(self.edit.document())
        cur.beginEditBlock()
        cur.select(QTextCursor.Document)
        cur.insertText(text.replace(old, new))
        cur.endEditBlock()
        return cnt

    def replace_one(self, old: str, new: str) -> bool:
        if not self._editing or not old:
            return False
        doc = self.edit.document()
        c = doc.find(old, self.edit.textCursor())
        if c.isNull():
            c = doc.find(old)
        if c.isNull():
            return False
        c.insertText(new)
        self.edit.setTextCursor(c)
        return True

    # ---------- 行操作 ----------
    def goto_line(self, n: int):
        doc = self.edit.document()
        blk = doc.findBlockByNumber(max(0, min(doc.blockCount() - 1, int(n) - 1)))
        if not blk.isValid():
            return
        c = QTextCursor(blk)
        self.edit.setTextCursor(c)
        self.edit.centerCursor()
        self.edit.setFocus()

    def _indent_lines(self, add: bool):
        if not self._editing:
            return
        cur = self.edit.textCursor()
        doc = self.edit.document()
        sb = doc.findBlock(cur.selectionStart())
        eb = doc.findBlock(cur.selectionEnd())
        blocks = []
        b = sb
        while b.isValid():
            blocks.append(b)
            if b == eb:
                break
            b = b.next()
        ec = QTextCursor(doc)
        ec.beginEditBlock()
        for b in blocks:
            txt = b.text()
            if add:
                c = QTextCursor(b)
                c.insertText("    ")
            else:
                strip = 0
                while strip < 4 and strip < len(txt) and txt[strip] == " ":
                    strip += 1
                if strip == 0 and txt.startswith("\t"):
                    strip = 1
                if strip:
                    c = QTextCursor(b)
                    c.setPosition(b.position() + strip, QTextCursor.KeepAnchor)
                    c.removeSelectedText()
        ec.endEditBlock()

    def toggle_comment(self):
        if not self._editing:
            return
        lang = self._lang or "plain"
        spec = _LANGS.get(lang)
        pref = (spec["cline"] if spec else "#") or "#"
        doc = self.edit.document()
        cur = self.edit.textCursor()
        sb = doc.findBlock(cur.selectionStart())
        eb = doc.findBlock(cur.selectionEnd())
        blocks = []
        b = sb
        while b.isValid():
            blocks.append(b)
            if b == eb:
                break
            b = b.next()
        nonempty = [b.text() for b in blocks if b.text().strip()]
        if pref in ("rem ", "REM ") and lang == "batch":
            stripped = pref.strip()
            allc = bool(nonempty) and all(l.lstrip().lower().startswith(stripped.lower()) for l in nonempty)
        else:
            allc = bool(nonempty) and all(l.lstrip().startswith(pref) for l in nonempty)
        ec = QTextCursor(doc)
        ec.beginEditBlock()
        for b in blocks:
            txt = b.text()
            if not txt.strip():
                continue
            c = QTextCursor(b)
            if allc:
                ind = len(txt) - len(txt.lstrip())
                p = txt.find(pref.strip() if lang == "batch" else pref, ind)
                if p < 0:
                    continue
                ln = len(pref.strip() if lang == "batch" else pref)
                end = p + ln
                if end < len(txt) and txt[end] == " ":
                    end += 1
                c.setPosition(b.position() + p)
                c.setPosition(b.position() + end, QTextCursor.KeepAnchor)
                c.removeSelectedText()
            else:
                ind = len(txt) - len(txt.lstrip())
                c.setPosition(b.position() + ind)
                c.insertText(pref if pref.endswith(" ") else pref + " ")
        ec.endEditBlock()

    def duplicate_line(self):
        if not self._editing:
            return
        cur = self.edit.textCursor()
        blk = cur.block()
        c = QTextCursor(blk)
        c.movePosition(QTextCursor.EndOfBlock)
        c.insertText("\n" + blk.text())
        self.edit.setTextCursor(c)

    def delete_line(self):
        if not self._editing:
            return
        cur = self.edit.textCursor()
        blk = cur.block()
        c = QTextCursor(blk)
        c.beginEditBlock()
        c.movePosition(QTextCursor.StartOfBlock)
        c.movePosition(QTextCursor.NextBlock, QTextCursor.KeepAnchor)
        if not c.hasSelection():
            c.movePosition(QTextCursor.EndOfBlock, QTextCursor.KeepAnchor)
        c.removeSelectedText()
        c.endEditBlock()
        self.edit.setTextCursor(c)

    def move_line(self, d: int):
        if not self._editing or d == 0:
            return
        cur = self.edit.textCursor()
        blk = cur.block()
        col = cur.positionInBlock()
        other = blk.next() if d > 0 else blk.previous()
        if not other.isValid():
            return
        a, b = (blk, other) if d > 0 else (other, blk)
        ta, tb = a.text(), b.text()
        nb_no = a.blockNumber() + (1 if d > 0 else 0)
        c = QTextCursor(a)
        c.beginEditBlock()
        c.setPosition(a.position())
        c.setPosition(b.position() + len(tb), QTextCursor.KeepAnchor)
        c.insertText(tb + "\n" + ta)
        c.endEditBlock()
        nb = self.edit.document().findBlockByNumber(nb_no)
        if nb.isValid():
            nc = QTextCursor(nb)
            nc.setPosition(nb.position() + min(col, len(nb.text())))
            self.edit.setTextCursor(nc)

    def set_wrap(self, on: bool):
        self._wrap_pref = bool(on)
        self.edit.set_wrap(self._wrap_pref)

    # ---------- 缩放 ----------
    def zoom_in(self):
        self.edit.set_pt(self.edit._pt + 1)

    def zoom_out(self):
        self.edit.set_pt(self.edit._pt - 1)

    def zoom_reset(self):
        self.edit.set_pt(BASE_PT)

    def fit_width(self):
        # 文本视图里「适应宽度」= 切换自动换行
        self.edit.set_wrap(not self.edit._wrap)
        self.message.emit("自动换行：开" if self.edit._wrap else "自动换行：关")

    # ---------- 接口 ----------
    def goto_page(self, n: int):
        cur = self.edit.textCursor()
        if n <= 1:
            cur.movePosition(QTextCursor.Start)
        else:
            cur.movePosition(QTextCursor.End)
        self.edit.setTextCursor(cur)

    def current_page(self) -> int:
        return 1

    def page_count(self) -> int:
        return 0

    def status_text(self) -> str:
        return "编辑中 · 等宽" if self._editing else "只读 · 等宽"