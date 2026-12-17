"""新建文件：空白 docx / pptx / xlsx / pdf，含一个极简 XLSX 写出器。

XLSX 写出器只用 zipfile 拼最小包（inlineStr 存文本），不依赖任何第三方库，
所以新建表格是毫秒级、内存占用可以忽略。
"""
from __future__ import annotations

import os
import shutil
import zipfile
from xml.sax.saxutils import escape

# ---------- docx ----------

def blank_docx(path: str, title: str = "") -> str:
    from docx import Document
    from docx.oxml.ns import qn
    from docx.shared import Pt, RGBColor

    doc = Document()
    normal = doc.styles["Normal"]
    normal.font.name = "Microsoft YaHei"
    normal.font.size = Pt(10.5)
    try:
        normal.element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), "微软雅黑")
    except Exception:
        pass
    for sec in doc.sections:
        sec.left_margin = sec.right_margin = Pt(72)
    if title:
        h = doc.add_paragraph()
        r = h.add_run(title)
        r.bold = True
        r.font.size = Pt(20)
        r.font.color.rgb = RGBColor(0x1F, 0x3A, 0x5F)
    doc.save(path)
    return path


# ---------- pptx ----------

def blank_pptx(path: str, title: str = "") -> str:
    from pptx import Presentation
    from pptx.util import Emu
    prs = Presentation()
    prs.slide_width = Emu(12192000)
    prs.slide_height = Emu(6858000)
    prs.slides.add_slide(prs.slide_layouts[6])
    prs.save(path)
    return path


# ---------- pdf ----------

def blank_pdf(path: str, title: str = "") -> str:
    try:
        import pymupdf as fitz
    except ImportError:
        import fitz
    doc = fitz.open()
    doc.new_page(width=595, height=842)
    doc.save(path, deflate=True)
    doc.close()
    return path


# ---------- xlsx ----------

_CT = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
{sheets}
<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
</Types>"""

_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"""

_STYLES = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<fonts count="3">
<font><sz val="10.5"/><name val="Microsoft YaHei"/></font>
<font><b/><sz val="10.5"/><name val="Microsoft YaHei"/></font>
<font><b/><sz val="13"/><color rgb="FF1F3A5F"/><name val="Microsoft YaHei"/></font>
</fonts>
<fills count="4">
<fill><patternFill patternType="none"/></fill>
<fill><patternFill patternType="gray125"/></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FF1F3A5F"/><bgColor indexed="64"/></patternFill></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FFEEF3FA"/><bgColor indexed="64"/></patternFill></fill>
</fills>
<borders count="2">
<border><left/><right/><top/><bottom/><diagonal/></border>
<border><left style="thin"><color rgb="FFC9D3E0"/></left><right style="thin"><color rgb="FFC9D3E0"/></right><top style="thin"><color rgb="FFC9D3E0"/></top><bottom style="thin"><color rgb="FFC9D3E0"/></bottom><diagonal/></border>
</borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="5">
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"><alignment horizontal="center" vertical="center"/></xf>
<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1"/>
<xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/>
<xf numFmtId="0" fontId="1" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"/>
</cellXfs>
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>"""


def _col_letter(i: int) -> str:
    s = ""
    i += 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


def _sheet_xml(rows, widths=None, freeze_header=False) -> str:
    out = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
           '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">']
    if freeze_header:
        out.append('<sheetViews><sheetView workbookViewId="0">'
                   '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
                   '</sheetView></sheetViews>')
    if widths:
        out.append("<cols>")
        for i, w in enumerate(widths):
            out.append(f'<col min="{i+1}" max="{i+1}" width="{w}" customWidth="1"/>')
        out.append("</cols>")
    out.append("<sheetData>")
    for ri, row in enumerate(rows, start=1):
        cells = []
        for ci, val in enumerate(row):
            if isinstance(val, tuple):
                val, style = val
            else:
                style = None
            ref = f"{_col_letter(ci)}{ri}"
            s_attr = f' s="{style}"' if style else ""
            if val is None or val == "":
                if style:
                    cells.append(f'<c r="{ref}"{s_attr}/>')
                continue
            if isinstance(val, (int, float)) and not isinstance(val, bool):
                cells.append(f'<c r="{ref}"{s_attr}><v>{val}</v></c>')
            elif isinstance(val, str) and val.startswith("="):
                cells.append(f'<c r="{ref}"{s_attr}><f>{escape(val[1:])}</f></c>')
            else:
                cells.append(f'<c r="{ref}"{s_attr} t="inlineStr"><is><t xml:space="preserve">'
                             f'{escape(str(val))}</t></is></c>')
        if cells:
            out.append(f'<row r="{ri}">' + "".join(cells) + "</row>")
        else:
            out.append(f'<row r="{ri}"/>')
    out.append("</sheetData></worksheet>")
    return "".join(out)


def write_xlsx(path: str, sheets) -> str:
    """sheets: [(name, rows, widths, freeze_header)]"""
    n = len(sheets)
    ct_sheets = "\n".join(
        f'<Override PartName="/xl/worksheets/sheet{i+1}.xml" '
        f'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        for i in range(n))
    sheet_tags = "".join(
        f'<sheet name="{escape(name)}" sheetId="{i+1}" r:id="rId{i+1}"/>'
        for i, (name, *_rest) in enumerate(sheets))
    wb = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
          '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
          'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
          f'<sheets>{sheet_tags}</sheets></workbook>')
    rels = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">']
    for i in range(n):
        rels.append(f'<Relationship Id="rId{i+1}" Type="http://schemas.openxmlformats.org/'
                    f'officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i+1}.xml"/>')
    rels.append(f'<Relationship Id="rId{n+1}" Type="http://schemas.openxmlformats.org/'
                f'officeDocument/2006/relationships/styles" Target="styles.xml"/>')
    rels.append("</Relationships>")

    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", _CT.format(sheets=ct_sheets))
        z.writestr("_rels/.rels", _RELS)
        z.writestr("xl/workbook.xml", wb)
        z.writestr("xl/_rels/workbook.xml.rels", "".join(rels))
        z.writestr("xl/styles.xml", _STYLES)
        for i, (name, rows, widths, freeze) in enumerate(sheets):
            z.writestr(f"xl/worksheets/sheet{i+1}.xml",
                       _sheet_xml(rows, widths, freeze))
    return path


def blank_xlsx(path: str) -> str:
    return write_xlsx(path, [("Sheet1", [[("", 0)]], [12], False)])


# ---------- 模板标志位修正 ----------

_TEMPLATE_CT = {
    "docx": ("application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml",
             "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"),
    "pptx": ("application/vnd.openxmlformats-officedocument.presentationml.template.main+xml",
             "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"),
    "xlsx": ("application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml",
             "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"),
}


def normalize_ooxml(path: str, ext: str) -> str:
    """把 .dotx/.potx/.xltx 复制出来的包改成普通文档类型，避免 Office 提示格式不符。"""
    ext = ext.lstrip(".").lower()
    if ext not in _TEMPLATE_CT:
        return path
    src, dst = _TEMPLATE_CT[ext]
    try:
        tmp = path + ".tmp"
        with zipfile.ZipFile(path) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename == "[Content_Types].xml":
                    data = data.replace(src.encode(), dst.encode())
                zout.writestr(item, data)
        os.replace(tmp, path)
    except Exception:
        pass
    return path


def create(kind: str, path: str, title: str = "") -> str:
    if kind == "doc":
        return blank_docx(path, title)
    if kind == "slide":
        return blank_pptx(path, title)
    if kind == "sheet":
        return blank_xlsx(path)
    if kind == "pdf":
        return blank_pdf(path)
    raise ValueError(kind)
