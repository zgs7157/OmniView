"""生成压测/演示用的样本文件（不参与运行，仅测试用）。"""
from __future__ import annotations

import csv
import os
import random

OUT = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "samples")
os.makedirs(OUT, exist_ok=True)


def make_pdf(path, pages=60):
    try:
        import pymupdf as fitz
    except ImportError:
        import fitz
    doc = fitz.open()
    for i in range(pages):
        page = doc.new_page(width=595, height=842)
        page.insert_text((60, 90), f"OmniView 测试文档 · 第 {i+1} 页",
                         fontsize=22, fontname="china-s")
        body = ("这是一个用于验证低延迟渲染的段落。" * 8)
        page.insert_textbox(fitz.Rect(60, 120, 535, 400), body,
                            fontsize=11, fontname="china-s", lineheight=1.6)
        # 表格线
        for r in range(8):
            y = 430 + r * 26
            page.draw_line((60, y), (535, y), color=(0.6, 0.6, 0.6), width=0.6)
        for c in range(4):
            x = 60 + c * 120
            page.draw_line((x, 430), (x, 430 + 7 * 26), color=(0.6, 0.6, 0.6), width=0.6)
        for r in range(7):
            for c in range(4):
                page.insert_text((66 + c * 120, 448 + r * 26),
                                 f"R{r+1}C{c+1} 数据", fontsize=9, fontname="china-s")
        page.draw_rect(fitz.Rect(60, 650, 535, 760), color=(0.3, 0.55, 1), width=1.2)
        page.insert_text((80, 690), "矩形框 · 图形元素", fontsize=14, fontname="china-s")
    doc.save(path, deflate=True, garbage=3)
    doc.close()


def make_pptx(path, slides=20):
    from pptx import Presentation
    from pptx.util import Emu, Pt
    from pptx.dml.color import RGBColor
    from pptx.enum.text import PP_ALIGN
    import io
    from PIL import Image, ImageDraw

    prs = Presentation()
    prs.slide_width = Emu(12192000)
    prs.slide_height = Emu(6858000)
    blank = prs.slide_layouts[6]
    # 生成一张测试图片
    im = Image.new("RGB", (600, 400), (24, 30, 44))
    d = ImageDraw.Draw(im)
    for i in range(0, 600, 40):
        d.line((i, 0, i, 400), fill=(70, 110, 200), width=2)
        d.line((0, i, 600, i), fill=(70, 110, 200), width=2)
    d.ellipse((150, 100, 450, 300), outline=(255, 255, 255), width=6)
    buf = io.BytesIO()
    im.save(buf, "PNG")
    buf.seek(0)

    for i in range(slides):
        s = prs.slides.add_slide(blank)
        box = s.shapes.add_textbox(Emu(600000), Emu(400000), Emu(9000000), Emu(1200000))
        tf = box.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = f"{i+1}. OmniView 渲染测试页"
        p.runs[0].font.size = Pt(34)
        p.runs[0].font.bold = True
        p.runs[0].font.color.rgb = RGBColor(0x1F, 0x3A, 0x5F)

        body = s.shapes.add_textbox(Emu(600000), Emu(1700000), Emu(5600000), Emu(3200000))
        btf = body.text_frame
        btf.word_wrap = True
        for j, line in enumerate(["矢量文字即时绘制，不转图片",
                                  "形状 / 图片 / 表格 全部原生解析",
                                  "只渲染当前页，内存恒定",
                                  "缩略图逐张补，不阻塞首屏"]):
            par = btf.paragraphs[0] if j == 0 else btf.add_paragraph()
            r = par.add_run()
            r.text = "· " + line
            r.font.size = Pt(20)
            par.space_after = Pt(10)

        if i % 2 == 0:
            s.shapes.add_picture(buf, Emu(6400000), Emu(1800000), Emu(5000000), Emu(3333000))
            buf.seek(0)
        else:
            rows, cols = 5, 4
            tbl = s.shapes.add_table(rows, cols, Emu(6400000), Emu(1800000),
                                     Emu(5000000), Emu(2600000)).table
            for r_ in range(rows):
                for c_ in range(cols):
                    cell = tbl.cell(r_, c_)
                    cell.text = f"R{r_+1}C{c_+1}"
                    for par in cell.text_frame.paragraphs:
                        par.alignment = PP_ALIGN.CENTER
                        for run in par.runs:
                            run.font.size = Pt(12)

        bar = s.shapes.add_shape(1, Emu(600000), Emu(5700000), Emu(10800000), Emu(160000))
        bar.fill.solid()
        bar.fill.fore_color.rgb = RGBColor(0x4C, 0x8D, 0xFF)
        bar.line.fill.background()

        foot = s.shapes.add_textbox(Emu(600000), Emu(6000000), Emu(3000000), Emu(400000))
        foot.text_frame.text = f"Page {i+1} / {slides}"
        foot.text_frame.paragraphs[0].runs[0].font.size = Pt(12)
    prs.save(path)
    buf.close()


def make_docx(path, paras=180):
    from docx import Document
    from docx.shared import Pt, Inches
    import io
    from PIL import Image, ImageDraw

    doc = Document()
    doc.add_heading("OmniView 文档渲染测试", 0)
    doc.add_paragraph("本文用于验证 DOCX 的分段灌入：靠下的内容仅在滚动时生成。")
    doc.add_heading("一、样式与字号", level=1)
    for i in range(paras // 3):
        p = doc.add_paragraph()
        r = p.add_run(f"第 {i+1} 段：")
        r.bold = True
        r.font.size = Pt(11)
        p.add_run("普通正文，包含中英文 mixed content、数字 1234567890，以及"
                  "用于测试换行与排版行为的较长句子，观察行距与分页表现。")
        if i % 7 == 0:
            doc.add_heading(f"小节 {i//7+1}", level=2)
    # 表格
    doc.add_heading("二、表格", level=1)
    t = doc.add_table(rows=6, cols=4)
    t.style = "Table Grid"
    for r_ in range(6):
        for c_ in range(4):
            t.cell(r_, c_).text = f"R{r_+1}C{c_+1}" if r_ else f"列 {c_+1}"
    # 图片
    doc.add_heading("三、图片", level=1)
    im = Image.new("RGB", (900, 500), (245, 247, 250))
    d = ImageDraw.Draw(im)
    d.rectangle((40, 40, 860, 460), outline=(76, 141, 255), width=4)
    d.text((80, 240), "inline image", fill=(30, 40, 60))
    buf = io.BytesIO()
    im.save(buf, "PNG")
    buf.seek(0)
    doc.add_picture(buf, width=Inches(5.2))
    buf.close()
    doc.save(path)


def make_xlsx(path, rows=20000, cols=12):
    from openpyxl import Workbook
    wb = Workbook(write_only=True)
    ws = wb.create_sheet("数据")
    ws.append([f"字段{i+1}" for i in range(cols)])
    for r in range(rows):
        ws.append([(r * 31 + c * 7) % 9999 if c % 3 else f"文本{r}-{c}"
                   for c in range(cols)])
    ws2 = wb.create_sheet("汇总")
    ws2.append(["指标", "值"])
    for i in range(20):
        ws2.append([f"KPI {i+1}", i * 3.14])
    wb.save(path)


def make_csv(path, rows=100000, cols=10):
    random.seed(7)
    with open(path, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow([f"col{i+1}" for i in range(cols)])
        for r in range(rows):
            w.writerow([r, f"名称{r}", round(random.random() * 1000, 3),
                        f"2026-12-{(r % 28) + 1:02d}", r * 7 % 97,
                        "备注" * (r % 3), "A" * (r % 5), r % 2, r * 1.5, "x" * (r % 9)])


if __name__ == "__main__":
    p = lambda n: os.path.join(OUT, n)
    make_pdf(p("report_60p.pdf"))
    make_pptx(p("deck_20p.pptx"))
    make_docx(p("notes.docx"))
    make_xlsx(p("data_20k.xlsx"))
    make_csv(p("data_100k.csv"))
    for n in os.listdir(OUT):
        print(n, round(os.path.getsize(p(n)) / 1024, 1), "KB")
