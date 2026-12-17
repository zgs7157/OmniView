"""分段计时探针：定位每个格式到底慢在哪一步（不含 GUI）。"""
from __future__ import annotations

import time
import traceback

S = r"D:\APP\OmniView\samples"


def t(label, fn):
    t0 = time.perf_counter()
    try:
        r = fn()
        print(f"{label:38s} {(time.perf_counter()-t0)*1000:8.1f} ms  -> {r}")
    except Exception:
        print(f"{label:38s} FAILED")
        traceback.print_exc()


import pymupdf as fitz
t("fitz.open(pdf)", lambda: len(fitz.open(S + r"\report_60p.pdf")))
d = fitz.open(S + r"\report_60p.pdf")
t("pdf page.rect x60", lambda: [(p.rect.width, p.rect.height) for p in d][:1])
t("pdf render page0 @1.33", lambda: d.load_page(0).get_pixmap(matrix=fitz.Matrix(1.33, 1.33)).width)

from pptx import Presentation
t("Presentation(pptx)", lambda: len(Presentation(S + r"\deck_20p.pptx").slides))
prs = Presentation(S + r"\deck_20p.pptx")

from docx import Document
t("Document(docx)", lambda: len(Document(S + r"\notes.docx").paragraphs))
doc = Document(S + r"\notes.docx")

from openpyxl import load_workbook
t("load_workbook(read_only)", lambda: load_workbook(S + r"\data_20k.xlsx", read_only=True,
                                                    data_only=True).sheetnames)
wb = load_workbook(S + r"\data_20k.xlsx", read_only=True, data_only=True)
ws = wb["数据"]
t("ws.max_row", lambda: (ws.max_row, ws.max_column))


def first_rows():
    it = ws.iter_rows(values_only=True)
    n = 0
    for _ in it:
        n += 1
        if n >= 30:
            break
    return n


t("xlsx first 30 rows stream", first_rows)

from omniview.sheetview import _CsvSource
src = _CsvSource(S + r"\data_100k.csv")
t("csv index 100k rows (sync)", lambda: (src.start_indexing(lambda r, p: None),
                                          time.sleep(0.01), len(src.offsets)))

from omniview.pptx_render import render_slide
from PySide6.QtGui import QImage, QPainter
from PySide6.QtCore import QRectF


def render_first():
    img = QImage(1600, 900, QImage.Format_RGB32)
    p = QPainter(img)
    render_slide(prs, prs.slides[0], p, QRectF(0, 0, 1600, 900))
    p.end()
    return img.width()


t("qt render slide 1600px", render_first)
