import cProfile
import io
import os
import pstats
import sys

sys.path.insert(0, r"D:\APP\OmniView")
from PySide6.QtWidgets import QApplication

app = QApplication([sys.argv[0]])
S = r"D:\APP\OmniView\samples"

targets = {
    "pdf": ("report_60p.pdf", lambda p: __import__("omniview.pdfview", fromlist=["PdfView"]).PdfView().open(p)),
    "pptx": ("deck_20p.pptx", lambda p: __import__("omniview.slideview", fromlist=["SlideView"]).SlideView().open(p)),
    "docx": ("notes.docx", lambda p: __import__("omniview.docview", fromlist=["DocView"]).DocView().open(p)),
    "xlsx": ("data_20k.xlsx", lambda p: __import__("omniview.sheetview", fromlist=["SheetView"]).SheetView().open(p)),
}

which = sys.argv[1] if len(sys.argv) > 1 else "pdf"
fn, call = targets[which]
path = os.path.join(S, fn)
pr = cProfile.Profile()
pr.enable()
w = call(path)
pr.disable()
s = io.StringIO()
ps = pstats.Stats(pr, stream=s).sort_stats("cumulative")
ps.print_stats(18)
print(s.getvalue())
