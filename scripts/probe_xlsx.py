import os
import sys
import time
import traceback

sys.path.insert(0, r"D:\APP\OmniView")
S = r"D:\APP\OmniView\samples"

t0 = time.perf_counter()
try:
    from omniview.sheetview import _XlsxSource
    src = _XlsxSource(S + r"\data_20k.xlsx")
    print("open", round((time.perf_counter() - t0) * 1000, 1), "ms",
          "rows", src.row_count, "cols", src.col_count)
    t1 = time.perf_counter()
    print("row 5:", src.row_values(5))
    print("row 19999:", src.row_values(19999))
    print("random access", round((time.perf_counter() - t1) * 1000, 1), "ms")
    src.select_sheet(1)
    print("sheet2", src.row_count, src.row_values(1))
except Exception:
    traceback.print_exc()

from openpyxl import load_workbook
t0 = time.perf_counter()
wb = load_workbook(S + r"\data_20k.xlsx", read_only=True, data_only=True)
ws = wb["数据"]
print("load_workbook", round((time.perf_counter() - t0) * 1000, 1), "ms",
      "max", ws.max_row, ws.max_column)
print("calc_dimension", ws.calculate_dimension())
