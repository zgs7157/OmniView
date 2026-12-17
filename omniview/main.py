"""OmniView 入口。

用法:
    python -m omniview            # 打开空窗口
    python -m omniview file.pdf   # 直接打开文件
    python -m omniview --bench f.pdf [f2.pptx ...]   # 无界面压测：打开+首帧渲染+内存
"""
from __future__ import annotations

import json
import os
import sys
import time

_T0 = time.perf_counter()


def main(argv=None) -> int:
    argv = list(sys.argv if argv is None else argv)
    from PySide6.QtCore import Qt, QTimer
    from PySide6.QtGui import QFont
    from PySide6.QtWidgets import QApplication

    QApplication.setHighDpiScaleFactorRoundingPolicy(
        Qt.HighDpiScaleFactorRoundingPolicy.PassThrough)
    app = QApplication([argv[0] if argv else "OmniView"])
    app.setApplicationName("OmniView")
    app.setOrganizationName("OmniView")
    app.setStyle("Fusion")
    f = QFont("Microsoft YaHei UI")
    f.setPointSize(9)
    app.setFont(f)

    from .app import MainWindow
    win = MainWindow()
    import_ms = (time.perf_counter() - _T0) * 1000

    if "--bench" in argv:
        items = argv[argv.index("--bench") + 1:]
        win.show()
        app.processEvents()
        return _bench(app, win, items, import_ms)

    win.show()
    files = [a for a in argv[1:] if not a.startswith("-")]
    if files:
        QTimer.singleShot(0, lambda: win.open_path(files[0]))
    return app.exec()


def _bench(app, win, items, import_ms) -> int:
    from .common import mem_mb
    from PySide6.QtCore import QTimer

    results = []
    state = {"i": 0, "phase": 0, "t0": 0.0}

    def measure(item):
        t0 = time.perf_counter()
        win.open_path(item)
        t_open = (time.perf_counter() - t0) * 1000
        v = win._viewer()
        t1 = time.perf_counter()
        win.tabs.currentWidget().repaint()
        t_paint = (time.perf_counter() - t1) * 1000
        cur, peak = mem_mb()
        info = {"file": os.path.basename(item), "kind": v.__class__.__name__,
                "open_ms": round(t_open, 1), "first_paint_ms": round(t_paint, 1),
                "rss_mb": round(cur, 1),
                "pages": getattr(v, "page_count", lambda: 0)()}
        results.append(info)
        win._close_tab(win.tabs.currentIndex())
        app.processEvents()

    step = QTimer()
    step.setInterval(30)

    def tick():
        if state["i"] >= len(items):
            step.stop()
            print("BENCH " + json.dumps(
                {"import_ms": round(import_ms, 1), "results": results,
                 "final_rss_mb": round(mem_mb()[0], 1)}, ensure_ascii=False))
            app.quit()
            return
        it = items[state["i"]]
        state["i"] += 1
        if os.path.isfile(it):
            measure(it)

    step.timeout.connect(tick)
    QTimer.singleShot(80, step.start)
    return app.exec()


if __name__ == "__main__":
    sys.exit(main())
