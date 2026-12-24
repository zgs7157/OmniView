import os
import sys

sys.path.insert(0, r"D:\APP\OmniView")
from PySide6.QtWidgets import QApplication

app = QApplication([])
try:
    from omniview import theme
    if hasattr(theme, "apply"):
        theme.apply(app)
except Exception:
    pass

from omniview.slideshow import SlideshowWindow
from pptx import Presentation

prs = Presentation(r"D:\APP\OmniView\samples\templates\商业提案.pptx")
win = SlideshowWindow(prs, list(prs.slides), 0)
win.resize(1600, 1000)
win.move(-5000, -5000)
win.show()
win.hud.show()
win._hide_timer.stop()
win.unsetCursor()
app.processEvents()
win.repaint()
app.processEvents()
out = r"D:\APP\OmniView\shots\22_slideshow.png"
win.grab().save(out)
print("saved", out, os.path.getsize(out))