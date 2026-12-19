"""新格式覆盖回归：生成样本 → 逐格式走 MainWindow.open_path → 断言无报错并计时。"""
import io
import json
import os
import sys
import time
import zipfile

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, "samples", "formats")
os.makedirs(OUT, exist_ok=True)


def make_samples():
    files = {}

    def put(name, data):
        p = os.path.join(OUT, name)
        mode = "wb" if isinstance(data, (bytes, bytearray)) else "w"
        with open(p, mode, **({} if mode == "wb" else {"encoding": "utf-8"})) as fh:
            fh.write(data)
        files[name] = p
        return p

    # HTML（带表格、标题、本地图片引用）
    put("demo.html", """<!doctype html><html><head><meta charset="utf-8"><style>h1{color:red}</style>
<script>alert(1)</script></head><body>
<h1>OmniView HTML 页面</h1>
<p>这是<b>加粗</b>和<i>斜体</i>段落，用于验证 QTextEdit 富文本渲染。</p>
<h2>表格</h2>
<table border="1"><tr><th>姓名</th><th>分数</th></tr>
<tr><td>张三</td><td>95</td></tr><tr><td>李四</td><td>88</td></tr></table>
<ul><li>第一项</li><li>第二项</li></ul>
<p><img src="demo_pic.png" width="120"></p>
</body></html>""")

    # RTF（GBK 编码中文 + 控制字）
    zh = "中文测试：RTF 段落一".encode("gbk")
    esc = "".join("\\'%02x" % b for b in zh)
    rtf = ("{\\rtf1\\ansi\\ansicpg936\\deff0{\\fonttbl{\\f0 SimSun;}}\\viewkind4\\uc1\n"
           "{\\b " + esc + "}\\par\n"
           "Second line in English with \\'e9 accent.\\par\n"
           "{\\i Italic}" + "".join("\\'%02x" % b for b in "斜体中文".encode("gbk")) + "\\par}")
    put("demo.rtf", rtf)

    # ODT
    odt_content = '''<?xml version="1.0" encoding="UTF-8"?>
<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
 xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
 xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"
 xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0"
 xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"
 office:version="1.2">
<office:automatic-styles>
 <style:style style:name="T1" style:family="text"><style:text-properties fo:font-weight="bold"/></style:style>
 <style:style style:name="P1" style:family="paragraph"><style:paragraph-properties fo:text-align="center"/></style:style>
</office:automatic-styles>
<office:body><office:text>
 <text:h text:outline-level="1">ODT 标题一</text:h>
 <text:p>普通段落，含<text:span text:style-name="T1">加粗片段</text:span>和<text:a xlink:href="https://example.com" xmlns:xlink="http://www.w3.org/1999/xlink">链接</text:a>。</text:p>
 <text:p text:style-name="P1">居中段落</text:p>
 <text:list><text:list-item><text:p>列表项 A</text:p></text:list-item>
 <text:list-item><text:p>列表项 B</text:p></text:list-item></text:list>
 <table:table table:name="数据表"><table:table-row><table:table-cell><text:p>名称</text:p></table:table-cell><table:table-cell><text:p>数值</text:p></table:table-cell></table:table-row>
 <table:table-row><table:table-cell><text:p>苹果</text:p></table:table-cell><table:table-cell office:value-type="float" office:value="12.5" xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"><text:p>12.5</text:p></table:table-cell></table:table-row></table:table>
 <text:p/><text:p/><text:p/>
</office:text></office:body></office:document-content>'''
    with zipfile.ZipFile(os.path.join(OUT, "demo.odt"), "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("mimetype", "application/vnd.oasis.opendocument.text")
        z.writestr("content.xml", odt_content)
    files["demo.odt"] = os.path.join(OUT, "demo.odt")

    # ODS
    ods_content = '''<?xml version="1.0" encoding="UTF-8"?>
<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
 xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
 xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" office:version="1.2">
<office:body><office:spreadsheet>
<table:table table:name="销售表">
<table:table-row><table:table-cell><text:p>月份</text:p></table:table-cell><table:table-cell><text:p>金额</text:p></table:table-cell></table:table-row>
<table:table-row><table:table-cell><text:p>一月</text:p></table:table-cell><table:table-cell office:value-type="float" office:value="1200"><text:p>1200</text:p></table:table-cell></table:table-row>
<table:table-row table:number-rows-repeated="1048570"><table:table-cell table:number-columns-repeated="16384"/></table:table-row>
</table:table></office:spreadsheet></office:body></office:document-content>'''
    with zipfile.ZipFile(os.path.join(OUT, "demo.ods"), "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("content.xml", ods_content)
    files["demo.ods"] = os.path.join(OUT, "demo.ods")

    # ODP（两页）
    odp_content = '''<?xml version="1.0" encoding="UTF-8"?>
<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
 xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
 xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" office:version="1.2">
<office:body><office:presentation>
<draw:page draw:name="封面"><draw:frame><draw:text-box><text:p>季度汇报</text:p><text:p>2026 Q4</text:p></draw:text-box></draw:frame></draw:page>
<draw:page draw:name="内容页"><draw:frame><draw:text-box><text:p>要点一：性能</text:p><text:p>要点二：格式</text:p></draw:text-box></draw:frame></draw:page>
</office:presentation></office:body></office:document-content>'''
    with zipfile.ZipFile(os.path.join(OUT, "demo.odp"), "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("content.xml", odp_content)
    files["demo.odp"] = os.path.join(OUT, "demo.odp")

    # 扁平 FODS
    put("demo.fods", ods_content.replace("office:document-content", "office:document-content"))

    # EPUB
    ch = lambda title, body: f'''<?xml version="1.0" encoding="utf-8"?>
<html xmlns="http://www.w3.org/1999/xhtml"><head><title>{title}</title><style>p{{color:red}}</style></head>
<body><h1>{title}</h1>{body}</body></html>'''
    with zipfile.ZipFile(os.path.join(OUT, "demo.epub"), "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("mimetype", "application/epub+zip")
        z.writestr("META-INF/container.xml",
                   '<?xml version="1.0"?><container version="1.0" '
                   'xmlns="urn:oasis:names:tc:opendocument:xmlns:container">'
                   '<rootfiles><rootfile full-path="OEBPS/content.opf" '
                   'media-type="application/oebps-package+xml"/></rootfiles></container>')
        z.writestr("OEBPS/content.opf",
                   '<?xml version="1.0"?><package xmlns="http://www.idpf.org/2007/opf" version="3.0">'
                   '<manifest><item id="c1" href="ch1.xhtml" media-type="application/xhtml+xml"/>'
                   '<item id="c2" href="ch2.xhtml" media-type="application/xhtml+xml"/></manifest>'
                   '<spine><itemref idref="c1"/><itemref idref="c2"/></spine></package>')
        z.writestr("OEBPS/ch1.xhtml", ch("第一章 起程", "<p>这是第一章的正文，包含<i>斜体</i>文字。</p>"))
        z.writestr("OEBPS/ch2.xhtml", ch("第二章 归来", "<p>这是第二章的正文。</p><ul><li>条目一</li><li>条目二</li></ul>"))
    files["demo.epub"] = os.path.join(OUT, "demo.epub")

    # 图片
    from PIL import Image, ImageDraw
    def pic(mode="RGB"):
        im = Image.new(mode, (640, 400), (245, 247, 250) if mode != "RGBA" else (0, 0, 0, 0))
        d = ImageDraw.Draw(im)
        for i in range(0, 640, 40):
            d.rectangle([i, 0, i + 20, 400], fill=(70, 120 + (i // 40) * 8 % 100, 200, 255) if mode == "RGBA" else (70, 120 + (i // 40) * 8 % 100, 200))
        d.text((30, 30), "OmniView Image 640x400", fill=(20, 20, 20))
        return im
    im = pic()
    im.save(os.path.join(OUT, "demo_pic.png"))
    files["demo_pic.png"] = os.path.join(OUT, "demo_pic.png")
    pic().save(os.path.join(OUT, "demo.jpg"), quality=88)
    files["demo.jpg"] = os.path.join(OUT, "demo.jpg")
    pic().save(os.path.join(OUT, "demo.bmp"))
    files["demo.bmp"] = os.path.join(OUT, "demo.bmp")
    pic("RGBA").save(os.path.join(OUT, "demo.webp"), quality=85)
    files["demo.webp"] = os.path.join(OUT, "demo.webp")
    # 3 帧动图
    frames = [pic().rotate(0), pic().rotate(3), pic().rotate(6)]
    frames[0].save(os.path.join(OUT, "demo.gif"), save_all=True, append_images=frames[1:], duration=120, loop=0)
    files["demo.gif"] = os.path.join(OUT, "demo.gif")
    # 多页 TIFF
    t1 = pic(); t2 = pic().rotate(180)
    t1.save(os.path.join(OUT, "demo.tiff"), save_all=True, append_images=[t2])
    files["demo.tiff"] = os.path.join(OUT, "demo.tiff")
    # SVG
    put("demo.svg", '''<svg xmlns="http://www.w3.org/2000/svg" width="480" height="300" viewBox="0 0 480 300">
<rect x="20" y="20" width="440" height="260" rx="18" fill="#eaf2ff" stroke="#2f6fed" stroke-width="4"/>
<circle cx="140" cy="150" r="70" fill="#2f6fed" opacity="0.85"/>
<text x="250" y="160" font-family="Microsoft YaHei" font-size="34" fill="#1b1e24">SVG 矢量图</text></svg>''')
    # 巨图（触发降采样分支）
    big = Image.new("RGB", (6000, 4500), (220, 235, 250))
    ImageDraw.Draw(big).text((100, 100), "BIG 6000x4500", fill=(0, 0, 0))
    big.save(os.path.join(OUT, "big_6000x4500.jpg"), quality=70)
    files["big_6000x4500.jpg"] = os.path.join(OUT, "big_6000x4500.jpg")

    # 文本 / 代码
    put("demo.json", json.dumps({"name": "OmniView", "ver": "1.4.0", "formats": ["pdf", "xlsx"], "nested": {"ok": True, "n": 3}}, ensure_ascii=False, separators=(",", ":")))
    put("demo.xml", '<config><app name="OmniView" version="1.4.0"><item id="1">a</item><item id="2">b</item></app></config>')
    put("demo.log", "\n".join(f"2026-12-19 10:{i//60%60:02d}:{i%60:02d} INFO request id={i} latency={i%97}ms" for i in range(3000)))
    put("demo.py", "def hello(name: str) -> str:\n    \"\"\"打招呼\"\"\"\n    return f'hello {name}'\n\nprint(hello('OmniView'))\n")
    put("demo.yaml", "name: OmniView\nversion: 1.4.0\nfeatures:\n  - pdf\n  - image\n  - text\n")
    put("Makefile", "all:\n\techo build\n")
    put(".env", "APP_ENV=dev\nPORT=8080\n")
    return files


def main():
    files = make_samples()
    from PySide6.QtWidgets import QApplication, QMessageBox
    app = QApplication.instance() or QApplication(sys.argv[:1])
    from omniview.app import MainWindow
    from omniview.common import mem_mb
    win = MainWindow()
    win.show()
    app.processEvents()

    dialogs = []
    QMessageBox.warning = staticmethod(lambda *a, **k: dialogs.append(("warn", a[2] if len(a) > 2 else a)))
    QMessageBox.information = staticmethod(lambda *a, **k: dialogs.append(("info", a[2] if len(a) > 2 else a)))

    bad = []
    rows = []
    only = [a for a in sys.argv[1:] if not a.startswith("-")]
    for name, path in files.items():
        if only and not any(o in name for o in only):
            continue
        t0 = time.perf_counter()
        win.open_path(path)
        app.processEvents()
        dt = (time.perf_counter() - t0) * 1000
        v = win._viewer()
        if v is None or dialogs:
            bad.append((name, v, dialogs)); dialogs.clear(); continue
        try:
            v.repaint()
            app.processEvents()
            # 接口齐全性
            for attr in ("zoom_in", "zoom_out", "zoom_reset", "fit_width",
                         "goto_page", "current_page", "page_count", "status_text"):
                if not hasattr(v, attr):
                    bad.append((name, "missing " + attr)); break
            extra = ""
            if name.startswith("demo_pic") or name.startswith("demo.gif") or name.startswith("demo.tiff"):
                v.zoom_in(); v.zoom_in(); v.fit_width(); v.zoom_reset()
                if v.page_count() > 1:
                    v.goto_page(2)
                extra = f" pages={v.page_count()}"
            if name in ("demo.json", "demo.log"):
                got = []
                v.search("OmniView" if name == "demo.json" else "latency", lambda *a: None, lambda n: got.append(n))
                extra = f" search_hits={got[0] if got else -1}"
            rows.append((name, v.__class__.__name__, round(dt, 1), round(mem_mb()[0], 1), extra))
        except Exception as e:
            bad.append((name, repr(e)))
        # 关掉当前标签
        win._close_tab(win.tabs.currentIndex())
        app.processEvents()

    for r in rows:
        print("OK  ", r)
    print("MEM final", round(mem_mb()[0], 1), "MB")
    if bad:
        print("BAD:")
        for b in bad:
            print("  ", b)
    else:
        print("bad = []")
    win.close()
    return 1 if bad else 0


if __name__ == "__main__":
    sys.exit(main())