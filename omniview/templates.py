"""内置模板库：全部由代码现场生成（离线、无下载、无第三方素材），点击即得可用的成稿。"""
from __future__ import annotations

from .newdoc import write_xlsx

PRIMARY = (0x1F, 0x3A, 0x5F)
ACCENT = (0x4C, 0x8D, 0xFF)
GREY = (0x5D, 0x64, 0x72)


# ============ DOCX 共用 ============
def _docx_setup():
    from docx import Document
    from docx.oxml.ns import qn
    from docx.shared import Pt

    doc = Document()
    st = doc.styles["Normal"]
    st.font.name = "Microsoft YaHei"
    st.font.size = Pt(10.5)
    try:
        st.element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), "微软雅黑")
    except Exception:
        pass
    for sec in doc.sections:
        sec.left_margin = sec.right_margin = Pt(64)
        sec.top_margin = Pt(56)
    return doc


def _hr(p, color="C9D3E0", sz="6"):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    pPr = p._p.get_or_add_pPr()
    bdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), sz)
    bottom.set(qn("w:space"), "2")
    bottom.set(qn("w:color"), color)
    bdr.append(bottom)
    pPr.append(bdr)


def _h(doc, text, size=12, space_before=10):
    from docx.shared import Pt, RGBColor

    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(4)
    r = p.add_run(text)
    r.bold = True
    r.font.size = Pt(size)
    r.font.color.rgb = RGBColor(*PRIMARY)
    _hr(p)
    return p


def _shade(cell, hexfill):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:fill"), hexfill)
    tcPr.append(shd)


def _table(doc, header, rows, widths=None):
    from docx.shared import Pt

    t = doc.add_table(rows=1, cols=len(header))
    t.style = "Table Grid"
    for i, h in enumerate(header):
        c = t.rows[0].cells[i]
        c.text = ""
        r = c.paragraphs[0].add_run(h)
        r.bold = True
        r.font.size = Pt(10)
        r.font.color.rgb = None or r.font.color.rgb
        _shade(c, "EEF3FA")
    for row in rows:
        cells = t.add_row().cells
        for i, v in enumerate(row):
            cells[i].text = ""
            cells[i].paragraphs[0].add_run(str(v)).font.size = Pt(10)
    return t


# ============ PPTX 共用 ============
def _pptx_setup(wide=True):
    from pptx import Presentation
    from pptx.util import Emu

    prs = Presentation()
    prs.slide_width = Emu(12192000)
    prs.slide_height = Emu(6858000)
    return prs


def _blank(prs):
    return prs.slides.add_slide(prs.slide_layouts[6])


def _rgb(c):
    from pptx.dml.color import RGBColor
    return RGBColor(*c)


def _box(slide, l, t, w, h, text, size=18, bold=False, color=(0x22, 0x26, 0x2E),
         align=None, anchor=None, spacing=None):
    from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
    from pptx.util import Inches, Pt

    tb = slide.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = Pt(2)
    tf.margin_top = tf.margin_bottom = Pt(2)
    if anchor:
        tf.vertical_anchor = anchor
    lines = text if isinstance(text, (list, tuple)) else [text]
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align if align is not None else PP_ALIGN.LEFT
        if spacing:
            p.line_spacing = spacing
        r = p.add_run()
        r.text = line
        r.font.size = Pt(size)
        r.font.bold = bold
        r.font.name = "Microsoft YaHei"
        r.font.color.rgb = _rgb(color)
    return tb


def _rect(slide, l, t, w, h, fill, shape=None):
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.util import Inches

    sp = slide.shapes.add_shape(shape or MSO_SHAPE.RECTANGLE,
                                Inches(l), Inches(t), Inches(w), Inches(h))
    sp.fill.solid()
    sp.fill.fore_color.rgb = _rgb(fill)
    sp.line.fill.background()
    sp.shadow.inherit = False
    return sp


# ============ 文档模板 ============
def t_resume_docx(path):
    from docx.shared import Pt, RGBColor

    doc = _docx_setup()
    p = doc.add_paragraph()
    r = p.add_run("张 三")
    r.bold = True
    r.font.size = Pt(24)
    r.font.color.rgb = RGBColor(*PRIMARY)
    p2 = doc.add_paragraph()
    r2 = p2.add_run("求职意向：产品运营 ｜ 138-0000-0000 ｜ zhangsan@example.com ｜ 郑州")
    r2.font.size = Pt(9.5)
    r2.font.color.rgb = RGBColor(*GREY)
    _hr(p2, "1F3A5F", "8")

    _h(doc, "教育背景")
    for line in ["2018.09 – 2022.06　某某大学　市场营销（本科）　GPA 3.7/4.0",
                 "主修课程：消费者行为学、数据分析、市场调研、品牌管理"]:
        doc.add_paragraph(line)

    _h(doc, "工作经历")
    for title, body in [
        ("2022.07 – 至今　某某科技　产品运营", "负责核心功能的活动策划与数据复盘，季度活跃提升 32%。"),
        ("2021.07 – 2021.12　某某传媒　运营实习", "独立运营账号从 0 到 5 万粉，单条内容最高曝光 120 万。"),
    ]:
        p = doc.add_paragraph()
        r = p.add_run(title)
        r.bold = True
        r.font.size = Pt(10.5)
        doc.add_paragraph(body)

    _h(doc, "项目经验")
    _table(doc, ["项目", "角色", "成果"],
           [["会员增长计划", "负责人", "3 个月新增付费会员 1.2 万"],
            ["内容中台改版", "协同", "内容生产效率提升 40%"]], [2.6, 1.6, 3.4])

    _h(doc, "技能")
    doc.add_paragraph("熟练：Excel / SQL / Python（数据清洗）/ Axure；英语 CET-6。")
    doc.save(path)
    return path


def t_weekly_docx(path):
    from docx.shared import Pt, RGBColor

    doc = _docx_setup()
    p = doc.add_paragraph()
    r = p.add_run("项目周报（第 50 周）")
    r.bold = True
    r.font.size = Pt(18)
    r.font.color.rgb = RGBColor(*PRIMARY)
    sub = doc.add_paragraph()
    rs = sub.add_run("项目：OmniView 客户端　｜　汇报人：张三　｜　周期：12.08 – 12.14")
    rs.font.size = Pt(9.5)
    rs.font.color.rgb = RGBColor(*GREY)

    _h(doc, "一、本周进展")
    _table(doc, ["事项", "状态", "说明"],
           [["PDF 渲染管线", "已完成", "可视页渲染 + 有界缓存"],
            ["表格虚拟化", "已完成", "10 万行滚动无卡顿"],
            ["模板库", "进行中", "内置 14 套，在线源待接"]], [2.4, 1.5, 3.7])

    _h(doc, "二、下周计划")
    for s in ["1. 完成模板库在线源接入", "2. 打包安装程序并做兼容性测试",
              "3. 补一份性能基准报告"]:
        doc.add_paragraph(s)

    _h(doc, "三、风险与需要支持")
    doc.add_paragraph("· 旧版 .doc/.xls 需用户另存，暂无法自动转换。")
    doc.add_paragraph("· 需要设计同学提供模板封面素材。")
    doc.save(path)
    return path


def t_minutes_docx(path):
    from docx.shared import Pt, RGBColor

    doc = _docx_setup()
    p = doc.add_paragraph()
    r = p.add_run("会议纪要")
    r.bold = True
    r.font.size = Pt(18)
    r.font.color.rgb = RGBColor(*PRIMARY)
    _hr(p, "1F3A5F", "8")

    info = doc.add_table(rows=3, cols=2)
    info.style = "Table Grid"
    pairs = [("会议主题", "OmniView 1.1 版本规划"), ("时间 / 地点", "12 月 15 日 14:00　三楼会议室"),
             ("参会人", "张三、李四、王五、赵六")]
    for i, (k, v) in enumerate(pairs):
        info.rows[i].cells[0].text = ""
        rk = info.rows[i].cells[0].paragraphs[0].add_run(k)
        rk.bold = True
        rk.font.size = Pt(10)
        _shade(info.rows[i].cells[0], "EEF3FA")
        info.rows[i].cells[1].text = v

    _h(doc, "一、讨论要点")
    for s in ["1. 首屏延迟已压到 30 ms 级别，方向正确；",
              "2. 模板库要有离线可用能力，不能依赖网络；",
              "3. 需要补一版浅色主题。"]:
        doc.add_paragraph(s)

    _h(doc, "二、决议")
    _table(doc, ["决议", "负责人", "截止"],
           [["完成模板库内置部分", "李四", "12-20"],
            ["补浅色主题", "王五", "12-22"]], [4.2, 1.6, 1.8])

    _h(doc, "三、待办")
    doc.add_paragraph("· 张三：整理性能基准数据并归档。")
    doc.save(path)
    return path


def t_contract_docx(path):
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Pt

    doc = _docx_setup()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("技术服务合作框架协议")
    r.bold = True
    r.font.size = Pt(18)

    doc.add_paragraph("")
    for line in ["甲方（委托方）：＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿",
                 "乙方（服务方）：＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿",
                 "签订地点：＿＿＿＿＿＿＿＿　签订日期：＿＿＿＿年＿＿月＿＿日"]:
        doc.add_paragraph(line)

    _h(doc, "第一条　服务内容")
    doc.add_paragraph("乙方按甲方需求提供软件定制开发、技术支持与运维服务，具体范围以双方确认的"
                      "《工作说明书》为准。")
    _h(doc, "第二条　服务期限")
    doc.add_paragraph("自＿＿年＿＿月＿＿日起至＿＿年＿＿月＿＿日止；期满前 30 日双方未提出异议的，"
                      "自动顺延一年。")
    _h(doc, "第三条　费用与支付")
    doc.add_paragraph("服务费总额为人民币＿＿＿＿元（大写：＿＿＿＿），分三期支付：合同签订后 30%、"
                      "中期验收后 40%、终验后 30%。")
    _h(doc, "第四条　知识产权")
    doc.add_paragraph("乙方为履行本协议专门开发的交付物，其著作权归甲方所有；乙方原有技术成果"
                      "仍归乙方所有，甲方享有永久使用权。")
    _h(doc, "第五条　保密")
    doc.add_paragraph("双方对因履行本协议获知的对方商业秘密负保密义务，保密期限至协议终止后三年。")
    _h(doc, "第六条　违约责任")
    doc.add_paragraph("任何一方违约，应向守约方支付合同总额 10% 的违约金；损失超过违约金的，"
                      "按实际损失赔偿。")

    doc.add_paragraph("")
    doc.add_paragraph("甲方（盖章）：＿＿＿＿＿＿＿＿　　乙方（盖章）：＿＿＿＿＿＿＿＿")
    doc.add_paragraph("授权代表：＿＿＿＿＿＿＿＿　　　　授权代表：＿＿＿＿＿＿＿＿")
    doc.save(path)
    return path


# ============ 演示模板 ============
def t_proposal_pptx(path):
    from pptx.enum.text import MSO_ANCHOR, PP_ALIGN

    prs = _pptx_setup()

    s = _blank(prs)
    _rect(s, 0, 0, 13.333, 7.5, (0x10, 0x18, 0x28))
    _rect(s, 0.9, 2.55, 0.12, 1.5, ACCENT)
    _box(s, 1.2, 2.45, 9.5, 0.9, "OmniView 商业合作提案", 40, True, (0xFF, 0xFF, 0xFF))
    _box(s, 1.22, 3.35, 9.5, 0.6, "更快、更省的文档查看基础设施", 18, False, (0xA8, 0xB6, 0xCC))
    _box(s, 1.22, 6.2, 8, 0.4, "汇报人 / 2026.12", 12, False, (0x7E, 0x8B, 0xA2))

    s = _blank(prs)
    _box(s, 0.9, 0.7, 11, 0.8, "一、我们要解决的问题", 30, True, PRIMARY)
    _rect(s, 0.92, 1.55, 1.2, 0.07, ACCENT)
    _box(s, 0.9, 2.0, 5.6, 3.5, ["· 打开大文件要等十几秒",
                                 "· 查看器常驻内存 300 MB+",
                                 "· 多格式要装一堆软件"], 18, False, (0x33, 0x3A, 0x45), spacing=1.6)
    _rect(s, 6.9, 1.95, 5.4, 3.7, (0xF2, 0xF6, 0xFD))
    _box(s, 7.2, 2.3, 4.8, 0.5, "现状对比", 16, True, PRIMARY)
    _box(s, 7.2, 2.85, 4.8, 2.6, ["传统方案：8–20 s 打开",
                                  "OmniView：20–80 ms 打开"], 15, False, (0x33, 0x3A, 0x45), spacing=1.9)

    s = _blank(prs)
    _box(s, 0.9, 0.7, 11, 0.8, "二、技术路线", 30, True, PRIMARY)
    _rect(s, 0.92, 1.55, 1.2, 0.07, ACCENT)
    cards = [("直接解析", "不经 Office 转换"),
             ("按需渲染", "只画看得见的部分"),
             ("有界缓存", "内存占用恒定")]
    for i, (t, d) in enumerate(cards):
        x = 0.9 + i * 4.0
        _rect(s, x, 2.1, 3.6, 2.7, (0xF4, 0xF7, 0xFC))
        _box(s, x + 0.35, 2.45, 2.9, 0.5, t, 20, True, PRIMARY)
        _box(s, x + 0.35, 3.05, 2.9, 0.9, d, 13, False, (0x50, 0x58, 0x66))

    s = _blank(prs)
    _box(s, 0.9, 0.7, 11, 0.8, "三、合作方式", 30, True, PRIMARY)
    _rect(s, 0.92, 1.55, 1.2, 0.07, ACCENT)
    for i, line in enumerate(["1. 提供 SDK 嵌入现有办公系统",
                              "2. 按终端数量授权，含三年升级",
                              "3. 提供私有化部署与定制开发"]):
        _box(s, 1.0, 2.2 + i * 0.85, 11, 0.6, line, 17, False, (0x33, 0x3A, 0x45))

    s = _blank(prs)
    _rect(s, 0, 0, 13.333, 7.5, PRIMARY)
    _box(s, 0, 2.9, 13.333, 1.0, "期待与您合作", 40, True, (0xFF, 0xFF, 0xFF),
         align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    _box(s, 0, 3.9, 13.333, 0.5, "contact@example.com", 14, False, (0x9F, 0xB4, 0xD4),
         align=PP_ALIGN.CENTER)
    prs.save(path)
    return path


def t_summary_pptx(path):
    from pptx.enum.text import PP_ALIGN

    prs = _pptx_setup()
    s = _blank(prs)
    _rect(s, 0, 0, 13.333, 7.5, (0xFF, 0xFF, 0xFF))
    _rect(s, 0, 0, 13.333, 0.5, ACCENT)
    _box(s, 1.0, 2.4, 11, 1.0, "2026 年度工作总结", 40, True, PRIMARY)
    _box(s, 1.0, 3.5, 11, 0.5, "部门　/　姓名　/　2026.12", 15, False, GREY)
    _rect(s, 1.02, 4.2, 3.0, 0.1, ACCENT)

    s = _blank(prs)
    _box(s, 1.0, 0.8, 11, 0.7, "年度关键数据", 28, True, PRIMARY)
    data = [("128%", "目标完成率"), ("46", "上线需求"), ("-38%", "故障率")]
    for i, (num, label) in enumerate(data):
        x = 1.0 + i * 3.9
        _box(s, x, 2.3, 3.4, 1.0, num, 44, True, ACCENT)
        _box(s, x, 3.4, 3.4, 0.5, label, 14, False, GREY)

    s = _blank(prs)
    _box(s, 1.0, 0.8, 11, 0.7, "重点项目回顾", 28, True, PRIMARY)
    for i, line in enumerate(["· 重构渲染内核，首屏从 3.2 s 降到 40 ms",
                              "· 建立自动化回归，发布事故下降 60%",
                              "· 推动跨团队接口标准化，联调时间减半"]):
        _box(s, 1.0, 2.1 + i * 0.75, 11, 0.6, line, 16, False, (0x33, 0x3A, 0x45))

    s = _blank(prs)
    _box(s, 1.0, 0.8, 11, 0.7, "不足与改进", 28, True, PRIMARY)
    _box(s, 1.0, 2.0, 11, 3.2, ["· 文档沉淀不足 → 每月一篇技术复盘",
                                "· 排期偏乐观 → 引入缓冲期估算",
                                "· 测试覆盖偏低 → 核心模块补到 70%"], 16, False,
         (0x33, 0x3A, 0x45), spacing=1.7)

    s = _blank(prs)
    _rect(s, 0, 0, 13.333, 7.5, (0xF4, 0xF7, 0xFC))
    _box(s, 0, 3.0, 13.333, 0.8, "谢谢", 44, True, PRIMARY, align=PP_ALIGN.CENTER)
    _box(s, 0, 3.9, 13.333, 0.5, "2027 继续加油", 16, False, GREY, align=PP_ALIGN.CENTER)
    prs.save(path)
    return path


def t_defense_pptx(path):
    from pptx.enum.text import PP_ALIGN

    prs = _pptx_setup()
    s = _blank(prs)
    _rect(s, 0, 0, 13.333, 7.5, (0xFF, 0xFF, 0xFF))
    _rect(s, 0, 0, 0.35, 7.5, PRIMARY)
    _box(s, 1.1, 2.2, 11, 1.0, "基于按需渲染的轻量文档查看器", 34, True, PRIMARY)
    _box(s, 1.1, 3.2, 11, 0.5, "设计与实现", 20, False, GREY)
    _box(s, 1.1, 5.4, 11, 1.0, ["答辩人：张三　　指导教师：李四",
                                "某某大学　计算机学院　2026.12"], 14, False, (0x50, 0x58, 0x66),
         spacing=1.7)

    s = _blank(prs)
    _box(s, 1.0, 0.75, 11, 0.7, "研究背景", 28, True, PRIMARY)
    _rect(s, 1.02, 1.5, 1.0, 0.06, ACCENT)
    _box(s, 1.0, 1.95, 11, 3.5, ["· 办公文档体积持续增长，打开等待成为常态",
                                 "· 现有查看器普遍依赖格式转换或整表载入",
                                 "· 低配设备上内存与响应难以兼顾"], 16, False,
         (0x33, 0x3A, 0x45), spacing=1.8)

    s = _blank(prs)
    _box(s, 1.0, 0.75, 11, 0.7, "系统架构", 28, True, PRIMARY)
    boxes = [("解析层", "OOXML / PDF 结构直读"), ("渲染层", "可视区按需绘制"),
             ("调度层", "缓存与索引"), ("界面层", "Qt 原生控件")]
    for i, (t, d) in enumerate(boxes):
        x = 1.0 + i * 2.9
        _rect(s, x, 2.2, 2.6, 1.9, (0xF2, 0xF6, 0xFD))
        _box(s, x + 0.2, 2.45, 2.2, 0.4, t, 17, True, PRIMARY)
        _box(s, x + 0.2, 2.95, 2.2, 0.9, d, 12, False, (0x50, 0x58, 0x66))

    s = _blank(prs)
    _box(s, 1.0, 0.75, 11, 0.7, "实验结果", 28, True, PRIMARY)
    rows = [["格式", "打开耗时", "内存增量"], ["PDF 60 页", "26 ms", "18 MB"],
            ["PPTX 20 页", "22 ms", "12 MB"], ["XLSX 2 万行", "84 ms", "9 MB"],
            ["CSV 10 万行", "147 ms", "11 MB"]]
    tbl = s.shapes.add_table(len(rows), 3, __import__("pptx.util", fromlist=["Inches"]).Inches(1.0),
                             __import__("pptx.util", fromlist=["Inches"]).Inches(1.9),
                             __import__("pptx.util", fromlist=["Inches"]).Inches(10.5),
                             __import__("pptx.util", fromlist=["Inches"]).Inches(3.2)).table
    for ri, row in enumerate(rows):
        for ci, v in enumerate(row):
            cell = tbl.cell(ri, ci)
            cell.text = v
            for p in cell.text_frame.paragraphs:
                p.alignment = PP_ALIGN.CENTER
                for r in p.runs:
                    r.font.size = __import__("pptx.util", fromlist=["Pt"]).Pt(14)
                    r.font.bold = ri == 0

    s = _blank(prs)
    _box(s, 1.0, 0.75, 11, 0.7, "结论与展望", 28, True, PRIMARY)
    _box(s, 1.0, 2.0, 11, 3.4, ["· 按需渲染可在毫秒级打开大文件",
                                "· 内存与文件规模解耦，具备工程可行性",
                                "· 后续将支持标注、批注与协作"], 16, False,
         (0x33, 0x3A, 0x45), spacing=1.8)
    prs.save(path)
    return path


def t_launch_pptx(path):
    from pptx.enum.text import PP_ALIGN

    prs = _pptx_setup()
    s = _blank(prs)
    _rect(s, 0, 0, 13.333, 7.5, (0x0B, 0x0F, 0x17))
    _rect(s, 0, 5.0, 13.333, 2.5, (0x14, 0x1B, 0x2A))
    _box(s, 1.0, 1.6, 11, 1.2, "OmniView 1.0", 54, True, (0xFF, 0xFF, 0xFF))
    _box(s, 1.0, 2.9, 11, 0.6, "今天，文档打开不再需要等待", 20, False, (0x7F, 0x9C, 0xC8))
    _rect(s, 1.02, 3.75, 2.6, 0.09, ACCENT)
    _box(s, 1.0, 5.6, 11, 0.5, "2026.12 正式发布", 14, False, (0x5F, 0x6D, 0x85))

    s = _blank(prs)
    _rect(s, 0, 0, 13.333, 7.5, (0xFF, 0xFF, 0xFF))
    _box(s, 1.0, 0.9, 11, 0.8, "三个数字", 30, True, PRIMARY)
    stats = [("20 ms", "PDF 首屏"), ("0.6×", "内存占用"), ("4", "格式统一")]
    for i, (n, l) in enumerate(stats):
        x = 1.0 + i * 3.95
        _rect(s, x, 2.2, 3.5, 2.4, (0xF4, 0xF7, 0xFC))
        _box(s, x + 0.3, 2.5, 2.9, 0.9, n, 34, True, ACCENT)
        _box(s, x + 0.3, 3.5, 2.9, 0.5, l, 14, False, GREY)

    s = _blank(prs)
    _box(s, 1.0, 0.9, 11, 0.8, "四个能力", 30, True, PRIMARY)
    for i, line in enumerate(["PDF：可视页渲染 + 有界缓存",
                              "表格：十万行秒开，虚拟滚动",
                              "文档：分段灌入，长文不卡",
                              "演示：矢量重绘，翻页即见"]):
        _box(s, 1.0, 2.0 + i * 0.95, 11, 0.6, line, 17, False, (0x33, 0x3A, 0x45))

    s = _blank(prs)
    _rect(s, 0, 0, 13.333, 7.5, ACCENT)
    _box(s, 0, 3.0, 13.333, 1.0, "立即体验", 46, True, (0xFF, 0xFF, 0xFF), align=PP_ALIGN.CENTER)
    _box(s, 0, 4.1, 13.333, 0.5, "OmniView.bat", 16, False, (0xE2, 0xEC, 0xFF), align=PP_ALIGN.CENTER)
    prs.save(path)
    return path


# ============ 表格模板 ============
def t_budget_xlsx(path):
    months = ["1 月", "2 月", "3 月", "4 月", "5 月", "6 月",
              "7 月", "8 月", "9 月", "10 月", "11 月", "12 月"]
    rows = [[("2026 年度预算表", 3)], []]
    rows.append([("月份", 1), ("收入", 1), ("支出", 1), ("净结余", 1), ("结余率", 1)])
    for i, m in enumerate(months, start=3):
        inc = 20000 + i * 300
        exp = 13000 + i * 220
        rows.append([(m, 2), (inc, 2), (exp, 2), (f"=B{i}-C{i}", 2), (f"=IF(B{i}=0,0,D{i}/B{i})", 2)])
    rows.append([("合计", 1), ("=SUM(B3:B14)", 1), ("=SUM(C3:C14)", 1),
                 ("=SUM(D3:D14)", 1), ("", 1)])
    return write_xlsx(path, [("预算", rows, [14, 14, 14, 14, 12], True)])


def t_schedule_xlsx(path):
    rows = [[("项目排期表", 3)], []]
    rows.append([("阶段", 1), ("任务", 1), ("负责人", 1), ("开始", 1), ("结束", 1), ("状态", 1)])
    data = [
        ("启动", "需求调研", "张三", "2026-12-01", "2026-12-05", "已完成"),
        ("启动", "方案评审", "李四", "2026-12-06", "2026-12-08", "已完成"),
        ("开发", "渲染内核", "王五", "2026-12-09", "2026-12-20", "进行中"),
        ("开发", "模板库", "李四", "2026-12-12", "2026-12-22", "进行中"),
        ("测试", "兼容性测试", "赵六", "2026-12-23", "2026-12-27", "未开始"),
        ("发布", "打包与灰度", "张三", "2026-12-28", "2026-12-31", "未开始"),
    ]
    for d in data:
        rows.append([(d[0], 2), (d[1], 2), (d[2], 2), (d[3], 2), (d[4], 2), (d[5], 2)])
    return write_xlsx(path, [("排期", rows, [10, 22, 12, 14, 14, 10], True)])


def t_sales_xlsx(path):
    rows = [[("销售台账", 3)], []]
    rows.append([("日期", 1), ("客户", 1), ("产品", 1), ("数量", 1),
                 ("单价", 1), ("金额", 1), ("备注", 1)])
    data = [("2026-12-01", "某某科技", "标准版授权", 20, 1800),
            ("2026-12-03", "某某集团", "企业版授权", 8, 6800),
            ("2026-12-06", "某某传媒", "标准版授权", 12, 1800),
            ("2026-12-10", "某某设计", "增值服务", 1, 12000)]
    for i, (d, c, p, q, price) in enumerate(data, start=3):
        rows.append([(d, 2), (c, 2), (p, 2), (q, 2), (price, 2), (f"=D{i}*E{i}", 2), ("", 2)])
    rows.append([("合计", 1), ("", 1), ("", 1), ("", 1), ("", 1), ("=SUM(F3:F6)", 1), ("", 1)])
    return write_xlsx(path, [("台账", rows, [14, 16, 16, 8, 10, 12, 14], True)])


def t_study_xlsx(path):
    rows = [[("学习计划打卡表（12 月）", 3)], []]
    rows.append([("周次", 1), ("学习内容", 1), ("周一", 1), ("周二", 1), ("周三", 1),
                 ("周四", 1), ("周五", 1), ("完成率", 1)])
    topics = ["数据结构", "算法设计", "操作系统", "计算机网络"]
    for i, t in enumerate(topics, start=3):
        rows.append([(f"第 {i-2} 周", 2), (t, 2), ("", 2), ("", 2), ("", 2), ("", 2), ("", 2),
                     (f"=COUNTIF(C{i}:G{i},\"√\")/5", 2)])
    return write_xlsx(path, [("打卡", rows, [10, 18, 7, 7, 7, 7, 7, 10], True)])


# ============ PDF 模板 ============
def t_letter_pdf(path):
    try:
        import pymupdf as fitz
    except ImportError:
        import fitz

    doc = fitz.open()
    page = doc.new_page(width=595, height=842)
    page.insert_text((60, 70), "某某公司", fontsize=16, fontname="china-s",
                     color=(0.12, 0.23, 0.37))
    page.draw_line((60, 82), (535, 82), color=(0.12, 0.23, 0.37), width=1.4)
    page.insert_text((60, 100), "内部备忘录 / 文件", fontsize=9, fontname="china-s",
                     color=(0.5, 0.53, 0.58))
    for i in range(34):
        y = 130 + i * 21
        page.draw_line((60, y), (535, y), color=(0.87, 0.89, 0.92), width=0.4)
    page.insert_text((60, 800), "第 1 页", fontsize=8, fontname="china-s",
                     color=(0.6, 0.63, 0.68))
    doc.save(path, deflate=True)
    doc.close()
    return path


def t_resume_pdf(path):
    try:
        import pymupdf as fitz
    except ImportError:
        import fitz

    doc = fitz.open()
    page = doc.new_page(width=595, height=842)
    page.insert_text((60, 80), "张 三", fontsize=26, fontname="china-s",
                     color=(0.12, 0.23, 0.37))
    page.insert_text((60, 106), "产品运营　|　138-0000-0000　|　zhangsan@example.com",
                     fontsize=9.5, fontname="china-s", color=(0.36, 0.39, 0.45))
    page.draw_line((60, 118), (535, 118), color=(0.12, 0.23, 0.37), width=1.2)

    y = 148
    for title, lines in [
        ("教育背景", ["2018.09 – 2022.06　某某大学　市场营销（本科）　GPA 3.7/4.0"]),
        ("工作经历", ["2022.07 – 至今　某某科技　产品运营",
                  "　负责核心功能活动策划与数据复盘，季度活跃提升 32%。",
                  "2021.07 – 2021.12　某某传媒　运营实习",
                  "　独立运营账号 0 → 5 万粉，单条最高曝光 120 万。"]),
        ("项目经验", ["会员增长计划：3 个月新增付费会员 1.2 万（负责人）",
                  "内容中台改版：内容生产效率提升 40%（协同）"]),
        ("技能", ["Excel / SQL / Python 数据清洗 / Axure；英语 CET-6"]),
    ]:
        page.insert_text((60, y), title, fontsize=12, fontname="china-s",
                         color=(0.12, 0.23, 0.37))
        page.draw_line((60, y + 5), (535, y + 5), color=(0.85, 0.88, 0.92), width=0.8)
        y += 22
        for ln in lines:
            page.insert_text((62, y), ln, fontsize=9.8, fontname="china-s",
                             color=(0.16, 0.18, 0.22))
            y += 17
        y += 14
    doc.save(path, deflate=True)
    doc.close()
    return path


# ============ 目录 ============
TEMPLATES = [
    {"id": "resume_docx", "kind": "doc", "cat": "文档", "name": "简约简历",
     "desc": "单栏排版 · 应届/社招通用", "color": "#3B82F6", "build": t_resume_docx,
     "ext": ".docx"},
    {"id": "weekly_docx", "kind": "doc", "cat": "文档", "name": "项目周报",
     "desc": "进展 / 计划 / 风险 三段式", "color": "#3B82F6", "build": t_weekly_docx,
     "ext": ".docx"},
    {"id": "minutes_docx", "kind": "doc", "cat": "文档", "name": "会议纪要",
     "desc": "议题 · 决议 · 待办", "color": "#3B82F6", "build": t_minutes_docx,
     "ext": ".docx"},
    {"id": "contract_docx", "kind": "doc", "cat": "文档", "name": "合作框架协议",
     "desc": "六条通用条款 · 可直接改", "color": "#3B82F6", "build": t_contract_docx,
     "ext": ".docx"},

    {"id": "proposal_pptx", "kind": "slide", "cat": "演示", "name": "商业提案",
     "desc": "深色封面 · 5 页完整结构", "color": "#8B5CF6", "build": t_proposal_pptx,
     "ext": ".pptx"},
    {"id": "summary_pptx", "kind": "slide", "cat": "演示", "name": "年度工作总结",
     "desc": "数据看板式 · 蓝白", "color": "#8B5CF6", "build": t_summary_pptx,
     "ext": ".pptx"},
    {"id": "defense_pptx", "kind": "slide", "cat": "演示", "name": "毕业答辩",
     "desc": "背景 / 架构 / 实验 / 结论", "color": "#8B5CF6", "build": t_defense_pptx,
     "ext": ".pptx"},
    {"id": "launch_pptx", "kind": "slide", "cat": "演示", "name": "产品发布",
     "desc": "强对比 · 数字打点", "color": "#8B5CF6", "build": t_launch_pptx,
     "ext": ".pptx"},

    {"id": "budget_xlsx", "kind": "sheet", "cat": "表格", "name": "月度预算表",
     "desc": "12 个月 · 含自动公式", "color": "#10B981", "build": t_budget_xlsx,
     "ext": ".xlsx"},
    {"id": "schedule_xlsx", "kind": "sheet", "cat": "表格", "name": "项目排期表",
     "desc": "阶段 / 任务 / 状态", "color": "#10B981", "build": t_schedule_xlsx,
     "ext": ".xlsx"},
    {"id": "sales_xlsx", "kind": "sheet", "cat": "表格", "name": "销售台账",
     "desc": "金额自动计算 · 汇总", "color": "#10B981", "build": t_sales_xlsx,
     "ext": ".xlsx"},
    {"id": "study_xlsx", "kind": "sheet", "cat": "表格", "name": "学习打卡表",
     "desc": "周计划 · 完成率公式", "color": "#10B981", "build": t_study_xlsx,
     "ext": ".xlsx"},

    {"id": "letter_pdf", "kind": "pdf", "cat": "PDF", "name": "横线信纸",
     "desc": "A4 · 带页眉横线", "color": "#F59E0B", "build": t_letter_pdf, "ext": ".pdf"},
    {"id": "resume_pdf", "kind": "pdf", "cat": "PDF", "name": "一页纸简历",
     "desc": "A4 · 分区标题线", "color": "#F59E0B", "build": t_resume_pdf, "ext": ".pdf"},
]

ONLINE_SOURCES = [
    ("微软 Create 模板库", "Word / Excel / PowerPoint 官方模板（下载 .dotx/.potx/.xltx）",
     "https://create.microsoft.com/zh-cn/templates"),
    ("Microsoft 365 模板中心", "微软官方模板入口",
     "https://templates.office.com/zh-cn/"),
    ("LibreOffice 模板库", "开源办公套件扩展模板（.ott/.ots/.otp）",
     "https://extensions.libreoffice.org/?Tags%5B%5D=114"),
    ("Vertex42 Excel 模板", "经典表格模板站（.xlsx 直下）",
     "https://www.vertex42.com/ExcelTemplates/"),
]
