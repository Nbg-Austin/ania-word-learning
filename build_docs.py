#!/usr/bin/env python3
"""AIGC Word 第一批实践：3份可编辑docx。原生样式/目录域/分节页码/原生表格。"""
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import os

OUT = os.path.dirname(os.path.abspath(__file__))
NAVY = RGBColor(0x1F, 0x3A, 0x5F)
GREY = RGBColor(0x59, 0x59, 0x59)

def set_font(run, east="宋体", west="Times New Roman", size=12, bold=False, color=None):
    run.font.name = west
    run.font.size = Pt(size)
    run.font.bold = bold
    if color: run.font.color.rgb = color
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts'); rPr.append(rFonts)
    rFonts.set(qn('w:eastAsia'), east)
    rFonts.set(qn('w:ascii'), west)
    rFonts.set(qn('w:hAnsi'), west)

def style_font(style, east, west, size, bold=False, color=None):
    f = style.font
    f.name = west; f.size = Pt(size); f.bold = bold
    if color: f.color.rgb = color
    rPr = style.element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts'); rPr.append(rFonts)
    rFonts.set(qn('w:eastAsia'), east)

def para(doc, text, east="宋体", size=12, bold=False, align=None, indent=True,
         space_after=6, line=1.5, color=None, style=None):
    p = doc.add_paragraph(style=style)
    if align is not None: p.alignment = align
    pf = p.paragraph_format
    pf.space_after = Pt(space_after)
    pf.line_spacing = line
    if indent: pf.first_line_indent = Pt(size * 2)
    r = p.add_run(text)
    set_font(r, east=east, size=size, bold=bold, color=color)
    return p

def heading(doc, text, level, size, east="黑体"):
    p = doc.add_heading(level=level)
    p.paragraph_format.space_before = Pt(14 if level == 1 else 6)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.first_line_indent = Pt(0)
    r = p.add_run(text)
    set_font(r, east=east, size=size, bold=True, color=NAVY if level == 1 else None)
    return p

def add_field(paragraph, instr):
    for tag, txt in (('begin', None), (None, instr), ('separate', None), ('end', None)):
        r = paragraph.add_run()
        if tag:
            el = OxmlElement('w:fldChar'); el.set(qn('w:fldCharType'), tag)
        else:
            el = OxmlElement('w:instrText'); el.set(qn('xml:space'), 'preserve'); el.text = txt
        r._element.append(el)

def shade(cell, fill):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear'); shd.set(qn('w:fill'), fill)
    tcPr.append(shd)

def make_table(doc, headers, rows, widths=None, header_fill="1F3A5F"):
    t = doc.add_table(rows=1, cols=len(headers))
    t.style = 'Table Grid'
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, h in enumerate(headers):
        c = t.rows[0].cells[i]
        c.text = ''
        p = c.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(h); set_font(r, east="黑体", size=10.5, bold=True, color=RGBColor(0xFF,0xFF,0xFF))
        shade(c, header_fill)
    for row in rows:
        cells = t.add_row().cells
        for i, v in enumerate(row):
            cells[i].text = ''
            p = cells[i].paragraphs[0]
            p.paragraph_format.space_after = Pt(2)
            p.paragraph_format.line_spacing = 1.15
            r = p.add_run(str(v)); set_font(r, size=10.5)
    if widths:
        for i, w in enumerate(widths):
            for row in t.rows:
                row.cells[i].width = Cm(w)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)
    return t

def setup(doc, header_text=None, cover_no_page=False):
    s = doc.sections[0]
    s.top_margin = Cm(2.54); s.bottom_margin = Cm(2.54)
    s.left_margin = Cm(3.0); s.right_margin = Cm(2.6)
    style_font(doc.styles['Normal'], "宋体", "Times New Roman", 12)
    doc.styles['Normal'].paragraph_format.line_spacing = 1.5
    for lv, sz in ((1, 16), (2, 14), (3, 12)):
        style_font(doc.styles[f'Heading {lv}'], "黑体", "Arial", sz, bold=True)
    if cover_no_page:
        s.different_first_page_header_footer = True
    if header_text:
        hp = s.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = hp.add_run(header_text); set_font(r, east="宋体", size=9, color=GREY)
    fp = s.footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = fp.add_run(); set_font(r, size=10.5)
    add_field(fp, 'PAGE')
    return doc

def toc(doc):
    heading(doc, "目录", 1, 16)
    p = doc.add_paragraph()
    add_field(p, 'TOC \\o "1-3" \\h \\z \\u')
    para(doc, "（在 Word 中右键此处 → 更新域，即可生成带页码的目录。）",
         size=10.5, indent=False, color=GREY)

# ---------- 1 课程论文/实验报告 ----------
def doc_paper():
    doc = Document()
    setup(doc, header_text="生物制药专业 · 课程论文（示例）", cover_no_page=True)
    for _ in range(5): doc.add_paragraph()
    para(doc, "暨南大学", east="黑体", size=22, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, indent=False)
    para(doc, "生物制药专业课程论文", east="黑体", size=18, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, indent=False, space_after=36)
    para(doc, "重组蛋白表达体系的比较与选择", east="黑体", size=16, align=WD_ALIGN_PARAGRAPH.CENTER, indent=False, space_after=48)
    for k, v in [("学　　院", "药学院"), ("专　　业", "生物制药"), ("姓　　名", "（示例）"), ("学　　号", "（示例）"), ("指导教师", "（示例）")]:
        para(doc, f"{k}：{v}", size=14, align=WD_ALIGN_PARAGRAPH.CENTER, indent=False, space_after=10)
    doc.add_page_break()
    toc(doc)
    doc.add_page_break()
    heading(doc, "摘要", 1, 16)
    para(doc, "重组蛋白药物已成为现代生物医药产业的核心产品形态，而表达体系的选择直接决定产量、成本与产品质量。本文比较大肠杆菌、酵母、昆虫细胞与哺乳动物细胞四类常用表达体系在表达效率、翻译后修饰能力、培养成本与放大难度上的差异，并结合生物制药企业的实际生产场景，给出按产品类型选型的决策框架。结论是：不存在普遍最优的体系，只有与产品结构特征和商业化阶段相匹配的体系。")
    para(doc, "关键词：重组蛋白；表达体系；生物制药；翻译后修饰", indent=False, bold=True)
    heading(doc, "1 引言", 1, 16)
    para(doc, "自1982年首个重组人胰岛素上市以来，重组蛋白药物经历了从激素、细胞因子到单克隆抗体、双特异性抗体的持续扩张。表达体系作为生产工艺的起点，其选择在项目立项阶段就被锁定，后期更换意味着可比性研究乃至重新申报，成本极高。因此，理解各体系的适用边界，是生物制药从业者的基本功。")
    heading(doc, "2 四类表达体系比较", 1, 16)
    heading(doc, "2.1 原核体系：大肠杆菌", 2, 14)
    para(doc, "大肠杆菌生长快、培养基便宜、遗传背景清楚，适合表达结构简单、无需糖基化修饰的小分子蛋白，如胰岛素、干扰素。其短板同样明显：缺乏真核翻译后修饰机制，产物常以包涵体形式存在，需要变性复性，活性回收率不稳定；内毒素去除也是下游工艺的固定成本。")
    heading(doc, "2.2 酵母体系", 2, 14)
    para(doc, "毕赤酵母兼具微生物的生长速度与真核的分泌表达能力，可高密度发酵并将产物分泌到培养基中，简化纯化。需要注意的是，酵母的糖基化模式与人源存在差异（高甘露糖型），用于注射类蛋白时需评估免疫原性风险，糖基化工程改造菌株是当前的研究热点。")
    heading(doc, "2.3 昆虫细胞与哺乳动物细胞", 2, 14)
    para(doc, "杆状病毒—昆虫细胞体系适合表达病毒样颗粒与多亚基复合物，疫苗领域应用广泛。哺乳动物细胞（以CHO为代表）糖基化模式最接近人源，是单克隆抗体的绝对主流；代价是培养周期长、培养基昂贵、工艺开发周期以年计。")
    make_table(doc,
        ["表达体系", "典型产物", "糖基化", "成本", "放大难度"],
        [["大肠杆菌", "胰岛素、干扰素", "无", "低", "低"],
         ["毕赤酵母", "疫苗抗原、酶制剂", "高甘露糖型", "中低", "中"],
         ["昆虫细胞", "病毒样颗粒", "简单型", "中", "中"],
         ["CHO细胞", "单克隆抗体", "人源样", "高", "高"]],
        widths=[2.6, 4.2, 2.8, 1.8, 2.2])
    para(doc, "表1 四类表达体系关键指标对比（定性）", size=10.5, align=WD_ALIGN_PARAGRAPH.CENTER, indent=False, color=GREY)
    heading(doc, "3 选型决策框架", 1, 16)
    para(doc, "选型可按三步推进：先看分子结构——是否需要糖基化、二硫键配对是否复杂；再看给药方式与剂量——高剂量、低单价产品对成本极度敏感；最后看商业化阶段——临床前可用快速体系验证概念，但进入临床后应尽早锁定商业化体系，避免可比性风险。把这三步写成检查表，比凭经验拍板可靠得多。")
    heading(doc, "4 结论", 1, 16)
    para(doc, "表达体系没有高低之分，只有匹配与否。结构简单的小蛋白用大肠杆菌，分泌型酶与抗原考虑酵母，抗体类产品老老实实做CHO。真正的竞争力来自对所选体系的工艺理解深度，而不是追逐最新平台。")
    heading(doc, "参考文献", 1, 16)
    for ref in ["[1] Walsh G. Biopharmaceutical benchmarks 2022. Nature Biotechnology, 2022.",
                "[2] 李校堃, 等. 生物制药工艺学. 北京: 化学工业出版社, 2020.",
                "[3] Kim J Y, et al. CHO cells in biotechnology for production of recombinant proteins. Applied Microbiology and Biotechnology, 2012."]:
        para(doc, ref, size=10.5, indent=False, space_after=4, line=1.3)
    doc.core_properties.title = "重组蛋白表达体系的比较与选择（示例课程论文）"
    doc.core_properties.author = "Ania Word 学习实践"
    path = os.path.join(OUT, "01-课程论文-重组蛋白表达体系.docx")
    doc.save(path); return path

# ---------- 2 简历 ----------
def doc_resume():
    doc = Document()
    setup(doc)
    s = doc.sections[0]
    s.top_margin = Cm(1.8); s.bottom_margin = Cm(1.8)
    para(doc, "胡某某（示例简历）", east="黑体", size=22, bold=True, indent=False, space_after=2, line=1.1)
    para(doc, "生物制药专业本科在读 · 暨南大学（2026级）", east="黑体", size=12, indent=False, color=NAVY, space_after=2)
    para(doc, "电话：138-0000-0000　邮箱：example@example.com　广州", size=10.5, indent=False, color=GREY, space_after=12)
    heading(doc, "教育背景", 1, 14)
    make_table(doc, ["时间", "学校 / 专业", "说明"],
        [["2026.09 – 2030.06", "暨南大学 · 生物制药（本科）", "主修课程：生物化学、微生物学、药理学、生物制药工艺学"]],
        widths=[3.6, 5.2, 7.2])
    heading(doc, "技能", 1, 14)
    for t in ["实验技能：无菌操作、微生物培养与计数、凝胶电泳、蛋白定量（BCA法）",
              "数据处理：Excel 数据整理与作图、Origin 基础拟合、文献检索（PubMed / CNKI）",
              "AI 工具：用 AI 辅助文献梳理、PPT 与 Word 文档排版，交付可编辑原生文件",
              "语言：英语六级（示例），可阅读英文文献摘要"]:
        para(doc, "· " + t, size=11, indent=False, space_after=3, line=1.3)
    heading(doc, "项目经历（示例）", 1, 14)
    para(doc, "课程设计：重组蛋白表达体系选型报告", east="黑体", size=12, bold=True, indent=False, space_after=2)
    para(doc, "比较四类表达体系并给出选型决策框架，报告含原生目录、页码与对比表；独立完成文献检索、数据整理与排版。", size=11, indent=False, space_after=8, line=1.35)
    para(doc, "AI 文档服务实践", east="黑体", size=12, bold=True, indent=False, space_after=2)
    para(doc, "为同学提供答辩 PPT、课程论文排版协助：先大纲后成稿，图表原生可改，交付前逐页渲染检查。", size=11, indent=False, space_after=8, line=1.35)
    heading(doc, "自我评价", 1, 14)
    para(doc, "做事先想清楚再动手，交付的东西经得起逐页检查。专业上对生物制药全流程（上游表达—下游纯化—质量控制）有整体认识，愿意从实验室基础工作做起。", size=11, indent=False, line=1.4)
    doc.core_properties.title = "示例简历"
    doc.core_properties.author = "Ania Word 学习实践"
    path = os.path.join(OUT, "02-简历-生物制药本科生.docx")
    doc.save(path); return path

# ---------- 3 公文通知 ----------
def doc_notice():
    doc = Document()
    setup(doc, header_text="（示例公文 · 非真实文件）")
    doc.sections[0].top_margin=Cm(2.0); doc.sections[0].bottom_margin=Cm(1.8)
    doc.styles['Normal'].paragraph_format.line_spacing=1.35
    para(doc, "关于开展实验室安全培训的通知", east="黑体", size=20, bold=True,
         align=WD_ALIGN_PARAGRAPH.CENTER, indent=False, space_after=6, line=1.2)
    para(doc, "药学院〔2026〕第 00 号（示例）", size=12, align=WD_ALIGN_PARAGRAPH.CENTER, indent=False, space_after=18)
    para(doc, "各实验室、各位同学：", indent=False)
    para(doc, "为加强实验室安全管理，提高师生安全意识与应急处置能力，学院定于近期组织实验室安全专题培训。现将有关事项通知如下：")
    heading(doc, "一、培训时间与地点", 2, 14)
    para(doc, "时间：2026年X月X日（星期X）14:30–16:30；地点：药学院报告厅（示例）。请提前10分钟签到入场。")
    heading(doc, "二、培训内容", 2, 14)
    make_table(doc, ["序号", "内容", "主讲", "时长"],
        [["1", "化学品分类与储存规范", "实验室管理办公室", "40分钟"],
         ["2", "生物安全与无菌操作要点", "微生物学教研室", "40分钟"],
         ["3", "应急处置演练与答疑", "学院安全员", "40分钟"]],
        widths=[1.6, 6.4, 4.4, 2.2])
    heading(doc, "三、参加对象", 2, 14)
    para(doc, "2026级生物制药专业全体学生，以及各实验室安全员。确有特殊情况不能参加者，须提前向辅导员请假并参加补训。")
    heading(doc, "四、有关要求", 2, 14)
    para(doc, "培训结束后将进行线上考核，考核通过后方可申请实验室准入资格。请各位同学认真参加，做好记录。")
    para(doc, "特此通知。", indent=False, space_after=12)
    para(doc, "药学院（示例）", align=WD_ALIGN_PARAGRAPH.RIGHT, indent=False, space_after=2)
    para(doc, "2026年12月29日", align=WD_ALIGN_PARAGRAPH.RIGHT, indent=False)
    doc.core_properties.title = "关于开展实验室安全培训的通知（示例公文）"
    doc.core_properties.author = "Ania Word 学习实践"
    path = os.path.join(OUT, "03-公文通知-实验室安全培训.docx")
    doc.save(path); return path

if __name__ == "__main__":
    for fn in (doc_paper, doc_resume, doc_notice):
        print(fn())
