# -*- coding: utf-8 -*-
from docx import Document
from docx.shared import Mm, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn


def set_font(run, cn_font="仿宋_GB2312", size=16, bold=False):
    run.font.name = "Times New Roman"
    run.font.size = Pt(size)
    run.font.bold = bold
    run._element.rPr.rFonts.set(qn('w:eastAsia'), cn_font)


def set_body_para(p, first_indent=True):
    pf = p.paragraph_format
    pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    pf.line_spacing = Pt(28)  # 国标：每页22行，行距约28磅
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    if first_indent:
        pf.first_line_indent = Pt(32)  # 国标：首行缩进2字符


def build_docx(doc_data: dict, out_path: str):
    doc = Document()
    sec = doc.sections[0]
    # 国标：A4纸，天头37，订口28，版心156x225
    sec.page_width, sec.page_height = Mm(210), Mm(297)
    sec.top_margin, sec.bottom_margin = Mm(37), Mm(35)
    sec.left_margin, sec.right_margin = Mm(28), Mm(26)

    lines = doc_data["lines"]
    if not lines: return

    # 1. 标题：2号小标宋体，居中
    title = lines[0].replace("标题：", "").replace("标题:", "").strip()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_body_para(p, first_indent=False)
    r = p.add_run(title)
    set_font(r, "方正小标宋简体", 22)

    # 2. 正文及主送、落款
    for line in lines[1:]:

        # 【第一步：杀菌消毒】不管 AI 加什么前缀，统统删掉！
        # 语法：字符串.replace(旧的, 新的)。这里把旧的替换成空字符串 ""，就等于删除。
        clean_line = line.replace("落款单位：", "").replace("落款单位:", "")
        clean_line = clean_line.replace("落款：", "").replace("落款:", "")
        clean_line = clean_line.replace("日期：", "").replace("日期:", "")
        clean_line = clean_line.strip()  # 去除首尾多余空格

        p = doc.add_paragraph()

        # 【第二步：精准判断】
        # 语法：in 用来判断“某段文字是否包含在字符串里”
        # len() 用来计算字符长度
        is_sign = ("办公室" in clean_line or "政府" in clean_line or "部门" in clean_line or "年" in clean_line) and (
                    len(clean_line) < 20)

        # endswith 判断是不是以某个符号结尾
        is_addressee = clean_line.endswith("：") or clean_line.endswith(":")

        if is_sign:
            # 【第三步：靠右对齐】
            # 语法：WD_ALIGN_PARAGRAPH.RIGHT 是 python-docx 自带的“右对齐”常量
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT

            # 设定段落格式（不首行缩进）
            set_body_para(p, first_indent=False)

            # 注意：国标要求落款右空 2 字（16磅），这里设置右缩进
            p.paragraph_format.right_indent = Pt(16)

            # 把消毒后的干净文字写进 Word
            r = p.add_run(clean_line)
            set_font(r, "仿宋_GB2312", 16)

        elif is_addressee:
            # 主送机关，顶格写
            set_body_para(p, first_indent=False)
            r = p.add_run(clean_line)
            set_font(r, "仿宋_GB2312", 16)
        else:
            # 普通正文
            set_body_para(p, first_indent=True)
            r = p.add_run(clean_line)
            set_font(r, "仿宋_GB2312", 16)
    # 3. 页码：4号宋体，单页居右，双页居左（这里仅演示基础单页居右）
    footer_p = sec.footer.paragraphs[0]
    footer_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    run = footer_p.add_run("- ")
    set_font(run, "宋体", 14)
    # 插入页码字段
    fld = run._r.makeelement(qn('w:fldSimple'), {qn('w:instr'): 'PAGE'})
    run._r.addnext(fld)
    run2 = footer_p.add_run(" -")
    set_font(run2, "宋体", 14)

    doc.save(out_path)