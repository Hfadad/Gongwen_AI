# formatter.py
import re
from docx import Document
from docx.shared import Mm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, WD_TAB_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement


# 国标字体名 → 本机可用的候选名（含老编码字体名、英文名、替代字体）
_FONT_FALLBACK = {
    "方正小标宋简体": ["方正小标宋简体", "FZXiaoBiaoSong-B05S", "华文中宋", "STZhongsong", "宋体", "SimSun"],
    "仿宋_GB2312": ["仿宋_GB2312", "仿宋", "FangSong", "华文仿宋", "STFangsong", "宋体", "SimSun"],
    "楷体_GB2312": ["楷体_GB2312", "楷体", "KaiTi", "华文楷体", "STKaiti", "宋体", "SimSun"],
    "黑体": ["黑体", "SimHei"],
    "宋体": ["宋体", "SimSun"],
}

_FONT_CACHE = {}


def _available_fonts():
    """读注册表拿到本机已安装的全部字体名，读不到就返回 None"""
    try:
        import winreg
        names = set()
        key = winreg.OpenKey(
            winreg.HKEY_LOCAL_MACHINE,
            r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts")
        i = 0
        while True:
            try:
                n, v, _ = winreg.EnumValue(key, i)
            except OSError:
                break
            i += 1
            names.add(n.split(" (")[0].strip())
            names.add(str(v).strip().lower())
        return names
    except Exception:
        return None


def _pick_font(cn_font):
    """按候选顺序挑本机真装了的字体；全都没有则退回宋体，避免悄悄被替换"""
    if cn_font in _FONT_CACHE:
        return _FONT_CACHE[cn_font]
    fonts = _available_fonts()
    cands = _FONT_FALLBACK.get(cn_font, [cn_font])
    chosen = None
    if fonts is not None:
        for c in cands:
            if c in fonts or c.lower() in fonts:
                chosen = c
                break
    if chosen is None:
        chosen = cands[-1]
    _FONT_CACHE[cn_font] = chosen
    return chosen


def set_font(run, cn_font="仿宋_GB2312", size=16, bold=False):
    run.font.name = "Times New Roman"
    run.font.size = Pt(size)
    run.font.bold = bold
    run._element.rPr.rFonts.set(qn('w:eastAsia'), _pick_font(cn_font))


def set_body_para(p, first_indent=True):
    pf = p.paragraph_format
    pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    pf.line_spacing = Pt(28)
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    if first_indent:
        pf.first_line_indent = Pt(32)


# pBdr 在 pPr 里必须排在这些元素之前，否则 Word 会报文件损坏
_PBDR_SUCCESSORS = (
    'w:shd', 'w:tabs', 'w:suppressAutoHyphens', 'w:kinsoku', 'w:wordWrap',
    'w:overflowPunct', 'w:topLinePunct', 'w:autoSpaceDE', 'w:autoSpaceDN',
    'w:bidi', 'w:adjustRightInd', 'w:snapToGrid', 'w:spacing', 'w:ind',
    'w:contextualSpacing', 'w:mirrorIndents', 'w:suppressOverlap', 'w:jc',
    'w:textDirection', 'w:textAlignment', 'w:textboxTightWrap', 'w:outlineLvl',
    'w:divId', 'w:cnfStyle', 'w:rPr', 'w:sectPr', 'w:pPrChange',
)


def set_para_border(p, top=None, bottom=None, color="000000"):
    """给段落加横线。top/bottom 传线宽，单位 1/8 磅（18≈2.25磅）。"""
    pPr = p._p.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    for edge, sz in (('top', top), ('bottom', bottom)):
        if not sz:
            continue
        el = OxmlElement('w:' + edge)
        el.set(qn('w:val'), 'single')
        el.set(qn('w:sz'), str(sz))
        el.set(qn('w:space'), '1')
        el.set(qn('w:color'), color)
        pBdr.append(el)
    pPr.insert_element_before(pBdr, *_PBDR_SUCCESSORS)


DATE_PATTERN = re.compile(r"^\d{4}\s*年\s*\d{1,2}\s*月\s*\d{1,2}\s*日$")
# 模型常把一级二级编号叠在一起写成“一、（一）xxx”，只保留一级编号
DOUBLE_NUM = re.compile(r"^([一二三四五六七八九十]+、)\s*（[一二三四五六七八九十]+）")
# 模型常在落款前加“发文单位：/落款单位：”等前缀，删掉
SIGN_PREFIX = re.compile(r"^(发文单位|落款单位|落款部门|落款|署名|单位名称|单位)\s*[：:]\s*")
# 一级标题和正文挤在一行：“一、标题。正文……”
H1_WITH_BODY = re.compile(r"^([一二三四五六七八九十]+、[^。]{2,40})。(\S.*)$")


def _fix_date_zero(s: str) -> str:
    """国标：成文日期不编虚位，10月8日不能写成10月08日"""
    s = re.sub(r"年\s*0(\d)", r"年\1", s)
    s = re.sub(r"月\s*0(\d)", r"月\1", s)
    return s


def parse_plaintext_to_items(plain_text: str):
    lines = [x.strip() for x in plain_text.splitlines() if x.strip()]
    items = []
    if len(lines) == 0:
        return items
    items.append({"type": "title", "text": lines[0]})

    # 先从后往前找到成文日期所在行，落款单位就是它上面一行
    date_idx = -1
    for i in range(len(lines) - 1, 0, -1):
        if DATE_PATTERN.match(lines[i].replace(" ", "")):
            date_idx = i
            break

    for idx in range(1, len(lines)):
        line = lines[idx].replace(" ", "") if DATE_PATTERN.match(lines[idx].replace(" ", "")) else lines[idx]
        line = DOUBLE_NUM.sub(r"\1", line)

        # 成文日期
        if DATE_PATTERN.match(line.replace(" ", "")):
            items.append({"type": "date", "text": _fix_date_zero(line)})
            continue
        # 落款单位：日期上一行，或全文最后一行（没有日期时兜底）
        if (date_idx != -1 and idx == date_idx - 1) or (date_idx == -1 and idx == len(lines) - 1):
            line = SIGN_PREFIX.sub("", line).strip()
            items.append({"type": "sign", "text": line})
            continue

        if re.fullmatch(r".*：", line):
            items.append({"type": "addressee", "text": line})
            continue
        if re.match(r"^[一二三四五六七八九十]+、", line):
            m = H1_WITH_BODY.match(line)
            if m:
                items.append({"type": "h1", "text": m.group(1)})
                items.append({"type": "body", "text": m.group(2)})
            else:
                items.append({"type": "h1", "text": line})
            continue
        if re.match(r"^（[一二三四五六七八九十]+）", line):
            items.append({"type": "h2", "text": line})
            continue
        if re.match(r"^\d+\.", line):
            items.append({"type": "h3", "text": line})
            continue
        items.append({"type": "body", "text": line})
    return items


def build_docx(doc_data: dict, out_path: str):
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Mm(210), Mm(297)
    sec.top_margin, sec.bottom_margin = Mm(37), Mm(35)
    sec.left_margin, sec.right_margin = Mm(28), Mm(26)

    items = doc_data["items"]
    if not items:
        return

    # ================= 版头（红头区）：全部由格式层生成，模型不参与 =================
    meta = doc_data.get("meta") or {}
    head_lines = 0

    def _black3(txt, indent=0):
        """份号/密级/紧急程度：三号黑体，顶格"""
        p = doc.add_paragraph()
        set_body_para(p, first_indent=False)
        if indent:
            p.paragraph_format.left_indent = Pt(indent)
        r = p.add_run(txt)
        set_font(r, "黑体", size=16)

    if meta.get("copy_no"):                      # 份号
        _black3(str(meta["copy_no"]))
        head_lines += 1
    if meta.get("secret"):                       # 密级和保密期限
        _black3(meta["secret"])
        head_lines += 1
    if meta.get("urgency"):                      # 紧急程度
        _black3(meta["urgency"])
        head_lines += 1

    # 发文机关标志：红色小标宋，上边缘距版心上边缘35mm(≈99磅)
    mark = meta.get("issuer_mark", "XX市人民政府文件")
    p_head = doc.add_paragraph()
    p_head.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_body_para(p_head, first_indent=False)
    p_head.paragraph_format.space_before = Pt(max(0, 99 - 28 * head_lines))
    r = p_head.add_run(mark)
    # 没有方正小标宋时退回宋体，补加粗以接近小标宋的笔画厚度
    set_font(r, "方正小标宋简体", size=meta.get("mark_size", 30),
             bold=(_pick_font("方正小标宋简体") != "方正小标宋简体"))
    r.font.color.rgb = RGBColor(0xFF, 0x00, 0x00)

    # 发文字号：三号仿宋居中，位于红头下空二行
    doc_no = meta.get("doc_no", "X政发〔2026〕15号")
    p_no = doc.add_paragraph()
    p_no.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_body_para(p_no, first_indent=False)
    p_no.paragraph_format.space_before = Pt(56)   # 空二行
    r = p_no.add_run(doc_no)
    set_font(r, "仿宋_GB2312", size=16)
    # 红色分隔线：在发文字号下方，与版心等宽
    set_para_border(p_no, bottom=18, color="FF0000")

    for it in items:
        p = doc.add_paragraph()
        ptype = it["type"]
        text = it["text"].strip()

        if ptype == "title":
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            set_body_para(p, first_indent=False)
            p.paragraph_format.space_before = Pt(56)   # 红线下方空二行
            r = p.add_run(text)
            # 方正小标宋本身即标题专用字，国标未要求再加粗；
            # 若本机缺这个字体、退成了宋体，则补加粗模拟小标宋
            set_font(r, "方正小标宋简体", size=22,
                     bold=(_pick_font("方正小标宋简体") != "方正小标宋简体"))
            # 标题下空一行，空行也按28磅行距，避免版面被拉走
            blank = doc.add_paragraph()
            set_body_para(blank, first_indent=False)

        elif ptype == "addressee":
            set_body_para(p, first_indent=False)
            r = p.add_run(text)
            set_font(r, "仿宋_GB2312", size=16)

        elif ptype == "h1":
            set_body_para(p, first_indent=False)
            r = p.add_run(text)
            # 黑体三号，不再叠加加粗
            set_font(r, "黑体", size=16, bold=False)

        elif ptype == "h2":
            set_body_para(p, first_indent=False)
            r = p.add_run(text)
            set_font(r, "楷体_GB2312", size=16)

        elif ptype == "h3":
            set_body_para(p, first_indent=False)
            r = p.add_run(text)
            set_font(r, "仿宋_GB2312", size=16, bold=True)

        elif ptype == "body":
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            set_body_para(p, first_indent=True)
            r = p.add_run(text)
            set_font(r, "仿宋_GB2312", size=16)

        elif ptype in ("sign", "date"):
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            set_body_para(p, first_indent=False)
            # 国标：成文日期右空四字，三号字4字=64磅
            p.paragraph_format.right_indent = Pt(64)
            r = p.add_run(text)
            set_font(r, "仿宋_GB2312", size=16)

    # ================= 版记（抄送、印发机关、印发日期）：四号仿宋 =================
    print_org = meta.get("print_org")
    print_date = meta.get("print_date")
    cc = meta.get("cc")
    if cc or print_org:
        doc.add_paragraph()                                   # 与正文空开一行
        bottom_line = None
        if cc:
            p_cc = doc.add_paragraph()
            set_body_para(p_cc, first_indent=False)
            p_cc.paragraph_format.left_indent = Pt(14)         # 左空一字
            set_para_border(p_cc, top=8)                       # 版记上线
            r = p_cc.add_run("抄送：" + cc.rstrip("。") + "。")
            set_font(r, "仿宋_GB2312", size=14)
            bottom_line = 8
        if print_org:
            p_pr = doc.add_paragraph()
            set_body_para(p_pr, first_indent=False)
            p_pr.paragraph_format.left_indent = Pt(14)
            p_pr.paragraph_format.tab_stops.add_tab_stop(Mm(156), WD_TAB_ALIGNMENT.RIGHT)
            set_para_border(p_pr, top=8, bottom=8)             # 印发行上下各一线
            r = p_pr.add_run(print_org)
            set_font(r, "仿宋_GB2312", size=14)
            r2 = p_pr.add_run("\t" + (print_date or ""))       # 日期右空一字
            set_font(r2, "仿宋_GB2312", size=14)
        elif cc and bottom_line:                               # 只有抄送时补下线
            p_end = doc.add_paragraph()
            set_body_para(p_end, first_indent=False)
            set_para_border(p_end, top=8)

    # ===== 页码：单页码居右空一字，双页码居左空一字，四号宋体，数字两侧一字线 =====
    def _write_page_no(footer, align):
        footer_p = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
        footer_p.clear()
        footer_p.alignment = align
        is_right = align == WD_ALIGN_PARAGRAPH.RIGHT
        head = "" if is_right else "　"   # 双页居左，前面空一字
        tail = "　" if is_right else ""   # 单页居右，后面空一字
        run = footer_p.add_run(head + "— ")
        set_font(run, "宋体", size=14)
        fld = run._r.makeelement(qn('w:fldSimple'), {qn('w:instr'): ' PAGE '})
        run._r.addnext(fld)
        run2 = footer_p.add_run(" —" + tail)
        set_font(run2, "宋体", size=14)

    # 打开“奇偶页不同页码”开关
    settings_el = doc.settings.element
    if settings_el.find(qn('w:evenAndOddHeaders')) is None:
        settings_el.append(OxmlElement('w:evenAndOddHeaders'))

    _write_page_no(sec.footer, WD_ALIGN_PARAGRAPH.RIGHT)           # 单页
    _write_page_no(sec.even_page_footer, WD_ALIGN_PARAGRAPH.LEFT)  # 双页

    doc.save(out_path)


# 对外暴露一个简便入口：输入纯文本 + 输出文件路径，直接生成word
def plaintext_to_gov_docx(plain_text: str, output_file: str, meta: dict = None):
    item_list = parse_plaintext_to_items(plain_text)
    data = {"items": item_list, "meta": meta or {
        "issuer_mark": "XX市人民政府文件",
        "doc_no": "X政发〔2026〕15号",
        "print_org": "XX市人民政府办公室",
        "print_date": "2026年11月30日印发",
        "cc": "",
    }}
    build_docx(data, output_file)
