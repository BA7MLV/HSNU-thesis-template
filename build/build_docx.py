# -*- coding: utf-8 -*-
"""生成韩山师范学院本科毕业论文 Word 模板。

用法：python3 build/build_docx.py
输出：word/hstc-thesis-template.docx

规范实现要点：
    页面 A4，上/下 2.5cm，左 3cm，右 2cm；1.25 倍行距；正文小四宋体；
    页码自正文起、页面底端居中；注释为页末注、带圈数字；三线表；图表题注五号宋体。
"""

import os
import sys

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor
from docx.enum.section import WD_SECTION

SONG = "宋体"
HEI = "黑体"
KAI = "楷体_GB2312"
TNR = "Times New Roman"
MATH = "Cambria Math"

TEXT_WIDTH_CM = 21.0 - 3.0 - 2.0  # A4 宽减去左右页边距 = 16cm

TABLE_NO = [1]
FOOTNOTES = {}
FOOTNOTE_MARKS = "①②③④⑤⑥⑦⑧⑨⑩"


# ---------------------------------------------------------------------------
# 基础工具
# ---------------------------------------------------------------------------

TCPR_ORDER = [
    "w:cnfStyle", "w:tcW", "w:gridSpan", "w:hMerge", "w:vMerge", "w:tcBorders",
    "w:shd", "w:noWrap", "w:tcMar", "w:textDirection", "w:tcFitText",
    "w:vAlign", "w:hideMark", "w:headers", "w:cellIns", "w:cellDel",
    "w:cellMerge", "w:tcPrChange",
]
SECTPR_ORDER = [
    "w:footnotePr", "w:endnotePr", "w:type", "w:pgSz", "w:pgMar",
    "w:paperSrc", "w:pgBorders", "w:lnNumType", "w:pgNumType", "w:cols",
    "w:formProt", "w:vAlign", "w:noEndnote", "w:titlePg",
    "w:textDirection", "w:bidi", "w:rtlGutter", "w:docGrid",
    "w:printerSettings", "w:sectPrChange",
]
TBLPR_ORDER = [
    "w:tblStyle", "w:tblpPr", "w:tblOverlap", "w:bidiVisual",
    "w:tblStyleRowBandSize", "w:tblStyleColBandSize", "w:tblW", "w:jc",
    "w:tblCellSpacing", "w:tblInd", "w:tblBorders", "w:shd", "w:tblLayout",
    "w:tblCellMar", "w:tblLook", "w:tblCaption", "w:tblDescription",
]


def insert_in_order(parent, element, order):
    """按 OOXML 规定的子元素顺序插入，避免 Word 报文件损坏。"""
    tag = element.tag
    try:
        idx = order.index(
            next(n for n in order if qn(n) == tag))
    except StopIteration:
        parent.append(element)
        return element
    for child in list(parent):
        try:
            child_idx = order.index(
                next(n for n in order if qn(n) == child.tag))
        except StopIteration:
            continue
        if child_idx > idx:
            child.addprevious(element)
            return element
    parent.append(element)
    return element


def get_or_insert(parent, tag, order):
    found = parent.find(qn(tag))
    if found is None:
        found = OxmlElement(tag)
        insert_in_order(parent, found, order)
    return found



def style_fonts(style, cn, en=TNR, size=None, bold=None, italic=None):
    rPr = style.element.get_or_add_rPr()
    rFonts = rPr.get_or_add_rFonts()
    for attr in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
        if rFonts.get(qn(attr)) is not None:
            del rFonts.attrib[qn(attr)]
    rFonts.set(qn("w:ascii"), en)
    rFonts.set(qn("w:hAnsi"), en)
    rFonts.set(qn("w:eastAsia"), cn)
    rFonts.set(qn("w:cs"), en)
    if size is not None:
        style.font.size = Pt(size)
    if bold is not None:
        style.font.bold = bold
    if italic is not None:
        style.font.italic = italic
    style.font.color.rgb = RGBColor(0, 0, 0)
    color = rPr.find(qn("w:color"))
    if color is not None:
        for attr in ("w:themeColor", "w:themeShade", "w:themeTint"):
            if color.get(qn(attr)) is not None:
                del color.attrib[qn(attr)]


def style_para(style, line=1.25, before=0, after=0, align="justify",
               first_line_chars=0, left_chars=0, hanging_chars=0,
               keep_next=False):
    pf = style.paragraph_format
    pf.line_spacing = line
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.alignment = {
        "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
        "left": WD_ALIGN_PARAGRAPH.LEFT,
        "center": WD_ALIGN_PARAGRAPH.CENTER,
        "right": WD_ALIGN_PARAGRAPH.RIGHT,
    }[align]
    pf.keep_with_next = keep_next
    pPr = style.element.get_or_add_pPr()
    ind = pPr.get_or_add_ind()
    size_pt = style.font.size.pt if style.font.size is not None else 12
    for attr in ("w:firstLineChars", "w:firstLine", "w:leftChars",
                 "w:left", "w:hangingChars", "w:hanging"):
        if ind.get(qn(attr)) is not None:
            del ind.attrib[qn(attr)]
    if first_line_chars:
        ind.set(qn("w:firstLineChars"), str(int(first_line_chars * 100)))
        ind.set(qn("w:firstLine"), str(int(first_line_chars * size_pt * 20)))
    if left_chars or hanging_chars:
        ind.set(qn("w:leftChars"), str(int(left_chars * 100)))
        ind.set(qn("w:left"), str(int(left_chars * size_pt * 20)))
        if hanging_chars:
            ind.set(qn("w:hangingChars"), str(int(hanging_chars * 100)))
            ind.set(qn("w:hanging"), str(int(hanging_chars * size_pt * 20)))


def run_font(run, cn=SONG, en=TNR, size=None, bold=None, italic=None,
             superscript=False, subscript=False):
    if cn is not None or en is not None:
        rFonts = run._r.get_or_add_rPr().get_or_add_rFonts()
        if cn is not None:
            rFonts.set(qn("w:eastAsia"), cn)
        if en is not None:
            for attr in ("w:ascii", "w:hAnsi", "w:cs"):
                rFonts.set(qn(attr), en)
    if size is not None:
        run.font.size = Pt(size)
    if bold is not None:
        run.font.bold = bold
    if italic is not None:
        run.font.italic = italic
    if superscript:
        run.font.superscript = True
    if subscript:
        run.font.subscript = True


def para(doc, style=None, text=None, align=None, first_line_chars=None,
         space_before=None, space_after=None, bold=None, cn=None, en=None,
         size=None, italic=None):
    p = doc.add_paragraph(style=style)
    if text is not None:
        run = p.add_run(text)
        # 没有显式覆盖时，从段落样式继承字体（例如封面黑体、声明楷体）。
        run_font(run, cn=cn, en=en, size=size, bold=bold, italic=italic)
    if align is not None:
        p.paragraph_format.alignment = {
            "left": WD_ALIGN_PARAGRAPH.LEFT,
            "center": WD_ALIGN_PARAGRAPH.CENTER,
            "right": WD_ALIGN_PARAGRAPH.RIGHT,
            "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
        }[align]
    if first_line_chars is not None:
        ind = p._p.get_or_add_pPr().get_or_add_ind()
        base = size or 12
        ind.set(qn("w:firstLineChars"), str(int(first_line_chars * 100)))
        ind.set(qn("w:firstLine"), str(int(first_line_chars * base * 20)))
    if space_before is not None:
        p.paragraph_format.space_before = Pt(space_before)
    if space_after is not None:
        p.paragraph_format.space_after = Pt(space_after)
    return p


def add_math_runs(p, text, size=12, bold=False):
    """把 a^{T} / d_{k} 语法排成上标、下标。"""
    i = 0
    buf = ""
    while i < len(text):
        ch = text[i]
        if ch in "^_":
            if buf:
                run = p.add_run(buf)
                run_font(run, cn=SONG, en=MATH, size=size, bold=bold,
                         italic=True)
                buf = ""
            if i + 1 < len(text) and text[i + 1] == "{":
                end = text.index("}", i)
                content = text[i + 2:end]
                i = end + 1
            else:
                content = text[i + 1]
                i += 2
            run = p.add_run(content)
            run_font(run, cn=SONG, en=MATH, size=size, bold=bold, italic=True)
            if ch == "^":
                run.font.superscript = True
            else:
                run.font.subscript = True
            continue
        buf += ch
        i += 1
    if buf:
        run = p.add_run(buf)
        run_font(run, cn=SONG, en=MATH, size=size, bold=bold, italic=True)


def add_formula(doc, text, number=None):
    p = doc.add_paragraph(style="公式")
    tabs = p.paragraph_format.tab_stops
    tabs.add_tab_stop(Cm(TEXT_WIDTH_CM / 2), WD_TAB_ALIGNMENT.CENTER)
    tabs.add_tab_stop(Cm(TEXT_WIDTH_CM), WD_TAB_ALIGNMENT.RIGHT)
    p.add_run("\t")
    add_math_runs(p, text)
    if number:
        p.add_run("\t（%d）" % number)
    return p


def add_footnote(p, text):
    fid = len(FOOTNOTES) + 1
    mark = FOOTNOTE_MARKS[fid - 1]
    FOOTNOTES[fid] = text
    run = p.add_run()
    run_font(run, cn=SONG, en=TNR, size=12)
    run.font.superscript = True
    ref = OxmlElement("w:footnoteReference")
    ref.set(qn("w:id"), str(fid))
    ref.set(qn("w:customMarkFollows"), "1")
    run._r.append(ref)
    t = OxmlElement("w:t")
    t.set(qn("xml:space"), "preserve")
    t.text = mark
    run._r.append(t)


def build_footnotes_part(document):
    """写入 word/footnotes.xml（带圈自定义标记的页末注）。"""
    head = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
        '<w:footnotes %s>' % nsdecls("w", "r")
    )
    body = []
    body.append(
        '<w:footnote w:type="separator" w:id="-1"><w:p><w:pPr><w:spacing '
        'w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r>'
        '<w:separator/></w:r></w:p></w:footnote>'
    )
    body.append(
        '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:pPr>'
        '<w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r>'
        '<w:continuationSeparator/></w:r></w:p></w:footnote>'
    )
    for fid in sorted(FOOTNOTES):
        mark = FOOTNOTE_MARKS[fid - 1]
        text = (FOOTNOTES[fid]
                .replace("&", "&amp;")
                .replace("<", "&lt;")
                .replace(">", "&gt;"))
        body.append(
            '<w:footnote w:id="%d"><w:p><w:pPr>'
            '<w:spacing w:line="240" w:lineRule="auto" w:before="0" w:after="0"/>'
            '<w:ind w:firstLine="0" w:left="0"/><w:jc w:val="left"/></w:pPr>'
            '<w:r><w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s" w:eastAsia="%s"/>'
            '<w:vertAlign w:val="superscript"/><w:sz w:val="18"/>'
            '<w:szCs w:val="18"/></w:rPr><w:t>%s</w:t></w:r>'
            '<w:r><w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s" w:eastAsia="%s"/>'
            '<w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr>'
            '<w:t xml:space="preserve"> %s</w:t></w:r></w:p></w:footnote>'
            % (fid, TNR, TNR, SONG, mark, TNR, TNR, SONG, text)
        )
    xml = head + "".join(body) + "</w:footnotes>"
    part = Part(
        PackURI("/word/footnotes.xml"),
        "application/vnd.openxmlformats-officedocument.wordprocessingml."
        "footnotes+xml",
        xml.encode("utf-8"),
        document.part.package,
    )
    document.part.relate_to(
        part,
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
        "footnotes",
    )


def add_page_number_footer(section):
    footer = section.footer
    footer.is_linked_to_previous = False
    p = footer.paragraphs[0]
    p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run()
    run_font(run, cn=SONG, en=TNR, size=10.5)
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE  \\* ARABIC "
    sep = OxmlElement("w:fldChar")
    sep.set(qn("w:fldCharType"), "separate")
    result = OxmlElement("w:t")
    result.text = "1"
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    run._r.append(begin)
    run._r.append(instr)
    run._r.append(sep)
    run._r.append(result)
    run._r.append(end)


def set_page_number_start(section, start=1):
    sectPr = section._sectPr
    pgNumType = get_or_insert(sectPr, "w:pgNumType", SECTPR_ORDER)
    pgNumType.set(qn("w:start"), str(start))


def clear_footer(section):
    section.footer.is_linked_to_previous = False
    for p in section.footer.paragraphs:
        for r in list(p.runs):
            r._r.getparent().remove(r._r)


def cell_border(cell, edge, sz, val="single"):
    tcPr = cell._tc.get_or_add_tcPr()
    borders = get_or_insert(tcPr, "w:tcBorders", TCPR_ORDER)
    el = borders.find(qn("w:" + edge))
    if el is None:
        el = OxmlElement("w:" + edge)
        borders.append(el)
    el.set(qn("w:val"), val)
    el.set(qn("w:sz"), str(sz))
    el.set(qn("w:space"), "0")
    el.set(qn("w:color"), "000000")


def table_no_borders(table):
    tblPr = table._tbl.tblPr
    for old in tblPr.findall(qn("w:tblBorders")):
        tblPr.remove(old)
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement("w:" + edge)
        el.set(qn("w:val"), "none")
        el.set(qn("w:sz"), "0")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "auto")
        borders.append(el)
    insert_in_order(tblPr, borders, TBLPR_ORDER)


def cell_text(cell, text, bold=False, align="center", size=10.5):
    cell.text = ""
    p = cell.paragraphs[0]
    p.style = cell.part.document.styles["表格文字"]
    p.paragraph_format.alignment = {
        "center": WD_ALIGN_PARAGRAPH.CENTER,
        "left": WD_ALIGN_PARAGRAPH.LEFT,
    }[align]
    run = p.add_run(text)
    run_font(run, cn=SONG, en=TNR, size=size, bold=bold)
    tcPr = cell._tc.get_or_add_tcPr()
    vAlign = get_or_insert(tcPr, "w:vAlign", TCPR_ORDER)
    vAlign.set(qn("w:val"), "center")


def three_line_table(doc, headers, rows, widths_cm=None, size=10.5):
    table = doc.add_table(rows=len(rows) + 1, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = True
    table_no_borders(table)
    for i, h in enumerate(headers):
        cell_text(table.rows[0].cells[i], h, size=size)
    for r, row in enumerate(rows, start=1):
        for c, value in enumerate(row):
            cell_text(table.rows[r].cells[c], value, size=size)
    for cell in table.rows[0].cells:
        cell_border(cell, "top", 12)
        cell_border(cell, "bottom", 4)
    for cell in table.rows[-1].cells:
        cell_border(cell, "bottom", 12)
    if widths_cm:
        tbl = table._tbl
        tblPr = tbl.tblPr
        tblW = OxmlElement("w:tblW")
        tblW.set(qn("w:type"), "dxa")
        tblW.set(qn("w:w"), str(int(sum(widths_cm) * 567)))
        for old in tblPr.findall(qn("w:tblW")):
            tblPr.remove(old)
        insert_in_order(tblPr, tblW, TBLPR_ORDER)
        layout = get_or_insert(tblPr, "w:tblLayout", TBLPR_ORDER)
        layout.set(qn("w:type"), "fixed")
        for row in table.rows:
            for idx, w in enumerate(widths_cm):
                row.cells[idx].width = Cm(w)
    return table



def table_head(doc, title, unit=""):
    """三段式表头：表号居左、表名居中、计量单位居右，宽度与表格线一致。"""
    p = doc.add_paragraph(style="图表题注")
    p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.first_line_indent = Pt(0)
    pf = p.paragraph_format
    pf.tab_stops.add_tab_stop(Cm(TEXT_WIDTH_CM / 2), WD_TAB_ALIGNMENT.CENTER)
    pf.tab_stops.add_tab_stop(Cm(TEXT_WIDTH_CM), WD_TAB_ALIGNMENT.RIGHT)
    p.add_run("表%d\t%s\t%s" % (TABLE_NO[0], title, unit))
    TABLE_NO[0] += 1
    return p


# ---------------------------------------------------------------------------
# 文档与样式
# ---------------------------------------------------------------------------
def build_styles(doc):
    styles = doc.styles

    # 文档默认字体：西文 Times New Roman，中文宋体
    rPrDefault = (styles.element.find(qn("w:docDefaults"))
                  .find(qn("w:rPrDefault")).find(qn("w:rPr")))
    rFonts = rPrDefault.get_or_add_rFonts()
    for attr in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
        if rFonts.get(qn(attr)) is not None:
            del rFonts.attrib[qn(attr)]
    rFonts.set(qn("w:ascii"), TNR)
    rFonts.set(qn("w:hAnsi"), TNR)
    rFonts.set(qn("w:eastAsia"), SONG)
    rFonts.set(qn("w:cs"), TNR)
    # 模板的东亚校对与主题语言统一为中国大陆简体中文。
    rPrDefault.find(qn("w:lang")).set(qn("w:eastAsia"), "zh-CN")
    doc.settings.element.find(qn("w:themeFontLang")).set(qn("w:eastAsia"), "zh-CN")

    normal = styles["Normal"]
    style_fonts(normal, SONG, TNR, 12, bold=False)
    style_para(normal, line=1.25, align="justify")

    def new(name, base="Normal", cn=SONG, en=TNR, size=12, bold=False,
            line=1.25, before=0, after=0, align="justify", first=0,
            left=0, hanging=0, keep_next=False):
        style = styles.add_style(name, 1)  # 1 = paragraph
        style.base_style = styles[base]
        style.quick_style = True
        style_fonts(style, cn, en, size, bold=bold)
        style_para(style, line=line, before=before, after=after, align=align,
                   first_line_chars=first, left_chars=left,
                   hanging_chars=hanging, keep_next=keep_next)
        return style

    # 正文各级标题：小四号黑体，顶格，单独占行
    for idx in (1, 2, 3, 4):
        st = styles["Heading %d" % idx]
        style_fonts(st, HEI, TNR, 12, bold=False, italic=False)
        style_para(st, line=1.25, before=8, after=4, align="left")
        st.paragraph_format.keep_with_next = True
        st.paragraph_format.outline_level = idx - 1

    new("论文题目", cn=SONG, size=18, align="center", after=6)
    new("论文副标题", cn=SONG, size=16, align="center", after=6)
    new("正文", cn=SONG, size=12, first=2)
    new("摘要正文", cn=SONG, size=14, first=2)
    new("英文摘要正文", cn=SONG, en=TNR, size=14, first=2, align="justify")
    new("声明标题", cn=KAI, size=22, align="center", after=18)
    new("声明正文", cn=KAI, size=15, first=2)
    new("封面条目", cn=HEI, size=16, bold=True, align="center", line=1.0,
        before=10)
    # OA 式样：校名 26 磅加粗，论文类型 36 磅，届别 26 磅。
    for name, size, bold, before, after in (
        ("封面标题", 26, True, 16, 0),
        ("封面副标题", 36, False, 0, 0),
        ("封面年份", 26, False, 0, 70),
    ):
        st = new(name, cn=HEI, size=size, bold=bold, align="center",
                 before=before, after=after)
        st.paragraph_format.line_spacing = Pt(49)
    new("封面英文题目", cn=SONG, en=TNR, size=14, align="center", line=1.25,
        before=8)
    new("目录标题", cn=HEI, size=18, align="center", after=12)
    new("图表题注", cn=SONG, size=10.5, align="center", line=1.0, before=3,
        after=3, keep_next=True)
    new("表格文字", cn=SONG, size=10.5, align="center", line=1.0)
    new("表注", cn=SONG, size=10.5, align="left", line=1.0, before=3)
    new("公式", cn=SONG, en=MATH, size=12, align="left", before=6, after=6)
    new("参考文献标题", cn=HEI, size=12, bold=True, align="left", after=6)
    new("参考文献条目", cn=SONG, size=12, align="justify", left=2.2,
        hanging=2.2)
    new("附录标题", cn=HEI, size=18, bold=True, align="center", before=6,
        after=8)
    new("附录项目", cn=HEI, size=14, bold=True, align="left", before=6,
        after=4, keep_next=True)
    new("致谢标题", cn=HEI, size=18, bold=True, align="center", before=6,
        after=10)
    new("程序代码", cn=SONG, en="Courier New", size=9, align="left", line=1.0)

    for idx in (1, 2):
        st = new("toc %d" % idx, cn=SONG, size=12, align="left", line=1.25,
                 after=2)
        st.element.set(qn("w:styleId"), "TOC%d" % idx)
        if st.element.get(qn("w:customStyle")) is not None:
            del st.element.attrib[qn("w:customStyle")]
        pf = st.paragraph_format
        pf.tab_stops.add_tab_stop(Cm(TEXT_WIDTH_CM * (1 if idx == 1 else 1)),
                                  WD_TAB_ALIGNMENT.RIGHT,
                                  WD_TAB_LEADER.DOTS)
        if idx == 2:
            ind = st.element.get_or_add_pPr().get_or_add_ind()
            ind.set(qn("w:leftChars"), "200")
            ind.set(qn("w:left"), "480")


# ---------------------------------------------------------------------------
# 各部分内容
# ---------------------------------------------------------------------------
def build_cover(doc):
    para(doc, "封面标题", "\u2002".join("韩山师范学院"))
    para(doc, "封面副标题", "\u2002".join("学生毕业论文"))
    para(doc, "封面年份", "（2026届）")
    para(doc, "封面条目", "题目（中文）　基于深度学习的中文文本情感分析方法研究")
    para(doc, "封面条目", "　　　　　　——以在线评论为应用场景", cn=HEI, size=15)
    para(doc, "封面英文题目",
         "（英文）Research on Chinese Text Sentiment Analysis Based on Deep "
         "Learning: A Case Study of Online Reviews")
    para(doc, "封面条目", "学    院：计算机与信息工程学院")
    para(doc, "封面条目", "专    业：计算机科学与技术      班    级：20221611")
    para(doc, "封面条目", "姓    名：张三                  学    号：2022161101")
    para(doc, "封面条目", "指导教师：李四  教授")
    p = para(doc, "封面条目", "韩山师范学院教务部制")
    # 给不同黑体的行框高度留余量，避免落款被挤到下一页。
    p.paragraph_format.space_before = Pt(130)


def build_declaration(doc):
    p = para(doc, "声明标题", "诚 信 声 明")
    p.paragraph_format.page_break_before = True
    para(doc, "声明正文",
         "我声明，所呈交的毕业论文是本人在老师指导下进行的研究工作及取得的研究"
         "成果。据我查证，除了文中特别加以标注和致谢的地方外，论文中不包含其他"
         "人已经发表或撰写过的研究成果，我承诺，论文中的所有内容均真实、可信。")
    p = para(doc, "声明正文", align="right")
    p.paragraph_format.space_before = Pt(120)
    run = p.add_run("毕业论文作者签名：电子签      签名日期：2026年5月1日")
    run_font(run, cn=KAI, size=15)


def build_abstract_cn(doc, abstract, keywords):
    head = para(doc, "摘要正文", first_line_chars=2)
    head.paragraph_format.page_break_before = True
    run = head.add_run("摘要：")
    run_font(run, cn=SONG, size=14)
    run = head.add_run(abstract)
    run_font(run, cn=SONG, size=14)

    p = para(doc, "摘要正文", first_line_chars=2)
    p.paragraph_format.space_before = Pt(14)
    run = p.add_run("关键词：")
    run_font(run, cn=SONG, size=14)
    run = p.add_run(keywords)
    run_font(run, cn=SONG, size=14)


def build_abstract_en(doc, abstract, keywords):
    head = para(doc, "英文摘要正文", first_line_chars=2)
    head.paragraph_format.page_break_before = True
    run = head.add_run("Abstract：")
    run_font(run, cn=SONG, en=TNR, size=14)
    run = head.add_run(abstract)
    run_font(run, cn=SONG, en=TNR, size=14)

    p = para(doc, "英文摘要正文", first_line_chars=2)
    p.paragraph_format.space_before = Pt(14)
    run = p.add_run("Key words:")
    run_font(run, cn=SONG, en=TNR, size=14)
    run = p.add_run(keywords)
    run_font(run, cn=SONG, en=TNR, size=14)


def build_toc(doc):
    p = para(doc, "目录标题", "目　录")
    p.paragraph_format.page_break_before = True
    p = doc.add_paragraph()
    p.paragraph_format.tab_stops.add_tab_stop(
        Cm(TEXT_WIDTH_CM), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
    run = p.add_run()
    run_font(run, cn=SONG, size=12)
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    begin.set(qn("w:dirty"), "true")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = ' TOC \\o "1-2" \\h \\z \\u '
    sep = OxmlElement("w:fldChar")
    sep.set(qn("w:fldCharType"), "separate")
    txt = OxmlElement("w:t")
    txt.text = "（打开文档后在此处右键 → 更新域，即可生成目录）"
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    for el in (begin, instr, sep):
        run._r.append(el)
    run2 = p.add_run()
    run_font(run2, cn=SONG, size=12)
    run2._r.append(txt)
    run3 = p.add_run()
    run_font(run3, cn=SONG, size=12)
    run3._r.append(end)


def build_body(doc):
    para(doc, "论文题目", "基于深度学习的中文文本情感分析方法研究")
    para(doc, "论文副标题", "——以在线评论为应用场景")

    def h(level, text):
        p = doc.add_paragraph(style="Heading %d" % level)
        run = p.add_run(text)
        run_font(run, cn=HEI, size=12)
        return p

    def body(text, first=True):
        return para(doc, "正文", text, first_line_chars=2 if first else 0)

    h(1, "1. 绪论")
    h(2, "1.1 研究背景与意义")
    p = body("随着移动互联网和电子商务的快速发展，网络购物已成为人们日常消费的重要"
             "方式。消费者在购买商品或服务后，往往会在电商平台、社交媒体上发布评论，"
             "表达自己的使用体验和情感倾向")
    add_footnote(p, "本研究中“在线评论”指用户在电商平台上发布的、针对具体商品或服务的"
                    "文字评价，不含图片与视频。")
    body("。这些评论中蕴含着丰富的用户意见，对商家改进产品、平台优化推荐以及消费者"
         "做出购买决策都具有重要的参考价值。", first=False)
    body("然而，在线评论数量巨大且增长迅速，人工阅读和分析已不现实，必须借助自然语言"
         "处理技术实现自动化的情感分析。中文评论具有表述简洁、口语化强、情感表达隐晦"
         "等特点，使得通用的情感分析方法难以取得理想效果。因此，研究面向中文短文本的"
         "高效情感分析方法具有重要的理论意义和应用价值。")

    h(2, "1.2 国内外研究现状")
    h(3, "1.2.1 基于词典与规则的方法")
    body("早期的研究主要依赖人工构建的情感词典和分类规则。这类方法可解释性强、计算"
         "开销小，但对词典的覆盖度和领域迁移能力依赖较大，难以处理反讽、隐喻等复杂"
         "表达。")
    h(3, "1.2.2 基于机器学习与深度学习的方法")
    body("随着深度学习的发展，循环神经网络、卷积神经网络等模型被广泛用于文本情感"
         "分类，预训练语言模型的出现进一步提升了模型的语义表示能力。")
    h(4, "1.2.2.1 预训练语言模型")
    body("预训练语言模型通过大规模语料的自监督学习获得通用语义表示能力，其输出的"
         "词向量随上下文变化而变化，显著提升了各类下游任务的效果。")
    body("预训练语言模型的优势主要体现在两个方面：")
    body("① 语义表示随上下文动态变化；")
    body("② 通过微调即可迁移到情感分析等下游任务。")
    h(3, "1.2.3 存在的问题")
    body("现有研究仍存在以下不足：")
    body("（1）中文评论文本较短，上下文信息有限，模型容易出现过拟合；")
    body("（2）面向特定领域的标注数据稀缺，模型跨领域泛化能力不足；")
    body("（3）注意力机制的可解释性尚未得到充分利用。")
    h(2, "1.3 研究内容与论文结构")
    body("本文围绕中文在线评论的情感分析展开研究，主要工作包括：")
    body("（1）构建面向电商评论的中文情感分析数据集，并完成数据清洗与标注；")
    body("（2）设计融合预训练语言模型与自注意力机制的情感分类模型；")
    body("（3）在公开数据集与自建数据集上进行对比实验与消融实验。")
    body("全文共分五章：第一章为绪论；第二章介绍相关理论与技术基础；第三章给出模型"
         "设计；第四章进行实验与分析；第五章总结全文并展望后续工作。")

    h(1, "2. 相关理论与技术基础")
    h(2, "2.1 注意力机制")
    body("注意力机制通过为输入序列的不同位置分配不同权重，使模型能够聚焦于关键信息。"
         "给定查询向量 q 与键值矩阵 K、V，缩放点积注意力的计算方式为")
    add_formula(doc, "Attention(q, K, V) = softmax(qK^{T}/√d_{k})V", 1)
    body("其中 d 为键向量的维度，用于防止内积过大导致梯度消失。式（1）是 Transformer "
         "结构的基础运算单元。")

    h(2, "2.2 评价指标")
    body("设真正例、假正例、真负例、假负例的数量分别为 TP、FP、TN、FN，则精确率 P、"
         "召回率 R 与 F 值的定义分别为")
    add_formula(doc, "P = TP/(TP+FP)    R = TP/(TP+FN)    F_{1} = 2PR/(P+R)", 2)
    body("分类准确率则定义为 Acc = (TP+TN)/(TP+FP+TN+FN)。")

    h(1, "3. 模型设计")
    h(2, "3.1 总体结构")
    body("本文提出的情感分析模型由输入表示层、语义编码层、注意力层与分类层四部分"
         "组成，整体结构如图 1 所示。")
    build_figure_placeholder(doc, "图1 情感分析模型总体结构图")

    h(2, "3.2 实验数据集与结果")
    body("实验数据由公开的中文情感分析数据集与自建电商评论数据集两部分组成，规模见"
         "表 1。")
    p = table_head(doc, "实验数据集规模统计表", "计量单位：条")
    p.paragraph_format.keep_with_next = True
    three_line_table(
        doc,
        ["数据集", "训练集", "验证集", "测试集"],
        [["公开数据集", "12 000", "1 500", "1 500"],
         ["自建数据集", "8 000", "1 000", "1 000"],
         ["合计", "20 000", "2 500", "2 500"]],
        widths_cm=[6.4, 3.2, 3.2, 3.2],
    )
    para(doc, "表注", "数据来源：作者整理。")

    body("为验证所提模型的有效性，将其与三种基线模型进行对比，结果见表 2。")
    p = table_head(doc, "不同模型的实验结果对比表")
    p.paragraph_format.keep_with_next = True
    three_line_table(
        doc,
        ["模型", "准确率/%", "F1 值/%", "训练时长/s"],
        [["TextCNN", "87.3", "86.5", "126"],
         ["BiGRU", "89.4", "88.7", "153"],
         ["BERT", "92.1", "91.6", "308"],
         ["本文模型", "93.6", "93.2", "325"]],
        widths_cm=[6.4, 3.2, 3.2, 3.2],
    )
    body("由表 2 可见，本文模型在准确率与 F 值上均优于基线模型，但训练时长略有增加。")

    h(1, "4. 结论")
    h(2, "4.1 工作总结")
    body("本文针对中文在线评论的情感分析问题，构建了融合预训练语言模型与自注意力机制"
         "的情感分类模型，并完成了数据集构建、模型实现与对比实验。实验结果表明，所提"
         "模型的准确率达到 93.6%，优于三种基线模型，验证了方法在中文短文本情感分析"
         "任务上的有效性。")
    h(2, "4.2 不足与展望")
    body("本文工作仍存在以下不足：一是自建数据集的规模有限，标注一致性有待进一步"
         "提高；二是模型未考虑评论中图文结合的多模态信息。后续工作将从扩充领域数据集、"
         "引入多模态特征以及模型轻量化部署三个方面继续深入。")


def build_figure_placeholder(doc, caption):
    table = doc.add_table(rows=1, cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table_no_borders(table)
    cell = table.rows[0].cells[0]
    cell.width = Cm(TEXT_WIDTH_CM * 0.7)
    cell.height = Cm(4.5)
    for edge in ("top", "left", "bottom", "right"):
        cell_border(cell, edge, 4)
    cell.text = ""
    p = cell.paragraphs[0]
    p.style = cell.part.document.styles["表格文字"]
    p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("（此处插入图片）")
    run_font(run, cn=SONG, size=10.5)
    para(doc, "图表题注", caption)


def build_references(doc):
    p = para(doc, "参考文献标题", "参考文献")
    p.paragraph_format.page_break_before = True
    refs = [
        "[1] 李航. 统计学习方法[M]. 北京: 清华大学出版社, 2019. 12-38.",
        "[2] 张三, 李四, 王五, 等. 基于注意力机制的中文情感分析[J]. 中文信息学报, "
        "2023, (37)4: 55-63.",
        "[3] 李四. 中文情感分析研究的现状与趋势[N]. 中国社会科学报, 2024-05-16.",
        "[4] 王五. 面向电商评论的情感分类方法[A]. 见: 赵六. 中国计算语言学大会"
        "论文集[C]. 北京: 科学出版社, 2023. 120-128.",
        "[5] 王芳. 面向电商评论的情感分析方法研究[D·硕士学位论文]. 广州: 华南理工"
        "大学, 2022.",
        "[6] 中国互联网络信息中心. 第 55 次中国互联网络发展状况统计报告[EB/OL]. "
        "https://www.cnnic.net.cn, 2025-01-17/2025-11-20.",
    ]
    for ref in refs:
        para(doc, "参考文献条目", ref)


def build_appendix(doc):
    p = para(doc, "附录标题", "附录")
    p.paragraph_format.page_break_before = True
    para(doc, "附录项目", "附 录 A")
    p = para(doc, "正文", "主要符号与缩略语说明", first_line_chars=2)
    p.paragraph_format.space_after = Pt(4)
    para(doc, "正文", "正文中使用的渐进符号一律采用国家标准 GB 3102.11—93 规定的写法，"
                      "主要符号说明见表 3。", first_line_chars=2)
    p = table_head(doc, "主要符号说明表")
    p.paragraph_format.keep_with_next = True
    three_line_table(
        doc,
        ["符号", "含义"],
        [["x", "输入文本的词向量序列"],
         ["α", "注意力权重"],
         ["Acc", "分类准确率"]],
        widths_cm=[5.0, 11.0],
    )
    para(doc, "附录项目", "附 录 B")
    p = para(doc, "正文", "核心程序代码", first_line_chars=2)
    p.paragraph_format.space_after = Pt(4)
    for line in [
        "for epoch in range(num_epochs):",
        "    model.train()",
        "    for batch in train_loader:",
        "        logits = model(batch.input_ids, batch.attention_mask)",
        "        loss = criterion(logits, batch.labels)",
        "        optimizer.zero_grad()",
        "        loss.backward()",
        "        optimizer.step()",
    ]:
        p = para(doc, "程序代码", line)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)


def build_thanks(doc):
    p = para(doc, "致谢标题", "致谢")
    p.paragraph_format.page_break_before = True
    para(doc, "正文",
         "本论文的完成得到了许多人的帮助。首先感谢我的指导教师李四教授，从选题、方案"
         "设计到论文修改，李老师都给予了悉心指导，提出了许多宝贵的意见。同时感谢计算机"
         "与信息工程学院的各位老师四年来的教导，感谢同学们在学习和生活中的帮助与陪伴。"
         "最后，感谢我的家人一直以来的理解与支持。", first_line_chars=2)
    p = para(doc, "正文", "张三", align="right")
    p.paragraph_format.space_before = Pt(48)
    para(doc, "正文", "2026年5月1日", align="right")


def main():
    doc = Document()
    build_styles(doc)

    # 前置部分：A4、页边距、无页码
    section = doc.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(2.5)
    section.bottom_margin = Cm(2.5)
    section.left_margin = Cm(3.0)
    section.right_margin = Cm(2.0)
    section.header_distance = Cm(1.5)
    section.footer_distance = Cm(1.75)
    clear_footer(section)

    build_cover(doc)
    build_declaration(doc)
    build_abstract_cn(
        doc,
        "随着移动互联网与电子商务的快速发展，在线评论已成为消费者表达观点与情感的"
        "重要载体。如何自动、准确地识别评论文本中的情感倾向，对商家改进产品和服务、"
        "平台优化推荐以及消费者做出购买决策都具有重要意义。本文以中文在线评论为研究"
        "对象，针对评论文本篇幅较短、口语化较强、情感表达较为隐晦等特点，构建了融合"
        "预训练语言模型与注意力机制的情感分析模型。首先，采用中文预训练模型对评论"
        "进行语义编码，获得上下文相关的动态词向量表示；其次，引入双向门控循环单元与"
        "自注意力机制，分别对上下文的时序依赖和关键情感词的权重分布进行建模，从而"
        "得到更具判别力的文本表示；再次，结合电商评论的特点设计数据清洗与标注流程，"
        "构建了包含两万条评论的中文情感分析数据集；最后，在公开数据集与自建数据集上"
        "进行对比实验与消融实验。实验结果表明，本文模型的准确率达到 93.6%，较基线"
        "模型提升 4.2 个百分点，F1 值也有相应提高，验证了所提方法在中文短文本情感"
        "分析任务上的有效性。",
        "情感分析；深度学习；预训练语言模型；注意力机制；在线评论",
    )
    build_abstract_en(
        doc,
        "With the rapid development of the mobile Internet and electronic "
        "commerce, online reviews have become an important carrier through which "
        "consumers express opinions and emotions. Automatically and accurately "
        "identifying the sentiment orientation of review texts is therefore of "
        "considerable significance for merchants seeking to improve their "
        "products and services, for platforms aiming to optimise recommendation, "
        "and for consumers who need to make purchase decisions. Taking Chinese "
        "online reviews as the research object, this thesis addresses the "
        "characteristics of review texts, namely their short length, strong "
        "colloquialism and implicit emotional expression, and constructs a "
        "sentiment analysis model that combines a pre-trained language model "
        "with an attention mechanism. Firstly, a Chinese pre-trained language "
        "model is adopted to encode the semantics of reviews and to obtain "
        "dynamic word representations that depend on the surrounding context. "
        "Secondly, a bidirectional gated recurrent unit is introduced to capture "
        "the temporal dependencies of the context, and a self-attention "
        "mechanism is employed to model the weight distribution of key emotional "
        "words, so that a text representation with stronger discriminative power "
        "can be derived. Thirdly, according to the properties of e-commerce "
        "reviews, a data cleaning and annotation procedure is designed, and a "
        "Chinese sentiment analysis dataset containing twenty thousand reviews "
        "is constructed. The annotated dataset is divided into a training set, a "
        "validation set and a test set at a ratio of eight to one to one, and "
        "the sentiment polarity of each review is annotated independently by "
        "three graduate students, with disagreements resolved through discussion "
        "so that the consistency of the labels can be guaranteed. Finally, "
        "comparative experiments and ablation experiments are carried out on a "
        "public dataset and on the self-built dataset, in which precision, "
        "recall, the F1 value and accuracy are adopted as the evaluation "
        "metrics, and all models are trained under identical experimental "
        "settings so that a fair comparison can be made. The experimental "
        "results show that the accuracy of the proposed model reaches 93.6%, "
        "which is 4.2 percentage points higher than that of the baseline model, "
        "and that the F1 value improves correspondingly. The ablation results "
        "further indicate that the self-attention layer contributes most to the "
        "accuracy, whereas the bidirectional encoder plays a more important role "
        "for long narrative reviews. These findings verify the effectiveness of "
        "the proposed method for Chinese short-text sentiment analysis and "
        "provide a reference for the application of deep learning models to the "
        "analysis of online reviews. From the practical point of view, the "
        "proposed model can be deployed as a component of an e-commerce platform "
        "to monitor customer feedback in real time, and the attention weights "
        "offer a certain degree of interpretability for the decision made by the "
        "model. Nevertheless, the scale of the self-built dataset is still "
        "limited, and the annotation of implicit sentiment remains difficult, so "
        "the model may be less reliable for reviews that contain irony, metaphor "
        "or mixed polarity. In addition, multimodal information, such as the "
        "images attached to reviews, is not considered in the present study. "
        "Future work will therefore focus on expanding the domain-specific "
        "dataset, on introducing multimodal features, and on compressing the "
        "model so that it can be deployed on resource-constrained devices.",
        "sentiment analysis; deep learning; pre-trained language model; "
        "attention mechanism; online reviews",
    )

    build_toc(doc)

    # 正文部分：新的节，页码从 1 开始，页脚居中
    body_section = doc.add_section(WD_SECTION.NEW_PAGE)
    body_section.page_width = Cm(21.0)
    body_section.page_height = Cm(29.7)
    body_section.top_margin = Cm(2.5)
    body_section.bottom_margin = Cm(2.5)
    body_section.left_margin = Cm(3.0)
    body_section.right_margin = Cm(2.0)
    body_section.header_distance = Cm(1.5)
    body_section.footer_distance = Cm(1.75)
    add_page_number_footer(body_section)
    set_page_number_start(body_section, 1)

    build_body(doc)
    build_references(doc)
    build_appendix(doc)
    build_thanks(doc)

    build_footnotes_part(doc)

    out = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                       "word", "hstc-thesis-template.docx")
    doc.save(out)
    print("saved:", out)


if __name__ == "__main__":
    main()
