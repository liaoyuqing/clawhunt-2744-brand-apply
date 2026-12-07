# -*- coding: utf-8 -*-
"""Brand document kit: shared styles, numbering, page furniture and helpers.

All three templates (report / minutes / proposal) and the pandoc reference
document are generated from the definitions in this module, so the style set
is identical by construction.
"""
import copy
import os
import re
import shutil
import zipfile

import docx
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

BRAND = "1F4E79"
BRAND_LIGHT = "DEEAF6"
BAND = "F2F6FA"
GRAY = "595959"
CODE_BG = "F2F4F7"
BORDER_GRAY = "BFBFBF"

FONT_SONG = "宋体"
FONT_HEI = "黑体"
FONT_KAI = "楷体"
FONT_LATIN = "Times New Roman"
FONT_MONO = "Consolas"

HEADING_NUM_ID = "90"
BULLET_NUM_ID = "91"
NUMBER_NUM_ID = "92"


# --------------------------------------------------------------------------
# small XML helpers
# --------------------------------------------------------------------------
def _xml(inner):
    """Parse a namespace-prefixed XML fragment that has no root declaration."""
    wrapper = ('<w:wrap xmlns:w="%s">%s</w:wrap>' % (W_NS, inner)).encode("utf-8")
    root = parse_xml(wrapper)
    children = list(root)
    if len(children) != 1:
        raise ValueError("expected exactly one element, got %d" % len(children))
    return children[0]


def _xmls(inner):
    """Parse a fragment into its child elements (may be more than one)."""
    wrapper = ('<w:wrap xmlns:w="%s">%s</w:wrap>' % (W_NS, inner)).encode("utf-8")
    return list(parse_xml(wrapper))


def r_fonts(ascii_font, ea_font, hint="eastAsia"):
    return (
        '<w:rFonts w:ascii="%s" w:hAnsi="%s" w:eastAsia="%s" w:cs="%s" w:hint="%s"/>'
        % (ascii_font, ascii_font, ea_font, ascii_font, hint)
    )


def r_sz(half_points):
    return '<w:sz w:val="%d"/><w:szCs w:val="%d"/>' % (half_points, half_points)


def r_bold(on=True):
    return "<w:b/><w:bCs/>" if on else ""


def r_color(color):
    return '<w:color w:val="%s"/>' % color


def r_shd(fill):
    return '<w:shd w:val="clear" w:color="auto" w:fill="%s"/>' % fill


def p_spacing(before=0, after=0, line=None, rule="auto"):
    attrs = 'w:before="%d" w:after="%d"' % (before, after)
    if line is not None:
        attrs += ' w:line="%d" w:lineRule="%s"' % (line, rule)
    return "<w:spacing %s/>" % attrs


def p_ind(left=0, right=0, hanging=None, first_line=None, first_line_chars=None):
    attrs = ""
    if left:
        attrs += ' w:left="%d"' % left
    if right:
        attrs += ' w:right="%d"' % right
    if hanging is not None:
        attrs += ' w:hanging="%d"' % hanging
    if first_line is not None:
        attrs += ' w:firstLine="%d"' % first_line
    if first_line_chars is not None:
        attrs += ' w:firstLineChars="%d"' % first_line_chars
    return "<w:ind%s/>" % attrs


def p_jc(val):
    return '<w:jc w:val="%s"/>' % val


def p_num(ilvl, num_id):
    return (
        '<w:numPr><w:ilvl w:val="%d"/><w:numId w:val="%s"/></w:numPr>'
        % (ilvl, num_id)
    )


def p_outline(level):
    return '<w:outlineLvl w:val="%d"/>' % level


def p_keep():
    return "<w:keepNext/><w:keepLines/>"


def p_tabs(*tabs):
    inner = "".join(
        '<w:tab w:val="%s" w:leader="%s" w:pos="%d"/>' % (kind, leader, pos)
        for kind, leader, pos in tabs
    )
    return "<w:tabs>%s</w:tabs>" % inner


def p_bdr(edge="bottom", color=BRAND, sz=6, space=1):
    return (
        '<w:pBdr><w:%s w:val="single" w:sz="%d" w:space="%d" w:color="%s"/></w:pBdr>'
        % (edge, sz, space, color)
    )


def mkstyle(sid, name, stype="paragraph", based="Normal", next_=None,
            ppr="", rpr="", custom=True, qformat=True, extra=""):
    attrs = 'w:type="%s" w:styleId="%s"' % (stype, sid)
    if custom:
        attrs += ' w:customStyle="1"'
    parts = ['<w:style xmlns:w="%s" %s>' % (W_NS, attrs), '<w:name w:val="%s"/>' % name]
    if based:
        parts.append('<w:basedOn w:val="%s"/>' % based)
    if next_:
        parts.append('<w:next w:val="%s"/>' % next_)
    if qformat:
        parts.append("<w:qFormat/>")
    if ppr:
        parts.append("<w:pPr>%s</w:pPr>" % ppr)
    if rpr:
        parts.append("<w:rPr>%s</w:rPr>" % rpr)
    parts.append(extra)
    parts.append("</w:style>")
    return "".join(parts)


# --------------------------------------------------------------------------
# style definitions
# --------------------------------------------------------------------------
BODY_RPR = r_fonts(FONT_LATIN, FONT_SONG) + r_sz(21) + r_color("000000")


def style_xmls():
    s = []

    s.append(
        mkstyle(
            "Normal", "正文", based=None, next_="BodyText", custom=False,
            ppr=p_spacing(0, 0, 360) + p_jc("both") + p_ind(),
            rpr=BODY_RPR,
        )
    )

    body_ppr = p_spacing(0, 3, 360) + p_jc("both") + p_ind(first_line_chars=200, first_line=420)

    s.append(
        mkstyle(
            "BodyText", "正文 首行缩进", next_="BodyText",
            ppr=body_ppr, rpr=BODY_RPR,
        )
    )
    s.append(
        mkstyle(
            "FirstParagraph", "正文 段首", next_="BodyText",
            ppr=body_ppr, rpr=BODY_RPR,
        )
    )
    s.append(
        mkstyle(
            "Compact", "紧凑段落", next_="Compact",
            ppr=p_spacing(0, 0, 240) + p_jc("both") + p_ind(),
            rpr=r_fonts(FONT_LATIN, FONT_SONG) + r_sz(20),
        )
    )

    heading_specs = [
        ("Heading1", "heading 1", 32, 360, 240, 0, 0, FONT_HEI, 1),
        ("Heading2", "heading 2", 28, 240, 120, 0, 420, FONT_HEI, 2),
        ("Heading3", "heading 3", 24, 200, 80, 0, 840, FONT_HEI, 3),
        ("Heading4", "heading 4", 21, 160, 60, 0, 1260, FONT_HEI, 4),
    ]
    hang = [0, 420, 560, 700]
    for idx, (sid, name, size, before, after, left, _, font, lvl) in enumerate(heading_specs):
        ppr = (
            p_keep()
            + p_spacing(before, after, 240)
            + p_num(idx, HEADING_NUM_ID)
            + p_ind(left=left, hanging=hang[idx] if idx else 0)
            + p_outline(idx)
            + p_jc("left")
        )
        rpr = r_fonts(FONT_LATIN, font) + r_sz(size) + r_color("000000") + r_bold(idx >= 2)
        s.append(mkstyle(sid, name, based="Normal", next_="BodyText",
                         ppr=ppr, rpr=rpr, custom=False))

    s.append(
        mkstyle(
            "Title", "title", based="Normal", next_="Subtitle", custom=False,
            ppr=p_spacing(0, 240, 240) + p_jc("center") + p_ind(),
            rpr=r_fonts(FONT_LATIN, FONT_HEI) + r_sz(52) + r_color(BRAND) + r_bold(True),
        )
    )
    s.append(
        mkstyle(
            "Subtitle", "subtitle", based="Normal", next_="CoverMeta", custom=False,
            ppr=p_spacing(0, 480, 240) + p_jc("center") + p_ind(),
            rpr=r_fonts(FONT_LATIN, FONT_KAI) + r_sz(32) + r_color(GRAY),
        )
    )
    s.append(
        mkstyle(
            "CoverMeta", "封面信息", next_="CoverMeta",
            ppr=p_spacing(60, 60, 300) + p_jc("center") + p_ind(),
            rpr=r_fonts(FONT_LATIN, FONT_SONG) + r_sz(24) + r_color("404040"),
        )
    )
    s.append(
        mkstyle(
            "Classification", "密级", next_="BodyText",
            ppr=p_spacing(360, 0, 240) + p_jc("right") + p_ind(),
            rpr=r_fonts(FONT_LATIN, FONT_SONG) + r_sz(21) + r_color("C00000") + r_bold(True),
        )
    )
    s.append(
        mkstyle(
            "TOCHeading", "toc heading", based="Normal", next_="TOC1", custom=False,
            ppr=p_spacing(240, 360, 240) + p_jc("center") + p_ind(),
            rpr=r_fonts(FONT_LATIN, FONT_HEI) + r_sz(36) + r_color(BRAND) + r_bold(True),
        )
    )

    toc_tab = p_tabs(("right", "dot", 8306))
    for i, left in enumerate([0, 420, 840, 1260]):
        s.append(
            mkstyle(
                "TOC%d" % (i + 1), "toc %d" % (i + 1), based="Normal",
                next_="TOC%d" % (i + 1), custom=False,
                ppr=toc_tab + p_spacing(60 if i == 0 else 30, 0, 300) + p_ind(left=left),
                rpr=r_fonts(FONT_LATIN, FONT_SONG) + r_sz(21 if i < 2 else 20),
            )
        )

    s.append(
        mkstyle(
            "ListBullet", "列表 项目符号", next_="ListBullet",
            ppr=p_spacing(0, 3, 360) + p_num(0, BULLET_NUM_ID) + p_ind(left=420, hanging=420) + p_jc("both"),
            rpr=BODY_RPR,
        )
    )
    s.append(
        mkstyle(
            "ListNumber", "列表 编号", next_="ListNumber",
            ppr=p_spacing(0, 3, 360) + p_num(0, NUMBER_NUM_ID) + p_ind(left=420, hanging=420) + p_jc("both"),
            rpr=BODY_RPR,
        )
    )
    s.append(
        mkstyle(
            "BlockText", "引用", next_="BodyText",
            ppr=p_spacing(120, 120, 320) + p_ind(left=420, right=420)
            + p_bdr("left", BRAND, 18, 12) + p_jc("both"),
            rpr=r_fonts(FONT_LATIN, FONT_KAI) + r_sz(21) + r_color("404040"),
        )
    )
    s.append(
        mkstyle(
            "SourceCode", "代码块", next_="SourceCode",
            ppr=p_spacing(120, 120, 240) + p_ind(left=284, right=284)
            + p_keep() + p_jc("left")
            + '<w:pBdr><w:top w:val="single" w:sz="4" w:space="4" w:color="%s"/>'
              '<w:left w:val="single" w:sz="4" w:space="4" w:color="%s"/>'
              '<w:bottom w:val="single" w:sz="4" w:space="4" w:color="%s"/>'
              '<w:right w:val="single" w:sz="4" w:space="4" w:color="%s"/></w:pBdr>' % ((BORDER_GRAY,) * 4)
            + r_shd(CODE_BG),
            rpr=r_fonts(FONT_MONO, FONT_SONG) + r_sz(18) + r_color("1F2328"),
        )
    )
    s.append(
        mkstyle(
            "ImageCaption", "图注", next_="BodyText",
            ppr=p_spacing(120, 240, 240) + p_jc("center") + p_ind(),
            rpr=r_fonts(FONT_LATIN, FONT_SONG) + r_sz(18) + r_color(GRAY),
        )
    )
    s.append(
        mkstyle(
            "TableCaption", "表注", next_="BodyText",
            ppr=p_spacing(240, 120, 240) + p_jc("center") + p_ind(),
            rpr=r_fonts(FONT_LATIN, FONT_SONG) + r_sz(18) + r_color(GRAY),
        )
    )
    s.append(
        mkstyle(
            "TableText", "表格文字", next_="TableText",
            ppr=p_spacing(0, 0, 240) + p_ind() + p_jc("left"),
            rpr=r_fonts(FONT_LATIN, FONT_SONG) + r_sz(20),
        )
    )
    s.append(
        mkstyle(
            "TableHeader", "表头文字", next_="TableText",
            ppr=p_spacing(0, 0, 240) + p_ind() + p_jc("left"),
            rpr=r_fonts(FONT_LATIN, FONT_SONG) + r_sz(20) + r_bold(True) + r_color("FFFFFF"),
        )
    )
    s.append(
        mkstyle(
            "FormLabel", "表单 标签", next_="FormValue",
            ppr=p_spacing(0, 0, 240) + p_ind() + p_jc("left"),
            rpr=r_fonts(FONT_LATIN, FONT_HEI) + r_sz(21) + r_bold(True) + r_color(BRAND),
        )
    )
    s.append(
        mkstyle(
            "FormValue", "表单 填写", next_="FormValue",
            ppr=p_spacing(0, 0, 240) + p_ind() + p_jc("left"),
            rpr=r_fonts(FONT_LATIN, FONT_SONG) + r_sz(21),
        )
    )
    s.append(
        mkstyle(
            "CaptionedFigure", "图片 段落", next_="ImageCaption",
            ppr=p_spacing(120, 0, 240) + p_jc("center") + p_ind(),
            rpr=r_sz(21),
        )
    )
    s.append(
        mkstyle(
            "Header", "页眉", based="Normal", next_="Header", custom=False,
            ppr=p_spacing(0, 0, 240) + p_jc("both") + p_ind(),
            rpr=r_fonts(FONT_LATIN, FONT_SONG) + r_sz(18) + r_color(GRAY),
        )
    )
    s.append(
        mkstyle(
            "Footer", "页脚", based="Normal", next_="Footer", custom=False,
            ppr=p_spacing(0, 0, 240) + p_jc("center") + p_ind(),
            rpr=r_fonts(FONT_LATIN, FONT_SONG) + r_sz(18) + r_color(GRAY),
        )
    )
    s.append(
        mkstyle(
            "Author", "author", based="Normal", next_="BodyText", custom=False,
            ppr=p_spacing(0, 0, 240) + p_jc("center") + p_ind(),
            rpr=r_fonts(FONT_LATIN, FONT_SONG) + r_sz(24),
        )
    )
    s.append(
        mkstyle(
            "Date", "date", based="Normal", next_="BodyText", custom=False,
            ppr=p_spacing(0, 240, 240) + p_jc("center") + p_ind(),
            rpr=r_fonts(FONT_LATIN, FONT_SONG) + r_sz(24) + r_color(GRAY),
        )
    )

    # character styles
    s.append(
        mkstyle(
            "VerbatimChar", "代码字符", stype="character", based=None,
            custom=False,
            rpr=r_fonts(FONT_MONO, FONT_SONG) + r_sz(18) + r_color("1F2328") + r_shd(CODE_BG),
        )
    )
    s.append(
        mkstyle(
            "Hyperlink", "Hyperlink", stype="character", based=None, custom=False,
            rpr=r_color("0563C1") + '<w:u w:val="single"/>',
        )
    )

    # table styles
    table_borders = (
        "<w:tblBorders>"
        '<w:top w:val="single" w:sz="4" w:space="0" w:color="%s"/>'
        '<w:left w:val="single" w:sz="4" w:space="0" w:color="%s"/>'
        '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="%s"/>'
        '<w:right w:val="single" w:sz="4" w:space="0" w:color="%s"/>'
        '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="%s"/>'
        '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="%s"/>'
        "</w:tblBorders>" % ((BORDER_GRAY,) * 6)
    )
    cell_mar = (
        "<w:tblCellMar>"
        '<w:top w:w="60" w:type="dxa"/><w:left w:w="108" w:type="dxa"/>'
        '<w:bottom w:w="60" w:type="dxa"/><w:right w:w="108" w:type="dxa"/>'
        "</w:tblCellMar>"
    )
    band = (
        '<w:tblStylePr w:type="band1Horz"><w:tcPr>%s</w:tcPr></w:tblStylePr>'
        '<w:tblStylePr w:type="band2Horz"><w:tcPr>%s</w:tcPr></w:tblStylePr>'
        % (r_shd(BAND), r_shd("FFFFFF"))
    )
    s.append(
        mkstyle(
            "Table", "品牌表格", stype="table", based="TableNormal", custom=True,
            qformat=False,
            ppr="",
            extra="<w:tblPr>%s%s</w:tblPr>"
            '<w:tblStylePr w:type="firstRow"><w:rPr>%s%s</w:rPr><w:tcPr>%s</w:tcPr></w:tblStylePr>'
            % (table_borders, cell_mar, r_bold(True), r_color("FFFFFF"), r_shd(BRAND))
            + band,
        )
    )
    s.append(
        mkstyle(
            "FormTable", "表单表格", stype="table", based="Table", custom=True,
            qformat=False,
            extra='<w:tblStylePr w:type="firstColumn"><w:rPr>%s%s</w:rPr><w:tcPr>%s</w:tcPr></w:tblStylePr>'
            % (r_bold(True), r_color(BRAND), r_shd(BRAND_LIGHT)),
        )
    )
    return s


# --------------------------------------------------------------------------
# numbering
# --------------------------------------------------------------------------
def numbering_xml():
    def lvl(ilvl, fmt, text, pstyle, left, hanging, start=1, suff="space", font=None):
        fontpart = '<w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s" w:hint="default"/></w:rPr>' % (font, font) if font else ""
        return (
            '<w:lvl w:ilvl="%d"><w:start w:val="%d"/><w:numFmt w:val="%s"/>'
            '<w:pStyle w:val="%s"/><w:suff w:val="%s"/><w:lvlText w:val="%s"/>'
            '<w:lvlJc w:val="left"/><w:pPr><w:ind w:left="%d" w:hanging="%d"/></w:pPr>%s</w:lvl>'
            % (ilvl, start, fmt, pstyle, suff, text, left, hanging, fontpart)
        )

    out = ['<w:numbering xmlns:w="%s">' % W_NS]
    out.append('<w:abstractNum w:abstractNumId="90"><w:multiLevelType w:val="multilevel"/>')
    for i, (text, left, hanging) in enumerate(
        [("%1", 0, 0), ("%1.%2", 420, 420), ("%1.%2.%3", 840, 560), ("%1.%2.%3.%4", 1260, 700)]
    ):
        out.append(lvl(i, "decimal", text, "Heading%d" % (i + 1), left, hanging))
    out.append("</w:abstractNum>")

    out.append('<w:abstractNum w:abstractNumId="91"><w:multiLevelType w:val="hybridMultilevel"/>')
    bullets = [("\u2022", "Arial"), ("\u25cb", "Arial"), ("\u25aa", "Arial")]
    for i, (ch, font) in enumerate(bullets):
        out.append(lvl(i, "bullet", ch, "ListBullet", 420 * (i + 1), 420, font=font))
    out.append("</w:abstractNum>")

    out.append('<w:abstractNum w:abstractNumId="92"><w:multiLevelType w:val="hybridMultilevel"/>')
    nums = [("%1.", "decimal"), ("(%2)", "lowerLetter"), ("%3)", "lowerRoman")]
    for i, (text, fmt) in enumerate(nums):
        out.append(lvl(i, fmt, text, "ListNumber", 420 * (i + 1), 420))
    out.append("</w:abstractNum>")

    for nid, aid in ((90, 90), (91, 91), (92, 92)):
        out.append('<w:num w:numId="%d"><w:abstractNumId w:val="%d"/></w:num>' % (nid, aid))
    out.append("</w:numbering>")
    return "".join(out)


# --------------------------------------------------------------------------
# document assembly
# --------------------------------------------------------------------------
def new_document():
    doc = docx.Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(2.54)
    sec.bottom_margin = Cm(2.54)
    sec.left_margin = Cm(3.17)
    sec.right_margin = Cm(3.17)
    sec.header_distance = Cm(1.5)
    sec.footer_distance = Cm(1.75)
    sec.different_first_page_header_footer = True
    return doc


def install_styles(doc):
    styles_el = doc.styles.element
    keep = {"TableNormal", "DefaultParagraphFont"}
    for child in list(styles_el):
        tag = child.tag.split("}")[-1]
        if tag == "style":
            sid = child.get(qn("w:styleId"))
            if sid not in keep:
                styles_el.remove(child)
    doc_defaults = (
        '<w:docDefaults xmlns:w="%s">'
        "<w:rPrDefault><w:rPr>"
        '<w:rFonts w:ascii="%s" w:hAnsi="%s" w:eastAsia="%s" w:cs="%s"/>'
        '<w:sz w:val="21"/><w:szCs w:val="21"/>'
        '<w:lang w:val="en-US" w:eastAsia="zh-CN" w:bidi="ar-SA"/>'
        "</w:rPr></w:rPrDefault>"
        "<w:pPrDefault><w:pPr><w:widowControl w:val=\"0\"/><w:jc w:val=\"both\"/></w:pPr></w:pPrDefault>"
        "</w:docDefaults>" % (W_NS, FONT_LATIN, FONT_LATIN, FONT_SONG, FONT_LATIN)
    )
    old = styles_el.find(qn("w:docDefaults"))
    if old is not None:
        styles_el.remove(old)
    styles_el.insert(0, _xml(doc_defaults))
    for sx in style_xmls():
        styles_el.append(_xml(sx))


def install_numbering(doc):
    numbering_el = doc.part.numbering_part.element
    for child in list(numbering_el):
        numbering_el.remove(child)
    new_el = _xml(numbering_xml())
    for child in list(new_el):
        numbering_el.append(child)


# --------------------------------------------------------------------------
# fields, header, footer, captions, content controls
# --------------------------------------------------------------------------
def add_field(paragraph, instr, cached="", style_run=None):
    run = paragraph.add_run()
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    run._r.append(begin)
    instr_run = paragraph.add_run()
    text = OxmlElement("w:instrText")
    text.set(qn("xml:space"), "preserve")
    text.text = " %s " % instr
    instr_run._r.append(text)
    sep_run = paragraph.add_run()
    sep = OxmlElement("w:fldChar")
    sep.set(qn("w:fldCharType"), "separate")
    sep_run._r.append(sep)
    if cached:
        paragraph.add_run(cached)
    end_run = paragraph.add_run()
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    end_run._r.append(end)


def add_logo_chip(paragraph):
    run = paragraph.add_run(" 标志 ")
    rpr = run._r.get_or_add_rPr()
    for fragment in (r_shd(BRAND), r_color("FFFFFF"), r_bold(True), r_sz(16)):
        for element in _xmls(fragment):
            rpr.append(element)
    run.font.name = FONT_SONG
    return run


def style(doc, style_id):
    """Return the style object whose w:styleId matches, without id lookups."""
    for candidate in doc.styles:
        if candidate.style_id == style_id:
            return candidate
    raise KeyError("style not found: %s" % style_id)


def add_para(doc, text="", style_id=None):
    """Create a paragraph and apply the style id directly (no name lookup)."""
    paragraph = doc.add_paragraph(text)
    if style_id:
        _set_pstyle(paragraph, style_id)
    return paragraph


def _set_pstyle(paragraph, style_id):
    ppr = paragraph._p.get_or_add_pPr()
    el = OxmlElement("w:pStyle")
    el.set(qn("w:val"), style_id)
    ppr.insert(0, el)


def build_header(section):
    section.header.is_linked_to_previous = False
    header = section.header
    p = header.paragraphs[0]
    _set_pstyle(p, "Header")
    ppr = p._p.get_or_add_pPr()
    ppr.append(_xml(p_bdr("bottom", BRAND, 6, 1)))
    add_logo_chip(p)
    p.add_run("  ")
    add_field(p, "TITLE \\* MERGEFORMAT", "文档标题")


def _fill_footer(footer):
    p = footer.paragraphs[0]
    _set_pstyle(p, "Footer")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run("第 ")
    add_field(p, "PAGE", "1")
    p.add_run(" 页 / 共 ")
    add_field(p, "NUMPAGES", "1")
    p.add_run(" 页")
    for run in p.runs:
        run.font.size = Pt(9)
        run.font.color.rgb = RGBColor(0x59, 0x59, 0x59)


def build_footer(section):
    section.footer.is_linked_to_previous = False
    _fill_footer(section.footer)


def build_first_page(section):
    """The cover keeps an empty first-page header but carries the same page
    footer, so page 1 shows 第 1 页 / 共 N 页."""
    section.first_page_header.is_linked_to_previous = False
    section.first_page_footer.is_linked_to_previous = False
    _fill_footer(section.first_page_footer)


def cover(doc, kind, subtitle, meta_lines, classification="内部"):
    for _ in range(3):
        add_para(doc, "", "CoverMeta")
    add_para(doc, "会员空间平台", "Title")
    add_para(doc, subtitle, "Subtitle")
    rule = add_para(doc, "", "CoverMeta")
    ppr = rule._p.get_or_add_pPr()
    ppr.append(_xml(p_bdr("bottom", BRAND, 12, 1)))
    for line in meta_lines:
        add_para(doc, line, "CoverMeta")

    p = add_para(doc, "", "Classification")
    p.add_run("密级：")
    sdt = (
        '<w:sdt xmlns:w="%s"><w:sdtPr><w:rPr>%s%s%s</w:rPr>'
        '<w:alias w:val="密级"/><w:tag w:val="brand.classification"/>'
        "<w:dropDownList>"
        '<w:listItem w:displayText="公开" w:value="公开"/>'
        '<w:listItem w:displayText="内部" w:value="内部"/>'
        '<w:listItem w:displayText="保密" w:value="保密"/>'
        "</w:dropDownList></w:sdtPr>"
        "<w:sdtContent><w:r><w:rPr>%s%s%s</w:rPr><w:t>%s</w:t></w:r></w:sdtContent></w:sdt>"
        % (W_NS, r_fonts(FONT_LATIN, FONT_SONG), r_sz(21), r_color("C00000"), r_bold(True),
           r_fonts(FONT_LATIN, FONT_SONG), r_sz(21), classification)
    )
    p._p.append(_xml(sdt))
    doc.add_page_break()


def front_heading(doc, text):
    """A front matter heading that is not part of the 1-4 numbering scheme."""
    p = doc.add_paragraph(text, style=style(doc, "TOCHeading"))
    return p


def toc_page(doc):
    add_para(doc, "目录", "TOCHeading")
    p = add_para(doc, "", "TOC1")
    add_field(p, 'TOC \\o "1-4" \\h \\z \\u', "打开本文档后，右键此处选择“更新域”生成目录")
    doc.add_page_break()


def caption(doc, kind, text):
    if kind == "figure":
        p = add_para(doc, "", "ImageCaption")
        p.add_run("图 ")
        add_field(p, 'STYLEREF "heading 1" \\w', "1")
        p.add_run("-")
        add_field(p, "SEQ 图 \\* ARABIC \\s 1", "1")
    else:
        p = add_para(doc, "", "TableCaption")
        p.add_run("表 ")
        add_field(p, 'STYLEREF "heading 1" \\w', "1")
        p.add_run("-")
        add_field(p, "SEQ 表格 \\* ARABIC \\s 1", "1")
    p.add_run("　" + text)
    p.paragraph_format.keep_with_next = True
    return p


def styled_table(doc, rows, cols, widths_cm, style_id="Table", header=True, first_col=False):
    table = doc.add_table(rows=rows, cols=cols)
    tblPr = table._tbl.tblPr
    for old in tblPr.findall(qn("w:tblStyle")):
        tblPr.remove(old)
    style_el = OxmlElement("w:tblStyle")
    style_el.set(qn("w:val"), style_id)
    tblPr.insert(0, style_el)
    tblW = OxmlElement("w:tblW")
    tblW.set(qn("w:type"), "pct")
    tblW.set(qn("w:w"), "5000")
    tblPr.append(tblW)
    look = OxmlElement("w:tblLook")
    look.set(qn("w:val"), "04A0")
    look.set(qn("w:firstRow"), "1" if header else "0")
    look.set(qn("w:lastRow"), "0")
    look.set(qn("w:firstColumn"), "1" if first_col else "0")
    look.set(qn("w:lastColumn"), "0")
    look.set(qn("w:noHBand"), "0")
    look.set(qn("w:noVBand"), "1")
    tblPr.append(look)
    grid = table._tbl.tblGrid
    for i, gc in enumerate(grid.findall(qn("w:gridCol"))):
        gc.set(qn("w:w"), str(int(widths_cm[i] * 567)))
    for row in table.rows:
        for i, cell in enumerate(row.cells):
            cell.width = Cm(widths_cm[i])
    # Keep the table on one page: rows may not split, and every row but the
    # last keeps with the next one, so the caption plus table move together.
    for row in table.rows[:-1]:
        trPr = row._tr.get_or_add_trPr()
        trPr.append(OxmlElement("w:cantSplit"))
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                paragraph.paragraph_format.keep_with_next = True
    return table


def fill_cell(cell, text, style="TableText", height_twips=None):
    p = cell.paragraphs[0]
    _set_pstyle(p, style)
    if text:
        p.add_run(text)
    if height_twips:
        row = cell._tc.getparent()
        trPr = row.get_or_add_trPr()
        if trPr.find(qn("w:trHeight")) is None:
            trHeight = OxmlElement("w:trHeight")
            trHeight.set(qn("w:val"), str(height_twips))
            trHeight.set(qn("w:hRule"), "atLeast")
            trPr.append(trHeight)


def code_block(doc, lines):
    for i, line in enumerate(lines):
        p = add_para(doc, line if line else "", "SourceCode")
        if i == 0:
            p.paragraph_format.space_before = Pt(6)
        if i == len(lines) - 1:
            p.paragraph_format.space_after = Pt(6)


def picture(doc, path, width_cm=13.0):
    p = add_para(doc, "", "CaptionedFigure")
    p.add_run().add_picture(path, width=Cm(width_cm))
    return p


# --------------------------------------------------------------------------
# package level: docx <-> dotx
# --------------------------------------------------------------------------
CT_DOC = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"
CT_TMPL = "application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml"


def retype_package(src, dst, from_ct, to_ct):
    with zipfile.ZipFile(src) as zin:
        names = zin.namelist()
        with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
            for name in names:
                data = zin.read(name)
                if name == "[Content_Types].xml":
                    data = data.replace(from_ct.encode("utf-8"), to_ct.encode("utf-8"))
                zout.writestr(name, data)


def save_as_template(docx_path, dotx_path):
    retype_package(docx_path, dotx_path, CT_DOC, CT_TMPL)


def instantiate(dotx_path, docx_path):
    retype_package(dotx_path, docx_path, CT_TMPL, CT_DOC)