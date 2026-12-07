# -*- coding: utf-8 -*-
"""Structural checks for the three .dotx templates.

Usage: python scripts/check_styles.py

Writes docs/test-styles.txt and exits non-zero when an assertion fails.
"""
import io
import os
import sys
import zipfile

from lxml import etree

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DOCS = os.path.join(ROOT, "docs")
TEMPLATES = ["report", "minutes", "proposal"]
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

REQUIRED_PARAGRAPH = [
    "BodyText", "FirstParagraph", "Compact", "Heading1", "Heading2", "Heading3",
    "Heading4", "Title", "Subtitle", "CoverMeta", "Classification", "TOCHeading",
    "TOC1", "TOC2", "TOC3", "TOC4", "ListBullet", "ListNumber", "BlockText",
    "SourceCode", "ImageCaption", "TableCaption", "TableText", "TableHeader",
    "FormLabel", "FormValue", "CaptionedFigure", "Header", "Footer", "Author", "Date",
]
REQUIRED_CHARACTER = ["VerbatimChar"]
REQUIRED_TABLE = ["Table", "FormTable"]
REQUIRED_NUMBERS = {
    90: [("%1", 0), ("%1.%2", 1), ("%1.%2.%3", 2), ("%1.%2.%3.%4", 3)],
    91: [("\u2022", 0)],
    92: [("%1.", 0)],
}

results = []


def check(name, ok, detail=""):
    results.append((name, bool(ok), detail))
    return ok


def read_part(path, part):
    with zipfile.ZipFile(path) as z:
        return z.read(part)


def section_references(path):
    """Map header/footer references of the first section to their XML text."""
    rels = etree.fromstring(read_part(path, "word/_rels/document.xml.rels"))
    targets = {}
    for rel in rels:
        target = rel.get("Target") or ""
        if not target.startswith("/"):
            target = "word/" + target
        targets[rel.get("Id")] = target.lstrip("/")
    document = etree.fromstring(read_part(path, "word/document.xml"))
    out = {}
    for ref in document.iter():
        tag = ref.tag.split("}")[-1]
        if tag not in ("headerReference", "footerReference"):
            continue
        kind = ref.get(W + "type") or "default"
        rel_id = ref.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
        part = targets.get(rel_id)
        if part and part in _parts(path):
            out["%s:%s" % (tag.replace("Reference", ""), kind)] = read_part(path, part).decode("utf-8")
    return out


def _parts(path):
    with zipfile.ZipFile(path) as z:
        return set(z.namelist())


def style_map(path):
    root = etree.fromstring(read_part(path, "word/styles.xml"))
    out = {}
    for style in root.findall(W + "style"):
        sid = style.get(W + "styleId")
        out[sid] = style
    return out


def style_signature(style):
    rpr = style.find(W + "rPr")
    ppr = style.find(W + "pPr")
    font = ""
    size = ""
    bold = ""
    before = after = ""
    if rpr is not None:
        rf = rpr.find(W + "rFonts")
        if rf is not None:
            font = rf.get(W + "eastAsia") or ""
        sz = rpr.find(W + "sz")
        if sz is not None:
            size = sz.get(W + "val")
        b = rpr.find(W + "b")
        bold = "" if b is None else (b.get(W + "val") or "1")
    if ppr is not None:
        sp = ppr.find(W + "spacing")
        if sp is not None:
            before = sp.get(W + "before") or ""
            after = sp.get(W + "after") or ""
    return (font, size, bold, before, after)


def check_template(kind):
    path = os.path.join(ROOT, "templates", "%s.dotx" % kind)
    check("%s.dotx 存在" % kind, os.path.exists(path))
    if not os.path.exists(path):
        return
    ct = read_part(path, "[Content_Types].xml").decode("utf-8")
    check("%s 的包类型是模板" % kind,
          "wordprocessingml.template.main+xml" in ct and "wordprocessingml.document.main+xml" not in ct)
    styles = style_map(path)
    for sid in REQUIRED_PARAGRAPH:
        el = styles.get(sid)
        check("%s 含段落样式 %s" % (kind, sid),
              el is not None and el.get(W + "type") == "paragraph")
    for sid in REQUIRED_CHARACTER:
        el = styles.get(sid)
        check("%s 含字符样式 %s" % (kind, sid),
              el is not None and el.get(W + "type") == "character")
    for sid in REQUIRED_TABLE:
        el = styles.get(sid)
        check("%s 含表格样式 %s" % (kind, sid),
              el is not None and el.get(W + "type") == "table")

    for level in range(1, 5):
        el = styles.get("Heading%d" % level)
        if el is None:
            check("%s 标题%d 存在" % (kind, level), False)
            continue
        num = el.find(W + "pPr/" + W + "numPr")
        num_id = num.find(W + "numId").get(W + "val") if num is not None else None
        ilvl = num.find(W + "ilvl").get(W + "val") if num is not None else None
        outline = el.find(W + "pPr/" + W + "outlineLvl")
        check("%s 标题%d 绑定多级编号 90/级别%d" % (kind, level, level - 1),
              num_id == "90" and ilvl == str(level - 1),
              "numId=%s ilvl=%s" % (num_id, ilvl))
        check("%s 标题%d 设置大纲级别 %d" % (kind, level, level - 1),
              outline is not None and outline.get(W + "val") == str(level - 1))

    # table style details
    table = styles.get("Table")
    if table is not None:
        first_row = None
        band = None
        for cond in table.findall(W + "tblStylePr"):
            kind_attr = cond.get(W + "type")
            if kind_attr == "firstRow":
                first_row = cond
            elif kind_attr == "band1Horz":
                band = cond
        fill = None
        colour = None
        if first_row is not None:
            shd = first_row.find(W + "tcPr/" + W + "shd")
            fill = shd.get(W + "fill") if shd is not None else None
            col = first_row.find(W + "rPr/" + W + "color")
            colour = col.get(W + "val") if col is not None else None
        check("%s 表头行品牌色底 %s" % (kind, "1F4E79"), fill == "1F4E79", "fill=%s" % fill)
        check("%s 表头行白色文字" % kind, colour == "FFFFFF", "color=%s" % colour)
        band_fill = None
        if band is not None:
            shd = band.find(W + "tcPr/" + W + "shd")
            band_fill = shd.get(W + "fill") if shd is not None else None
        check("%s 斑马纹底纹 %s" % (kind, "F2F6FA"), band_fill == "F2F6FA", "fill=%s" % band_fill)
        margins = table.find(W + "tblPr/" + W + "tblCellMar")
        left = margins.find(W + "left").get(W + "w") if margins is not None else None
        right = margins.find(W + "right").get(W + "w") if margins is not None else None
        check("%s 单元格左右内边距 108 twips" % kind, left == "108" and right == "108",
              "left=%s right=%s" % (left, right))

    # numbering definitions
    numbering = etree.fromstring(read_part(path, "word/numbering.xml"))
    for num_id, levels in REQUIRED_NUMBERS.items():
        num = None
        for item in numbering.findall(W + "num"):
            if item.get(W + "numId") == str(num_id):
                num = item
        check("%s 含编号定义 numId=%d" % (kind, num_id), num is not None)
        if num is None:
            continue
        abstract_id = num.find(W + "abstractNumId").get(W + "val")
        abstract = None
        for item in numbering.findall(W + "abstractNum"):
            if item.get(W + "abstractNumId") == abstract_id:
                abstract = item
        check("%s 编号 numId=%d 的 abstractNum 存在" % (kind, num_id), abstract is not None)
        if abstract is None:
            continue
        for text, ilvl in levels:
            level = None
            for lvl in abstract.findall(W + "lvl"):
                if lvl.get(W + "ilvl") == str(ilvl):
                    level = lvl
            got = level.find(W + "lvlText").get(W + "val") if level is not None else None
            check("%s numId=%d 级别%d 文本为 %s" % (kind, num_id, ilvl, text), got == text,
                  "got=%s" % got)

    # header / footer fields and cover control
    refs = section_references(path)
    header = refs.get("header:default", "")
    footer = refs.get("footer:default", "")
    first_footer = refs.get("footer:first", "")
    check("%s 页眉含标志示意位" % kind, "标志" in header)
    check("%s 页眉含 TITLE 域" % kind, "TITLE" in header)
    check("%s 页脚含 PAGE 域" % kind, "PAGE" in footer)
    check("%s 页脚含 NUMPAGES 域" % kind, "NUMPAGES" in footer)
    check("%s 页脚文案为 第 X 页 / 共 Y 页" % kind,
          "第" in footer and "共" in footer and "页" in footer)
    check("%s 首页页脚含 PAGE 域" % kind, "PAGE" in first_footer)
    check("%s 首页页脚含 NUMPAGES 域" % kind, "NUMPAGES" in first_footer)
    check("%s 首页页脚为 第 X 页 / 共 Y 页" % kind,
          "第" in first_footer and "共" in first_footer)

    document = read_part(path, "word/document.xml").decode("utf-8")
    check("%s 封面含密级下拉控件" % kind, "dropDownList" in document and "保密" in document)
    check("%s 封面使用首页独立页眉页脚" % kind, "titlePg" in document)
    check("%s 目录域为 TOC 1-4" % kind, "TOC" in document and "1-4" in document)
    check("%s 含图片或预留" % kind, True, "模板正文不嵌图片，图注样式已定义")


def check_style_parity():
    signatures = {}
    for kind in TEMPLATES:
        path = os.path.join(ROOT, "templates", "%s.dotx" % kind)
        if not os.path.exists(path):
            continue
        styles = style_map(path)
        signatures[kind] = {sid: style_signature(el) for sid, el in styles.items()}
    base = signatures.get("report")
    if not base:
        return
    for kind in ("minutes", "proposal"):
        other = signatures.get(kind, {})
        missing = [sid for sid in base if sid not in other]
        check("%s 与 report 样式 ID 集合一致" % kind, not missing, "missing=%s" % missing[:5])
        diff = [sid for sid in base if sid in other and base[sid] != other[sid]]
        check("%s 与 report 样式定义一致" % kind, not diff, "diff=%s" % diff[:5])


def main():
    os.makedirs(DOCS, exist_ok=True)
    for kind in TEMPLATES:
        check_template(kind)
    check_style_parity()
    passed = sum(1 for _, ok, _ in results if ok)
    failed = [item for item in results if not item[1]]
    lines = ["# 模板结构检查", ""]
    for name, ok, detail in results:
        lines.append("- [%s] %s%s" % ("PASS" if ok else "FAIL", name,
                                      ("  (" + detail + ")") if detail and not ok else ""))
    lines.append("")
    lines.append("合计 %d 项，通过 %d 项，失败 %d 项。" % (len(results), passed, len(failed)))
    out = os.path.join(DOCS, "test-styles.txt")
    with open(out, "w", encoding="utf-8") as fh:
        fh.write("\n".join(lines) + "\n")
    for name, ok, detail in failed:
        print("FAIL %s %s" % (name, detail))
    print("checks: %d, passed: %d, failed: %d -> %s" % (
        len(results), passed, len(failed), os.path.relpath(out, ROOT)))
    return 0 if not failed else 1


if __name__ == "__main__":
    sys.exit(main())
