# -*- coding: utf-8 -*-
"""Read templates/report.dotx and write the style inventory.

Outputs:
    docs/style-list.csv   machine readable inventory
    docs/style-list.md    the same inventory as a Markdown table
"""
import csv
import os
import sys
import zipfile

from lxml import etree

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SRC = os.path.join(ROOT, "templates", "report.dotx")
DOCS = os.path.join(ROOT, "docs")
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

PURPOSE = {
    "Normal": "默认段落，正文的基底样式",
    "BodyText": "正文段落",
    "FirstParagraph": "段首段（随标题），与正文一致的缩进控制",
    "Compact": "紧凑段落，用于列表项的收尾",
    "Heading1": "一级标题，绑定多级编号 1",
    "Heading2": "二级标题，编号 1.1",
    "Heading3": "三级标题，编号 1.1.1",
    "Heading4": "四级标题，编号 1.1.1.1",
    "Title": "封面主标题",
    "Subtitle": "封面副标题",
    "CoverMeta": "封面元信息行",
    "Classification": "封面密级行（内容控件所在段落）",
    "TOCHeading": "目录与前置页标题",
    "TOC1": "自动目录一级条目",
    "TOC2": "自动目录二级条目",
    "TOC3": "自动目录三级条目",
    "TOC4": "自动目录四级条目",
    "ListBullet": "项目符号列表",
    "ListNumber": "编号列表",
    "BlockText": "引用段落（pandoc BlockText）",
    "SourceCode": "代码块（等宽、浅底纹）",
    "ImageCaption": "图注（图 章-序）",
    "TableCaption": "表注（表 章-序）",
    "TableText": "表格数据单元格",
    "TableHeader": "表格表头单元格（品牌色底白字）",
    "FormLabel": "两列表单式表格的标签列",
    "FormValue": "两列表单式表格的填写列",
    "CaptionedFigure": "图片段落（图注前）",
    "Header": "页眉",
    "Footer": "页脚",
    "Author": "作者行（pandoc 映射）",
    "Date": "日期行（pandoc 映射）",
    "VerbatimChar": "行内代码字符样式",
    "Hyperlink": "超链接字符样式",
    "Table": "品牌表格样式（表头/斑马纹/内边距）",
    "FormTable": "表单式表格样式（无表头、标签列浅底）",
}

CUSTOM = {
    "BodyText", "FirstParagraph", "Compact", "CoverMeta", "Classification",
    "TOCHeading", "TOC1", "TOC2", "TOC3", "TOC4", "ListBullet", "ListNumber",
    "BlockText", "SourceCode", "ImageCaption", "TableCaption", "TableText",
    "TableHeader", "FormLabel", "FormValue", "CaptionedFigure", "Header",
    "Footer", "VerbatimChar", "Table", "FormTable",
}


def half_points(node, tag):
    """Read a half-point value from the style's run properties."""
    rpr = node.find(W + "rPr")
    if rpr is None:
        return None
    el = rpr.find(W + tag)
    if el is None:
        return None
    val = el.get(W + "val")
    try:
        return int(val) / 2.0
    except (TypeError, ValueError):
        return None


def value_in(node, tag, attr):
    el = node.find(W + tag)
    if el is None:
        return None
    return el.get(W + attr)


def fonts(style):
    rpr = style.find(W + "rPr")
    if rpr is None:
        return "", ""
    rf = rpr.find(W + "rFonts")
    if rf is None:
        return "", ""
    return rf.get(W + "ascii") or "", rf.get(W + "eastAsia") or ""


def spacing(style):
    ppr = style.find(W + "pPr")
    if ppr is None:
        return None, None, ""
    before = after = None
    line = ""
    sp = ppr.find(W + "spacing")
    if sp is not None:
        if sp.get(W + "before") is not None:
            before = int(sp.get(W + "before")) / 20.0
        if sp.get(W + "after") is not None:
            after = int(sp.get(W + "after")) / 20.0
        raw = sp.get(W + "line")
        if raw is not None:
            rule = sp.get(W + "lineRule") or "auto"
            if rule == "auto":
                line = "%.2f 倍" % (int(raw) / 240.0)
            else:
                line = "%.1f pt" % (int(raw) / 20.0)
    return before, after, line


def bold(style):
    rpr = style.find(W + "rPr")
    if rpr is None:
        return ""
    b = rpr.find(W + "b")
    if b is None:
        return ""
    return "是" if b.get(W + "val") not in ("0", "false") else "否"


def numbering(style):
    ppr = style.find(W + "pPr")
    if ppr is None:
        return "", ""
    num = ppr.find(W + "numPr")
    if num is None:
        return "", ""
    return value_in(num, "numId", "val") or "", value_in(num, "ilvl", "val") or ""


def collect():
    with zipfile.ZipFile(SRC) as z:
        root = etree.fromstring(z.read("word/styles.xml"))
    rows = []
    for style in root.findall(W + "style"):
        sid = style.get(W + "styleId")
        if sid in ("DefaultParagraphFont", "TableNormal", "Normal"):
            continue
        name_el = style.find(W + "name")
        name = name_el.get(W + "val") if name_el is not None else ""
        if not name:
            continue
        ascii_font, east_font = fonts(style)
        before, after, line = spacing(style)
        num_id, ilvl = numbering(style)
        size = half_points(style, "sz")
        rows.append({
            "样式ID": sid,
            "样式名": name,
            "类型": {"paragraph": "段落", "character": "字符", "table": "表格"}.get(
                style.get(W + "type"), style.get(W + "type") or ""),
            "西文字体": ascii_font,
            "中文字体": east_font,
            "字号pt": size if size is not None else "",
            "加粗": bold(style),
            "段前pt": before if before is not None else "",
            "段后pt": after if after is not None else "",
            "行距": line,
            "编号numId": num_id,
            "编号级别": ilvl,
            "自定义": "是" if sid in CUSTOM else "否",
            "用途": PURPOSE.get(sid, ""),
        })
    return rows


def main():
    os.makedirs(DOCS, exist_ok=True)
    rows = collect()
    fields = list(rows[0].keys()) if rows else []
    csv_path = os.path.join(DOCS, "style-list.csv")
    with open(csv_path, "w", newline="", encoding="utf-8-sig") as fh:
        writer = csv.DictWriter(fh, fieldnames=fields)
        writer.writeheader()
        writer.writerows(rows)

    md_path = os.path.join(DOCS, "style-list.md")
    with open(md_path, "w", encoding="utf-8") as fh:
        fh.write("# 样式清单\n\n")
        fh.write("由 scripts/style_report.py 从 templates/report.dotx 的 word/styles.xml 直接生成；")
        fh.write("三套模板共用同一份样式集，因此清单与模板一致。\n\n")
        fh.write("| %s |\n" % " | ".join(fields))
        fh.write("|%s|\n" % "|".join(["---"] * len(fields)))
        for row in rows:
            fh.write("| %s |\n" % " | ".join(str(row[f]) for f in fields))
        fh.write("\n共 %d 个样式，其中自定义 %d 个，沿用 Word 内置 %d 个。\n" % (
            len(rows), sum(1 for r in rows if r["自定义"] == "是"),
            sum(1 for r in rows if r["自定义"] == "否")))
    print("styles: %d -> %s, %s" % (len(rows), os.path.relpath(csv_path, ROOT),
                                    os.path.relpath(md_path, ROOT)))
    return 0


if __name__ == "__main__":
    sys.exit(main())
