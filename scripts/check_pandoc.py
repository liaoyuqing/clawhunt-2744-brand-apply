# -*- coding: utf-8 -*-
"""Verify that a pandoc conversion picked up the template styles.

Usage: python scripts/check_pandoc.py

Reads demo/pandoc-sample.docx (produced by scripts/convert_md.py) and
templates/reference.docx, then writes docs/test-pandoc.txt. Exits non-zero when
an assertion fails.
"""
import os
import sys
import zipfile

from lxml import etree

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DOCS = os.path.join(ROOT, "docs")
DOCX = os.path.join(ROOT, "demo", "pandoc-sample.docx")
REF = os.path.join(ROOT, "templates", "reference.docx")
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

results = []


def check(name, ok, detail=""):
    results.append((name, bool(ok), detail))
    return ok


def part(path, name):
    with zipfile.ZipFile(path) as z:
        try:
            return z.read(name)
        except KeyError:
            return None


def style_ids(xml):
    root = etree.fromstring(xml)
    return {el.get(W + "styleId") for el in root.findall(W + "style")}


def main():
    os.makedirs(DOCS, exist_ok=True)
    check("转换结果 demo/pandoc-sample.docx 存在", os.path.exists(DOCX))
    check("reference.docx 存在", os.path.exists(REF))
    if not (os.path.exists(DOCX) and os.path.exists(REF)):
        report()
        return 1

    ref_styles = style_ids(part(REF, "word/styles.xml"))
    out_styles = style_ids(part(DOCX, "word/styles.xml"))
    missing = sorted(sid for sid in ref_styles if sid not in out_styles)
    check("转换结果保留 reference.docx 全部样式", not missing, "missing=%s" % missing)

    document = etree.fromstring(part(DOCX, "word/document.xml"))
    used = [el.get(W + "val") for el in document.iter(W + "pStyle")]
    counts = {}
    for sid in used:
        counts[sid] = counts.get(sid, 0) + 1

    for sid in ("Heading1", "Heading2", "Heading3", "Heading4"):
        check("转换结果使用 %s" % sid, counts.get(sid, 0) > 0, "count=%d" % counts.get(sid, 0))
    check("转换结果使用正文样式 BodyText", counts.get("BodyText", 0) > 0)
    check("转换结果使用代码块样式 SourceCode", counts.get("SourceCode", 0) > 0)
    check("转换结果使用图注样式 ImageCaption", counts.get("ImageCaption", 0) > 0)
    check("转换结果使用列表样式", counts.get("Compact", 0) > 0 or counts.get("FirstParagraph", 0) > 0)
    look = document.find(".//" + W + "tblLook")
    check("表头行按首行样式渲染（tblLook firstRow=1）",
          look is not None and look.get(W + "firstRow") == "1",
          "tblLook=%s" % (look.get(W + "firstRow") if look is not None else None))

    tables = document.findall(".//" + W + "tbl")
    check("转换结果含表格", len(tables) >= 1, "tables=%d" % len(tables))
    table_style = None
    if tables:
        style = tables[0].find(W + "tblPr/" + W + "tblStyle")
        table_style = style.get(W + "val") if style is not None else None
    check("表格套用模板表格样式 Table", table_style == "Table", "tblStyle=%s" % table_style)

    images = document.findall(".//" + W + "drawing")
    check("转换结果内嵌图片", len(images) >= 1, "drawings=%d" % len(images))
    check("行内代码使用 VerbatimChar 字符样式",
          any(el.get(W + "val") == "VerbatimChar" for el in document.iter(W + "rStyle")))

    numbering = part(DOCX, "word/numbering.xml")
    check("转换结果保留 numbering.xml", numbering is not None)
    if numbering is not None:
        root = etree.fromstring(numbering)
        num_ids = {el.get(W + "numId") for el in root.findall(W + "num")}
        check("标题编号 numId=90 保留", "90" in num_ids, "nums=%s" % sorted(num_ids)[:8])

    styles_root = etree.fromstring(part(DOCX, "word/styles.xml"))
    heading1 = None
    for el in styles_root.findall(W + "style"):
        if el.get(W + "styleId") == "Heading1":
            heading1 = el
    num = heading1.find(W + "pPr/" + W + "numPr") if heading1 is not None else None
    check("标题 1 样式仍绑定多级编号 90",
          num is not None and num.find(W + "numId").get(W + "val") == "90")

    mapping = []
    for sid, count in sorted(counts.items(), key=lambda item: -item[1]):
        mapping.append((sid, count))
    lines = ["# pandoc 转换检查", ""]
    for name, ok, detail in results:
        lines.append("- [%s] %s%s" % ("PASS" if ok else "FAIL", name,
                                      ("  (" + detail + ")") if detail and not ok else ""))
    lines.append("")
    lines.append("## 转换后实际使用的段落样式")
    lines.append("")
    lines.append("| 样式 ID | 段落数 |")
    lines.append("| --- | --- |")
    for sid, count in mapping:
        lines.append("| %s | %d |" % (sid, count))
    failures = [item for item in results if not item[1]]
    lines.append("")
    lines.append("合计 %d 项，通过 %d 项，失败 %d 项。" % (
        len(results), len(results) - len(failures), len(failures)))
    with open(os.path.join(DOCS, "test-pandoc.txt"), "w", encoding="utf-8") as fh:
        fh.write("\n".join(lines) + "\n")
    report()
    return 0 if not failures else 1


def report():
    failures = [item for item in results if not item[1]]
    for name, ok, detail in failures:
        print("FAIL %s %s" % (name, detail))
    print("checks: %d, failed: %d -> %s" % (
        len(results), len(failures), os.path.join("docs", "test-pandoc.txt")))


if __name__ == "__main__":
    sys.exit(main())
