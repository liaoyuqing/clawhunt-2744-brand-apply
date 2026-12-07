# -*- coding: utf-8 -*-
"""Page level checks on the rendered PDFs of the demo documents.

Usage: python scripts/check_pages.py

The demo documents are converted to PDF by scripts/render_demos.py; this script
only reads the PDFs and asserts things a reviewer can see on the page. Writes
docs/test-pages.txt and exits non-zero when an assertion fails.
"""
import glob
import os
import re
import sys
import zipfile

import fitz
from lxml import etree

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
PDF_DIR = os.path.join(ROOT, "build", "pdf")
DEMO_DIR = os.path.join(ROOT, "demo")
DOCS = os.path.join(ROOT, "docs")
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

results = []


def check(name, ok, detail=""):
    results.append((name, bool(ok), detail))
    return ok


def page_texts(pdf):
    doc = fitz.open(pdf)
    try:
        return [doc.load_page(i).get_text() for i in range(doc.page_count)]
    finally:
        doc.close()


def check_pdf(name):
    pdf = os.path.join(PDF_DIR, name + ".pdf")
    check("%s.pdf 已生成" % name, os.path.exists(pdf))
    if not os.path.exists(pdf):
        return
    pages = page_texts(pdf)
    total = len(pages)
    check("%s 页数为 %d，满足 3 页以上" % (name, total), total >= 3)
    check("%s 封面无页脚页码" % name, "共" not in pages[0] and "第" not in pages[0])
    ok_footers = True
    for index in range(1, total):
        expected = "第 %d 页 / 共 %d 页" % (index + 1, total)
        if expected not in pages[index].replace("\n", " "):
            ok_footers = False
            check("%s 第 %d 页页脚为 %s" % (name, index + 1, expected), False, pages[index][:60])
    if ok_footers:
        check("%s 每页页脚页码连续且总页数正确" % name, True, "共 %d 页" % total)

    joined = "\n".join(pages)
    check("%s 无字段错误提示" % name,
          "错误" not in joined and "Error!" not in joined)
    check("%s 页眉显示文档标题域" % name, "会员空间平台" in pages[1])
    check("%s 页眉保留标志占位" % name, "标志" in pages[1])

    toc_text = ""
    for text in pages:
        if "目录" in text:
            toc_text = text
            break
    check("%s 含自动目录" % name, bool(toc_text))
    levels = set()
    for line in toc_text.splitlines():
        match = re.match(r"^(\d+(?:\.\d+){0,3})\s", line.strip())
        if match:
            levels.add(match.group(1).count(".") + 1)
    check("%s 目录含四级标题条目" % name, 4 in levels, "levels=%s" % sorted(levels))
    check("%s 目录条目从一级开始" % name, 1 in levels, "levels=%s" % sorted(levels))
    check("%s 目录不含占位文字" % name, "更新域" not in toc_text and "TBD" not in toc_text)
    return pages


def check_demo_docx(name):
    path = os.path.join(DEMO_DIR, name + ".docx")
    check("%s.docx 已生成" % name, os.path.exists(path))
    if not os.path.exists(path):
        return
    with zipfile.ZipFile(path) as z:
        document = z.read("word/document.xml")
    root = etree.fromstring(document)
    styles = [el.get(W + "val") for el in root.iter(W + "pStyle")]
    for level in range(1, 5):
        check("%s 文档内使用标题%d" % (name, level), ("Heading%d" % level) in styles)
    check("%s 文档内含表格" % name, root.find(".//" + W + "tbl") is not None)


def check_template_reuse():
    for kind in ("report", "minutes", "proposal"):
        dotx = os.path.join(ROOT, "templates", "%s.dotx" % kind)
        demo = os.path.join(DEMO_DIR, "%s-demo.docx" % kind)
        if not (os.path.exists(dotx) and os.path.exists(demo)):
            continue
        with zipfile.ZipFile(dotx) as z:
            tpl = z.read("word/styles.xml")
        with zipfile.ZipFile(demo) as z:
            got = z.read("word/styles.xml")
        check("%s-demo.docx 沿用模板样式表" % kind, tpl == got)


def main():
    os.makedirs(DOCS, exist_ok=True)
    for name in ("report-demo", "minutes-demo", "proposal-demo"):
        pages = check_pdf(name)
        check_demo_docx(name)
        if pages:
            joined = "\n".join(pages)
            check("%s 含自动编号表注" % name, re.search(r"表 \d+-\d+", joined) is not None)
    report = page_texts(os.path.join(PDF_DIR, "report-demo.pdf")) if os.path.exists(
        os.path.join(PDF_DIR, "report-demo.pdf")) else []
    if report:
        check("report-demo 含自动编号图注",
              re.search(r"图 \d+-\d+", "\n".join(report)) is not None)
    check_template_reuse()

    passed = sum(1 for _, ok, _ in results if ok)
    failures = [item for item in results if not item[1]]
    lines = ["# 页面与目录检查", ""]
    for name, ok, detail in results:
        lines.append("- [%s] %s%s" % ("PASS" if ok else "FAIL", name,
                                      ("  (" + detail + ")") if detail and not ok else ""))
    lines.append("")
    lines.append("合计 %d 项，通过 %d 项，失败 %d 项。" % (len(results), passed, len(failures)))
    out = os.path.join(DOCS, "test-pages.txt")
    with open(out, "w", encoding="utf-8") as fh:
        fh.write("\n".join(lines) + "\n")
    for name, ok, detail in failures:
        print("FAIL %s %s" % (name, detail))
    print("checks: %d, passed: %d, failed: %d -> %s" % (
        len(results), passed, len(failures), os.path.relpath(out, ROOT)))
    return 0 if not failures else 1


if __name__ == "__main__":
    sys.exit(main())
