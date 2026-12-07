# -*- coding: utf-8 -*-
"""Run the whole delivery chain and write docs/test-summary.txt.

Usage: python scripts/verify.py

Steps: build templates and demos -> style inventory -> pandoc conversion ->
optional PDF rendering (skipped when LibreOffice is missing) -> the three
check scripts. Returns non-zero if any step fails.
"""
import os
import subprocess
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
PY = sys.executable
DOCS = os.path.join(ROOT, "docs")
FENCE = chr(96) * 3

STEPS = [
    ("生成模板与演示文档", ["scripts/build_templates.py"]),
    ("生成样式清单", ["scripts/style_report.py"]),
    ("pandoc 转换", ["scripts/convert_md.py"]),
    ("结构检查", ["scripts/check_styles.py"]),
    ("pandoc 结果检查", ["scripts/check_pandoc.py"]),
]

RENDER = ("渲染 PDF 与截图", ["scripts/render_demos.py"])
PAGE_CHECK = ("页面检查", ["scripts/check_pages.py"])


def run(title, args, optional=False):
    cmd = [PY] + [os.path.join(ROOT, item) for item in args]
    print("== %s" % title)
    result = subprocess.run(cmd, cwd=ROOT, capture_output=True, text=True)
    output = (result.stdout or "") + (result.stderr or "")
    print(output.strip()[-2000:])
    if result.returncode != 0:
        if optional:
            return ("跳过" if "LibreOffice" in output else "失败"), output
        return "失败", output
    return "通过", output


def main():
    lines = ["# 交付自检汇总", ""]
    logs = []
    status = {}
    for title, args in STEPS:
        state, output = run(title, args)
        status[title] = state
        lines.append("- %s：%s" % (title, state))
        logs.append((title, output))
    state, output = run(RENDER[0], RENDER[1], optional=True)
    status[RENDER[0]] = state
    lines.append("- %s：%s" % (RENDER[0], state))
    logs.append((RENDER[0], output))
    if state == "通过":
        page_state, page_output = run(PAGE_CHECK[0], PAGE_CHECK[1])
        status[PAGE_CHECK[0]] = page_state
        lines.append("- %s：%s" % (PAGE_CHECK[0], page_state))
        logs.append((PAGE_CHECK[0], page_output))
    else:
        status[PAGE_CHECK[0]] = "未执行"
        lines.append("- 页面检查：未执行（渲染不可用）")

    failed = [title for title, state in status.items() if state == "失败"]
    lines.append("")
    lines.append("结论：%s" % ("全部通过" if not failed else "存在失败项：" + "、".join(failed)))
    os.makedirs(DOCS, exist_ok=True)
    with open(os.path.join(DOCS, "test-summary.txt"), "w", encoding="utf-8") as fh:
        fh.write("\n".join(lines) + "\n")
        fh.write("\n## 各步骤输出\n")
        for title, output in logs:
            fh.write("\n### %s\n\n" % title)
            fh.write(FENCE + "\n" + output.strip()[-4000:] + "\n" + FENCE + "\n")
    print("summary -> docs/test-summary.txt")
    return 0 if not failed else 1


if __name__ == "__main__":
    sys.exit(main())
