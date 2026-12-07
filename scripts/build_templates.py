# -*- coding: utf-8 -*-
"""Generate the three branded templates, the pandoc reference document and the
demo documents used as acceptance evidence.

Usage::

    python scripts/build_templates.py [--out .]

Outputs (relative to the repository root):

    templates/report.dotx      board style report template
    templates/minutes.dotx     meeting minutes template
    templates/proposal.dotx    solution proposal template
    templates/reference.docx   pandoc reference document
    demo/*-demo.docx           four-page demo of every template
"""
import argparse
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import docx
from docx.oxml.ns import qn

import brandkit as bk

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
TEMPLATES = os.path.join(ROOT, "templates")
SAMPLES = os.path.join(ROOT, "samples")
DEMO = os.path.join(ROOT, "demo")
BUILD = os.path.join(ROOT, "build")

TODAY = "____ 年 __ 月 __ 日"


# --------------------------------------------------------------------------
# small helpers
# --------------------------------------------------------------------------
def para(doc, text, style_id):
    return doc.add_paragraph(text, style=bk.style(doc, style_id))


def heading(doc, text, level):
    return para(doc, text, "Heading%d" % level)


def page_furniture(doc):
    section = doc.sections[0]
    bk.build_header(section)
    bk.build_footer(section)
    bk.build_first_page(section)


def strip_body_from_first_heading(doc):
    """Drop the guidance body of a template, keeping cover, front matter,
    table of contents and the section properties."""
    body = doc.element.body
    children = list(body.iterchildren())
    start = None
    for child in children:
        if not child.tag.endswith("}p"):
            continue
        ppr = child.find(qn("w:pPr"))
        if ppr is None:
            continue
        pstyle = ppr.find(qn("w:pStyle"))
        if pstyle is not None and pstyle.get(qn("w:val")) == "Heading1":
            start = child
            break
    if start is None:
        raise RuntimeError("no Heading1 paragraph found in template body")
    remove = False
    for child in children:
        if child is start:
            remove = True
        if remove and not child.tag.endswith("}sectPr"):
            body.remove(child)


# --------------------------------------------------------------------------
# body texts
# --------------------------------------------------------------------------
REPORT_GUIDE = {
    "h1": "概述",
    "intro": "本节说明报告的目的、适用范围与读者对象。正式撰写时替换为实际内容，"
             "全篇沿用同一套标题、正文、列表与表格样式。",
    "h2a": "背景与目标",
    "body_a": "描述事项的起因、业务背景与本次报告要回答的问题；目标建议写成可核对的结果描述。",
    "h2b": "编制说明",
    "h3a": "数据口径",
    "body_b": "说明数据来源、统计区间与换算规则，避免不同章节口径不一致。",
    "h3b": "章节结构",
    "body_c": "正文按章编写；插图、表格统一使用自动编号的图注与表注。",
    "h4": "阅读指引",
    "body_d": "决策层阅读第一章与结论章，执行层按章节查阅明细。",
    "table_caption": "报告结构示意",
    "table_head": ["章节", "内容", "责任角色"],
    "table_rows": [
        ("第一章", "背景、目标与结论摘要", "报告编制人"),
        ("第二至四章", "现状、方案与实施安排", "业务与交付团队"),
    ],
    "h1b": "结论与建议",
    "body_e": "用一段话给出结论，再以列表列出建议动作与优先级。",
    "bullets": ["建议动作一：明确责任人与完成时点。", "建议动作二：约定复盘节奏与检查口径。"],
    "h1c": "附录 A　术语与缩略语",
    "gloss_caption": "术语表",
    "gloss_head": ["术语", "说明"],
    "gloss_rows": [
        ("会员空间", "线下空间与线上服务组合的载体"),
        ("工单", "可独立验收的最小交付单元"),
    ],
}

REPORT_DEMO = dict(REPORT_GUIDE)
REPORT_DEMO.update({
    "h1": "项目概述",
    "intro": "会员空间平台把场地、服务与产业资源放在同一条业务链路上，报告需要一套稳定的"
             "文档外观，让读者在翻阅时先看到结构，再看到内容。本文档为虚构演示，不涉及真实企业信息。",
    "h2a": "背景与目标",
    "body_a": "文档的层级由标题决定：一级标题承接章节，二级承接小节，三级与四级用于拆分操作步骤"
              "与判定口径。编号由样式绑定，插入新章节时后续编号自动顺延，不需要手工改动。",
    "h2b": "编制说明",
    "h3a": "数据口径",
    "body_b": "本演示中的数字均为虚构，只用来说明表格、图注与页码的排版效果，不能作为业务依据。",
    "h3b": "章节结构",
    "body_c": "正文按章编写；插图、表格统一使用自动编号的图注与表注，跨页时表头自动重复。",
    "h4": "阅读指引",
    "body_d": "先读目录确认结构，再按章节查阅明细；表格与图注编号与章节号对应。",
    "table_caption": "文档类型与使用场景",
    "table_head": ["文档类型", "使用场景", "关键章节"],
    "table_rows": [
        ("报告", "阶段汇报与复盘", "封面、目录、正文、附录"),
        ("会议纪要", "例会与专题会", "会议信息、决议、待办"),
        ("方案", "立项与交付设计", "修订记录、目录、正文"),
    ],
    "h1b": "结论与建议",
    "body_e": "三套模板共用一套样式集，改一处样式即可同步到全部文档。",
    "bullets": ["里程碑一：三套模板通过样式检查。", "里程碑二：转换链路在示例文档上通过检查。"],
    "h1c": "附录 A　样式与编号约定",
    "gloss_caption": "样式对照",
    "gloss_head": ["样式", "用途"],
    "gloss_rows": [
        ("标题 1–4", "四级编号，绑定多级列表"),
        ("图表题注", "章节号 + 顺序号，自动重排"),
    ],
})

MINUTES_GUIDE = {
    "h1": "会议信息",
    "info_caption": "会议基本信息",
    "info_labels": ["会议主题", "时间", "地点", "主持人", "参会人", "记录人"],
    "h1b": "议题",
    "body_a": "按顺序列出本次会议讨论的议题，每条一行。",
    "items": ["议题一：", "议题二："],
    "h1c": "讨论要点",
    "body_b": "记录各方观点与关键数据，注明提出人；不写结论性判断。",
    "h1d": "决议",
    "body_c": "逐条写明确认事项、生效范围与执行要求。",
    "h1e": "待办事项",
    "todo_caption": "待办事项清单",
    "todo_head": ["事项", "负责人", "截止日期", "状态"],
}

MINUTES_DEMO = dict(MINUTES_GUIDE)
MINUTES_DEMO.update({
    "h1": "会议信息",
    "info_labels": ["会议主题", "时间", "地点", "主持人", "参会人", "记录人"],
    "h1b": "议题",
    "body_a": "本次会议围绕文档模板的验收口径展开，下面列出两条虚构议题。",
    "items": ["议题一：三套模板的样式一致性", "议题二：pandoc 转换链路的验收方式"],
    "h1c": "讨论要点",
    "body_b": "与会人认为样式清单应当由脚本生成，避免人工抄写造成偏差；转换结果以样式引用核对为准。",
    "h1d": "决议",
    "body_c": "确认模板样式集冻结为 V1.0，后续变更走修订记录表并升级版本号。",
    "h1e": "待办事项",
    "todo_caption": "待办事项清单",
    "todo_head": ["事项", "负责人", "截止日期", "状态"],
})

PROPOSAL_GUIDE = {
    "h1": "方案概述",
    "body_a": "用三到五段说明方案要解决的问题、总体思路与预期效果。",
    "h2a": "建设目标",
    "body_b": "目标写成可验收的结果，避免使用形容词堆叠。",
    "h2b": "总体架构",
    "body_c": "分层描述业务、应用、数据与基础设施；跨系统对接单列一节。",
    "h3a": "对接点",
    "body_d": "列出上下游系统的接口、数据流向与责任边界。",
    "h1b": "实施计划",
    "body_e": "按阶段说明范围、交付物、里程碑与验收方式。",
    "h2c": "阶段划分",
    "body_f": "第一阶段完成底座与规范；后续阶段按业务域推进。",
    "h3b": "里程碑",
    "body_g": "每个里程碑写明时间点、可演示内容与验收材料。",
    "h1c": "附录 A　样式与编号约定",
    "body_h": "标题 1 至标题 4 已绑定多级编号，插入或删除标题后编号自动重排。",
    "plan_caption": "阶段计划",
    "plan_head": ["阶段", "时间", "交付物"],
    "plan_rows": [("第一阶段", "", ""), ("第二阶段", "", "")],
}

PROPOSAL_DEMO = dict(PROPOSAL_GUIDE)
PROPOSAL_DEMO.update({
    "h1": "方案概述",
    "body_a": "本方案为虚构演示，用来说明方案模板的封面、修订记录、目录与正文章节的排版效果。",
    "h2a": "建设目标",
    "body_b": "目标一：三套模板在新建文档中可直接套用；目标二：转换链路可复核。",
    "h2b": "总体架构",
    "body_c": "文档层由样式集、模板与转换脚本三部分组成，样式集是唯一来源。",
    "h3a": "对接点",
    "body_d": "上游为品牌规范，下游为办公套件与 pandoc 转换链路。",
    "h1b": "实施计划",
    "body_e": "分两个阶段推进：先冻结样式集，再打通转换与检查。",
    "h2c": "阶段划分",
    "body_f": "第一阶段完成样式与模板，第二阶段完成批量转换与培训。",
    "h3b": "里程碑",
    "body_g": "里程碑一：三套模板通过样式检查；里程碑二：转换链路通过检查。",
    "h1c": "附录 A　样式与编号约定",
    "body_h": "标题 1 至标题 4 已绑定多级编号，插入或删除标题后编号自动重排。",
    "plan_rows": [("第一阶段", "第 1–3 周", "样式集与三套模板"), ("第二阶段", "第 4–6 周", "转换链路与检查脚本")],
})


# --------------------------------------------------------------------------
# bodies
# --------------------------------------------------------------------------
def report_body(doc, demo):
    text = REPORT_DEMO if demo else REPORT_GUIDE
    heading(doc, text["h1"], 1)
    para(doc, text["intro"], "BodyText")
    heading(doc, text["h2a"], 2)
    para(doc, text["body_a"], "BodyText")
    heading(doc, text["h2b"], 2)
    heading(doc, text["h3a"], 3)
    para(doc, text["body_b"], "BodyText")
    heading(doc, text["h3b"], 3)
    para(doc, text["body_c"], "BodyText")
    heading(doc, text["h4"], 4)
    para(doc, text["body_d"], "BodyText")

    bk.caption(doc, "table", text["table_caption"])
    table = bk.styled_table(doc, len(text["table_rows"]) + 1, 3, [4.2, 5.6, 4.9])
    for i, cell in enumerate(text["table_head"]):
        bk.fill_cell(table.rows[0].cells[i], cell, "TableHeader")
    for r, row in enumerate(text["table_rows"], start=1):
        for c, cell in enumerate(row):
            bk.fill_cell(table.rows[r].cells[c], cell, "TableText")

    heading(doc, text["h1b"], 1)
    para(doc, text["body_e"], "BodyText")
    for item in text["bullets"]:
        para(doc, item, "ListBullet" if demo else "ListBullet")

    if demo:
        heading(doc, "实施安排", 1)
        heading(doc, "阶段划分", 2)
        heading(doc, "里程碑", 3)
        heading(doc, "验收口径", 4)
        para(doc, "验收以机器可读的检查报告为准，人工只复核视觉一致性。", "BodyText")
        bk.code_block(doc, [
            "def heading_levels(docx_path):",
            "    styles = read_styles(docx_path)",
            "    return {sid: s.num_level for sid, s in styles.items()",
            "            if s.has_numbering}",
        ])
        para(doc, "下面的图示由虚构数据绘制，用于验证图片与图注的排版。", "BodyText")
        figure = os.path.join(SAMPLES, "figure.png")
        if os.path.exists(figure):
            bk.picture(doc, figure, 13.0)
            bk.caption(doc, "figure", "虚构数据示意")

    heading(doc, text["h1c"], 1)
    bk.caption(doc, "table", text["gloss_caption"])
    gloss = bk.styled_table(doc, len(text["gloss_rows"]) + 1, 2, [4.0, 10.7])
    for i, cell in enumerate(text["gloss_head"]):
        bk.fill_cell(gloss.rows[0].cells[i], cell, "TableHeader")
    for r, (term, desc) in enumerate(text["gloss_rows"], start=1):
        bk.fill_cell(gloss.rows[r].cells[0], term, "TableText")
        bk.fill_cell(gloss.rows[r].cells[1], desc, "TableText")


def minutes_body(doc, demo):
    text = MINUTES_DEMO if demo else MINUTES_GUIDE
    heading(doc, text["h1"], 1)
    bk.caption(doc, "table", text["info_caption"])
    info = bk.styled_table(doc, len(text["info_labels"]), 2, [3.6, 11.1],
                           style_id="FormTable", header=False, first_col=True)
    for r, label in enumerate(text["info_labels"]):
        bk.fill_cell(info.rows[r].cells[0], label, "FormLabel", height_twips=510)
        bk.fill_cell(info.rows[r].cells[1], "", "FormValue", height_twips=510)

    heading(doc, text["h1b"], 1)
    para(doc, text["body_a"], "BodyText")
    for item in text["items"]:
        para(doc, item, "ListNumber")

    heading(doc, text["h1c"], 1)
    heading(doc, "议题一讨论", 2)
    heading(doc, "各方观点", 3)
    heading(doc, "结论", 4)
    para(doc, text["body_b"], "BodyText")

    heading(doc, text["h1d"], 1)
    para(doc, text["body_c"], "BodyText")

    heading(doc, text["h1e"], 1)
    bk.caption(doc, "table", text["todo_caption"])
    todo = bk.styled_table(doc, 4, 4, [6.2, 3.0, 3.2, 2.3])
    for i, cell in enumerate(text["todo_head"]):
        bk.fill_cell(todo.rows[0].cells[i], cell, "TableHeader")
    for r in range(1, 4):
        for c in range(4):
            bk.fill_cell(todo.rows[r].cells[c], "", "TableText", height_twips=510)


def proposal_body(doc, demo):
    text = PROPOSAL_DEMO if demo else PROPOSAL_GUIDE
    heading(doc, text["h1"], 1)
    para(doc, text["body_a"], "BodyText")
    heading(doc, text["h2a"], 2)
    para(doc, text["body_b"], "BodyText")
    heading(doc, text["h2b"], 2)
    para(doc, text["body_c"], "BodyText")
    heading(doc, text["h3a"], 3)
    para(doc, text["body_d"], "BodyText")
    if demo:
        heading(doc, "部署方式", 4)
        para(doc, "模板随仓库分发，使用方按需复制到自己的模板目录。", "BodyText")

    heading(doc, text["h1b"], 1)
    para(doc, text["body_e"], "BodyText")
    heading(doc, text["h2c"], 2)
    para(doc, text["body_f"], "BodyText")
    bk.caption(doc, "table", text["plan_caption"])
    plan = bk.styled_table(doc, len(text["plan_rows"]) + 1, 3, [3.6, 4.2, 6.9])
    for i, cell in enumerate(text["plan_head"]):
        bk.fill_cell(plan.rows[0].cells[i], cell, "TableHeader")
    for r, row in enumerate(text["plan_rows"], start=1):
        for c, cell in enumerate(row):
            bk.fill_cell(plan.rows[r].cells[c], cell, "TableText", height_twips=420)
    heading(doc, text["h3b"], 3)
    para(doc, text["body_g"], "BodyText")
    if demo:
        bk.code_block(doc, [
            "pandoc sample.md \\",
            "  --reference-doc=templates/reference.docx \\",
            "  -o demo/sample.docx",
        ])
        para(doc, "命令与结果同时写入 docs/ 下的测试报告。", "BodyText")

    heading(doc, text["h1c"], 1)
    para(doc, text["body_h"], "BodyText")


BODIES = {"report": report_body, "minutes": minutes_body, "proposal": proposal_body}


# --------------------------------------------------------------------------
# document assembly
# --------------------------------------------------------------------------
def template(kind):
    doc = bk.new_document()
    bk.install_styles(doc)
    bk.install_numbering(doc)
    page_furniture(doc)
    covers = {
        "report": ("报　告", "CL-RP-001", "品牌与知识管理"),
        "minutes": ("会议纪要", "CL-MT-001", "综合管理"),
        "proposal": ("方　案", "CL-PP-001", "解决方案组"),
    }
    subtitle, number, department = covers[kind]
    bk.cover(doc, kind, subtitle, [
        "文档编号：" + number,
        "编制部门：" + department,
        "版本：V1.0",
        "编制日期：" + TODAY,
    ])
    if kind == "proposal":
        bk.front_heading(doc, "修订记录")
        rev = bk.styled_table(doc, 4, 4, [2.2, 3.2, 4.2, 5.1])
        for i, cell in enumerate(["版本", "日期", "修订人", "修订说明"]):
            bk.fill_cell(rev.rows[0].cells[i], cell, "TableHeader")
        for r in range(1, 4):
            for c in range(4):
                bk.fill_cell(rev.rows[r].cells[c], "", "TableText", height_twips=480)
        doc.add_page_break()
    bk.toc_page(doc)
    BODIES[kind](doc, False)
    return doc


def demo_doc(kind, dotx_path):
    tmp = os.path.join(BUILD, "%s-demo-base.docx" % kind)
    bk.instantiate(dotx_path, tmp)
    doc = docx.Document(tmp)
    strip_body_from_first_heading(doc)
    BODIES[kind](doc, True)
    return doc


def reference_doc():
    doc = bk.new_document()
    bk.install_styles(doc)
    bk.install_numbering(doc)
    body = doc.element.body
    for child in list(body.iterchildren()):
        if child.tag.endswith("}p") or child.tag.endswith("}tbl"):
            body.remove(child)
    doc.add_paragraph("", style=bk.style(doc, "BodyText"))
    doc.core_properties.title = "会员空间平台 文档样式参考"
    doc.core_properties.subject = "pandoc reference document"
    doc.core_properties.author = "Brand Kit"
    return doc


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--out", default=ROOT)
    args = parser.parse_args()
    global TEMPLATES, SAMPLES, DEMO, BUILD
    TEMPLATES = os.path.join(args.out, "templates")
    SAMPLES = os.path.join(args.out, "samples")
    DEMO = os.path.join(args.out, "demo")
    BUILD = os.path.join(args.out, "build")
    for path in (TEMPLATES, SAMPLES, DEMO, BUILD):
        os.makedirs(path, exist_ok=True)

    built = []
    titles = {
        "report": "会员空间平台 项目报告",
        "minutes": "会员空间平台 会议纪要",
        "proposal": "会员空间平台 解决方案",
    }
    for kind in ("report", "minutes", "proposal"):
        doc = template(kind)
        doc.core_properties.title = titles[kind]
        doc.core_properties.author = "Brand Kit"
        docx_path = os.path.join(BUILD, "%s.docx" % kind)
        doc.save(docx_path)
        dotx_path = os.path.join(TEMPLATES, "%s.dotx" % kind)
        bk.save_as_template(docx_path, dotx_path)
        built.append(dotx_path)

        demo = demo_doc(kind, dotx_path)
        demo.core_properties.title = titles[kind] + "（演示）"
        demo_path = os.path.join(DEMO, "%s-demo.docx" % kind)
        demo.save(demo_path)
        built.append(demo_path)

    ref = reference_doc()
    ref_path = os.path.join(TEMPLATES, "reference.docx")
    ref.save(ref_path)
    built.append(ref_path)

    for path in built:
        print("built %s (%d bytes)" % (os.path.relpath(path, ROOT), os.path.getsize(path)))
    print("done")


if __name__ == "__main__":
    main()
