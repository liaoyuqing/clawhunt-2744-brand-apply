# Markdown 元素与模板样式的对应

pandoc 3.x 转 docx 时写入的是样式引用，而不是直接格式。下面列出本套 reference.docx 实际接收到的映射，全部来自对 `demo/pandoc-sample.docx` 的 XML 核对（`scripts/check_pandoc.py` 会逐条验证）。

| Markdown 元素 | pandoc 写入的样式 | 模板中的样式 | 说明 |
| --- | --- | --- | --- |
| `#` 一级标题 | `Heading1` | heading 1 | 保留 `numPr`（numId 90 / ilvl 0），编号 1 |
| `##` 二级标题 | `Heading2` | heading 2 | numId 90 / ilvl 1，编号 1.1 |
| `###` 三级标题 | `Heading3` | heading 3 | numId 90 / ilvl 2，编号 1.1.1 |
| `####` 四级标题 | `Heading4` | heading 4 | numId 90 / ilvl 3，编号 1.1.1.1 |
| 正文段落 | `BodyText` / `FirstParagraph` | 正文 首行缩进 / 正文 段首 | 段首段落用 `FirstParagraph`，其余 `BodyText` |
| `-` 项目符号列表 | `Compact` + `numPr` | 紧凑段落 + 列表 项目符号 | 列表项段落本身用 `Compact`，项目符号由模板 numId 91 提供 |
| `1.` 编号列表 | `Compact` + `numPr` | 紧凑段落 + 列表 编号 | 编号由模板 numId 92 提供 |
| `>` 引用块 | `BlockText` | 引用 | 楷体、左侧品牌色竖线 |
| 围栏代码块 | `SourceCode` | 代码块 | Consolas、浅底纹、灰框、左对齐 |
| 行内代码 | `VerbatimChar`（字符样式） | 代码字符 | 等宽字体 |
| 管道表格 | `Table`（表格样式）+ `tblLook firstRow=1` | 品牌表格 | 首行套用表头格式：品牌色底、白字 |
| 图片 | `CaptionedFigure` + `ImageCaption` | 图片 段落 / 图注 | 替代文字写入 `ImageCaption` 段落 |
| 文档标题（`title` 元数据） | `Title` | title | 与封面主标题同一份样式 |
| 日期（`date` 元数据） | `Date` | date | 与封面日期同一样式 |

## 注意事项

1. 标题文字里不要再手写“一、”“1.1”之类的编号，否则会和模板的多级编号叠加，出现“1.1 一、概述”。
2. 表格单元格内的段落由 pandoc 直接写入、不带段落样式，因此表头颜色来自表格样式本身（`tblLook` 的 firstRow），不依赖 `TableHeader` 段落样式。
3. 语法高亮会把代码块拆成多个带 `KeywordTok`、`NormalTok` 等字符样式的 run；这些样式不存在于模板时会回退到 `SourceCode` 的段落格式，不影响排版。
4. pandoc 按 Markdown 的相对路径解析图片，务必在 Markdown 所在目录执行转换，或使用本仓库的 `scripts/convert_md.py`（内部已切换工作目录）。
5. 转换后目录需要重新更新：Word 中 `Ctrl+A` → `F9`。
