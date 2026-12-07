# 样式清单

由 scripts/style_report.py 从 templates/report.dotx 的 word/styles.xml 直接生成；三套模板共用同一份样式集，因此清单与模板一致。

| 样式ID | 样式名 | 类型 | 西文字体 | 中文字体 | 字号pt | 加粗 | 段前pt | 段后pt | 行距 | 编号numId | 编号级别 | 自定义 | 用途 |
|---|---|---|---|---|---|---|---|---|---|---|---|---|---|
| BodyText | 正文 首行缩进 | 段落 | Times New Roman | 宋体 | 10.5 |  | 0.0 | 0.15 | 1.50 倍 |  |  | 是 | 正文段落 |
| FirstParagraph | 正文 段首 | 段落 | Times New Roman | 宋体 | 10.5 |  | 0.0 | 0.15 | 1.50 倍 |  |  | 是 | 段首段（随标题），与正文一致的缩进控制 |
| Compact | 紧凑段落 | 段落 | Times New Roman | 宋体 | 10.0 |  | 0.0 | 0.0 | 1.00 倍 |  |  | 是 | 紧凑段落，用于列表项的收尾 |
| Heading1 | heading 1 | 段落 | Times New Roman | 黑体 | 16.0 |  | 18.0 | 12.0 | 1.00 倍 | 90 | 0 | 否 | 一级标题，绑定多级编号 1 |
| Heading2 | heading 2 | 段落 | Times New Roman | 黑体 | 14.0 |  | 12.0 | 6.0 | 1.00 倍 | 90 | 1 | 否 | 二级标题，编号 1.1 |
| Heading3 | heading 3 | 段落 | Times New Roman | 黑体 | 12.0 | 是 | 10.0 | 4.0 | 1.00 倍 | 90 | 2 | 否 | 三级标题，编号 1.1.1 |
| Heading4 | heading 4 | 段落 | Times New Roman | 黑体 | 10.5 | 是 | 8.0 | 3.0 | 1.00 倍 | 90 | 3 | 否 | 四级标题，编号 1.1.1.1 |
| Title | title | 段落 | Times New Roman | 黑体 | 26.0 | 是 | 0.0 | 12.0 | 1.00 倍 |  |  | 否 | 封面主标题 |
| Subtitle | subtitle | 段落 | Times New Roman | 楷体 | 16.0 |  | 0.0 | 24.0 | 1.00 倍 |  |  | 否 | 封面副标题 |
| CoverMeta | 封面信息 | 段落 | Times New Roman | 宋体 | 12.0 |  | 3.0 | 3.0 | 1.25 倍 |  |  | 是 | 封面元信息行 |
| Classification | 密级 | 段落 | Times New Roman | 宋体 | 10.5 | 是 | 18.0 | 0.0 | 1.00 倍 |  |  | 是 | 封面密级行（内容控件所在段落） |
| TOCHeading | toc heading | 段落 | Times New Roman | 黑体 | 18.0 | 是 | 12.0 | 18.0 | 1.00 倍 |  |  | 是 | 目录与前置页标题 |
| TOC1 | toc 1 | 段落 | Times New Roman | 宋体 | 10.5 |  | 3.0 | 0.0 | 1.25 倍 |  |  | 是 | 自动目录一级条目 |
| TOC2 | toc 2 | 段落 | Times New Roman | 宋体 | 10.5 |  | 1.5 | 0.0 | 1.25 倍 |  |  | 是 | 自动目录二级条目 |
| TOC3 | toc 3 | 段落 | Times New Roman | 宋体 | 10.0 |  | 1.5 | 0.0 | 1.25 倍 |  |  | 是 | 自动目录三级条目 |
| TOC4 | toc 4 | 段落 | Times New Roman | 宋体 | 10.0 |  | 1.5 | 0.0 | 1.25 倍 |  |  | 是 | 自动目录四级条目 |
| ListBullet | 列表 项目符号 | 段落 | Times New Roman | 宋体 | 10.5 |  | 0.0 | 0.15 | 1.50 倍 | 91 | 0 | 是 | 项目符号列表 |
| ListNumber | 列表 编号 | 段落 | Times New Roman | 宋体 | 10.5 |  | 0.0 | 0.15 | 1.50 倍 | 92 | 0 | 是 | 编号列表 |
| BlockText | 引用 | 段落 | Times New Roman | 楷体 | 10.5 |  | 6.0 | 6.0 | 1.33 倍 |  |  | 是 | 引用段落（pandoc BlockText） |
| SourceCode | 代码块 | 段落 | Consolas | 宋体 | 9.0 |  | 6.0 | 6.0 | 1.00 倍 |  |  | 是 | 代码块（等宽、浅底纹） |
| ImageCaption | 图注 | 段落 | Times New Roman | 宋体 | 9.0 |  | 6.0 | 12.0 | 1.00 倍 |  |  | 是 | 图注（图 章-序） |
| TableCaption | 表注 | 段落 | Times New Roman | 宋体 | 9.0 |  | 12.0 | 6.0 | 1.00 倍 |  |  | 是 | 表注（表 章-序） |
| TableText | 表格文字 | 段落 | Times New Roman | 宋体 | 10.0 |  | 0.0 | 0.0 | 1.00 倍 |  |  | 是 | 表格数据单元格 |
| TableHeader | 表头文字 | 段落 | Times New Roman | 宋体 | 10.0 | 是 | 0.0 | 0.0 | 1.00 倍 |  |  | 是 | 表格表头单元格（品牌色底白字） |
| FormLabel | 表单 标签 | 段落 | Times New Roman | 黑体 | 10.5 | 是 | 0.0 | 0.0 | 1.00 倍 |  |  | 是 | 两列表单式表格的标签列 |
| FormValue | 表单 填写 | 段落 | Times New Roman | 宋体 | 10.5 |  | 0.0 | 0.0 | 1.00 倍 |  |  | 是 | 两列表单式表格的填写列 |
| CaptionedFigure | 图片 段落 | 段落 |  |  | 10.5 |  | 6.0 | 0.0 | 1.00 倍 |  |  | 是 | 图片段落（图注前） |
| Header | 页眉 | 段落 | Times New Roman | 宋体 | 9.0 |  | 0.0 | 0.0 | 1.00 倍 |  |  | 是 | 页眉 |
| Footer | 页脚 | 段落 | Times New Roman | 宋体 | 9.0 |  | 0.0 | 0.0 | 1.00 倍 |  |  | 是 | 页脚 |
| Author | author | 段落 | Times New Roman | 宋体 | 12.0 |  | 0.0 | 0.0 | 1.00 倍 |  |  | 否 | 作者行（pandoc 映射） |
| Date | date | 段落 | Times New Roman | 宋体 | 12.0 |  | 0.0 | 12.0 | 1.00 倍 |  |  | 否 | 日期行（pandoc 映射） |
| VerbatimChar | 代码字符 | 字符 | Consolas | 宋体 | 9.0 |  |  |  |  |  |  | 是 | 行内代码字符样式 |
| Hyperlink | Hyperlink | 字符 |  |  |  |  |  |  |  |  |  | 否 | 超链接字符样式 |
| Table | 品牌表格 | 表格 |  |  |  |  |  |  |  |  |  | 是 | 品牌表格样式（表头/斑马纹/内边距） |
| FormTable | 表单表格 | 表格 |  |  |  |  |  |  |  |  |  | 是 | 表单式表格样式（无表头、标签列浅底） |

共 35 个样式，其中自定义 26 个，沿用 Word 内置 9 个。
