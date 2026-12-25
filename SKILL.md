---
name: md2docx
description: "将 Markdown 文件或内容转换为可编辑 DOCX，支持主题色、中文字体、正文基准字号、分级标题、GFM 表格与列表、代码高亮、图片、Mermaid 和 LaTeX。用户要求 Markdown/MD 转 Word/DOCX、技术文档导出或自动化转换时使用。必需依赖：markdown-it-py>=3,<5、mdit-py-plugins>=0.4,<1、beautifulsoup4>=4.12,<5、Pillow>=10,<12、python-docx>=1.2,<2、Pygments>=2.17,<3；可选公式依赖 matplotlib>=3.8,<4；Mermaid 可使用全局 mmdc 或通过 bunx/npx 调用 @mermaid-js/mermaid-cli。"
---

# MD2DOCX

使用 `scripts/markdown_to_word.py` 将 Markdown 文件或 Markdown 字符串转换为专业排版的 Word 文档。优先运行现有脚本，不要复制或重新实现转换逻辑。

## 快速开始

在项目根目录执行，使用默认样式转换文件：

```bash
python .agents/skills/md2docx/scripts/markdown_to_word.py \
  --markdown-file document.md \
  --output document.docx
```

添加封面和 Word 原生目录：

```bash
python .agents/skills/md2docx/scripts/markdown_to_word.py \
  --markdown-file document.md \
  --output document.docx \
  --cover \
  --toc
```

交付含 Mermaid 的正式文档，要求所有图必须渲染：

```bash
python .agents/skills/md2docx/scripts/markdown_to_word.py \
  --markdown-file document.md \
  --output document.docx \
  --mermaid required \
  --mermaid-timeout 180
```

覆盖主题、字体和字号：

```bash
python .agents/skills/md2docx/scripts/markdown_to_word.py \
  --color professional-green \
  --font 'Microsoft YaHei' \
  --heading-font '黑体' \
  --latin-font 'Arial' \
  --font-size 11 \
  --markdown-file document.md \
  --output document.docx
```

直接传入短 Markdown 内容：

```bash
python .agents/skills/md2docx/scripts/markdown_to_word.py \
  --markdown-content '# 标题' \
  --output output.docx
```

## 默认样式

未指定样式参数时使用以下默认值：

| 项目 | 默认值 |
| --- | --- |
| 主题色 | `gray-background`：页面浅灰底、黑色文字，图片与 Mermaid 保持彩色 |
| 正文字体 | 中文宋体（`SimSun`）；英文字母、数字 `Times New Roman` |
| 标题字体 | 中文黑体（`SimHei`）；英文字母、数字 `Times New Roman` |
| 正文字号 | `9pt`（小五）；表格内文字同为 `9pt` |
| 标题字号 | H1 `22pt`、H2 `18pt`、H3 `16pt`、H4 `14pt`、H5 `13pt`、H6 `12pt`，全部左对齐 |
| 行距 | 正文、标题、列表 `1.5` 倍；表格单元格内单倍 |
| 首行缩进 | 正文段落缩进两个字符（`2 ×` 正文字号，对应 Word `firstLineChars=200`） |
| 表格 | 整体居中；表头居中加粗、主题色底纹（`gray-background` 下为 `BFBFBF`）、上下单元格边距 `3.5pt`；表体左对齐（Markdown 显式对齐优先）、交替行 `F7F9FB` 浅底；`0.5pt` 单线边框；单元格垂直居中；段落间距 `0.75pt` |
| 图片 | 居中，宽度不超过页面内容区；Mermaid 图高度默认不超过 `7.5in` |
| 页面 | A4，标题映射为 Word 原生 `Heading 1` 至 `Heading 6` |

中文字体由 `w:eastAsia` 控制，英文与数字由 `w:ascii`/`w:hAnsi` 控制，因此同一段落可同时满足中英文字体要求。

`--font` 指正文中文字体，`--heading-font` 指标题中文字体，`--latin-font` 指非中文字体。`--font-size` 仅表示正文基准字号，标题按层级相对放大且不低于上表字号，不能全部使用正文大小。

代码块保持 `Consolas` 等宽字体，公式回退保持 `Cambria Math`，不受 `--latin-font` 影响；Mermaid 图内文字使用正文中文字体。

`--cover` 使用 Markdown 首个一级标题生成封面，并附当前日期。`--toc` 会在封面下一页插入 Word 原生目录字段，并在生成时写入实际目录条目与页码；使用 `--toc` 时自动包含封面。Windows 上检测到 Word 或 WPS 时通过 COM 只读读取标题页码，不可用时目录条目仍会写入，可在 Word 中更新域刷新页码。

`--multi-level-headings` 为正文标题添加不缩进的 Word 多级列表（`1.`、`1.1.`、`1.1.1.`……），并删除标题文本开头的常见编号（如 `1.1.3.`、`1 概述`、`一、`、`（一）`、`第1章`、`A.`）。封面标题不参与编号，也不删除原文前缀。编号通过 Word 原生 `numbering.xml` 实现，目录与导航窗格会显示编号。

Python API 使用 `multi_level_headings=True` 启用同一行为，同样自动删除标题手写序号。调用方无需在转换前预处理 Markdown，也无需在生成后另写脚本修改 DOCX。

## 参数速查

| 参数 | 默认值 | 说明 |
| --- | --- | --- |
| `--markdown-file` | — | 输入 `.md`、`.markdown` 或 `.txt` 文件；与 `--markdown-content` 二选一 |
| `--markdown-content` | — | 直接在命令行传入 Markdown 字符串 |
| `--output` | `<源文件名>-转换版.docx` | 输出路径，扩展名自动规范为 `.docx` |
| `--color` | `gray-background` | 主题预设名或任意 `#RRGGBB` |
| `--font` | `宋体` | 正文中文字体 |
| `--heading-font` | `黑体` | 标题中文字体 |
| `--latin-font` | `Times New Roman` | 英文字母与数字字体 |
| `--font-size` | `9` | 正文与表格基准字号（6-72pt） |
| `--cover` | 关闭 | 生成封面 |
| `--toc` | 关闭 | 插入目录字段并写入实际目录条目与页码，自动启用封面 |
| `--multi-level-headings` | 关闭 | 标题自动编号 `1.`/`1.1.`/`1.1.1.`（不缩进），自动删除标题自带编号前缀（CLI 与 Python API 均生效）；封面标题除外 |
| `--mermaid` | `auto` | `auto` / `required` / `skip` |
| `--mermaid-timeout` | `120` | 单张 Mermaid 渲染超时（秒） |
| `--mermaid-max-height` | `7.5` | Mermaid 图最大高度（英寸，1-9.9） |
| `--no-download-images` | 关闭 | 不下载远程图片，避免联网 |
| `--overwrite` | 关闭 | 允许覆盖已存在的输出文件 |

主题色支持以下预设名，也可传 `#RRGGBB`：

- `traditional-black`
- `classic-blue`
- `professional-green`
- `modern-purple`
- `corporate-orange`
- `elegant-red`
- `minimalist-gray`
- `gray-background`
- `creative-teal`

`gray-background` 使用浅灰页面背景、黑色标题与正文、灰阶表格和代码样式；普通图片保留原图色彩，Mermaid 使用经典蓝彩色主题。

## 依赖

必需 Python 依赖：

- `markdown-it-py>=3,<5`
- `mdit-py-plugins>=0.4,<1`
- `beautifulsoup4>=4.12,<5`
- `Pillow>=10,<12`
- `python-docx>=1.2,<2`
- `Pygments>=2.17,<3`

在缺少依赖时，优先使用项目现有 Python 环境。需要安装时执行：

```bash
python -m pip install 'markdown-it-py>=3,<5' 'mdit-py-plugins>=0.4,<1' 'beautifulsoup4>=4.12,<5' 'Pillow>=10,<12' 'python-docx>=1.2,<2' 'Pygments>=2.17,<3'
```

如果系统启用了 PEP 668，不要破坏系统 Python；创建虚拟环境后安装，或使用项目已有环境。

可选能力：

- LaTeX 图片渲染：安装 `matplotlib>=3.8,<4`。未安装或公式不兼容时，以 `Cambria Math` 保留 LaTeX 源文，不丢失内容。
- Mermaid 图表：脚本依次检测全局 `mmdc`、`bunx --bun @mermaid-js/mermaid-cli` 和 `npx --yes @mermaid-js/mermaid-cli`。
- `bunx`/`npx` 首次使用可能下载 Mermaid CLI，需要网络访问，并可能耗时较长。
- Mermaid CLI 需要 Chromium/Chrome。脚本会检测 `google-chrome`、`chromium`、`chromium-browser`，并兼容 Windows 常见 Chrome/Edge 安装路径。
- SVG 图片转 PNG 需要 `rsvg-convert`。
- 目录页码：Windows 上安装 Word 或 WPS 且可通过 COM 调用（`pywin32`）时，`--toc` 会只读打开生成的文档读取标题页码；不可用时目录条目仍会写入，可在 Word 中更新域刷新页码。

不要创建单独的 requirements 文件；依赖以本技能文档为准。

## 转换流程

1. 确认输入是 Markdown 文件还是 Markdown 内容。二者必须且只能提供一个。
2. 确认输出路径。默认文件输入会生成 `<源文件名>-转换版.docx`。
3. 未收到样式要求时使用技能默认样式（默认 `gray-background`）。
4. 文档包含 Mermaid 时保持默认 `auto`；需要交付或验收时使用 `--mermaid required`，确保任何回退直接报错，不得静默输出纯文本图源。仅在快速检查排版且明确不需要图片时使用 `skip`。
5. 执行转换并向用户报告输出路径、样式参数以及 Mermaid/公式回退情况。
6. 本技能不进行测试验证：不校验 DOCX 容器或 OOXML，不检查产出文件的媒体数量，不导出 PDF 抽查页面，也不运行任何回归测试。

## Mermaid 模式

- `auto`：默认。能找到渲染器时嵌入 PNG，否则保留 Mermaid 源码并发出警告。
- `required`：任何 Mermaid 图无法渲染都使转换失败。交付正式技术文档必须使用此模式。
- `skip`：不尝试渲染，直接保留 Mermaid 源码。仅用于快速检查排版，禁止用于交付文档。

Mermaid CLI 与浏览器的检测顺序见上文“依赖”。首次调用需要联网下载 CLI，可能耗时数分钟。

多图渲染按图拆分为独立命令，最多 `10` 个 mmdc 进程同时执行。首次使用 `bunx`/`npx` 时缓存尚未就绪，建议先用一张图的文档预热，避免多个进程同时下载或写缓存。

图表使用紧凑排版：主题字号 `15px`，flowchart 节点 / 层级间距 `22`、节点内边距 `6`、图外边距 `4`，sequence 演员与消息间距同步收紧，gantt 字号 `15`、行高 `18`。Mermaid 图默认高度上限 `7.5in`，避免垂直流程图占满整页；可用 `--mermaid-max-height` 调整。

远程图片默认会下载并嵌入 DOCX，单张上限 16 MB，超时 20 秒。如涉及隐私、离线转换或不应访问外网，使用 `--no-download-images`。

## 支持范围

脚本支持以下 Markdown 到 Word 映射：

- H1-H6 到 Word 原生标题样式和内部书签（标题 id 由脚本生成，重复标题自动加序号）；`--multi-level-headings` 可添加 `1.`/`1.1.`/`1.1.1.` 多级编号并自动删除标题自带序号（Python API 传 `multi_level_headings=True` 同样生效）
- 粗体、斜体、删除线、行内代码，以及 HTML `<u>`、`<sub>`、`<sup>` 下划线与上下标
- 有序列表、无序列表、嵌套列表和任务清单（复选框使用 `■`/`□`，不依赖特殊符号字体；含列表项内的引用、代码块、表格等块内容）
- GFM 表格、表头主题色与交替行底色、表头居中、表体对齐、`0.5pt` 单线边框和列宽估算；单元格内的嵌套表格会生成真实 Word 嵌套表，列宽不超出父单元格
- 引用块、分隔线、脚注（含引用与回链锚点）和内部/外部链接
- 带语言标记的围栏代码块和 Pygments 语法高亮（围栏支持 `~` 与更长的闭合围栏）；整块词法分析，多行字符串与注释高亮一致；语言标记只用于选择词法器，不写成 `TEXT`、`RUST` 之类的标签段落
- 代码块使用单一段落 + 段内换行，文件体积更小；长代码块可跨页
- 本地图片、`file://` 图片、远程图片、Base64 图片和 SVG 转换
- Mermaid 图表转 PNG 并嵌入 DOCX；每图独立 CLI 进程，最多 `10` 路并发（`MERMAID_MAX_WORKERS`），图高默认不超过 `7.5in`，单图失败只降级该图（`auto`）或整体报错（`required`）
- `$...$` 与 `$$...$$` 公式；有 matplotlib 时尝试渲染，否则保留源文

公式识别在词法阶段完成，不会进入行内代码、缩进代码块或围栏代码块，也不会把货币金额（如 `$5` 与 `$10`）当作公式。文档开头的 YAML front matter 会被忽略，HTML 注释不会写入正文。

## 文件安全

- 输出文件已存在时传递 `--overwrite`（脚本默认不覆盖）。
- 默认传递 `--output <源文件名>-转换版.docx`，与脚本的默认输出名一致。
- 不修改 Markdown 源文件。
- 不删除与转换无关的用户文件或工作区变更。

## 不进行测试验证

本技能只负责执行转换并报告脚本输出，不进行测试验证：不校验 DOCX 容器与 OOXML 结构，不检查 `word/media/` 媒体数量或 `Mermaid rendered` 计数，不导出 PDF 做页面抽查，也不运行任何回归测试。
