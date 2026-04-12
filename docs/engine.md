# 引擎架构

本文档详细介绍 autoDoc 文档生成引擎的内部架构、构建管线、各构建器职责以及底层 XML 操作层的实现方式。

---

## 整体架构

autoDoc 的文档生成引擎采用分层架构，从 CLI 入口到最终输出 `.docx` 文件，数据流经多个层次：

```
CLI (click) → DocumentEngine → Pipeline → Builders → .docx
                  ↑                          ↓
            Schema (Pydantic)          XML 层 (lxml)
                  ↑
            YAML 配置文件
```

**各层职责：**

- **CLI (click)**：命令行入口，解析用户参数，调用 DocumentEngine。
- **DocumentEngine**：核心引擎，协调配置加载、校验和构建流程。
- **Pipeline**：构建管线，按顺序执行多个构建阶段（Phase）。
- **Builders**：具体的构建器，每个 Builder 负责文档的一个方面（样式、段落、表格等）。
- **Schema (Pydantic)**：配置模型定义与校验，确保 YAML 配置的正确性和完整性。
- **XML 层 (lxml)**：直接操作 OOXML XML，实现 python-docx 不支持的高级功能。
- **YAML 配置文件**：用户编写的文档描述文件，定义文档的所有属性。

---

## 构建管线 (Pipeline)

Pipeline 是引擎的核心调度器，负责按顺序执行 8 个构建阶段。每个阶段对应文档生成过程中的一个逻辑步骤：

### 1. StylePhase — 样式阶段

遍历 `styles` 配置，创建或修改文档样式。

- 解析样式定义（字体、字号、颜色、段落间距等）
- 创建自定义样式并注册到文档中
- 修改内置样式的属性
- 建立样式继承关系

### 2. SectionPhase — 页面设置阶段

设置文档的页面属性：

- 页面大小（A4、Letter 等）
- 页面方向（纵向 portrait / 横向 landscape）
- 页边距（上、下、左、右、装订线）
- 分栏设置（栏数、栏宽、栏间距）

### 3. BackgroundPhase — 页面背景阶段

设置文档的页面背景：

- 页面背景色
- 水印文字（通过 XML 层的 watermark_xml / background_xml）

### 4. PropertiesPhase — 文档属性阶段

设置文档核心属性（core properties）：

- 标题、作者、主题、关键词
- 公司/机构、分类、描述

### 5. CoverPhase — 封面阶段

如果配置中定义了 `cover`，则生成封面页：

- 渲染封面元素（标题、副标题、作者、日期等）
- 插入封面图片或装饰元素
- 添加封面后的分页符

### 6. HeaderFooterPhase — 页眉页脚阶段

设置文档的页眉和页脚：

- 页眉内容（文字、图片、域代码）
- 页脚内容（页码、文字）
- 首页不同、奇偶页不同等设置

### 7. ContentPhase — 内容阶段

处理所有内容块（content blocks），这是最复杂的阶段：

- 按顺序遍历 `content` 配置中的每个内容块
- 根据内容块的 `type` 字段分发到对应的 Builder
- 支持段落、表格、图片、列表、公式、目录、脚注、尾注、超链接、文本框、批注等多种类型

### 8. FootnoteFinalizationPhase — 脚注/尾注收尾阶段

在所有内容块生成完毕后，处理脚注和尾注的最终写入：

- 将所有脚注写入 footnotes.xml 文档部件
- 将所有尾注写入 endnotes.xml 文档部件
- 确保脚注/尾注 ID 的一致性

---

## BuildContext

`BuildContext` 是构建过程中所有阶段和构建器共享的状态对象。它在 Pipeline 初始化时创建，贯穿整个构建过程。

| 属性 | 类型 | 说明 |
|------|------|------|
| `document` | `AutoDocDocument` | python-docx Document 的包装对象，提供扩展方法 |
| `config` | `DocumentConfig` | 经过 Pydantic 校验的完整配置对象 |
| `numbering_tracker` | `NumberingTracker` | 列表编号追踪器，管理多级列表的编号状态 |
| `style_registry` | `StyleRegistry` | 已创建样式的注册表，防止重复创建，支持样式查找 |
| `image_cache` | `ImageCache` | 图片缓存，避免同一图片重复加载和嵌入 |

`BuildContext` 确保各构建器之间能够协调工作。例如，`ListBuilder` 通过 `numbering_tracker` 追踪当前的列表编号状态，`ParagraphBuilder` 通过 `style_registry` 查找已创建的样式。

---

## Builders 列表

autoDoc 包含 **19 个构建器**和 **1 个分发器**，每个构建器负责文档的一个具体方面：

### StyleBuilder — 样式构建器

负责创建和修改文档样式：

- 字体属性（字体名称、大小、颜色、加粗、斜体等）
- 段落格式（对齐、缩进、行距、段前段后间距）
- 样式继承（`based_on` 基于已有样式派生）
- 中文/西文字体分别设置

### SectionBuilder — 页面设置构建器

控制页面级别的设置：

- 页面大小和方向
- 分栏布局
- 页面边框（通过 XML 层实现）

### ParagraphBuilder — 段落构建器

创建和格式化段落：

- 段落文本内容
- 应用段落样式
- 段落级格式覆盖（覆盖样式中的默认值）
- 管理段落中的多个 Run

### RunBuilder — 字符构建器

处理字符级别的格式：

- 字体格式（加粗、斜体、下划线、删除线）
- 字体颜色和高亮色
- 上标/下标
- 字符间距和文字效果

### TableBuilder — 表格构建器

创建和格式化表格：

- 表格创建（行数、列数）
- 单元格合并（水平合并、垂直合并）
- 表格边框样式
- 单元格底纹/背景色
- 列宽设置

### ListBuilder — 列表构建器

管理列表和编号：

- 列表编号定义
- 多级列表（最多 9 级）
- 有序列表和无序列表
- 自定义编号格式

### ImageBuilder — 图片构建器

插入图片，支持两种模式：

- **内联图片**：通过 python-docx 原生 API 插入，随文字流排列
- **浮动图片**：通过 XML 层直接生成 DrawingML，支持绝对定位、文字环绕

### HeaderFooterBuilder — 页眉页脚构建器

设置页眉和页脚：

- 页眉/页脚文字内容
- 页码插入（域代码）
- 首页不同设置
- 奇偶页不同设置

### TocBuilder — 目录构建器

生成文档目录：

- 通过域代码（TOC field code）插入目录
- 支持指定目录级别范围
- 目录样式自定义

### CoverBuilder — 封面构建器

处理封面页的各种元素：

- 标题和副标题
- 作者、日期、机构等信息
- 封面布局和样式

### FormulaBuilder — 公式构建器

将 LaTeX 公式转换为 Word 公式：

- LaTeX 语法解析
- LaTeX → MathML 转换
- MathML → OMML (Office Math Markup Language) 转换（通过 XSLT）
- 行内公式和独立公式

### CaptionBuilder — 题注构建器

处理图表题注：

- 自动编号（图 1、表 1 等）
- 题注前缀自定义
- SEQ 域代码生成

### BreakBuilder — 分隔符构建器

插入各种分隔符：

- 换行符（line break）
- 换页符（page break）
- 分栏符（column break）

### FootnoteBuilder — 脚注构建器

处理脚注和尾注：

- 在正文中插入脚注/尾注引用标记
- 生成对应的脚注/尾注内容条目
- 自动分配唯一 ID

### HyperlinkBuilder — 超链接构建器

创建文档内的超链接：

- 外部超链接（URL）
- 内部超链接（书签跳转）
- 超链接样式和字体定制

### TextBoxBuilder — 文本框构建器

创建浮动文本框：

- DrawingML wordprocessingShape 文本框
- 位置、尺寸、边框、背景色
- 文本内容和字体设置

### CommentBuilder — 批注构建器

在文档中添加批注/审阅标注：

- 批注范围标记（commentRangeStart / commentRangeEnd）
- 批注引用标记
- 批注内容（作者、日期、文本）

### BackgroundBuilder — 背景构建器

设置文档页面背景：

- 页面背景色
- 水印文字（通过 VML 或 background XML）

### ContentDispatcher — 内容分发器

核心分发器，不直接生成内容，而是根据内容块的 `type` 字段将其路由到对应的 Builder：

- 解析内容块的类型标识
- 查找并调用对应的 Builder
- 处理未知类型的错误报告

---

## XML 层

python-docx 提供了便捷的 API，但某些 Word 高级功能需要直接操作底层的 OOXML (Office Open XML) 文档。autoDoc 通过 XML 层使用 `lxml` 库直接构造和操作 XML 元素，扩展了 python-docx 的能力。

### drawing.py / image_xml.py — DrawingML 浮动图片

实现浮动图片功能，生成 `wp:anchor` 元素：

- 绝对定位（相对于页面、段落、字符）
- 文字环绕方式（四周型、紧密型、穿越型、上下型等）
- 图片大小和偏移量
- 图片效果（阴影、反射等）

### math_xml.py — OMML 公式

将 LaTeX 公式转换为 Word 原生公式格式：

- LaTeX → MathML 转换
- MathML → OMML 转换（通过 XSLT 样式表）
- 生成 `m:oMath` 和 `m:oMathPara` 元素

### border_xml.py — 边框

处理多种级别的边框样式：

- 段落边框
- 表格边框
- 单元格边框
- 页面边框
- 支持多种边框样式（单线、双线、虚线、点线等）

### numbering_xml.py — 列表编号定义

管理 Word 文档的编号定义部分（numbering.xml）：

- `abstractNum` 抽象编号定义
- `num` 编号实例
- 多级列表格式定义
- 编号重启和继续

### field_xml.py — 域代码

生成 Word 域代码：

- `TOC` — 目录
- `PAGE` — 当前页码
- `SEQ` — 序列编号（用于题注）
- `STYLEREF` — 样式引用

### caption_xml.py — 题注自动编号

生成题注相关的 XML 结构：

- SEQ 域代码用于自动编号
- 题注段落格式
- 交叉引用支持

### text_effects_xml.py — 文字效果

实现高级文字效果：

- 阴影效果
- 轮廓效果
- 浮凸效果
- 阳刻效果
- 字符间距调整

### watermark_xml.py — 水印

在文档中添加水印：

- 文字水印
- 图片水印
- 水印旋转角度和透明度

### footnote_xml.py — 脚注/尾注

生成脚注和尾注的 XML 结构：

- `build_footnote` / `build_endnote` — 脚注/尾注内容元素
- `build_footnote_reference` / `build_endnote_reference` — 正文中的引用标记
- 支持自定义脚注/尾注样式

### bookmark_xml.py — 书签

生成书签和交叉引用的 XML 结构：

- `build_bookmark_start` / `build_bookmark_end` — 书签锚点
- `build_cross_reference` — 基于 REF 域代码的交叉引用

### hyperlink_xml.py — 超链接

生成超链接 XML 元素：

- `build_hyperlink_external` — 外部 URL 超链接（通过 relationship ID）
- `build_hyperlink_bookmark` — 内部书签超链接（通过 anchor 属性）

### textbox_xml.py — 文本框

生成浮动文本框的 DrawingML XML：

- `build_textbox` — 包含 wp:anchor、wps:wsp wordprocessingShape
- 支持位置、尺寸、边框、底纹、字号设置

### comment_xml.py — 批注

生成批注/审阅标注的 XML 结构：

- `build_comment` — 批注内容元素（含作者、日期）
- `build_comment_range_start` / `build_comment_range_end` — 批注范围标记
- `build_comment_reference` — 批注引用标记

### background_xml.py — 页面背景

生成页面背景色 XML 元素：

- `build_page_background` — w:background 元素，添加到 w:document 根元素

---

## 双模式实现

autoDoc 提供两种文档生成模式，适用于不同的使用场景：

### Mode 1: generate — 配置生成模式

从 YAML 配置文件完整生成文档：

```
YAML 配置文件 → Pydantic 模型校验 → Pipeline 构建 → save .docx
```

**流程说明：**

1. 读取并解析 YAML 配置文件
2. 通过 Pydantic 模型进行数据校验和类型转换
3. 创建 BuildContext，初始化空白文档
4. Pipeline 按顺序执行 8 个构建阶段
5. 保存生成的 `.docx` 文件

**适用场景：** 需要完全通过配置定义文档结构和内容的场景，如批量生成标准化文档。

### Mode 2: render — 模板渲染模式

基于已有的 `.docx` 模板文件，使用 Jinja2 模板引擎渲染数据：

```
.docx 模板文件 → docxtpl 加载 → Jinja2 渲染上下文数据 → save .docx
```

**流程说明：**

1. 使用 `docxtpl` (python-docx-template) 库加载 `.docx` 模板
2. 读取上下文数据（YAML 或 JSON 格式）
3. Jinja2 引擎替换模板中的变量标签
4. 保存渲染后的 `.docx` 文件

**适用场景：** 已有格式复杂的 Word 模板，只需要填充数据的场景，如合同、报告等。

---

## 总结

autoDoc 引擎通过清晰的分层架构和管线设计，将文档生成过程分解为多个独立的构建阶段和构建器。XML 层弥补了 python-docx 在高级功能上的不足，而双模式设计则为不同使用场景提供了灵活的选择。
