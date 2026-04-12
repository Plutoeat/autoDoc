# autoDoc

YAML 驱动的 Word 文档生成框架。通过 YAML 配置文件定义文档结构、样式和内容，自动生成格式化的 `.docx` 文件。

## 功能特性

- **双模式**：YAML 配置生成文档 / Jinja2 模板渲染文档
- **完整格式控制**：字符级（字体/加粗/斜体/下划线/删除线/上下标/颜色/字符间距/文字效果）、段落级（对齐/缩进/行距/边框/底纹/制表位）
- **表格**：合并单元格、边框、底纹、文字方向、跨页重复标题行
- **图片**：内联插入、浮动环绕（四周/紧密/穿越/上下/衬于文字下方）、定位、透明度、裁剪、旋转
- **公式**：LaTeX → OMML（Word 原生公式格式）
- **列表**：编号/项目符号/多级列表、自定义编号格式、编号重启
- **题注与编号**：图/表/公式自动编号、章节前缀、交叉引用
- **脚注/尾注**：正文中插入脚注和尾注引用，自动编号
- **超链接**：外部 URL 和内部书签链接
- **文本框**：浮动文本框（位置、尺寸、边框、底纹）
- **批注**：文档审阅批注（作者、日期、内容）
- **书签/交叉引用**：Run 级别书签锚点和交叉引用
- **文档属性**：标题、作者、关键词、公司、分类、描述
- **页面背景/水印**：页面背景色和水印文字
- **页码格式**：支持阿拉伯数字、罗马数字、字母等页码格式，支持起始页码
- **页眉页脚**：自定义内容、页码、首页/奇偶页不同、页眉线
- **封面页**：logo、标题、信息字段表格、分隔线
- **目录**：自动生成 TOC 域代码，支持图表目录
- **插件系统**：entry_points 发现机制，可扩展模板和后处理器
- **CLI**：基于 click 的命令行工具
- **AI 智能生成**：自然语言描述 → 多阶段 Function Calling 管线 → 合法 YAML（支持 OpenAI 兼容 API）

## 安装

```bash
# 克隆项目
git clone git@github.com:Plutoeat/autoDoc.git
cd autoDoc

# 安装依赖（使用 uv）
uv sync
```

## 快速开始

### 从内置模板生成

```bash
# 生成论文模板
uv run autodoc init paper --type 论文
uv run autodoc generate paper.yaml -o paper.docx

# 生成报告模板
uv run autodoc init report --type 报告
uv run autodoc generate report.yaml -o report.docx
```

### 从 YAML 配置生成

```bash
# 校验配置
uv run autodoc validate config.yaml

# 生成文档
uv run autodoc generate config.yaml -o output.docx
```

### Jinja2 模板渲染

```bash
# 用上下文数据渲染 .docx 模板
uv run autodoc render template.docx context.yaml -o output.docx
```

## YAML 配置示例

```yaml
version: "1.0"
document:
  type: "custom"
  page:
    size: "A4"
    orientation: "portrait"
    margins: { top: 2.54, bottom: 2.54, left: 3.18, right: 3.18 }

  styles:
    - name: "标题"
      method: "add"
      base_style: "Heading 1"
      font: { cn: "黑体", size: "二号", bold: true }
      paragraph: { alignment: "居中", space_after: 12 }

    - name: "Normal"
      method: "modify"
      font: { cn: "宋体", en: "Times New Roman", size: "小四" }
      paragraph: { first_line_indent: "2chars", line_spacing_rule: "1.5 倍行距" }

  content:
    - type: "heading"
      text: "文档标题"
      level: 1
      style: "标题"

    - type: "paragraph"
      text: "正文内容，支持完整的格式控制。"
      style: "Normal"

    - type: "list"
      list_type: "number"
      items:
        - { text: "第一项", level: 0 }
        - { text: "第二项", level: 0 }

    - type: "table"
      rows: 2
      cols: 3
      col_widths: [3.0, 5.0, 3.0]
      borders:
        all: { style: "single", width: 0.5, color: "000000" }
```

## 示例模板

`templates/` 目录包含 9 个预设模板（中英文），`examples/` 目录包含对应的生成效果文件：

| 模板 | 配置文件 | 语言 | 演示功能 |
|------|---------|------|---------|
| 学术论文 | `templates/paper_config.yaml` | 中文 | 封面、页眉页脚、目录、公式、图表题注、多级标题 |
| 商务邮件 | `templates/email_config.yaml` | 中文 | 表格布局、混合格式 runs、列表 |
| 政府公文 | `templates/official_config.yaml` | 中文 | 红头文件、编号列表、段落底纹 |
| 邀请函 | `templates/invitation_config.yaml` | 中文 | 页面边框、装饰性字体、议程表格 |
| 通知公告 | `templates/notice_config.yaml` | 中文 | 多级列表、备注样式、附件列表 |
| 采购合同 | `templates/contract_config.yaml` | 中文 | 签署页表格、Jinja2 变量、多级项目符号 |
| 法律文书 | `templates/legal_config.yaml` | 中文 | 法条引用样式、证据表格、落款格式 |
| Project Proposal | `templates/proposal_config.yaml` | English | Cover page, TOC, highlight boxes, risk tables, budget |
| Resume / CV | `templates/resume_config.yaml` | English | Compact layout, skill tables, bullet achievements |

## CLI 命令

```bash
uv run autodoc --help              # 查看帮助
uv run autodoc generate CONFIG -o OUTPUT   # 从 YAML 生成文档
uv run autodoc render TEMPLATE CONTEXT -o OUTPUT  # Jinja2 模板渲染
uv run autodoc validate CONFIG     # 校验 YAML 配置
uv run autodoc init NAME [--type TYPE]     # 创建配置骨架
uv run autodoc ai "描述" -o CONFIG         # AI 自然语言生成配置
uv run autodoc ai-config --show            # 管理 AI 配置
```

### AI 智能生成（可选）

```bash
# 安装 AI 依赖
uv add openai

# 配置 API（支持任何 OpenAI 兼容 API）
uv run autodoc ai-config --set-api-key sk-xxx --set-model gpt-4o

# 自然语言生成配置
uv run autodoc ai "A4论文，黑体三号一级标题居中，宋体小四正文首行缩进" -o paper.yaml

# 在已有配置上增量修改
uv run autodoc ai "把页眉改成红色仿宋" --input paper.yaml -o paper.yaml

# 生成配置并直接输出 docx
uv run autodoc ai "英文简历" -o resume.yaml --generate resume.docx
```

AI 通过多阶段 Function Calling 管线（setup -> structure -> content -> control）约束输出，完整保留每个工具的 JSON Schema，保证生成的 YAML 始终合法。无法实现的需求会如实报告。详见 [AI 文档](docs/ai.md)。

## 文档

详细文档位于 `docs/` 目录：

| 文档 | 说明 |
|------|------|
| [快速入门](docs/getting-started.md) | 安装、CLI 命令、第一个文档 |
| [YAML 配置参考](docs/yaml-schema.md) | 完整的配置字段、类型、默认值 |
| [值映射参考](docs/value-mappings.md) | 字号、对齐、行距、下划线、颜色的中英文映射表 |
| [引擎架构](docs/engine.md) | 构建管线、Builders、XML 层 |
| [Jinja2 模板引擎](docs/template-engine.md) | Mode 2 渲染、语法、过滤器、模板继承 |
| [插件开发指南](docs/plugins.md) | 自定义模板插件、后处理器、注册方式 |
| [AI 智能生成](docs/ai.md) | 自然语言生成配置、Function Calling、兼容模型 |

## 项目结构

```
src/autodoc/
├── cli/          # click CLI 命令
├── schema/       # Pydantic v2 配置模型 + YAML 校验
├── units/        # 单位转换（中文字号、对齐、行距、颜色等）
├── core/         # DocumentEngine 引擎 + Pipeline
├── builders/     # 14 个文档元素构建器
├── xml/          # OOXML 直接操作（DrawingML、OMML、域代码等）
├── template/     # Jinja2 模板引擎（docxtpl）
├── plugins/      # 插件系统 + 内置模板
└── resources/    # XSLT 样式表等资源
```

## 技术栈

- **python-docx** — Word 文档操作
- **lxml** — 直接 OOXML XML 操作（浮动图片、公式、域代码等）
- **docxtpl** — Jinja2 模板渲染
- **latex2mathml** — LaTeX 公式转换
- **Pydantic v2** — YAML 配置校验
- **click** — CLI 框架

## 开发

```bash
# 安装开发依赖
uv sync

# 运行测试
uv run pytest

# 运行特定测试
uv run pytest tests/test_units/
uv run pytest tests/test_integration/ -v
```

## License

见 [LICENSE](LICENSE) 文件。
