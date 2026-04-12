# autoDoc 快速入门

## 安装

```bash
# 克隆仓库
git clone https://github.com/your-org/autoDoc.git
cd autoDoc

# 使用 uv 安装依赖
uv sync
```

要求 Python >= 3.13。

---

## 第一个文档

### 1. 创建配置文件

使用 `autodoc init` 命令快速创建一个 YAML 配置文件：

```bash
uv run autodoc init myconfig
```

这将在当前目录生成 `myconfig.yaml`，内含基础的 A4 页面设置、Normal 样式和一个示例段落。

你也可以基于内置模板创建配置：

```bash
uv run autodoc init myconfig --type 论文
```

### 2. 生成文档

```bash
uv run autodoc generate myconfig.yaml -o myconfig.docx
```

输出文件 `myconfig.docx` 即为生成的 Word 文档。

### 3. 验证配置（可选）

在生成前可以先验证 YAML 配置是否合法：

```bash
uv run autodoc validate myconfig.yaml
```

---

## CLI 命令总览

autoDoc 提供四个核心命令，均通过 `autodoc` 或 `python -m autodoc` 调用。

### `generate` — 从 YAML 生成 Word 文档

```
autodoc generate CONFIG_PATH [OPTIONS]
```

| 参数/选项 | 说明 |
|-----------|------|
| `CONFIG_PATH` | **必填**。YAML 配置文件路径 |
| `-o, --output PATH` | 输出文件路径。默认值：`<config文件名>.docx` |
| `-t, --template NAME` | 使用内置模板名称（如 `论文`）。指定时将忽略 CONFIG_PATH 中的内容，使用模板默认配置 |

示例：

```bash
uv run autodoc generate config.yaml -o output.docx
uv run autodoc generate config.yaml -t 论文 -o paper.docx
```

### `render` — Jinja2 模板渲染

```
autodoc render TEMPLATE_PATH CONTEXT_PATH [OPTIONS]
```

| 参数/选项 | 说明 |
|-----------|------|
| `TEMPLATE_PATH` | **必填**。包含 Jinja2 标签的 `.docx` 模板文件路径 |
| `CONTEXT_PATH` | **必填**。YAML 或 JSON 格式的上下文变量文件路径 |
| `-o, --output PATH` | 输出文件路径。默认值：`<template文件名>_rendered.docx` |

示例：

```bash
uv run autodoc render template.docx context.yaml -o rendered.docx
```

### `validate` — 校验 YAML 配置

```
autodoc validate CONFIG_PATH
```

| 参数/选项 | 说明 |
|-----------|------|
| `CONFIG_PATH` | **必填**。待验证的 YAML 配置文件路径 |

校验通过输出 `Schema validation: PASSED`，并列出可能的 warnings。校验失败输出错误信息并以非零状态码退出。

示例：

```bash
uv run autodoc validate config.yaml
```

### `init` — 创建配置文件

```
autodoc init [NAME] [OPTIONS]
```

| 参数/选项 | 说明 |
|-----------|------|
| `NAME` | 配置文件名称（不含扩展名）。默认值：`config` |
| `--type TYPE` | 基于内置模板类型创建配置（如 `论文`）。未指定则生成默认空白配置 |
| `-o, --output-dir DIR` | 输出目录。默认值：当前目录 `.` |

如果目标文件已存在，会提示确认是否覆盖。

示例：

```bash
uv run autodoc init myconfig --type 论文 -o ./configs
```

---

## 两种模式说明

autoDoc 支持两种文档生成模式：

### Mode 1：YAML → docx（配置驱动）

通过编写 YAML 配置文件，声明式地定义文档的页面设置、样式、内容块（段落、标题、表格、图片、公式、列表等）、页眉页脚、封面、目录等。使用 `autodoc generate` 命令生成 `.docx` 文件。

适用场景：
- 需要完全通过配置控制文档格式
- 批量生成结构化文档（论文、合同、公文等）
- 不需要预先设计 Word 模板

```bash
uv run autodoc generate config.yaml -o output.docx
```

### Mode 2：Jinja2 模板渲染

在已有的 `.docx` 文件中嵌入 Jinja2 模板标签（如 `{{ title }}`、`{% for item in items %}`），然后通过 YAML/JSON 上下文数据文件填充变量，生成最终文档。使用 `autodoc render` 命令。

适用场景：
- 已有设计好的 Word 模板
- 需要动态填充数据（报告、邮件、通知等）
- 熟悉 Jinja2 模板语法

```bash
uv run autodoc render template.docx data.yaml -o output.docx
```

---

## 从预设模板开始

`templates/` 目录下提供了 9 个预设 YAML 配置模板，覆盖常见文档类型。可以直接使用或作为自定义配置的起点。

| 模板文件 | 类型 | 说明 |
|----------|------|------|
| `paper_config.yaml` | 论文 (paper) | 学术论文模板，含封面、摘要、目录、章节标题、参考文献等标准学术格式 |
| `email_config.yaml` | 邮件 (email) | 电子邮件/信函模板，包含收件人、主题、正文、落款等邮件标准结构 |
| `official_config.yaml` | 公文 (official) | 政府/机关公文模板，符合国标公文格式规范，含红头、文号、签发等 |
| `invitation_config.yaml` | 邀请函 (invitation) | 活动邀请函模板，包含活动信息、时间地点、RSVP 等元素 |
| `notice_config.yaml` | 通知 (notice) | 通知/公告模板，适用于企业内部或外部通知发布 |
| `contract_config.yaml` | 合同 (contract) | 合同/协议模板，包含甲乙方信息、条款、签章等法律文书结构 |
| `legal_config.yaml` | 法律文书 (legal) | 法律文书模板，适用于起诉书、判决书、法律意见书等 |
| `proposal_config.yaml` | 提案/方案 (proposal) | 项目提案或方案书模板，含背景、目标、实施计划、预算等 |
| `resume_config.yaml` | 简历 (resume) | 个人简历模板，包含基本信息、教育背景、工作经历、技能等 |

使用预设模板创建配置文件：

```bash
# 以论文模板为起点创建配置
uv run autodoc init my_paper --type 论文

# 直接使用模板生成文档
uv run autodoc generate templates/paper_config.yaml -o paper.docx
```

---

## `python -m autodoc` 用法

autoDoc 支持以 Python 模块方式运行，功能与 `autodoc` CLI 完全一致：

```bash
# 等价于 autodoc --help
python -m autodoc --help

# 等价于 autodoc generate
python -m autodoc generate config.yaml -o output.docx

# 等价于 autodoc render
python -m autodoc render template.docx context.yaml -o output.docx

# 等价于 autodoc validate
python -m autodoc validate config.yaml

# 等价于 autodoc init
python -m autodoc init myconfig --type 论文
```

在使用 `uv` 管理环境时，推荐通过 `uv run` 调用：

```bash
uv run python -m autodoc --help
```

也可以在代码中直接导入使用：

```python
from autodoc.core.engine import DocumentEngine

engine = DocumentEngine()
engine.generate("config.yaml", "output.docx")
```
