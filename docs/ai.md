# AI 智能生成

通过自然语言描述文档规范，AI 自动生成符合 autoDoc schema 的 YAML 配置。

---

## 工作原理

autoDoc 的 AI 功能**不是让大模型自由输出 YAML 文本**，而是通过 OpenAI Function Calling 机制约束输出：

```
用户自然语言描述
    ↓
Multi-stage Pipeline（4 阶段 API 调用）
    ↓
LLM 调用结构化 Tools（set_page, add_style, add_heading...）
    ↓
ConfigBuilder 按 tool calls 拼装 DocumentConfig
    ↓
Pydantic 校验 → 输出合法 YAML
```

每个 Tool 的参数直接从 Pydantic model 的 JSON Schema 导出，**完整保留原始 schema，不做简化**，无论模型能力如何，输出格式都是合法的。

### 多阶段管线 (Multi-stage Pipeline)

为了在保留完整 schema 的同时控制单次 API 调用的 token 数量，AI 功能采用 **4 阶段管线**，每个阶段只发送该阶段相关的 Tools：

| 阶段 | 名称 | 包含的 Tools | 结束信号 |
|------|------|-------------|---------|
| 1 | **setup** | set_page, add_style, set_properties, set_background, set_toc | `setup_done` |
| 2 | **structure** | set_header, set_footer, set_cover | `structure_done` |
| 3 | **content** | add_paragraph, add_heading, add_table, add_image, add_formula, add_list, add_break, add_section, add_footnote, add_endnote, add_hyperlink, add_textbox, add_comment, add_toc_insert | `content_done` |
| 4 | **control** | report_limitation, finish | — |

每个阶段末尾，LLM 调用 `*_done` 信号工具（如 `setup_done`）表示当前阶段完成，客户端随即切换到下一阶段的 Tools 集合。

### 诚实原则

**AI 不会欺骗用户。** 如果用户要求的功能超出 autoDoc 当前能力：

- AI 会调用 `report_limitation` 工具如实报告
- 输出结果明确标注 ✅ 已完成 和 ⚠️ 未能实现
- 给出未实现的原因和手动处理建议
- **绝不会**用近似功能冒充、修改已有模板文件、或编写未经验证的插件代码

---

## 安装

AI 功能依赖 `openai` 包（可选安装）：

```bash
uv add openai
# 或
uv sync --extra ai
```

## 配置 API

### 方式一：命令行配置（推荐）

```bash
autodoc ai-config --set-base-url https://api.openai.com/v1
autodoc ai-config --set-api-key sk-your-key-here
autodoc ai-config --set-model gpt-4o

# 查看当前配置
autodoc ai-config --show
```

配置保存在 `~/.autodoc/ai.yaml`。

### 方式二：环境变量

```bash
export AUTODOC_AI_BASE_URL="https://api.openai.com/v1"
export AUTODOC_AI_API_KEY="sk-your-key-here"
export AUTODOC_AI_MODEL="gpt-4o"
```

### 方式三：CLI 参数（临时覆盖）

```bash
autodoc ai "..." --base-url https://api.deepseek.com/v1 --api-key sk-xxx --model deepseek-chat
```

**优先级**：CLI 参数 > 环境变量 > 配置文件 > 默认值

### 兼容模型

任何兼容 OpenAI API 规范的模型均可使用，只需配置对应的 `base_url`：

| 服务商 | base_url | 推荐模型 |
|--------|----------|---------|
| OpenAI | `https://api.openai.com/v1` | gpt-4o, gpt-4o-mini |
| DeepSeek | `https://api.deepseek.com/v1` | deepseek-chat |
| 智谱 AI | `https://open.bigmodel.cn/api/paas/v4` | glm-4 |
| 月之暗面 | `https://api.moonshot.cn/v1` | moonshot-v1-8k |
| 本地 Ollama | `http://localhost:11434/v1` | qwen2.5, llama3 |

---

## 使用

### 一次性生成

```bash
# 描述需求，生成 YAML
autodoc ai "A4纵向论文，页眉宋体五号居中写'毕业论文'，正文仿宋四号首行缩进两字符，行距固定值28磅，一级标题黑体三号居中，二级标题黑体四号，需要目录和封面"

# 保存到文件
autodoc ai "英文项目提案，Letter纸，Calibri 11pt正文，Georgia 18pt标题，需要封面和目录" -o proposal.yaml

# 生成 YAML 并直接输出 .docx
autodoc ai "采购合同模板，含签署页" -o contract.yaml --generate contract.docx
```

### 增量修改（多轮）

```bash
# 先生成基础模板
autodoc ai "A4公文模板" -o doc.yaml

# 在已有 YAML 上修改
autodoc ai "把页眉改成红色仿宋三号，加粗，加下划线" --input doc.yaml -o doc.yaml
autodoc ai "给表格加题注，图片题注用五号宋体居中" --input doc.yaml -o doc.yaml
autodoc ai "正文行距改成固定值28磅" --input doc.yaml -o doc.yaml
```

### 输出示例

```
🤖 Using model: gpt-4o
   Generating from: "A4论文，黑体三号一级标题居中，宋体小四正文..."

📄 Config saved: paper.yaml

✅ 已完成配置：
   页面: A4 portrait | 样式: 4 个 (一级标题, 二级标题, 正文, 关键词) | 内容: 3个heading, 5个paragraph | 页眉: 已配置 | 目录: 已配置

⚠️  未能实现的需求（1 项）：
   1. 页码使用罗马数字
      原因：autoDoc 暂不支持自定义页码格式（如罗马数字），当前仅支持阿拉伯数字页码
      建议：请在生成的文档中手动修改页码格式：右键页码 → 设置页码格式 → 编号格式选择 i, ii, iii
```

---

## Tool 列表

AI 可调用以下 Tools 构建文档配置（按阶段分组）：

### Stage 1: setup — 页面、样式与全局
| Tool | 说明 |
|------|------|
| `set_page` | 纸张大小、方向、页边距、分栏、页面边框、页码格式 |
| `add_style` | 添加/修改样式（名称、字体、段落格式） |
| `set_properties` | 文档属性（标题、作者、关键词、公司、分类等） |
| `set_background` | 页面背景色、水印文字（字体、颜色、旋转角度） |
| `set_toc` | 目录标题、深度、超链接、图表目录 |
| `setup_done` | 信号：页面和样式设置完成 |

### Stage 2: structure — 页眉页脚、封面
| Tool | 说明 |
|------|------|
| `set_header` | 页眉内容、边框线、首页/奇偶页不同 |
| `set_footer` | 页脚内容、页码 |
| `set_cover` | 封面元素（文字/图片/间距/分隔线/字段表格） |
| `structure_done` | 信号：结构设置完成 |

### Stage 3: content — 内容块
| Tool | 说明 |
|------|------|
| `add_paragraph` | 段落（文本、样式、行内格式 runs） |
| `add_heading` | 标题（级别 1-9） |
| `add_table` | 表格（行列、边框、合并、底纹、题注） |
| `add_image` | 图片（尺寸、浮动、环绕、题注） |
| `add_formula` | LaTeX 公式（行内/独立、编号） |
| `add_list` | 列表（编号/符号、多级、续行） |
| `add_break` | 换行/换页/分栏符 |
| `add_section` | 分节符（新页/连续/奇偶页） |
| `add_footnote` | 脚注（文本、样式） |
| `add_endnote` | 尾注（文本、样式） |
| `add_hyperlink` | 超链接（外部 URL 或内部书签） |
| `add_textbox` | 浮动文本框（尺寸、位置、边框、底纹） |
| `add_comment` | 批注（作者、日期、批注内容） |
| `add_toc_insert` | 插入目录位置 |
| `content_done` | 信号：内容生成完成 |

### Stage 4: control — 反馈与完成
| Tool | 说明 |
|------|------|
| `report_limitation` | 报告无法实现的需求（功能名、原因、建议） |
| `finish` | 完成生成 |

---

## 预设参数

| 参数 | 默认值 | 说明 |
|------|--------|------|
| temperature | 0.15 | 低温保证结构化输出稳定 |
| max_tokens | 4096 | 足够生成复杂配置 |
| timeout | 120s | API 超时 |

这些参数已预设为最佳值，一般无需修改。
