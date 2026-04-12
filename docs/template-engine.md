# Jinja2 模板引擎

本文档介绍 autoDoc 的 Mode 2 (render) 模式，即基于 Jinja2 模板引擎的文档渲染功能。

---

## 概述

Mode 2 使用 `docxtpl` (python-docx-template) 库，在 `.docx` 文件中嵌入 Jinja2 标签，然后用上下文数据进行渲染，生成最终文档。

这种方式适合已有格式精美的 Word 模板，只需要动态填充数据的场景。模板保留了 Word 的所有格式和排版，Jinja2 标签在渲染时被替换为实际数据。

---

## 使用方法

通过 `autodoc render` 命令启动模板渲染：

```bash
autodoc render template.docx context.yaml -o output.docx
```

**参数说明：**

| 参数 | 说明 |
|------|------|
| `template.docx` | 包含 Jinja2 标签的 Word 模板文件 |
| `context.yaml` | 上下文数据文件（YAML 或 JSON 格式） |
| `-o output.docx` | 输出文件路径 |

---

## 创建模板

### 步骤

1. **创建基础文档**：用 Microsoft Word 或 autoDoc (Mode 1) 创建一个 `.docx` 文件，设置好所有格式和排版。

2. **插入 Jinja2 变量标签**：在文档中需要动态替换的位置，输入 Jinja2 变量标签，例如 `{{ variable_name }}`。

3. **准备上下文文件**：编写 YAML 或 JSON 格式的上下文文件，定义所有变量的值。

### 注意事项

- 变量标签必须在 Word 中作为**连续的文本**输入。如果标签被 Word 拆分为多个 Run（常见于手动编辑时），渲染可能失败。建议一次性粘贴完整标签。
- 模板中的格式会保留在输出文档中，变量被替换后继承所在位置的格式。

---

## 支持的 Jinja2 语法

### 变量替换

在文档中插入变量值：

```
{{ title }}
{{ author.name }}
{{ items[0].name }}
```

支持点号访问嵌套属性，以及索引访问列表元素。

### 条件语句

根据条件决定是否显示某段内容：

```
{% if show_abstract %}
摘要内容在这里...
{% endif %}
```

也支持 `else` 和 `elif`：

```
{% if status == "approved" %}
已批准
{% elif status == "pending" %}
审批中
{% else %}
未提交
{% endif %}
```

### 循环语句

遍历列表生成重复内容：

```
{% for item in items %}
项目名称：{{ item.name }}
项目状态：{{ item.status }}
{% endfor %}
```

循环也可用于表格行，实现动态表格：

```
| 序号 | 名称 | 状态 |
{% for item in items %}
| {{ loop.index }} | {{ item.name }} | {{ item.status }} |
{% endfor %}
```

### 过滤器

通过管道符 `|` 对变量值进行处理：

```
{{ date | format_date }}
{{ num | chinese_number }}
{{ title | upper_first }}
```

---

## 内置过滤器

autoDoc 提供了以下内置过滤器，扩展了 Jinja2 的默认功能：

| 过滤器 | 用法 | 说明 |
|--------|------|------|
| `format_date` | `{{ date \| format_date }}` | 将日期格式化为默认格式 `%Y年%m月%d日`（如：2026年04月12日） |
| `format_date(fmt)` | `{{ date \| format_date('%Y-%m-%d') }}` | 将日期格式化为自定义格式（如：2026-04-12） |
| `chinese_number` | `{{ 5 \| chinese_number }}` | 将阿拉伯数字转换为中文数字（支持范围：零 ~ 九十九） |
| `upper_first` | `{{ text \| upper_first }}` | 将文本的首字母转换为大写 |

### 过滤器使用示例

```yaml
# 上下文数据
date: "2026-04-12"
chapter_num: 3
project_name: "autoDoc"
```

```
日期：{{ date | format_date }}          → 2026年04月12日
章节：第{{ chapter_num | chinese_number }}章  → 第三章
名称：{{ project_name | upper_first }}   → AutoDoc
```

---

## 上下文文件格式

上下文文件定义了模板中所有变量的值。支持 YAML 和 JSON 两种格式。

### YAML 格式

```yaml
title: "我的文档"
author:
  name: "张三"
  department: "技术部"
date: "2026-04-12"
show_abstract: true
items:
  - name: "项目A"
    status: "进行中"
  - name: "项目B"
    status: "已完成"
  - name: "项目C"
    status: "未开始"
```

### JSON 格式

```json
{
  "title": "我的文档",
  "author": {
    "name": "张三",
    "department": "技术部"
  },
  "date": "2026-04-12",
  "show_abstract": true,
  "items": [
    {"name": "项目A", "status": "进行中"},
    {"name": "项目B", "status": "已完成"},
    {"name": "项目C", "status": "未开始"}
  ]
}
```

### 数据类型支持

| 类型 | YAML 示例 | 模板中使用 |
|------|-----------|-----------|
| 字符串 | `title: "我的文档"` | `{{ title }}` |
| 数字 | `count: 42` | `{{ count }}` |
| 布尔值 | `show_abstract: true` | `{% if show_abstract %}` |
| 列表 | `items: [...]` | `{% for item in items %}` |
| 嵌套对象 | `author: {name: "张三"}` | `{{ author.name }}` |

---

## 模板继承

子配置可以通过 `extends` 键继承基础配置，避免重复定义相同的配置项：

### 基础配置 (base_config.yaml)

```yaml
version: "1.0"
document:
  page:
    size: "A4"
    orientation: "portrait"
    margin:
      top: 2.54
      bottom: 2.54
      left: 3.18
      right: 3.18
  styles:
    - name: "正文"
      font:
        name: "宋体"
        size: 12
```

### 子配置 (my_config.yaml)

```yaml
extends: "base_config.yaml"
document:
  # 覆盖基础配置中的 page 设置
  page:
    orientation: "landscape"
  # 补充新的内容
  content:
    - type: "paragraph"
      text: "这是正文内容"
```

继承规则：

- 子配置中的字段会**覆盖**基础配置中的同名字段
- 基础配置中存在但子配置中未定义的字段会被**保留**
- 支持多级继承（A extends B extends C）

---

## YAML 中的 Jinja2 变量

Mode 1 的 YAML 配置中也可以使用 Jinja2 变量标签。这在创建模板时非常有用：

```yaml
version: "1.0"
document:
  content:
    - type: "paragraph"
      text: "{{ title }}"
      style: "标题"
    - type: "paragraph"
      text: "作者：{{ author.name }}"
    - type: "paragraph"
      text: "日期：{{ date | format_date }}"
```

**重要说明：**

- 使用 `autodoc generate` (Mode 1) 时，Jinja2 变量标签 `{{ ... }}` 会作为**纯文本**原样输出到文档中，不会被替换。
- 要替换这些变量，需要将 Mode 1 生成的 `.docx` 文件作为模板，再通过 `autodoc render` (Mode 2) 进行渲染。
- 这种工作流适合先用 YAML 定义复杂的文档格式和布局（Mode 1），再批量填充数据（Mode 2）。

---

## 完整示例

以下是一个完整的模板渲染示例，演示从模板创建到最终输出的全过程。

### 第一步：创建模板 (template.docx)

使用 Word 创建一个文档，内容如下：

```
                    {{ title }}

项目名称：{{ project_name }}
编写部门：{{ author.department }}
编写人员：{{ author.name }}
日期：{{ date | format_date }}

{% if show_abstract %}
一、摘要
{{ abstract }}
{% endif %}

二、项目列表

{% for item in items %}
{{ loop.index }}. {{ item.name }}
   状态：{{ item.status }}
   负责人：{{ item.owner }}
{% endfor %}

三、总结

本报告共包含 {{ items | length }} 个项目。
```

在 Word 中为标题设置好字体大小、颜色等格式，为表格设置好边框样式等。这些格式会在渲染后保留。

### 第二步：准备上下文数据 (context.yaml)

```yaml
title: "2026年第一季度项目进展报告"
project_name: "autoDoc 文档自动化平台"
author:
  name: "张三"
  department: "技术研发部"
date: "2026-04-12"
show_abstract: true
abstract: "本报告汇总了2026年第一季度各项目的进展情况，包括项目状态、负责人及关键里程碑。"
items:
  - name: "autoDoc 核心引擎优化"
    status: "已完成"
    owner: "李四"
  - name: "插件系统开发"
    status: "进行中"
    owner: "王五"
  - name: "Web 界面设计"
    status: "未开始"
    owner: "赵六"
```

### 第三步：渲染文档

```bash
autodoc render template.docx context.yaml -o 项目进展报告.docx
```

### 输出结果

生成的 `项目进展报告.docx` 文件中，所有 Jinja2 标签都被替换为实际数据：

- `{{ title }}` → 2026年第一季度项目进展报告
- `{{ date | format_date }}` → 2026年04月12日
- `{% if show_abstract %}` 条件为 `true`，摘要部分被保留
- `{% for item in items %}` 循环生成了 3 个项目条目
- `{{ items | length }}` → 3

文档保留了模板中定义的所有 Word 格式和排版。
