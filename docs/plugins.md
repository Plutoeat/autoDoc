# 插件开发指南

本文档介绍如何为 autoDoc 开发自定义插件，包括插件类型、开发方法、注册方式以及内置插件参考。

---

## 插件类型

autoDoc 支持两种类型的插件：

| 插件类型 | 基类 | 用途 |
|----------|------|------|
| **TemplatePlugin** | `TemplatePlugin` | 预设文档模板，提供预定义的 YAML 配置 |
| **PostProcessorPlugin** | `PostProcessorPlugin` | 文档后处理器，对生成的文档进行二次加工 |

---

## TemplatePlugin 开发

TemplatePlugin 用于创建预设的文档模板。用户可以通过模板名称快速生成特定类型的文档，无需手动编写完整的 YAML 配置。

### 基本结构

```python
from autodoc.plugins.base import TemplatePlugin


class MyTemplatePlugin(TemplatePlugin):
    @property
    def name(self) -> str:
        return "我的模板"

    @property
    def description(self) -> str:
        return "自定义模板描述"

    def default_config_yaml(self) -> str:
        return '''
version: "1.0"
document:
  type: "my_template"
  page:
    size: "A4"
    orientation: "portrait"
    margin:
      top: 2.54
      bottom: 2.54
      left: 3.18
      right: 3.18
  styles:
    - name: "标题"
      font:
        name: "黑体"
        size: 22
        bold: true
      paragraph:
        alignment: "center"
        space_before: 0
        space_after: 12
    - name: "正文"
      font:
        name: "宋体"
        size: 12
      paragraph:
        line_spacing: 1.5
        first_line_indent: 2
  content:
    - type: "paragraph"
      text: "{{ title }}"
      style: "标题"
    - type: "paragraph"
      text: "{{ body }}"
      style: "正文"
'''
```

### 属性说明

| 属性/方法 | 返回类型 | 说明 |
|-----------|---------|------|
| `name` | `str` | 模板名称，用户通过此名称引用模板 |
| `description` | `str` | 模板描述，在模板列表中展示 |
| `default_config_yaml()` | `str` | 返回完整的 YAML 配置字符串，定义模板的默认配置 |

### 开发建议

- `name` 应简洁明了，建议使用中文名称便于用户理解
- `default_config_yaml()` 返回的 YAML 必须是合法的 autoDoc 配置
- 可以在配置中使用 Jinja2 变量标签（如 `{{ title }}`），后续通过 Mode 2 渲染填充数据
- 建议在 `styles` 中定义完整的样式集合，确保模板开箱即用

---

## PostProcessorPlugin 开发

PostProcessorPlugin 用于对已生成的 `.docx` 文件进行后处理操作，例如添加水印、转换格式、压缩图片等。

### 基本结构

```python
from autodoc.plugins.base import PostProcessorPlugin


class MyPostProcessor(PostProcessorPlugin):
    @property
    def name(self) -> str:
        return "my_processor"

    def process(self, file_path: str, **kwargs) -> str:
        """
        处理文件。

        Args:
            file_path: 输入文件的路径
            **kwargs: 额外的参数

        Returns:
            处理后的输出文件路径
        """
        # 在这里实现后处理逻辑
        # 可以就地修改文件，也可以生成新文件

        # 示例：打开文档并添加处理
        from docx import Document
        doc = Document(file_path)
        # ... 执行处理操作 ...
        doc.save(file_path)

        return file_path
```

### 方法说明

| 属性/方法 | 参数 | 返回类型 | 说明 |
|-----------|------|---------|------|
| `name` | 无 | `str` | 处理器名称，用于标识和调用 |
| `process()` | `file_path: str, **kwargs` | `str` | 执行后处理逻辑，返回输出文件路径 |

### 开发建议

- `process()` 方法应当返回输出文件的路径，如果就地修改则返回原路径
- 通过 `**kwargs` 接收额外的配置参数，保持接口灵活性
- 注意异常处理，确保处理失败时给出有意义的错误信息
- 如果生成新文件，建议遵循命名约定（如在原文件名基础上添加后缀）

---

## 注册插件

插件通过 Python 的 `entry_points` 机制注册到 autoDoc 中。在插件包的 `pyproject.toml` 中声明入口点：

### 注册 TemplatePlugin

```toml
[project.entry-points."autodoc.templates"]
my_template = "my_package.plugins:MyTemplatePlugin"
```

### 注册 PostProcessorPlugin

```toml
[project.entry-points."autodoc.postprocessors"]
my_processor = "my_package.plugins:MyPostProcessor"
```

### 完整的 pyproject.toml 示例

```toml
[project]
name = "autodoc-my-plugins"
version = "0.1.0"
description = "My custom autoDoc plugins"
dependencies = ["autodoc"]

[project.entry-points."autodoc.templates"]
my_template = "autodoc_my_plugins.templates:MyTemplatePlugin"

[project.entry-points."autodoc.postprocessors"]
my_processor = "autodoc_my_plugins.processors:MyPostProcessor"
```

### 注册后使用

安装插件包后，autoDoc 会自动发现并加载注册的插件：

```bash
# 安装插件包
pip install autodoc-my-plugins

# 列出所有可用模板（包括插件提供的）
autodoc templates list

# 使用插件模板
autodoc generate --template my_template -o output.docx
```

---

## 内置插件

autoDoc 自带以下内置插件：

### 论文 (PaperTemplatePlugin)

预设的学术论文模板：

- A4 页面，标准学术论文页边距
- 预定义样式：论文标题、摘要、章节标题、正文、参考文献
- 包含封面、摘要、目录、章节结构

### 报告 (ReportTemplatePlugin)

预设的报告文档模板：

- A4 页面，标准报告页边距
- 预定义样式：报告标题、各级标题、正文、表格
- 包含封面、目录、章节结构、页眉页脚

### 水印 (WatermarkPlugin)

后处理器插件，为文档添加水印：

- 支持文字水印和图片水印
- 可配置水印文字内容、字体、颜色
- 可配置旋转角度和透明度

---

## PluginRegistry API

`PluginRegistry` 是插件管理的核心类，负责发现、注册和检索插件。

### 基本用法

```python
from autodoc.plugins import PluginRegistry

# 创建注册表实例
registry = PluginRegistry()

# 自动发现所有通过 entry_points 注册的插件
registry.discover()

# 列出所有已注册的模板插件
templates = registry.list_templates()
for template in templates:
    print(f"{template.name}: {template.description}")

# 按名称获取特定模板
template = registry.get_template("论文")
config_yaml = template.default_config_yaml()

# 列出所有已注册的后处理器
processors = registry.list_postprocessors()

# 按名称获取特定后处理器
processor = registry.get_postprocessor("watermark")
output_path = processor.process("input.docx", text="机密")
```

### API 参考

| 方法 | 参数 | 返回类型 | 说明 |
|------|------|---------|------|
| `discover()` | 无 | `None` | 扫描所有已安装包的 entry_points，自动注册插件 |
| `list_templates()` | 无 | `List[TemplatePlugin]` | 返回所有已注册的模板插件列表 |
| `get_template(name)` | `name: str` | `TemplatePlugin` | 按名称获取模板插件，未找到时抛出异常 |
| `list_postprocessors()` | 无 | `List[PostProcessorPlugin]` | 返回所有已注册的后处理器列表 |
| `get_postprocessor(name)` | `name: str` | `PostProcessorPlugin` | 按名称获取后处理器，未找到时抛出异常 |

---

## 生命周期钩子

autoDoc 的 `HookDispatcher` 提供了构建过程中的生命周期钩子，允许插件在文档生成的关键节点介入处理。

### 支持的事件

| 事件名 | 触发时机 | 说明 |
|--------|---------|------|
| `before_build` | Pipeline 开始执行前 | 可用于初始化资源、修改配置 |
| `after_styles` | StylePhase 完成后 | 可用于检查或修改已创建的样式 |
| `before_content` | ContentPhase 开始前 | 可用于预处理内容数据 |
| `after_content` | ContentPhase 完成后 | 可用于追加额外内容 |
| `before_save` | 文档保存前 | 可用于最终检查或修改 |

### 使用钩子

```python
from autodoc.plugins.base import PostProcessorPlugin


class MyHookPlugin(PostProcessorPlugin):
    @property
    def name(self) -> str:
        return "my_hook_plugin"

    def register_hooks(self, dispatcher):
        """注册生命周期钩子。"""
        dispatcher.on("before_build", self.on_before_build)
        dispatcher.on("after_content", self.on_after_content)
        dispatcher.on("before_save", self.on_before_save)

    def on_before_build(self, context):
        """构建开始前的处理。"""
        print(f"开始构建文档: {context.config.document.type}")

    def on_after_content(self, context):
        """内容构建完成后的处理。"""
        # 例如：自动添加页脚信息
        pass

    def on_before_save(self, context):
        """保存前的处理。"""
        # 例如：添加文档属性
        context.document.core_properties.author = "autoDoc"

    def process(self, file_path: str, **kwargs) -> str:
        return file_path
```

### 钩子执行顺序

当多个插件注册了同一事件时，钩子按照插件注册的顺序依次执行：

```
before_build → StylePhase → after_styles → SectionPhase →
CoverPhase → HeaderFooterPhase → before_content → ContentPhase →
after_content → before_save → save .docx
```

### 注意事项

- 钩子函数接收 `BuildContext` 作为参数，可以读取和修改构建状态
- 钩子函数应尽量保持轻量，避免在钩子中执行耗时操作
- 钩子中抛出的异常会中断整个构建过程，请做好异常处理
- 修改 `BuildContext` 时要谨慎，避免与其他插件或构建器冲突
