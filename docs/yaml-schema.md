# YAML 配置参考

本文档是 autoDoc YAML 配置的完整 schema 参考。涵盖每个字段、默认值和可选枚举值。

---

## 根结构

```yaml
version: "1.0"
document:
  type: string
  page: PageConfig
  styles: list[StyleConfig]
  content: list[ContentBlock]
  header: HeaderFooterConfig
  footer: HeaderFooterConfig
  cover: CoverConfig
  toc: TocConfig
  properties: DocumentProperties
  background: PageBackgroundConfig
  metadata: dict
```

| 字段 | 类型 | 默认值 | 说明 |
|------|------|--------|------|
| `version` | string | `"1.0"` | 配置文件版本号 |
| `document` | DocumentSpec | **必填** | 文档规格定义 |

### DocumentSpec

| 字段 | 类型 | 默认值 | 说明 |
|------|------|--------|------|
| `type` | string | `"custom"` | 文档类型标识（如 `paper`, `official`, `custom` 等） |
| `page` | PageConfig | 见下方 | 页面配置 |
| `styles` | list[StyleConfig] | `[]` | 样式定义列表 |
| `content` | list[ContentBlock] | `[]` | 内容块列表 |
| `header` | HeaderFooterConfig \| null | `null` | 页眉配置 |
| `footer` | HeaderFooterConfig \| null | `null` | 页脚配置 |
| `cover` | CoverConfig \| null | `null` | 封面页配置 |
| `toc` | TocConfig \| null | `null` | 目录配置 |
| `properties` | DocumentProperties \| null | `null` | 文档属性（标题、作者、关键词等） |
| `background` | PageBackgroundConfig \| null | `null` | 页面背景配置（颜色、水印） |
| `metadata` | dict | `{}` | 文档元数据（自定义键值对，如 title、author、date 等） |

---

## 页面配置 (PageConfig)

```yaml
page:
  size: "A4"
  width: null
  height: null
  orientation: "portrait"
  margins:
    top: 2.54
    bottom: 2.54
    left: 3.18
    right: 3.18
    header_distance: 1.5
    footer_distance: 1.25
  gutter: 0
  columns: null
  page_borders: null
  line_numbers: null
  vertical_alignment: null
  page_number_format: null
  page_number_start: null
```

| 字段 | 类型 | 默认值 | 说明 |
|------|------|--------|------|
| `size` | string | `"A4"` | 预设纸张大小，见下方纸张大小表。也可设为自定义并通过 `width`/`height` 指定 |
| `width` | float \| null | `null` | 自定义纸张宽度（cm）。指定后覆盖 `size` 的宽度 |
| `height` | float \| null | `null` | 自定义纸张高度（cm）。指定后覆盖 `size` 的高度 |
| `orientation` | string | `"portrait"` | 页面方向：`portrait`（纵向）\| `landscape`（横向） |
| `margins` | MarginsConfig | 见下方 | 页边距配置 |
| `gutter` | float | `0` | 装订线宽度（cm） |
| `columns` | ColumnsConfig \| null | `null` | 多栏布局配置 |
| `page_borders` | BorderSetConfig \| null | `null` | 页面边框配置 |
| `line_numbers` | LineNumberConfig \| null | `null` | 行号配置 |
| `vertical_alignment` | string \| null | `null` | 页面垂直对齐方式：`top`、`center`、`bottom`、`both` |
| `page_number_format` | string \| null | `null` | 页码格式：`arabic`、`roman`、`roman_upper`、`letter`、`letter_upper` |
| `page_number_start` | int \| null | `null` | 起始页码编号 |

### 预设纸张大小

| 名称 | 宽度 (cm) | 高度 (cm) |
|------|-----------|-----------|
| `A4` | 21.0 | 29.7 |
| `A3` | 29.7 | 42.0 |
| `Letter` | 21.59 | 27.94 |
| `Legal` | 21.59 | 35.56 |
| `B5` | 17.6 | 25.0 |

自定义尺寸示例：

```yaml
page:
  size: "custom"
  width: 18.0
  height: 26.0
```

### 页边距 (MarginsConfig)

| 字段 | 类型 | 默认值 | 单位 | 说明 |
|------|------|--------|------|------|
| `top` | float | `2.54` | cm | 上边距 |
| `bottom` | float | `2.54` | cm | 下边距 |
| `left` | float | `3.18` | cm | 左边距 |
| `right` | float | `3.18` | cm | 右边距 |
| `header_distance` | float | `1.5` | cm | 页眉距页面顶端距离 |
| `footer_distance` | float | `1.25` | cm | 页脚距页面底端距离 |

### 多栏配置 (ColumnsConfig)

```yaml
columns:
  count: 2
  spacing: 1.27
  equal_width: true
  widths: null
  separator: false
```

| 字段 | 类型 | 默认值 | 说明 |
|------|------|--------|------|
| `count` | int | `1` | 栏数 |
| `spacing` | float | `1.27` | 栏间距（cm） |
| `equal_width` | bool | `true` | 是否等宽分栏 |
| `widths` | list[float] \| null | `null` | 各栏宽度（cm），设为非 null 时需要与 `count` 对应 |
| `separator` | bool | `false` | 是否显示分栏线 |

### 行号配置 (LineNumberConfig)

```yaml
line_numbers:
  start: 1
  count_by: 1
  restart: "each_page"
```

| 字段 | 类型 | 默认值 | 说明 |
|------|------|--------|------|
| `start` | int | `1` | 起始行号 |
| `count_by` | int | `1` | 行号间隔（每隔几行显示一个行号） |
| `restart` | string | `"each_page"` | 行号重新编号方式：`each_page` \| `continuous` \| `each_section` |

---

## 样式定义 (StyleConfig)

```yaml
styles:
  - name: "MyStyle"
    method: "add"
    base_style: "Normal"
    type: "paragraph"
    font:
      cn: "宋体"
      en: null
      size: "小四"
    paragraph:
      alignment: "左对齐"
    next_style: null
    list_config: null
```

| 字段 | 类型 | 默认值 | 说明 |
|------|------|--------|------|
| `name` | string | **必填** | 样式名称 |
| `method` | string | `"add"` | 样式创建方式：`add`（新增样式）\| `modify`（修改已有样式） |
| `base_style` | string | `"Normal"` | 基础样式名称 |
| `type` | string | `"paragraph"` | 样式类型：`paragraph`（段落样式）\| `character`（字符样式）\| `table`（表格样式） |
| `font` | FontConfig | 见下方 | 字体配置 |
| `paragraph` | ParagraphFormatConfig \| null | `null` | 段落格式配置 |
| `next_style` | string \| null | `null` | 下一段落自动应用的样式名称 |
| `list_config` | ListConfig \| null | `null` | 列表样式配置 |

### 列表样式配置 (ListConfig)

```yaml
list_config:
  list_type: "bullet"
  levels:
    - format: "decimal"
      text: "%1."
      bullet: null
      indent: 0.63
```

| 字段 | 类型 | 默认值 | 说明 |
|------|------|--------|------|
| `list_type` | string | `"bullet"` | 列表类型：`bullet`（项目符号）\| `ordered`（编号列表） |
| `levels` | list[ListLevelConfig] | `[]` | 列表各级别定义 |

#### ListLevelConfig

| 字段 | 类型 | 默认值 | 说明 |
|------|------|--------|------|
| `format` | string \| null | `null` | 编号格式：`decimal`, `lower_alpha`, `upper_alpha`, `lower_roman`, `upper_roman` 等 |
| `text` | string \| null | `null` | 编号文本模板，如 `"%1."`, `"%1）"` |
| `bullet` | string \| null | `null` | 项目符号字符 |
| `indent` | float | `0.63` | 缩进量（cm） |

---

## 字体配置 (FontConfig)

```yaml
font:
  cn: "宋体"
  en: null
  size: "小四"
  bold: false
  italic: false
  underline: false
  strikethrough: false
  double_strikethrough: false
  superscript: false
  subscript: false
  color: "000000"
  highlight: null
  spacing: null
  effects: null
  small_caps: false
  all_caps: false
  hidden: false
```

| 字段 | 类型 | 默认值 | 说明 |
|------|------|--------|------|
| `cn` | string | `"宋体"` | 中文字体名称（East Asian font）。常用值：`宋体`、`黑体`、`楷体`、`仿宋`、`微软雅黑` 等 |
| `en` | string \| null | `null` | 英文/西文字体名称。如 `Times New Roman`、`Arial`、`Calibri`。为 null 时使用样式继承 |
| `size` | string \| int \| float | `"小四"` | 字号。支持中文名（如 `小四`）、拼音名（如 `xiaosihao`）、数值（如 `12`）。详见[值映射参考](value-mappings.md#字号映射) |
| `bold` | bool | `false` | 是否加粗 |
| `italic` | bool | `false` | 是否斜体 |
| `underline` | string \| bool | `false` | 下划线类型。`true` 等于 `single`，`false` 等于无下划线。也可指定具体类型字符串（如 `double`、`波浪线`）。详见[值映射参考](value-mappings.md#下划线类型) |
| `strikethrough` | bool | `false` | 是否添加删除线 |
| `double_strikethrough` | bool | `false` | 是否添加双删除线 |
| `superscript` | bool | `false` | 是否设为上标 |
| `subscript` | bool | `false` | 是否设为下标 |
| `color` | string | `"000000"` | 字体颜色。支持 hex 值（如 `FF0000`、`#FF0000`）、英文名（如 `red`）、中文名（如 `红色`）。详见[值映射参考](value-mappings.md#颜色) |
| `highlight` | string \| null | `null` | 高亮/突出显示颜色 |
| `spacing` | float \| null | `null` | 字符间距（pt） |
| `effects` | TextEffectsConfig \| null | `null` | 文本视觉效果 |
| `small_caps` | bool | `false` | 是否使用小型大写字母 |
| `all_caps` | bool | `false` | 是否全部大写 |
| `hidden` | bool | `false` | 是否隐藏文本 |

### 文本效果 (TextEffectsConfig)

```yaml
effects:
  shadow: false
  outline: false
  emboss: false
  engrave: false
```

| 字段 | 类型 | 默认值 | 说明 |
|------|------|--------|------|
| `shadow` | bool | `false` | 阴影效果 |
| `outline` | bool | `false` | 轮廓效果 |
| `emboss` | bool | `false` | 浮雕效果 |
| `engrave` | bool | `false` | 阴刻效果 |

---

## 段落格式 (ParagraphFormatConfig)

```yaml
paragraph:
  alignment: "左对齐"
  left_indent: 0
  right_indent: 0
  first_line_indent: false
  hanging_indent: null
  space_before: 0
  space_after: 0
  line_spacing_rule: "单倍行距"
  line_spacing: null
  keep_with_next: false
  keep_together: false
  page_break_before: false
  widow_orphan_control: true
  outline_level: null
  borders: null
  shading: null
  tab_stops: null
```

| 字段 | 类型 | 默认值 | 说明 |
|------|------|--------|------|
| `alignment` | string | `"左对齐"` | 段落对齐方式。支持中文/英文名称。详见[值映射参考](value-mappings.md#对齐方式) |
| `left_indent` | float | `0` | 左缩进（cm） |
| `right_indent` | float | `0` | 右缩进（cm） |
| `first_line_indent` | float \| bool \| string | `false` | 首行缩进。`false` 表示无缩进；数值为缩进量（cm）；字符串如 `"2chars"` 表示按字符数缩进 |
| `hanging_indent` | float \| null | `null` | 悬挂缩进（cm） |
| `space_before` | float | `0` | 段前间距（pt） |
| `space_after` | float | `0` | 段后间距（pt） |
| `line_spacing_rule` | string | `"单倍行距"` | 行距规则。支持中文/英文名称。详见[值映射参考](value-mappings.md#行距规则) |
| `line_spacing` | float \| null | `null` | 行距值。配合 `line_spacing_rule` 使用——`multiple` 模式下为倍数（如 `1.5`），`exactly`/`at_least` 模式下为磅值（pt） |
| `keep_with_next` | bool | `false` | 与下段同页 |
| `keep_together` | bool | `false` | 段中不分页 |
| `page_break_before` | bool | `false` | 段前分页 |
| `widow_orphan_control` | bool | `true` | 孤行控制 |
| `outline_level` | int \| null | `null` | 大纲级别（0-8），用于控制在导航和目录中的层级 |
| `borders` | ParagraphBordersConfig \| null | `null` | 段落边框 |
| `shading` | string \| null | `null` | 段落底纹/背景色（hex 颜色值） |
| `tab_stops` | list[TabStopConfig] \| null | `null` | 制表位列表 |

### 段落边框 (ParagraphBordersConfig)

| 字段 | 类型 | 默认值 | 说明 |
|------|------|--------|------|
| `top` | BorderConfig \| null | `null` | 上边框 |
| `bottom` | BorderConfig \| null | `null` | 下边框 |
| `left` | BorderConfig \| null | `null` | 左边框 |
| `right` | BorderConfig \| null | `null` | 右边框 |
| `between` | BorderConfig \| null | `null` | 相邻段落之间的边框 |

### 制表位 (TabStopConfig)

```yaml
tab_stops:
  - position: 8.0
    alignment: "center"
    leader: "none"
```

| 字段 | 类型 | 默认值 | 说明 |
|------|------|--------|------|
| `position` | float | **必填** | 制表位位置（cm） |
| `alignment` | string | `"left"` | 对齐方式：`left`、`center`、`right`、`decimal` |
| `leader` | string | `"none"` | 前导符：`none`、`dots`、`dashes`、`underline` |

---

## 内容块 (ContentBlock)

内容块通过 `type` 字段区分类型。所有内容块放在 `document.content` 列表中，按顺序渲染。

支持的类型：`paragraph`、`heading`、`image`、`table`、`formula`、`list`、`break`、`section`、`toc_insert`、`footnote`、`endnote`、`hyperlink`、`textbox`、`comment`。

### paragraph — 段落

```yaml
- type: "paragraph"
  text: "这是一段文本"
  style: "Normal"
  alignment: null
  runs: null
  override: null
```

| 字段 | 类型 | 默认值 | 说明 |
|------|------|--------|------|
| `type` | `"paragraph"` | — | 固定值 |
| `text` | string | `""` | 段落文本内容 |
| `style` | string | `"Normal"` | 应用的段落样式名称 |
| `alignment` | string \| null | `null` | 覆盖对齐方式（不改变样式定义时使用） |
| `runs` | list[RunConfig] \| null | `null` | 富文本 run 列表。指定后可对段落内不同文本片段设置不同格式 |
| `override` | ParagraphFormatConfig \| null | `null` | 覆盖段落格式（仅对当前段落生效，不改变样式定义） |

#### RunConfig（文本 Run）

```yaml
runs:
  - text: "加粗文本"
    font:
      bold: true
    type: null
```

| 字段 | 类型 | 默认值 | 说明 |
|------|------|--------|------|
| `text` | string | **必填** | Run 文本内容 |
| `font` | FontConfig \| null | `null` | 字体格式覆盖 |
| `type` | string \| null | `null` | 特殊 run 类型（如 `cross_ref` 交叉引用） |
| `bookmark` | BookmarkConfig \| null | `null` | 在此 Run 位置放置一个书签锚点 |
| `cross_ref` | CrossRefConfig \| null | `null` | 插入对书签的交叉引用 |
| `url` | string \| null | `null` | 将此 Run 设置为超链接（外部 URL） |

### heading — 标题

```yaml
- type: "heading"
  text: "第一章 引言"
  level: 1
  style: null
```

| 字段 | 类型 | 默认值 | 说明 |
|------|------|--------|------|
| `type` | `"heading"` | — | 固定值 |
| `text` | string | **必填** | 标题文本 |
| `level` | int | **必填** | 标题级别（1-9） |
| `style` | string \| null | `null` | 自定义标题样式名称。为 null 时使用默认 Heading 样式 |

### image — 图片

```yaml
- type: "image"
  path: "./images/fig1.png"
  width: 10.0
  height: null
  placement: "inline"
  wrapping: null
  position: null
  transparency: null
  crop: null
  rotation: null
  alt_text: null
  border: null
  caption: null
```

| 字段 | 类型 | 默认值 | 说明 |
|------|------|--------|------|
| `type` | `"image"` | — | 固定值 |
| `path` | string | **必填** | 图片文件路径（相对于配置文件或绝对路径） |
| `width` | float \| null | `null` | 图片宽度（cm）。为 null 时使用原始宽度 |
| `height` | float \| null | `null` | 图片高度（cm）。为 null 时按比例缩放 |
| `placement` | string | `"inline"` | 放置方式：`inline`（行内）\| `floating`（浮动） |
| `wrapping` | string \| null | `null` | 文字环绕方式（浮动时有效）：`tight`、`square`、`behind`、`in_front` 等 |
| `position` | ImagePositionConfig \| null | `null` | 浮动位置配置 |
| `transparency` | float \| null | `null` | 透明度（0.0-1.0） |
| `crop` | ImageCropConfig \| null | `null` | 裁剪配置 |
| `rotation` | float \| null | `null` | 旋转角度（度） |
| `alt_text` | string \| null | `null` | 替代文本（无障碍） |
| `border` | BorderConfig \| null | `null` | 图片边框 |
| `caption` | CaptionConfig \| null | `null` | 图片题注 |

#### 图片浮动位置 (ImagePositionConfig)

```yaml
position:
  horizontal: "left"
  vertical: "top"
  relative_to_h: "column"
  relative_to_v: "paragraph"
  offset_x: 0
  offset_y: 0
```

| 字段 | 类型 | 默认值 | 说明 |
|------|------|--------|------|
| `horizontal` | string | `"left"` | 水平对齐：`left`、`center`、`right` |
| `vertical` | string | `"top"` | 垂直对齐：`top`、`center`、`bottom` |
| `relative_to_h` | string | `"column"` | 水平相对于：`column`、`page`、`margin` |
| `relative_to_v` | string | `"paragraph"` | 垂直相对于：`paragraph`、`page`、`margin` |
| `offset_x` | float | `0` | 水平偏移量（cm） |
| `offset_y` | float | `0` | 垂直偏移量（cm） |

#### 图片裁剪 (ImageCropConfig)

```yaml
crop:
  left: 0
  right: 0
  top: 0
  bottom: 0
```

| 字段 | 类型 | 默认值 | 说明 |
|------|------|--------|------|
| `left` | float | `0` | 左侧裁剪百分比 |
| `right` | float | `0` | 右侧裁剪百分比 |
| `top` | float | `0` | 顶部裁剪百分比 |
| `bottom` | float | `0` | 底部裁剪百分比 |

### table — 表格

```yaml
- type: "table"
  rows: 3
  cols: 4
  style: null
  col_widths: null
  row_heights: null
  alignment: "center"
  autofit: "fixed"
  repeat_header: false
  borders: null
  cells: null
  caption: null
```

| 字段 | 类型 | 默认值 | 说明 |
|------|------|--------|------|
| `type` | `"table"` | — | 固定值 |
| `rows` | int | **必填** | 行数 |
| `cols` | int | **必填** | 列数 |
| `style` | string \| null | `null` | 表格样式名称 |
| `col_widths` | list[float] \| null | `null` | 各列宽度（cm），列表长度应等于 `cols` |
| `row_heights` | list[float] \| null | `null` | 各行高度（cm），列表长度应等于 `rows` |
| `alignment` | string | `"center"` | 表格整体对齐方式 |
| `autofit` | string | `"fixed"` | 自动调整模式：`fixed`（固定列宽）\| `auto`（根据内容自动调整） |
| `repeat_header` | bool | `false` | 是否在跨页时重复表头行 |
| `borders` | TableBordersConfig \| null | `null` | 表格边框配置 |
| `cells` | list[CellConfig] \| null | `null` | 单元格配置列表 |
| `caption` | CaptionConfig \| null | `null` | 表格题注 |

#### 表格边框 (TableBordersConfig)

```yaml
borders:
  all:
    style: "single"
    width: 0.5
    color: "000000"
  top: null
  bottom: null
  left: null
  right: null
  insideH: null
  insideV: null
```

| 字段 | 类型 | 默认值 | 说明 |
|------|------|--------|------|
| `all` | BorderConfig \| null | `null` | 快捷方式——同时设置所有边框 |
| `top` | BorderConfig \| null | `null` | 表格顶部边框 |
| `bottom` | BorderConfig \| null | `null` | 表格底部边框 |
| `left` | BorderConfig \| null | `null` | 表格左侧边框 |
| `right` | BorderConfig \| null | `null` | 表格右侧边框 |
| `insideH` | BorderConfig \| null | `null` | 内部水平边框（行间） |
| `insideV` | BorderConfig \| null | `null` | 内部垂直边框（列间） |

#### 单元格配置 (CellConfig)

```yaml
cells:
  - row: 0
    col: 0
    text: "标题"
    style: null
    merge_right: 0
    merge_down: 0
    shading: null
    vertical_alignment: "top"
    text_direction: "horizontal"
    borders: null
```

| 字段 | 类型 | 默认值 | 说明 |
|------|------|--------|------|
| `row` | int | **必填** | 行索引（从 0 开始） |
| `col` | int | **必填** | 列索引（从 0 开始） |
| `text` | string \| null | `null` | 单元格文本 |
| `style` | string \| null | `null` | 单元格段落样式 |
| `merge_right` | int | `0` | 向右合并的单元格数 |
| `merge_down` | int | `0` | 向下合并的单元格数 |
| `shading` | string \| null | `null` | 单元格底纹颜色（hex 值） |
| `vertical_alignment` | string | `"top"` | 垂直对齐：`top`、`center`、`bottom` |
| `text_direction` | string | `"horizontal"` | 文字方向：`horizontal`、`vertical`、`vertical_270` |
| `borders` | BorderSetConfig \| null | `null` | 单元格边框 |

### formula — 公式

```yaml
- type: "formula"
  latex: "E = mc^2"
  display: "inline"
  caption: null
```

| 字段 | 类型 | 默认值 | 说明 |
|------|------|--------|------|
| `type` | `"formula"` | — | 固定值 |
| `latex` | string | **必填** | LaTeX 公式字符串 |
| `display` | string | `"inline"` | 显示模式：`inline`（行内）\| `block`（独立行/居中显示） |
| `caption` | CaptionConfig \| null | `null` | 公式题注 |

### list — 列表

```yaml
- type: "list"
  list_type: "bullet"
  style: null
  items:
    - text: "第一项"
      level: 0
      runs: null
      paragraphs: null
      items: null
      restart: false
```

| 字段 | 类型 | 默认值 | 说明 |
|------|------|--------|------|
| `type` | `"list"` | — | 固定值 |
| `list_type` | string | `"bullet"` | 列表类型：`bullet`（项目符号）\| `ordered`（有序编号） |
| `style` | string \| null | `null` | 列表样式名称 |
| `items` | list[ListItemConfig] | `[]` | 列表项列表 |

#### 列表项 (ListItemConfig)

| 字段 | 类型 | 默认值 | 说明 |
|------|------|--------|------|
| `text` | string | `""` | 列表项文本 |
| `level` | int | `0` | 缩进级别（0 为顶级） |
| `runs` | list[RunConfig] \| null | `null` | 富文本 run 列表 |
| `paragraphs` | list[ParagraphBlock] \| null | `null` | 列表项内嵌的段落列表 |
| `items` | list[ListItemConfig] \| null | `null` | 嵌套子项（递归结构） |
| `restart` | bool | `false` | 是否重新开始编号 |

### break — 分隔符

```yaml
- type: "break"
  break_type: "page"
```

| 字段 | 类型 | 默认值 | 说明 |
|------|------|--------|------|
| `type` | `"break"` | — | 固定值 |
| `break_type` | string | **必填** | 分隔类型：`line`（换行）\| `page`（分页）\| `column`（分栏） |

### section — 节

```yaml
- type: "section"
  break_type: "new_page"
  page: null
```

| 字段 | 类型 | 默认值 | 说明 |
|------|------|--------|------|
| `type` | `"section"` | — | 固定值 |
| `break_type` | string | `"new_page"` | 分节类型：`new_page`（新页）\| `continuous`（连续）\| `odd_page`（奇数页）\| `even_page`（偶数页） |
| `page` | PageConfig \| null | `null` | 新节的页面配置。为 null 时继承上一节的页面设置 |

### toc_insert — 目录插入点

```yaml
- type: "toc_insert"
```

| 字段 | 类型 | 默认值 | 说明 |
|------|------|--------|------|
| `type` | `"toc_insert"` | — | 固定值。标记目录插入位置，无其他参数 |

在内容块中放置 `toc_insert` 后，autoDoc 将在该位置插入目录。需要同时配置 `document.toc` 才能生效。

### footnote — 脚注

```yaml
- type: "footnote"
  text: "这是一条脚注内容"
  style: null
```

| 字段 | 类型 | 默认值 | 说明 |
|------|------|--------|------|
| `type` | `"footnote"` | — | 固定值 |
| `text` | string | **必填** | 脚注文本内容 |
| `style` | string \| null | `null` | 脚注段落样式 |

### endnote — 尾注

```yaml
- type: "endnote"
  text: "这是一条尾注内容"
  style: null
```

| 字段 | 类型 | 默认值 | 说明 |
|------|------|--------|------|
| `type` | `"endnote"` | — | 固定值 |
| `text` | string | **必填** | 尾注文本内容 |
| `style` | string \| null | `null` | 尾注段落样式 |

### hyperlink — 超链接

```yaml
- type: "hyperlink"
  text: "点击访问"
  url: "https://example.com"
  bookmark: null
  style: null
  font: null
```

| 字段 | 类型 | 默认值 | 说明 |
|------|------|--------|------|
| `type` | `"hyperlink"` | — | 固定值 |
| `text` | string | **必填** | 超链接显示文本 |
| `url` | string \| null | `null` | 外部 URL。与 `bookmark` 二选一 |
| `bookmark` | string \| null | `null` | 内部书签名称（跳转到文档内锚点）。与 `url` 二选一 |
| `style` | string \| null | `null` | 超链接段落样式 |
| `font` | FontConfig \| null | `null` | 超链接字体配置 |

### textbox — 浮动文本框

```yaml
- type: "textbox"
  text: "文本框内容"
  width: 5.0
  height: 3.0
  position: null
  border: null
  shading: null
  font: null
  paragraph: null
```

| 字段 | 类型 | 默认值 | 说明 |
|------|------|--------|------|
| `type` | `"textbox"` | — | 固定值 |
| `text` | string | `""` | 文本框内容 |
| `width` | float | `5.0` | 文本框宽度（cm） |
| `height` | float | `3.0` | 文本框高度（cm） |
| `position` | ImagePositionConfig \| null | `null` | 浮动位置配置（复用图片位置模型） |
| `border` | BorderConfig \| null | `null` | 文本框边框 |
| `shading` | string \| null | `null` | 背景色（hex 值） |
| `font` | FontConfig \| null | `null` | 文本框字体配置 |
| `paragraph` | ParagraphFormatConfig \| null | `null` | 文本框段落格式 |

### comment — 批注

```yaml
- type: "comment"
  text: "被批注的文本"
  comment: "这是批注内容"
  author: "审核人"
  date: null
```

| 字段 | 类型 | 默认值 | 说明 |
|------|------|--------|------|
| `type` | `"comment"` | — | 固定值 |
| `text` | string | **必填** | 被批注的文本内容 |
| `comment` | string | **必填** | 批注内容 |
| `author` | string | `""` | 批注作者 |
| `date` | string \| null | `null` | 批注日期（ISO 格式） |

---

## 文档属性 (DocumentProperties)

```yaml
properties:
  title: "文档标题"
  author: "作者"
  subject: "主题"
  keywords: "关键词1, 关键词2"
  company: "公司名称"
  category: "分类"
  description: "文档描述"
```

| 字段 | 类型 | 默认值 | 说明 |
|------|------|--------|------|
| `title` | string \| null | `null` | 文档标题 |
| `author` | string \| null | `null` | 文档作者 |
| `subject` | string \| null | `null` | 文档主题 |
| `keywords` | string \| null | `null` | 关键词（逗号分隔） |
| `company` | string \| null | `null` | 公司/机构名称 |
| `category` | string \| null | `null` | 文档分类 |
| `description` | string \| null | `null` | 文档描述 |

---

## 页面背景 (PageBackgroundConfig)

```yaml
background:
  color: "F0F0F0"
  watermark_text: "机密"
  watermark_font: "宋体"
  watermark_color: "C0C0C0"
  watermark_rotation: -45
```

| 字段 | 类型 | 默认值 | 说明 |
|------|------|--------|------|
| `color` | string \| null | `null` | 页面背景色（hex 值） |
| `watermark_text` | string \| null | `null` | 水印文字 |
| `watermark_font` | string | `"宋体"` | 水印字体 |
| `watermark_color` | string | `"C0C0C0"` | 水印颜色（hex 值） |
| `watermark_rotation` | int | `-45` | 水印旋转角度（度） |

---

## 题注 (CaptionConfig)

```yaml
caption:
  text: "示意图"
  category: "figure"
  position: "below"
  style: null
  chapter_prefix: false
  chapter_level: 1
  separator: "-"
  format: null
```

| 字段 | 类型 | 默认值 | 说明 |
|------|------|--------|------|
| `text` | string | `""` | 题注文本 |
| `category` | string | `"figure"` | 题注类别：`figure`（图）\| `table`（表）\| `equation`（公式） |
| `position` | string | `"below"` | 题注位置：`above`（上方）\| `below`（下方）\| `right`（右侧） |
| `style` | string \| null | `null` | 题注段落样式 |
| `chapter_prefix` | bool | `false` | 是否包含章节前缀（如 "图 1-1"） |
| `chapter_level` | int | `1` | 章节前缀取自第几级标题 |
| `separator` | string | `"-"` | 章节号与序号之间的分隔符 |
| `format` | string \| null | `null` | 编号格式 |

---

## 页眉页脚 (HeaderFooterConfig)

```yaml
header:
  default:
    content:
      - type: "paragraph"
        text: "文档标题"
    tab_stops:
      - position: 8.0
        alignment: "center"
        leader: "none"
  first_page: null
  odd_page: null
  even_page: null
  distance: null
  border: null
```

| 字段 | 类型 | 默认值 | 说明 |
|------|------|--------|------|
| `default` | HeaderFooterContent \| null | `null` | 默认页眉/页脚内容 |
| `first_page` | HeaderFooterContent \| null | `null` | 首页页眉/页脚内容（不同于默认页时使用） |
| `odd_page` | HeaderFooterContent \| null | `null` | 奇数页页眉/页脚内容 |
| `even_page` | HeaderFooterContent \| null | `null` | 偶数页页眉/页脚内容 |
| `distance` | float \| null | `null` | 页眉/页脚距离（cm），覆盖 margins 中的 header_distance/footer_distance |
| `border` | BorderConfig \| null | `null` | 页眉/页脚边框 |

### HeaderFooterContent

| 字段 | 类型 | 默认值 | 说明 |
|------|------|--------|------|
| `content` | list[ContentBlock] | `[]` | 页眉/页脚内的内容块列表（支持 paragraph、image 等所有内容块类型） |
| `tab_stops` | list[TabStopConfig] \| null | `null` | 制表位列表 |

### PAGE_NUMBER 特殊标记

在页眉/页脚的段落文本中，可以使用 `PAGE_NUMBER` 作为特殊标记，autoDoc 会将其替换为自动页码域代码。

示例：

```yaml
footer:
  default:
    content:
      - type: "paragraph"
        text: "PAGE_NUMBER"
        alignment: "center"
```

---

## 封面页 (CoverConfig)

```yaml
cover:
  page: null
  show_header: false
  show_footer: false
  page_break_after: true
  elements: []
```

| 字段 | 类型 | 默认值 | 说明 |
|------|------|--------|------|
| `page` | PageConfig \| null | `null` | 封面页的页面配置。为 null 时继承文档页面配置 |
| `show_header` | bool | `false` | 封面页是否显示页眉 |
| `show_footer` | bool | `false` | 封面页是否显示页脚 |
| `page_break_after` | bool | `true` | 封面页后是否自动插入分页符 |
| `elements` | list[CoverElement] | `[]` | 封面元素列表 |

### 封面元素 (CoverElement)

封面元素通过 `type` 字段区分类型，不同类型使用不同的字段子集。

#### type: "text" — 文本元素

```yaml
- type: "text"
  text: "论文标题"
  font:
    cn: "黑体"
    size: "二号"
    bold: true
  alignment: "center"
  spacing_before: 20
  spacing_after: 10
```

| 字段 | 类型 | 默认值 | 说明 |
|------|------|--------|------|
| `type` | `"text"` | — | 固定值 |
| `text` | string | — | 文本内容 |
| `font` | FontConfig \| null | `null` | 字体配置 |
| `alignment` | string \| null | `null` | 对齐方式 |
| `spacing_before` | float \| null | `null` | 段前间距（pt） |
| `spacing_after` | float \| null | `null` | 段后间距（pt） |

#### type: "image" — 图片元素

```yaml
- type: "image"
  path: "./logo.png"
  width: 4.0
  height: 4.0
  alignment: "center"
```

| 字段 | 类型 | 默认值 | 说明 |
|------|------|--------|------|
| `type` | `"image"` | — | 固定值 |
| `path` | string | — | 图片文件路径 |
| `width` | float \| null | `null` | 图片宽度（cm） |
| `height` | float \| null | `null` | 图片高度（cm） |
| `alignment` | string \| null | `null` | 对齐方式 |

#### type: "spacer" — 空白间距

```yaml
- type: "spacer"
  height: 3.0
```

| 字段 | 类型 | 默认值 | 说明 |
|------|------|--------|------|
| `type` | `"spacer"` | — | 固定值 |
| `height` | float \| null | `null` | 空白高度（cm） |

#### type: "line" — 水平线

```yaml
- type: "line"
  width: 14.0
  style: "single"
  weight: 1.0
  color: "000000"
  alignment: "center"
```

| 字段 | 类型 | 默认值 | 说明 |
|------|------|--------|------|
| `type` | `"line"` | — | 固定值 |
| `width` | float \| null | `null` | 线条宽度（cm） |
| `style` | string \| null | `null` | 线条样式 |
| `weight` | float \| null | `null` | 线条粗细（pt） |
| `color` | string \| null | `null` | 线条颜色 |
| `alignment` | string \| null | `null` | 对齐方式 |

#### type: "field_table" — 字段表格

用于封面上的"学院：___"、"专业：___"等信息填写区域。

```yaml
- type: "field_table"
  label_width: 5.0
  value_width: 8.0
  font:
    cn: "宋体"
    size: "三号"
  row_spacing: 12
  underline_style: "single"
  fields:
    - label: "学    院"
      value: "计算机学院"
    - label: "专    业"
      value: "计算机科学与技术"
```

| 字段 | 类型 | 默认值 | 说明 |
|------|------|--------|------|
| `type` | `"field_table"` | — | 固定值 |
| `label_width` | float \| null | `null` | 标签列宽度（cm）。默认 `5.0` |
| `value_width` | float \| null | `null` | 值列宽度（cm）。默认 `8.0` |
| `font` | FontConfig \| null | `null` | 字体配置 |
| `row_spacing` | float \| null | `null` | 行间距（pt）。默认 `12` |
| `underline_style` | string \| null | `null` | 值区域下划线样式。默认 `"single"` |
| `fields` | list[CoverFieldConfig] \| null | `null` | 字段列表 |

##### CoverFieldConfig

| 字段 | 类型 | 默认值 | 说明 |
|------|------|--------|------|
| `label` | string | **必填** | 字段标签文本 |
| `value` | string | `""` | 字段值 |

---

## 目录 (TocConfig)

```yaml
toc:
  title: "目    录"
  title_style: null
  depth: 3
  show_page_numbers: true
  hyperlinks: true
  figure_toc: false
  table_toc: false
```

| 字段 | 类型 | 默认值 | 说明 |
|------|------|--------|------|
| `title` | string | `"目    录"` | 目录标题文本 |
| `title_style` | string \| null | `null` | 目录标题样式名称 |
| `depth` | int | `3` | 目录深度（包含到第几级标题，1-9） |
| `show_page_numbers` | bool | `true` | 是否显示页码 |
| `hyperlinks` | bool | `true` | 是否添加超链接（点击跳转） |
| `figure_toc` | bool | `false` | 是否生成图片目录 |
| `table_toc` | bool | `false` | 是否生成表格目录 |

---

## 边框 (BorderConfig)

边框配置在多个位置使用：页面边框、段落边框、表格边框、单元格边框、图片边框、页眉页脚边框等。

```yaml
border:
  style: "single"
  width: 0.5
  color: "000000"
  spacing: 1
```

| 字段 | 类型 | 默认值 | 单位 | 说明 |
|------|------|--------|------|------|
| `style` | string | `"single"` | — | 边框样式。常用值：`single`（单线）、`double`（双线）、`dashed`（虚线）、`dotted`（点线）、`thick`（粗线）、`none`（无边框）等 |
| `width` | float | `0.5` | pt | 边框宽度 |
| `color` | string | `"000000"` | — | 边框颜色（hex 值） |
| `spacing` | float | `1` | pt | 边框与内容之间的间距 |

### 四边边框集合 (BorderSetConfig)

用于页面边框 (`page_borders`) 和单元格边框 (`cells[].borders`)。

```yaml
page_borders:
  top:
    style: "single"
    width: 1.0
    color: "000000"
  bottom:
    style: "single"
    width: 1.0
    color: "000000"
  left: null
  right: null
```

| 字段 | 类型 | 默认值 | 说明 |
|------|------|--------|------|
| `top` | BorderConfig \| null | `null` | 上边框 |
| `bottom` | BorderConfig \| null | `null` | 下边框 |
| `left` | BorderConfig \| null | `null` | 左边框 |
| `right` | BorderConfig \| null | `null` | 右边框 |
