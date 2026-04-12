# 值映射参考

本文档列出 autoDoc 中所有枚举值、名称映射和单位换算表。YAML 配置中使用中文名或英文名均可。

---

## 字号映射

autoDoc 支持三种字号表示方式：**中文名**、**拼音名**（English pinyin）和**数值**（直接指定 pt 值）。

### 中文名 / 拼音名 → pt 值

| 中文名 | 拼音名 (pinyin) | pt 值 |
|--------|-----------------|-------|
| 初号 | chuhao | 42 |
| 小初 | xiaochuhao | 36 |
| 一号 | yihao | 26 |
| 小一 | xiaoyihao | 24 |
| 二号 | erhao | 22 |
| 小二 | xiaoerhao | 18 |
| 三号 | sanhao | 16 |
| 小三 | xiaosanhao | 15 |
| 四号 | sihao | 14 |
| 小四 | xiaosihao | 12 |
| 五号 | wuhao | 10.5 |
| 小五 | xiaowuhao | 9 |
| 六号 | liuhao | 7.5 |
| 小六 | xiaoliuhao | 6.5 |
| 七号 | qihao | 5.5 |
| 八号 | bahao | 5 |

### 数值方式

直接传入数值（int 或 float），即为 pt 值。也支持数字字符串（如 `"12"` 或 `"10.5"`）。

```yaml
# 以下三种写法等价，均为 12pt
font:
  size: "小四"
  size: "xiaosihao"
  size: 12
```

> 拼音名匹配不区分大小写（case-insensitive）。

---

## 对齐方式

段落对齐方式 (`alignment`) 字段的可用值。英文名不区分大小写。

| 中文名 | 英文名 | python-docx 枚举值 |
|--------|--------|---------------------|
| 左对齐 | left | `WD_PARAGRAPH_ALIGNMENT.LEFT` |
| 居中 | center | `WD_PARAGRAPH_ALIGNMENT.CENTER` |
| 右对齐 | right | `WD_PARAGRAPH_ALIGNMENT.RIGHT` |
| 两端对齐 | justify | `WD_PARAGRAPH_ALIGNMENT.JUSTIFY` |
| 分散对齐 | distribute | `WD_PARAGRAPH_ALIGNMENT.DISTRIBUTE` |

示例：

```yaml
# 以下两种写法等价
paragraph:
  alignment: "居中"
  alignment: "center"
```

---

## 行距规则

行距规则 (`line_spacing_rule`) 字段的可用值。英文名不区分大小写。

| 中文名 | 英文名 | python-docx 枚举值 |
|--------|--------|---------------------|
| 单倍行距 | single | `WD_LINE_SPACING.SINGLE` |
| 1.5倍行距 / 1.5 倍行距 | one_point_five / 1.5 | `WD_LINE_SPACING.ONE_POINT_FIVE` |
| 2倍行距 / 2 倍行距 | double | `WD_LINE_SPACING.DOUBLE` |
| 最小值 | at_least | `WD_LINE_SPACING.AT_LEAST` |
| 固定值 | exactly | `WD_LINE_SPACING.EXACTLY` |
| 多倍行距 | multiple | `WD_LINE_SPACING.MULTIPLE` |

### 配合 `line_spacing` 使用

| 规则 | `line_spacing` 含义 | 示例 |
|------|---------------------|------|
| `single` | 不需要指定（自动 1 倍） | — |
| `one_point_five` / `1.5` | 不需要指定（自动 1.5 倍） | — |
| `double` | 不需要指定（自动 2 倍） | — |
| `multiple` | 行距倍数 | `line_spacing: 1.25`（1.25 倍行距） |
| `at_least` | 最小行距值（pt） | `line_spacing: 20`（至少 20pt） |
| `exactly` | 固定行距值（pt） | `line_spacing: 24`（固定 24pt） |

示例：

```yaml
paragraph:
  line_spacing_rule: "多倍行距"
  line_spacing: 1.25

paragraph:
  line_spacing_rule: "固定值"
  line_spacing: 24
```

---

## 下划线类型

下划线 (`underline`) 字段的可用值。支持 `bool` 类型（`true` = 单线，`false` = 无）和字符串类型。英文名不区分大小写。

| 中文名 | 英文名 | python-docx 枚举值 |
|--------|--------|---------------------|
| 无 | none | `WD_UNDERLINE.NONE` |
| 单线 | single | `WD_UNDERLINE.SINGLE` |
| 仅限单词 | words | `WD_UNDERLINE.WORDS` |
| 双线 | double | `WD_UNDERLINE.DOUBLE` |
| 点线 | dotted | `WD_UNDERLINE.DOTTED` |
| 粗线 | thick / heavy | `WD_UNDERLINE.THICK` |
| 虚线 | dash | `WD_UNDERLINE.DASH` |
| 点划线 | dot_dash | `WD_UNDERLINE.DOT_DASH` |
| 双点划线 | dot_dot_dash | `WD_UNDERLINE.DOT_DOT_DASH` |
| 波浪线 | wavy | `WD_UNDERLINE.WAVY` |
| 粗波浪线 | heavy_wavy / wavy_heavy | `WD_UNDERLINE.WAVY_HEAVY` |
| 双波浪线 | double_wavy / wavy_double | `WD_UNDERLINE.WAVY_DOUBLE` |
| 粗点线 | dotted_heavy | `WD_UNDERLINE.DOTTED_HEAVY` |
| 粗虚线 | dash_heavy | `WD_UNDERLINE.DASH_HEAVY` |
| 粗点划线 | dot_dash_heavy | `WD_UNDERLINE.DOT_DASH_HEAVY` |
| 粗双点划线 | dot_dot_dash_heavy | `WD_UNDERLINE.DOT_DOT_DASH_HEAVY` |
| 长虚线 | dash_long | `WD_UNDERLINE.DASH_LONG` |
| 粗长虚线 | dash_long_heavy | `WD_UNDERLINE.DASH_LONG_HEAVY` |

> `heavy` 是 `thick` 的别名，两者均映射到 `WD_UNDERLINE.THICK`。
>
> `heavy_wavy` 和 `wavy_heavy` 等价；`double_wavy` 和 `wavy_double` 等价。

示例：

```yaml
# 以下写法均有效
font:
  underline: true         # 等价于 "single"
  underline: false        # 等价于 "none"
  underline: "单线"       # 中文名
  underline: "single"     # 英文名
  underline: "波浪线"     # 中文名
  underline: "wavy"       # 英文名
```

---

## 颜色

颜色 (`color`) 字段支持三种格式：**命名颜色**（英文/中文）、**hex 值**。

### 命名颜色表

| 英文名 | 中文名 | Hex 值 |
|--------|--------|--------|
| black | 黑色 | `000000` |
| white | 白色 | `FFFFFF` |
| red | 红色 | `FF0000` |
| green | 绿色 | `008000` |
| blue | 蓝色 | `0000FF` |
| yellow | 黄色 | `FFFF00` |
| gray / grey | 灰色 | `808080` |
| orange | 橙色 | `FFA500` |
| purple | 紫色 | `800080` |
| pink | 粉色 | `FFC0CB` |
| brown | 棕色 | `A52A2A` |
| cyan | 青色 | `00FFFF` |
| magenta | 品红 | `FF00FF` |
| lime | — | `00FF00` |
| navy | — | `000080` |
| maroon | — | `800000` |
| olive | — | `808000` |
| teal | — | `008080` |
| silver | — | `C0C0C0` |
| darkgray / darkgrey | 深灰 | `A9A9A9` |
| lightgray / lightgrey | 浅灰 | `D3D3D3` |

> 英文名匹配不区分大小写（case-insensitive）。`gray` 和 `grey` 均可使用。

### Hex 格式

支持以下 hex 颜色格式：

| 格式 | 示例 | 说明 |
|------|------|------|
| 6 位 hex | `FF0000` | 标准 6 位十六进制 |
| 6 位带 `#` | `#FF0000` | 自动去除 `#` 前缀 |
| 3 位 hex | `F00` | 自动展开为 `FF0000` |
| 3 位带 `#` | `#F00` | 自动去除 `#` 并展开 |

示例：

```yaml
# 以下写法均表示红色
font:
  color: "FF0000"
  color: "#FF0000"
  color: "F00"
  color: "#F00"
  color: "red"
  color: "红色"
```

---

## 单位换算

autoDoc 内部使用多种度量单位。YAML 配置中的值以 **cm**（厘米）或 **pt**（磅）为主，框架会自动进行单位转换。

### 换算关系

| 换算 | 公式 |
|------|------|
| 1 cm = 360,000 EMU | `cm * 360000 = EMU` |
| 1 pt = 12,700 EMU | `pt * 12700 = EMU` |
| 1 pt = 20 twips | `pt * 20 = twips` |
| 1 inch = 2.54 cm | `inch * 2.54 = cm` |
| 1 inch = 72 pt | `inch * 72 = pt` |
| 1 inch = 914,400 EMU | `inch * 914400 = EMU` |
| 1 pt = 8 eighth-points | `pt * 8 = eighth-points`（用于边框宽度） |

### 各字段使用的单位

| 配置字段 | 用户输入单位 | 内部转换目标 |
|----------|-------------|-------------|
| 页面尺寸（width, height） | cm | EMU |
| 页边距（margins.*） | cm | EMU |
| 装订线（gutter） | cm | EMU |
| 栏间距（columns.spacing） | cm | EMU |
| 字号（font.size） | pt（或中文名） | pt |
| 字符间距（font.spacing） | pt | EMU |
| 段前/段后间距（space_before/after） | pt | pt |
| 行距（line_spacing） | pt 或倍数 | pt / 倍数 |
| 缩进（left_indent 等） | cm | EMU |
| 制表位位置（tab_stops.position） | cm | EMU |
| 图片尺寸（width, height） | cm | EMU |
| 边框宽度（border.width） | pt | eighth-points |
| 边框间距（border.spacing） | pt | pt |

### 常用参考值

| 描述 | cm | pt | EMU |
|------|----|----|-----|
| A4 宽度 | 21.0 | 595.28 | 7,560,000 |
| A4 高度 | 29.7 | 841.89 | 10,692,000 |
| 默认上/下边距 | 2.54 | 72 | 914,400 |
| 默认左/右边距 | 3.18 | 90.14 | 1,144,800 |
| 小四字号 | — | 12 | 152,400 |
| 五号字号 | — | 10.5 | 133,350 |
