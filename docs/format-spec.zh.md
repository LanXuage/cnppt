# CNPPT 中间格式规范说明 v2

> **目的：** 本文档定义 CNPPT 使用的 JSON 中间格式，以结构化、LLM 友好的方式表示 PPTX 演示文稿。本文档与 `cnppt/schema.json` 同为格式的权威参考。

---

## 目录

1. [概述](#1-概述)
2. [坐标体系与单位](#2-坐标体系与单位)
3. [颜色格式](#3-颜色格式)
4. [默认值省略规则](#4-默认值省略规则)
5. [顶层结构](#5-顶层结构)
6. [Slide 对象](#6-slide-对象)
7. [Shape 通用字段](#7-shape-通用字段)
8. [Shape 类型详解](#8-shape-类型详解)
   - [8.1 `text_box` — 文本框](#81-text_box--文本框)
   - [8.2 `auto_shape` — 自选图形](#82-auto_shape--自选图形)
   - [8.3 `table` — 表格](#83-table--表格)
   - [8.4 `picture` — 图片](#84-picture--图片)
   - [8.5 `group` — 组合](#85-group--组合)
   - [8.6 `placeholder` — 占位符](#86-placeholder--占位符)
9. [排版系统](#9-排版系统)
   - [9.1 Paragraph — 段落](#91-paragraph--段落)
   - [9.2 Run — 文本运行](#92-run--文本运行)
10. [填充与边框](#10-填充与边框)
    - [10.1 Fill — 填充](#101-fill--填充)
    - [10.2 Line — 边框](#102-line--边框)
11. [空间分析](#11-空间分析)
    - [11.1 `_overlaps` — 重叠关系](#111-_overlaps--重叠关系)
    - [11.2 `_gaps` — 间距关系](#112-_gaps--间距关系)
12. [Builder 行为边界](#12-builder-行为边界)
13. [完整示例](#13-完整示例)
14. [LLM 使用指南](#14-llm-使用指南)

---

## 1. 概述

CNPPT 在 PPTX 文件和结构化 JSON 中间格式之间转换。数据流如下：

```
PPTX  --[parser.py]-->  JSON dict  --[LLM 编辑]-->  JSON dict  --[builder.py]-->  PPTX
```

**设计原则：**

- **Token 高效：** 默认值不出现在 JSON 中，最大限度节省 LLM 的 token 消耗。
- **LLM 友好：** 所有视觉属性以描述性键值对表示（如 `"bold": true`），而非不透明的二进制数据。
- **空间感知：** Parser 自动计算形状之间的重叠和间距关系，使 LLM 无需逐像素分析即可理解布局。
- **单一事实来源：** `cnppt/schema.json` 是规范定义，本文档是与之对应的人类可读参考。

**命名约定 — 下划线前缀字段（`_`）：**

以下划线 `_` 开头的字段由 parser 自动计算或由 builder 自动生成，**LLM 不应编辑**这些字段。

| 字段 | 计算者 | 作用 |
|---|---|---|
| `_id` | Parser | 形状唯一标识（来自 PPTX `shape_id`） |
| `_overlaps` | Parser (spatial) | 自动检测的形状重叠关系 |
| `_gaps` | Parser (spatial) | 自动检测的形状间距关系 |
| `_comment` | LLM | 意图标注，builder 忽略 |
| `_image_content_type` | Parser | 内嵌图片的 MIME 类型 |
| `_image_size` | Parser | 内嵌图片的字节大小 |

---

## 2. 坐标体系与单位

本格式中的所有坐标均采用 **EMU**（English Metric Units，英制公制单位）。

| 单位 | EMU 值 |
|---|---|
| 1 英寸 | 914,400 EMU |
| 1 厘米 | 360,000 EMU |
| 1 磅 (pt) | 12,700 EMU |
| 16:9 幻灯片宽度 | 12,192,000 EMU |
| 16:9 幻灯片高度 | 6,858,000 EMU |

**例外：** 字号 (`size`) 以 **磅 (pt)** 表示，而非 EMU。Parser 在输出时将 EMU 转为 pt，builder 在构建时将 pt 转回 EMU。

**坐标原点：** `(left=0, top=0)` 为幻灯片左上角。对于 `group` 内的子形状，坐标相对于父组合的左上角。

---

## 3. 颜色格式

所有颜色均使用 hex 字符串格式：

```
#RRGGBB   (24 位 RGB)
#AARRGGBB (32 位 ARGB — alpha 通道可选)
```

**示例：** `#FFFFFF`（白色），`#58A6FF`（蓝色），`#0D1117`（深色背景）

颜色不会因匹配默认值而被省略——每个显式设置的颜色都会保留在 JSON 中。

---

## 4. 默认值省略规则

为节省 token，parser 在输出时省略值与 PowerPoint / Schema 默认值一致的字段。Builder 将字段缺失视为使用默认值。

| 字段 | 默认值 | 省略条件 |
|---|---|---|
| `rotation` | 0 | 值 == 0 |
| `flip_h` / `flip_v` | `false` | 值为 `false` |
| `fill` | 无 | 无填充 |
| `line` | 无 | 无边框或线宽 == 0 |
| `align`（段落） | `"LEFT"` | 值 == `"LEFT"` |
| `align`（单元格） | `"LEFT"` | 值 == `"LEFT"` |
| `level` | 0 | 值 == 0 |
| `bullet` | `false` | 值为 `false` |
| `bold` / `italic` / `underline` / `strike` | `false` | 值为 `false` |
| `spacing` | 无 | before/after/line 均无非默认值 |
| `spacing.before` | 0 | 值 == 0 |
| `spacing.after` | 0 | 值 == 0 |
| `spacing.line` | 1.0 | 值 == 1.0 |
| `dash`（边框） | `"solid"` | 存在 line 时始终输出 |
| `notes` | 无 | 空白或仅有空格 |
| `bg_color` | 透明 | 无背景填充色 |

---

## 5. 顶层结构

根级 JSON 对象表示整个演示文稿。

```jsonc
{
  // 必填：
  "slides": [ /* Slide[] — 至少 1 个 */ ],

  // 可选：
  "width":  12192000,         // 整数, EMU。默认：12192000 (16:9)
  "height": 6858000,          // 整数, EMU。默认：6858000 (16:9)
  "$schema": "https://...",   // 字符串, JSON Schema 引用
  "_comment": "..."           // 字符串, LLM 标注（builder 忽略）
}
```

| 字段 | 类型 | 必填 | 默认值 | 说明 |
|---|---|---|---|---|
| `slides` | array | **是** | — | Slide 对象数组（至少 1 项） |
| `width` | integer | 否 | 12192000 | 幻灯片宽度 (EMU) |
| `height` | integer | 否 | 6858000 | 幻灯片高度 (EMU) |
| `$schema` | string | 否 | — | JSON Schema `$id` 引用 |
| `_comment` | string | 否 | — | 任意标注 |

---

## 6. Slide 对象

`slides[]` 中的每一项代表一张幻灯片。

```jsonc
{
  // 必填：
  "index":  0,                // 整数，从 0 开始的幻灯片序号
  "shapes": [ /* Shape[] */ ], // 数组，按 z-order 排列（第一个 = 最底层）

  // 可选：
  "layout":    "Title Slide", // 字符串，幻灯片版式名称
  "bg_color":  "#0D1117",    // 颜色，背景填充
  "notes":     "...",         // 字符串，演讲者备注
  "_overlaps": [ /* Overlap[] */ ],  // 自动计算（只读）
  "_gaps":     [ /* Gap[] */ ],      // 自动计算（只读）
  "_comment":  "..."           // 字符串，LLM 标注
}
```

| 字段 | 类型 | 必填 | 默认值 | 说明 |
|---|---|---|---|---|
| `index` | integer | **是** | — | 幻灯片序号（0-based） |
| `shapes` | array | **是** | — | 形状列表，按 z-order 升序 |
| `layout` | string | 否 | — | 版式名称，如 `"Title Slide"`、`"Blank"` |
| `bg_color` | color | 否 | 透明 | 幻灯片背景色 |
| `notes` | string | 否 | — | 演讲者备注（非空时才输出） |
| `_overlaps` | array | 否 | — | **只读。** Parser 计算的重叠关系 |
| `_gaps` | array | 否 | — | **只读。** Parser 计算的间距关系 |
| `_comment` | string | 否 | — | LLM 标注 |

---

## 7. Shape 通用字段

每个 shape 对象（不论 `type` 为何）都共享以下字段：

```jsonc
{
  // 必填：
  "type": "text_box",         // 字符串，枚举：见 §8
  "bbox": {                   // 包围盒（均为整数，EMU）
    "left":   1100000,
    "top":    1200000,
    "width":  10000000,
    "height": 1200000
  },

  // 可选（通用）：
  "_id":       1,             // 整数，形状唯一 ID（只读）
  "name":      "Title",      // 字符串，形状名称
  "z":         2,             // 整数 ≥ 0，层叠顺序（越大越靠上）
  "rotation":  45.0,          // 数字，旋转角度（0 时省略）
  "flip_h":    true,          // 布尔，水平翻转（false 时省略）
  "flip_v":    false,         // 布尔，垂直翻转（false 时省略）
  "fill":      { /* Fill */ },  // 填充对象（无填充时省略）
  "line":      { /* Line */ },  // 边框对象（无边框时省略）
  "_comment":  "..."           // 字符串，LLM 标注
}
```

| 字段 | 类型 | 必填 | 默认值 | 说明 |
|---|---|---|---|---|
| `type` | string | **是** | — | `text_box`, `auto_shape`, `picture`, `table`, `group`, `placeholder` 之一 |
| `bbox` | object | **是** | — | `{left, top, width, height}` — 全部为整数 (EMU) |
| `_id` | integer | 否 | — | **只读。** 来自原始 PPTX 的唯一 ID |
| `name` | string | 否 | — | 来自原始 PPTX 的形状名称 |
| `z` | integer | 否 | 数组索引 | 层叠顺序；越大越靠前；不出现时按数组位置隐式确定 |
| `rotation` | number | 否 | 0 | 旋转角度（度，逆时针） |
| `flip_h` | boolean | 否 | false | 水平翻转 **（builder 忽略）** |
| `flip_v` | boolean | 否 | false | 垂直翻转 **（builder 忽略）** |
| `fill` | object | 否 | 无 | 填充样式 — 见 §10.1 |
| `line` | object | 否 | 无 | 边框/线条 — 见 §10.2 |
| `_comment` | string | 否 | — | LLM 标注 |

---

## 8. Shape 类型详解

### 8.1 `text_box` — 文本框

包含格式化段落的文本框。除通用字段外无额外必填字段。

**类型特有可选字段：**

| 字段 | 类型 | 说明 |
|---|---|---|
| `p` | array | Paragraph 对象数组 — 见 §9 |

```jsonc
{
  "type": "text_box",
  "bbox": { "left": 1100000, "top": 1200000, "width": 10000000, "height": 1200000 },
  "p": [
    { "align": "LEFT", "r": [{ "text": "你好", "font": "Microsoft YaHei", "size": 44, "bold": true, "color": "#FFFFFF" }] }
  ]
}
```

---

### 8.2 `auto_shape` — 自选图形

PowerPoint 内置自选图形（矩形、椭圆、箭头等）。

**类型特有可选字段：**

| 字段 | 类型 | 说明 |
|---|---|---|
| `subtype` | string | 自选图形类型枚举（见下表）。默认：`RECTANGLE` |
| `p` | array | Paragraph 对象数组 — 见 §9（形状包含文本时） |

**可用 `subtype` 值（共 33 种）：**

| 分类 | 可选值 |
|---|---|
| 基础 | `RECTANGLE`, `ROUNDED_RECTANGLE`, `OVAL`, `DIAMOND` |
| 三角形 | `TRIANGLE`, `RIGHT_TRIANGLE` |
| 多边形 | `PARALLELOGRAM`, `TRAPEZOID`, `HEXAGON`, `OCTAGON`, `PLUS`, `PENTAGON` |
| 星形 | `STAR_5`, `STAR_8`, `STAR_16` |
| 箭头 | `ARROW_RIGHT`, `ARROW_LEFT`, `ARROW_UP`, `ARROW_DOWN`, `CHEVRON` |
| 特殊 | `PIE`, `MOON`, `CLOUD`, `HEART`, `LIGHTNING_BOLT`, `SUN`, `SMILEY_FACE`, `NO_SYMBOL` |
| 3D | `CUBE`, `BEVEL`, `FOLDED_CORNER`, `PLAQUE`, `CAN` |

```jsonc
{
  "type": "auto_shape",
  "subtype": "ROUNDED_RECTANGLE",
  "bbox": { "left": 10600000, "top": 3400000, "width": 1400000, "height": 600000 },
  "fill": { "type": "solid", "color": "#DA3633" },
  "p": [
    { "align": "CENTER", "r": [{ "text": "NEW", "font": "Microsoft YaHei", "size": 18, "bold": true, "color": "#FFFFFF" }] }
  ]
}
```

---

### 8.3 `table` — 表格

包含行和单元格的表格。

**类型特有字段：**

| 字段 | 类型 | 必填 | 说明 |
|---|---|---|---|
| `rows` | array | 否 | TableRow 对象数组 |
| `col_widths` | array | 否 | 列宽数组（整数，EMU） |

**TableRow（表格行）：**

| 字段 | 类型 | 必填 | 说明 |
|---|---|---|---|
| `cells` | array | **是** | Cell 对象数组（至少 1 项） |
| `_comment` | string | 否 | LLM 标注 |

**Cell（单元格）：**

| 字段 | 类型 | 必填 | 默认值 | 说明 |
|---|---|---|---|---|
| `text` | string | **是** | — | 单元格文本内容 |
| `bold` | boolean | 否 | false | 加粗 |
| `color` | color | 否 | — | 文字颜色 |
| `fill` | color | 否 | — | 单元格背景色 |
| `align` | string | 否 | `"LEFT"` | 文字对齐：`LEFT`, `CENTER`, `RIGHT` |
| `row_span` | integer | 否 | 1 | 行合并 **（builder 忽略）** |
| `col_span` | integer | 否 | 1 | 列合并 **（builder 忽略）** |
| `font` | string | 否 | — | 字体名称 |
| `size` | number | 否 | — | 字号 (pt) |
| `_comment` | string | 否 | — | LLM 标注 |

```jsonc
{
  "type": "table",
  "bbox": { "left": 1100000, "top": 4200000, "width": 4800000, "height": 2200000 },
  "col_widths": [2400000, 2400000],
  "rows": [
    { "cells": [
      { "text": "指标", "bold": true, "color": "#FFFFFF", "fill": "#21262D" },
      { "text": "数值", "bold": true, "color": "#FFFFFF", "fill": "#21262D" }
    ]},
    { "cells": [
      { "text": "月活用户" },
      { "text": "2,847 万", "color": "#3FB950" }
    ]}
  ]
}
```

---

### 8.4 `picture` — 图片

图片占位符。Parser 提取图片元数据但不嵌入图片数据。

**类型特有可选字段：**

| 字段 | 类型 | 说明 |
|---|---|---|
| `src` | string | 图片文件路径。Parser 输出时设为 `""`——用户或 LLM 需填入实际路径后方可构建 |

```jsonc
{
  "type": "picture",
  "bbox": { "left": 6600000, "top": 4200000, "width": 5000000, "height": 2200000 },
  "src": "charts/q1_trend.png"
}
```

> **注意：** Parser 同时输出 `_image_content_type`（MIME 类型字符串）和 `_image_size`（字节数整数）作为只读元数据，builder 不使用这两个字段。

---

### 8.5 `group` — 组合

包含子形状的组合。子形状的坐标相对于组合的左上角。

| 字段 | 类型 | 必填 | 说明 |
|---|---|---|---|
| `shapes` | array | 否 | 子 Shape 对象数组（可递归嵌套） |

```jsonc
{
  "type": "group",
  "bbox": { "left": 1000000, "top": 1000000, "width": 5000000, "height": 3000000 },
  "shapes": [
    // 子形状坐标相对于组合的 (0, 0)
    { "type": "text_box", "bbox": { "left": 0, "top": 0, "width": 2000000, "height": 500000 }, "p": [...] }
  ]
}
```

> **Builder 限制：** python-pptx 不支持通过公开 API 创建组合。Builder 会将每个子形状以绝对坐标（组合原点 + 子形状偏移）直接添加到幻灯片上，组合的嵌套结构将丢失。

---

### 8.6 `placeholder` — 占位符

PowerPoint 占位符形状（标题、正文、内容等）。Parser 将占位符作为独立类型处理；builder 将其视为普通文本框处理。

**类型特有可选字段：**

| 字段 | 类型 | 说明 |
|---|---|---|
| `role` | string | 占位符角色 — 见下方枚举 |
| `p` | array | Paragraph 对象数组 — 见 §9 |

**`role` 枚举（11 种值）：**

| 值 | 含义 |
|---|---|
| `TITLE` | 标题占位符 |
| `BODY` | 正文文本 |
| `CENTER_TITLE` | 居中标题 |
| `SUBTITLE` | 副标题 |
| `CONTENT` | 通用内容 |
| `PICTURE` | 图片占位符 |
| `TABLE` | 表格占位符 |
| `CHART` | 图表占位符 |
| `DATE` | 日期字段 |
| `FOOTER` | 页脚文本 |
| `SLIDE_NUMBER` | 幻灯片编号 |

```jsonc
{
  "type": "placeholder",
  "role": "TITLE",
  "bbox": { "left": 914400, "top": 914400, "width": 9144000, "height": 1828800 },
  "p": [
    { "align": "CENTER", "r": [{ "text": "我的标题", "font": "Microsoft YaHei", "size": 44 }] }
  ]
}
```

---

## 9. 排版系统

`text_box`、`auto_shape` 和 `placeholder` 形状中的文本内容表示为**段落**（`p`）数组，每个段落包含**文本运行**（`r`）数组。

### 9.1 Paragraph — 段落

| 字段 | 类型 | 必填 | 默认值 | 说明 |
|---|---|---|---|---|
| `r` | array | **是** | — | Run 对象数组（至少 1 项） |
| `align` | string | 否 | `"LEFT"` | `LEFT`, `CENTER`, `RIGHT`, `JUSTIFY`, `DISTRIBUTE` |
| `level` | integer | 否 | 0 | 缩进级别（0–8） |
| `bullet` | boolean | 否 | false | 是否显示项目符号 **（builder 忽略）** |
| `spacing` | object | 否 | — | 段落间距 — 见下方 |
| `_comment` | string | 否 | — | LLM 标注 |

**Spacing 对象（段落间距）：**

| 字段 | 类型 | 必填 | 默认值 | 说明 |
|---|---|---|---|---|
| `before` | number | 否 | 0 | 段前间距 (EMU) **（builder 忽略）** |
| `after` | number | 否 | 0 | 段后间距 (EMU) **（builder 忽略）** |
| `line` | number | 否 | 1.0 | 行间距倍率 **（builder 忽略）** |

```jsonc
{
  "p": [
    {
      "align": "CENTER",
      "level": 0,
      "spacing": { "before": 127000, "after": 63500, "line": 1.5 },
      "r": [ /* ... */ ]
    }
  ]
}
```

### 9.2 Run — 文本运行

Run 是具有统一格式的最小文本单元。

| 字段 | 类型 | 必填 | 默认值 | 说明 |
|---|---|---|---|---|
| `text` | string | **是** | — | 文本内容（可为空字符串） |
| `font` | string | 否 | — | 字体名称（如 `"Arial"`、`"Microsoft YaHei"`） |
| `size` | number | 否 | — | 字号，单位为**磅 (pt)** |
| `bold` | boolean | 否 | false | 加粗 |
| `italic` | boolean | 否 | false | 斜体 |
| `underline` | boolean | 否 | false | 下划线 |
| `strike` | boolean | 否 | false | 删除线 |
| `color` | color | 否 | — | 文字颜色 |
| `href` | string | 否 | — | 超链接 URL |
| `_comment` | string | 否 | — | LLM 标注 |

```jsonc
{ "text": "加粗蓝色", "font": "Microsoft YaHei", "size": 18, "bold": true, "color": "#58A6FF" }
```

**注意：** Run 的属性为 `false` 或 `null` 时，会从 JSON 中**省略**。例如纯文本 run 如下：

```jsonc
{ "text": "纯文本" }
```

---

## 10. 填充与边框

### 10.1 Fill — 填充

控制形状背景填充。**不出现 = 无填充（透明）。**

| 字段 | 类型 | 必填 | 说明 |
|---|---|---|---|
| `type` | string | **是** | `"solid"`（纯色）, `"gradient"`（渐变）, `"none"`（无） |

**`type: "solid"` — 额外字段：**

| 字段 | 类型 | 必填 | 说明 |
|---|---|---|---|
| `color` | color | 否 | 填充颜色 |

**`type: "gradient"` — 额外字段：**

| 字段 | 类型 | 必填 | 默认值 | 说明 |
|---|---|---|---|---|
| `angle` | number | 否 | 90 | 渐变角度（度，90 = 从上到下） |
| `stops` | array | 否 | — | 渐变停止点对象数组 |

**渐变停止点（Gradient stop）：**

| 字段 | 类型 | 必填 | 说明 |
|---|---|---|---|
| `color` | color | **是** | 停止点颜色 |
| `pos` | number | **是** | 位置 0.0–1.0（0 = 起点，1 = 终点） |

```jsonc
// 纯色填充
{ "type": "solid", "color": "#58A6FF" }

// 渐变填充
{ "type": "gradient", "angle": 180, "stops": [
  { "color": "#0D1117", "pos": 0.0 },
  { "color": "#161B22", "pos": 1.0 }
]}

// 显式无填充
{ "type": "none" }
```

> **Builder 说明：** 超过两个停止点的渐变仅部分支持。Builder 创建基本渐变填充，但不应用 JSON 中的单个停止点颜色。

---

### 10.2 Line — 边框

控制形状边框/线条。**不出现 = 无边框。**

| 字段 | 类型 | 必填 | 默认值 | 说明 |
|---|---|---|---|---|
| `width` | number | 否 | — | 线宽 (EMU)。0 = 无边框 |
| `color` | color | 否 | — | 线条颜色 |
| `dash` | string | 否 | `"solid"` | 虚线样式 — 见下方枚举 **（builder 忽略）** |

**`dash` 枚举（5 种值）：**

| 值 | 视觉 |
|---|---|
| `solid` | ———————— |
| `dash` | ---- ---- |
| `dot` | · · · · · |
| `dash_dot` | ----·----· |
| `long_dash` | ——— ——— |

```jsonc
{ "width": 25400, "color": "#FF0000" }
// 2pt 红色边框（25400 EMU = 2pt）
```

---

## 11. 空间分析

Parser 自动计算每张幻灯片上形状之间的空间关系，以**只读**字段形式存储在 slide 对象中。

### 11.1 `_overlaps` — 重叠关系

检测包围盒相交的形状对。

**数组元素：**

| 字段 | 类型 | 说明 |
|---|---|---|
| `above` | integer | 上层形状（更靠近观察者）的 `_id` |
| `below` | integer | 下层形状的 `_id` |
| `region` | bbox | 交集区域的包围盒（相对于幻灯片） |

**层叠顺序逻辑：** `z` 值更大（无 `z` 时按数组索引越靠后）的形状被视为"上层"。

```jsonc
"_overlaps": [
  { "above": 3, "below": 1, "region": { "left": 1100000, "top": 1200000, "width": 10000000, "height": 1200000 } }
]
```

### 11.2 `_gaps` — 间距关系

检测**不重叠**且在正交轴方向投影有交集的形状对之间的最近水平和垂直间距。

**数组元素：**

| 字段 | 类型 | 说明 |
|---|---|---|
| `a` | integer | 参照形状的 `_id`（水平间距时为左侧，垂直间距时为上方） |
| `b` | integer | 相邻形状的 `_id`（水平间距时为右侧，垂直间距时为下方） |
| `dir` | string | `"h"` = 水平间距，`"v"` = 垂直间距 |
| `gap` | integer | 边缘到边缘的间距 (EMU) |

**计算规则：**

- 垂直间距 (`dir: "v"`)：形状 A 在 B 上方，水平投影重叠，且垂直方向不重叠。`gap = B.top - A.bottom`。
- 水平间距 (`dir: "h"`)：形状 A 在 B 左侧，垂直投影重叠，且水平方向不重叠。`gap = B.left - A.right`。
- 对于每个唯一的 `(a, b, dir)` 组合，仅保留**最小**间距值。

```jsonc
"_gaps": [
  { "a": 3, "b": 4, "dir": "v", "gap": 100000 },
  { "a": 5, "b": 7, "dir": "h", "gap": 700000 }
]
```

> **LLM 提示：** 这些字段帮助你理解现有布局——在添加或移动形状时，可以参考 gap 值来保持一致的间距。

---

## 12. Builder 行为边界

Builder（`cnppt/builder.py`）**不会**还原 JSON 中的所有字段。了解哪些字段被读取、哪些被忽略对于 LLM 编辑策略至关重要。

### Builder **读取并应用**的字段：

| 层级 | 字段 |
|---|---|
| 根级 | `width`, `height`, `slides` |
| Slide | `bg_color`, `shapes` |
| Shape | `type`, `bbox`, `subtype`, `rotation`, `fill`（type/color/angle）, `line`（width/color） |
| 文本 | `p[].r[].text`, `font`, `size`, `bold`, `italic`, `underline`, `strike`, `color`, `href` |
| 段落 | `align`, `level` |
| 表格 | `rows[].cells[].text`, `bold`, `color`, `size`, `font`, `align`, `fill`, `col_widths` |
| 图片 | `src` |

### Builder **忽略**的字段：

| 层级 | 字段 | 影响 |
|---|---|---|
| 根级 | `$schema`, `_comment` | 无效果 |
| Slide | `index`, `layout`, `notes`, `_overlaps`, `_gaps` | 版式名称丢失；备注丢失；幻灯片顺序按数组排列；空间数据仅供阅读 |
| Shape | `_id`, `name`, `z`, `flip_h`, `flip_v` | ID 和名称自动分配；z-order 按数组顺序；翻转不应用 |
| Shape | `role`（placeholder） | 占位符变为普通文本框；角色丢失 |
| Shape | `_image_content_type`, `_image_size`（picture） | 图片只读元数据；schema 已纳入白名单但 builder 不消费 |
| 段落 | `spacing`（before/after/line）, `bullet` | 段落间距和项目符号不还原 |
| 边框 | `dash` | 边框虚线样式不还原 |
| 填充 | `stops`（gradient） | 多停止点渐变被简化为基本渐变 |
| 单元格 | `row_span`, `col_span` | 单元格合并不还原 |
| 组合 | （group 结构） | 子元素独立添加；组合嵌套丢失 |

### 对 LLM 编辑的影响：

1. **可靠编辑：** 修改 `text`、`size`、`bold`、`italic`、`color`、`href`、`fill`（纯色）、`line`（width/color）、`bbox`、`rotation` 和 `align` 在往返中能够保留。
2. **非持久编辑：** 设置 `layout`、`notes`、`spacing`、`bullet`、`dash`、`flip_h`、`flip_v`、`row_span` 或 `col_span` **不会**反映在输出的 PPTX 中。
3. **幻灯片顺序：** Builder 按 `slides[]` 数组中的顺序创建幻灯片。`index` 字段仅作描述用途——修改它不会重新排序幻灯片。

---

## 13. 完整示例

以下解析 `cnppt/example.json`，一份季度总结的封面幻灯片。

**幻灯片概览：**

| 属性 | 值 | 含义 |
|---|---|---|
| `index` | 0 | 第一页 |
| `layout` | Title Slide | PowerPoint 版式名称 |
| `bg_color` | `#0D1117` | 深色背景 |
| `width` × `height` | 12192000 × 6858000 | 16:9 宽屏 |

**形状（从后到前）：**

| `_id` | 类型 | 名称 | 用途 |
|---|---|---|---|
| 1 | `auto_shape` | Background | 全屏渐变背景（无 subtype → 默认 RECTANGLE） |
| 2 | `auto_shape` | Accent Bar | 纵向窄装饰条（蓝色，`RECTANGLE`） |
| 3 | `text_box` | Title | 主标题："Q1 2025 季度总结"（44pt, 白色, 粗体） |
| 4 | `text_box` | Subtitle | 副标题："产品线营收与用户增长概览"（18pt, 灰色） |
| 5 | `text_box` | Left Header | 左侧分区标题："核心指标"（24pt, 蓝色, 粗体） |
| 6 | `table` | Metrics | 4 行表格，含表头和绿色指标数值 |
| 7 | `text_box` | Right Header | 右侧分区标题："增长趋势"（24pt, 蓝色, 粗体） |
| 8 | `picture` | Trend Chart | 趋势图图片占位符 |
| 9 | `auto_shape` | Badge NEW | 红色圆角矩形徽章，含 "NEW" 文字 |

**空间分析（节选）：**

```
_overlaps (2):
  Title (3) 盖在 Background (1) 上 → region: 1100000,1200000 10000000×1200000
  Badge (9) 盖在 Chart (8)   上 → region: 10600000,4200000 1000000×1400000

_gaps (6):
  v: Title(3) → Subtitle(4)    gap=100000   (紧凑间距)
  v: LeftHead(5) → Metrics(6)  gap=200000   (标题→表格)
  v: RightHead(7) → Badge(9)   gap=200000   (标题→徽章，一致！)
  v: Subtitle(4) → LeftHead(5) gap=400000   (分区间隔)
  h: LeftHead(5) → RightHead(7) gap=700000  (列间距)
  h: Metrics(6) → Chart(8)     gap=700000   (列间距，一致！)
```

---

## 14. LLM 使用指南

### 推荐工作流程

1. **理解现有布局：** 阅读 `_overlaps` 和 `_gaps` 来了解间距模式和元素关系。
2. **保持空间一致性：** 添加新形状时，匹配已有的 `gap` 值以保持间距一致。
3. **编辑内容字段：** 修改 `p[].r[].text` 来更改文本，修改 `fill.color` 来更改颜色，修改 `bbox` 来重新定位。
4. **不修改只读字段：** 不要编辑 `_id`、`_overlaps` 或 `_gaps`。Parser 会自动重新计算。
5. **添加新形状：** 在 `shapes[]` 末尾追加新的 `type`、`bbox` 和必要的类型特有字段。Builder 按 z-order 添加。

### 编辑最佳实践

| 目标 | 操作 |
|---|---|
| 修改文字 | 修改已有形状的 `p[].r[].text` |
| 修改字体/大小/颜色 | 修改 `r[].font`、`r[].size`、`r[].color` |
| 加粗/斜体 | 将 `r[].bold` 或 `r[].italic` 设为 `true` |
| 移动形状 | 更新 `bbox.left` 和 `bbox.top` |
| 调整大小 | 更新 `bbox.width` 和 `bbox.height` |
| 添加新文本框 | 在 `shapes[]` 中追加一条 `text_box` shape |
| 修改背景色 | 在 slide 上设置 `bg_color` |
| 修改幻灯片尺寸 | 在根级设置 `width`/`height` |
| 添加超链接 | 在 `r[].href` 中设置 URL |

### 校验

编辑 JSON 后，运行 `cnppt validate data.json` 确保结果符合 schema 后再构建 PPTX。

---

> **Schema：** `cnppt/schema.json` — 规范 JSON Schema v2 定义
> **CLI 参考：** `docs/cli-reference.zh.md`
> **示例：** `cnppt/example.json`