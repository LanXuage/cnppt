# CNPPT — PPTX ↔ LLM 中间格式转换工具

将 PPTX 解析为 LLM 友好的 JSON 中间格式，支持编辑后还原为 PPTX。

## 特性

- **PPTX → JSON 解析** — 提取所有形状（文本框、自选图形、表格、图片、组合）、文本格式、布局信息
- **空间感知** — 自动计算形状间的重叠关系和间距，辅助 LLM 理解布局
- **JSON → PPTX 构建** — 将编辑后的 JSON 还原为完整 PPTX，保留文本、格式、边框、旋转属性
- **Schema 校验** — 内置 JSON Schema，确保数据格式正确
- **往返测试** — PPTX → JSON → PPTX 完整闭环验证

## 快速开始

```bash
# 安装
pip install -e .

# PPTX → JSON
cnppt to-json template.pptx -o draft.json

# LLM 或人工编辑 draft.json...

# 校验 JSON 格式
cnppt validate draft.json

# JSON → PPTX
cnppt from-json draft.json -o final.pptx

# 往返测试（验证数据保真度）
cnppt roundtrip template.pptx -o roundtrip.pptx
```

## 工作流程

```
┌──────────┐    to-json    ┌───────────┐    LLM 编辑    ┌───────────┐    from-json    ┌──────────┐
│  .pptx   │ ────────────→ │  .json     │ ────────────→ │  .json     │ ────────────→ │  .pptx   │
│ (原始)   │               │ (中间格式) │               │ (编辑后)   │               │ (最终)   │
└──────────┘               └───────────┘               └───────────┘               └──────────┘
```

## 坐标体系

所有坐标使用 EMU（1 英寸 = 914,400 EMU，16:9 幻灯片 ≈ 12192000 × 6858000）。字号使用 pt。

## 中间格式示例

```jsonc
{
  "width": 12192000,
  "height": 6858000,
  "slides": [
    {
      "index": 0,
      "bg_color": "#0D1117",
      "shapes": [
        {
          "type": "text_box",
          // 位置（left, top）和尺寸（width, height）— EMU
          "bbox": { "left": 1100000, "top": 1200000, "width": 10000000, "height": 1200000 },
          "p": [
            {
              "align": "LEFT",
              "r": [
                // 字号 pt，颜色 #RRGGBB
                { "text": "Q1 2025 季度总结", "font": "Microsoft YaHei", "size": 44, "bold": true, "color": "#FFFFFF" }
              ]
            }
          ]
        },
        {
          "type": "table",
          "bbox": { "left": 1100000, "top": 4200000, "width": 4800000, "height": 2200000 },
          "col_widths": [2400000, 2400000],
          "rows": [
            { "cells": [
              { "text": "指标", "bold": true, "color": "#FFFFFF", "fill": "#21262D" },
              { "text": "数值", "bold": true, "color": "#FFFFFF", "fill": "#21262D" }
            ]},
            { "cells": [{ "text": "月活用户" }, { "text": "2,847 万", "color": "#3FB950" }] }
          ]
        }
      ],
      // 自动计算的空间信息（只读，LLM 无需编辑）
      "_overlaps": [{ "above": 1, "below": 2, "region": { /* bbox */ } }],
      "_gaps": [{ "a": 1, "b": 2, "dir": "v", "gap": 100000 }]
    }
  ]
}
```

更多格式细节见完整示例 `cnppt/example.json`。

## 依赖

- Python **3.11+**
- `python-pptx >= 0.6.21`
- `click >= 8.0`
- `jsonschema >= 4.0`

## 文档

| 文档 | 语言 | 路径 |
|---|---|---|
| 格式规范说明书 | 中文 | [`docs/format-spec.zh.md`](docs/format-spec.zh.md) |
| Format Specification | English | [`docs/format-spec.en.md`](docs/format-spec.en.md) |
| CLI 命令参考 | 中文 | [`docs/cli-reference.zh.md`](docs/cli-reference.zh.md) |
| CLI Command Reference | English | [`docs/cli-reference.en.md`](docs/cli-reference.en.md) |
| JSON Schema | — | [`cnppt/schema.json`](cnppt/schema.json) |
| 完整示例 | — | [`cnppt/example.json`](cnppt/example.json) |

## 项目结构

```
cnppt/
├── cnppt/                  # 核心代码
│   ├── __init__.py
│   ├── parser.py           # PPTX → dict 解析器
│   ├── builder.py          # dict → PPTX 构建器
│   ├── validate.py         # JSON Schema 校验
│   ├── spatial.py          # 空间分析（重叠/间距）
│   ├── cli.py              # CLI 入口（click）
│   ├── schema.json         # 中间格式 JSON Schema
│   └── example.json        # 完整示例
├── tests/                  # 测试套件
│   ├── test_parser.py
│   ├── test_builder.py
│   ├── test_roundtrip.py
│   └── test_spatial.py
├── docs/                   # 文档
│   ├── format-spec.zh.md
│   ├── format-spec.en.md
│   ├── cli-reference.zh.md
│   └── cli-reference.en.md
├── pyproject.toml
└── README.md
```

## 运行测试

```bash
pytest
```

## License

MIT