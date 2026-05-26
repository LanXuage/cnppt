# CNPPT CLI 命令参考

> **版本：** 0.1.0
> **入口：** `cnppt`（通过 `pyproject.toml` 注册为 `cnppt.cli:main`）

---

## 概览

CNPPT 提供四个 CLI 子命令，覆盖 PPTX ↔ JSON 转换管线：

| 命令 | 输入 → 输出 | 用途 |
|---|---|---|
| `cnppt to-json` | PPTX → JSON | 将 PPTX 文件解析为 LLM 友好的中间格式 |
| `cnppt from-json` | JSON → PPTX | 从中间格式 JSON 构建 PPTX 文件 |
| `cnppt roundtrip` | PPTX → JSON → PPTX | 完整往返测试，验证数据保真度 |
| `cnppt validate` | JSON | 校验 JSON 文件是否符合 CNPPT Schema |

---

## 安装

```bash
# 从源码安装（开发模式）
pip install -e .

# 需要 Python 3.11+
python --version
```

安装后，`cnppt` 命令即可在终端中使用。

---

## 命令详解

### `cnppt to-json`

将 PPTX 文件解析为 CNPPT 中间 JSON 格式。

```
用法: cnppt to-json [参数] INPUT

  将 PPTX 文件解析为 LLM 友好的 JSON 中间格式。

参数:
  INPUT   输入的 .pptx 文件路径  [必填]

选项:
  -o, --output PATH   输出 JSON 文件路径。省略时输出到 stdout。
  --help              显示帮助信息并退出。
```

**示例：**

```bash
# 解析并输出到 stdout
cnppt to-json presentation.pptx

# 解析并保存到文件
cnppt to-json presentation.pptx -o output.json

# 管道给其他工具
cnppt to-json presentation.pptx | python -m json.tool > formatted.json
```

**退出码：**

| 码 | 含义 |
|---|---|
| 0 | 成功 |
| 1 | 解析错误（如无效的 PPTX 文件、损坏的数据） |

---

### `cnppt from-json`

从 CNPPT 中间格式 JSON 构建 PPTX 文件。

```
用法: cnppt from-json [参数] INPUT

  将 JSON 中间格式构建为 PPTX 文件。

参数:
  INPUT   输入的 .json 文件路径  [必填]

选项:
  -o, --output PATH   输出 PPTX 文件路径  [必填]
  --help              显示帮助信息并退出。
```

**示例：**

```bash
# 从 JSON 构建 PPTX
cnppt from-json edited.json -o final.pptx

# 使用绝对路径
cnppt from-json /path/to/data.json -o /path/to/output.pptx
```

**退出码：**

| 码 | 含义 |
|---|---|
| 0 | 成功 |
| 1 | JSON 解析错误（语法无效）、Schema 校验失败或 PPTX 构建失败 |

**注意：** `-o` / `--output` 选项为**必填**。构建前会使用 `cnppt/schema.json` 校验 JSON。

---

### `cnppt roundtrip`

执行完整的 PPTX → JSON → PPTX 往返，验证数据保真度。

```
用法: cnppt roundtrip [参数] INPUT

  往返测试：PPTX → JSON → PPTX。

参数:
  INPUT   输入的 .pptx 文件路径  [必填]

选项:
  -o, --output PATH   输出 PPTX 文件路径  [必填]
  --help              显示帮助信息并退出。
```

**示例：**

```bash
# 测试往返保真度
cnppt roundtrip presentation.pptx -o roundtrip-output.pptx
```

**输出包含实时进度：**

```
① 解析 PPTX...
   已解析 3 页
② 构建 PPTX...
✓ 往返完成 — roundtrip-output.pptx
```

**退出码：**

| 码 | 含义 |
|---|---|
| 0 | 成功 |
| 1 | 解析失败或构建失败 |

---

### `cnppt validate`

校验 JSON 文件是否符合 CNPPT 中间格式 Schema。

```
用法: cnppt validate [参数] INPUT

  校验 JSON 文件是否符合 CNPPT 中间格式。

参数:
  INPUT   输入的 .json 文件路径  [必填]

选项:
  --help  显示帮助信息并退出。
```

**示例：**

```bash
# 构建前先校验
cnppt validate edited.json

# 检查格式合规性
cnppt validate output.json
```

**成功输出：**

```
✓ 校验通过 — 3 页, 12 个元素
```

**失败输出：**

```
❌ 非合法 JSON — Expecting value: line 42 column 5 (char 1024)
```

或

```
❌ Schema 校验失败 — 'shapes' is a required property
```

**退出码：**

| 码 | 含义 |
|---|---|
| 0 | 校验通过 |
| 1 | JSON 语法无效或 Schema 校验失败 |

---

## 常用工作流程

### 典型的 LLM 编辑流程

```bash
# 1. 解析 PPTX 为 JSON
cnppt to-json template.pptx -o draft.json

# 2. （LLM 或人工编辑 draft.json）

# 3. 校验编辑后的 JSON
cnppt validate draft.json

# 4. 构建最终 PPTX
cnppt from-json draft.json -o final.pptx
```

### 批量处理多个文件

```bash
# 将目录中所有 PPTX 文件转为 JSON
for f in *.pptx; do
  cnppt to-json "$f" -o "${f%.pptx}.json"
done
```

### 管道工作流（无中间文件）

```bash
# 用 jq 编辑后直接构建
cnppt to-json template.pptx | \
  jq '.slides[0].shapes[0].p[0].r[0].text = "新标题"' | \
  tee /dev/stderr | \
  # （from-json 需要文件路径输入 — 当前暂不支持 stdin）
```

> **注意：** `cnppt from-json` 当前要求输入为文件路径。如需管道输入，先用 `cnppt to-json ... -o tmp.json` 保存中间文件。

---

## 错误信息

CNPPT 使用前缀为 `Error:` 的描述性错误信息：

| 信息模式 | 原因 |
|---|---|
| `Error: 解析 PPTX 失败 — ...` | PPTX 文件无效或损坏 |
| `Error: 非合法 JSON — ...` | 输入文件 JSON 语法错误 |
| `Error: 校验失败 — ...` | JSON 不符合 CNPPT Schema |
| `Error: 构建 PPTX 失败 — ...` | 构建错误（如无效坐标、缺少必填字段） |

---

## 运行环境

| 依赖 | 最低版本 |
|---|---|
| Python | 3.11+ |
| python-pptx | 0.6.21+ |
| click | 8.0+ |
| jsonschema | 4.0+ |

---

> **格式说明书：** `docs/format-spec.zh.md`
> **JSON Schema：** `cnppt/schema.json`
> **示例 JSON：** `cnppt/example.json`