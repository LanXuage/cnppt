# CNPPT CLI Command Reference

> **Version:** 0.1.0
> **Entry point:** `cnppt` (registered via `pyproject.toml` as `cnppt.cli:main`)

---

## Overview

CNPPT provides four CLI sub-commands for the PPTX ↔ JSON conversion pipeline:

| Command | Input → Output | Purpose |
|---|---|---|
| `cnppt to-json` | PPTX → JSON | Parse a PPTX file into the LLM-friendly intermediate format |
| `cnppt from-json` | JSON → PPTX | Build a PPTX file from the intermediate format JSON |
| `cnppt roundtrip` | PPTX → JSON → PPTX | Verify data fidelity through a full roundtrip |
| `cnppt validate` | JSON | Validate a JSON file against the CNPPT schema |

---

## Installation

```bash
# From source (development install)
pip install -e .

# Requires Python 3.11+
python --version
```

After installation, the `cnppt` command is available in your shell.

---

## Commands

### `cnppt to-json`

Parse a PPTX file into the CNPPT intermediate JSON format.

```
Usage: cnppt to-json [OPTIONS] INPUT

  Parse a PPTX file into the LLM-friendly JSON intermediate format.

Arguments:
  INPUT   Path to the input .pptx file  [required]

Options:
  -o, --output PATH   Output JSON file path. If omitted, output is written to stdout.
  --help              Show this message and exit.
```

**Examples:**

```bash
# Parse and print to stdout
cnppt to-json presentation.pptx

# Parse and save to a file
cnppt to-json presentation.pptx -o output.json

# Pipe to another tool
cnppt to-json presentation.pptx | python -m json.tool > formatted.json
```

**Exit codes:**

| Code | Meaning |
|---|---|
| 0 | Success |
| 1 | Parse error (e.g., invalid PPTX file, corrupted data) |

---

### `cnppt from-json`

Build a PPTX file from a CNPPT intermediate JSON file.

```
Usage: cnppt from-json [OPTIONS] INPUT

  Build a PPTX file from the JSON intermediate format.

Arguments:
  INPUT   Path to the input .json file  [required]

Options:
  -o, --output PATH   Output PPTX file path  [required]
  --help              Show this message and exit.
```

**Examples:**

```bash
# Build a PPTX from JSON
cnppt from-json edited.json -o final.pptx

# Build with absolute paths
cnppt from-json /path/to/data.json -o /path/to/output.pptx
```

**Exit codes:**

| Code | Meaning |
|---|---|
| 0 | Success |
| 1 | JSON parse error (invalid syntax) or schema validation failure or PPTX build failure |

**Note:** The `-o` / `--output` flag is **required**. The JSON is validated against `cnppt/schema.json` before building.

---

### `cnppt roundtrip`

Perform a full PPTX → JSON → PPTX roundtrip to verify data fidelity.

```
Usage: cnppt roundtrip [OPTIONS] INPUT

  Roundtrip test: PPTX → JSON → PPTX.

Arguments:
  INPUT   Path to the input .pptx file  [required]

Options:
  -o, --output PATH   Output PPTX file path  [required]
  --help              Show this message and exit.
```

**Examples:**

```bash
# Test roundtrip fidelity
cnppt roundtrip presentation.pptx -o roundtrip-output.pptx
```

**Output includes real-time progress:**

```
① Parsing PPTX...
   Parsed 3 slides
② Building PPTX...
✓ Roundtrip complete — roundtrip-output.pptx
```

**Exit codes:**

| Code | Meaning |
|---|---|
| 0 | Success |
| 1 | Parse failure or build failure |

---

### `cnppt validate`

Validate a JSON file against the CNPPT intermediate format schema.

```
Usage: cnppt validate [OPTIONS] INPUT

  Validate a JSON file against the CNPPT intermediate format schema.

Arguments:
  INPUT   Path to the input .json file  [required]

Options:
  --help  Show this message and exit.
```

**Examples:**

```bash
# Validate before building
cnppt validate edited.json

# Check format compliance
cnppt validate output.json
```

**Success output:**

```
✓ Validation passed — 3 slides, 12 shapes
```

**Failure output:**

```
❌ Invalid JSON — Expecting value: line 42 column 5 (char 1024)
```

or

```
❌ Schema validation failed — 'shapes' is a required property
```

**Exit codes:**

| Code | Meaning |
|---|---|
| 0 | Validation passed |
| 1 | Invalid JSON syntax or schema validation failure |

---

## Common Workflows

### Typical LLM editing pipeline

```bash
# 1. Parse PPTX to JSON
cnppt to-json template.pptx -o draft.json

# 2. (LLM or human edits draft.json)

# 3. Validate the edited JSON
cnppt validate draft.json

# 4. Build final PPTX
cnppt from-json draft.json -o final.pptx
```

### Batch processing multiple files

```bash
# Convert all PPTX files in a directory to JSON
for f in *.pptx; do
  cnppt to-json "$f" -o "${f%.pptx}.json"
done
```

### Pipe-based workflow (no intermediate files)

```bash
# Edit with jq and build directly
cnppt to-json template.pptx | \
  jq '.slides[0].shapes[0].p[0].r[0].text = "New Title"' | \
  tee /dev/stderr | \
  # (would need from-json with stdin support — currently requires a file)
```

> **Note:** `cnppt from-json` currently requires a file path for input. Use `cnppt to-json ... -o tmp.json` for intermediate saving.

---

## Error Messages

CNPPT uses descriptive error messages prefixed with `Error:`:

| Pattern | Cause |
|---|---|
| `Error: 解析 PPTX 失败 — ...` | Invalid or corrupted PPTX file |
| `Error: 非合法 JSON — ...` | JSON syntax error in input file |
| `Error: 校验失败 — ...` | JSON does not conform to the CNPPT schema |
| `Error: 构建 PPTX 失败 — ...` | Build error (e.g., invalid coordinates, missing required fields) |

---

## Environment

| Requirement | Minimum |
|---|---|
| Python | 3.11+ |
| python-pptx | 0.6.21+ |
| click | 8.0+ |
| jsonschema | 4.0+ |

---

> **Format Specification:** `docs/format-spec.en.md`
> **JSON Schema:** `cnppt/schema.json`
> **Example JSON:** `cnppt/example.json`