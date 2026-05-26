"""CLI 入口 — click 命令组。

Commands:
    cnppt to-json    input.pptx [-o output.json]
    cnppt from-json  input.json [-o output.pptx]
    cnppt roundtrip  input.pptx [-o output.pptx]
    cnppt validate   input.json
"""

from __future__ import annotations

import json
import sys
from pathlib import Path

import click

from cnppt.parser import parse
from cnppt.builder import build
from cnppt.validate import validate as validate_data, to_json as _to_json


@click.group()
def main() -> None:
    """CNPPT — PPTX ↔ LLM 中间格式转换工具。"""


@main.command("to-json")
@click.argument("input", type=click.Path(exists=True, path_type=Path))
@click.option(
    "-o", "--output", type=click.Path(path_type=Path),
    help="输出 JSON 文件路径。不指定时输出到 stdout。",
)
def cmd_to_json(input: Path, output: Path | None) -> None:
    """将 PPTX 文件解析为 LLM 友好的 JSON 中间格式。"""
    try:
        data = parse(input)
    except Exception as e:
        click.echo(f"Error: 解析 PPTX 失败 — {e}", err=True)
        sys.exit(1)

    json_str = _to_json(data)

    if output:
        output.write_text(json_str, encoding="utf-8")
        click.echo(f"✓ 已输出到 {output}")
    else:
        click.echo(json_str)


@main.command("from-json")
@click.argument("input", type=click.Path(exists=True, path_type=Path))
@click.option(
    "-o", "--output", type=click.Path(path_type=Path),
    required=True, help="输出 PPTX 文件路径。",
)
def cmd_from_json(input: Path, output: Path) -> None:
    """将 JSON 中间格式构建为 PPTX 文件。"""
    try:
        data = json.loads(input.read_text(encoding="utf-8"))
        validate_data(data)
    except json.JSONDecodeError as e:
        click.echo(f"Error: 非合法 JSON — {e}", err=True)
        sys.exit(1)
    except Exception as e:
        click.echo(f"Error: 校验失败 — {e}", err=True)
        sys.exit(1)

    try:
        build(data, output)
    except Exception as e:
        click.echo(f"Error: 构建 PPTX 失败 — {e}", err=True)
        sys.exit(1)

    click.echo(f"✓ 已输出到 {output}")


@main.command("roundtrip")
@click.argument("input", type=click.Path(exists=True, path_type=Path))
@click.option(
    "-o", "--output", type=click.Path(path_type=Path),
    required=True, help="输出 PPTX 文件路径。",
)
def cmd_roundtrip(input: Path, output: Path) -> None:
    """往返测试：PPTX → JSON → PPTX。"""
    click.echo("① 解析 PPTX...")
    try:
        data = parse(input)
    except Exception as e:
        click.echo(f"Error: 解析失败 — {e}", err=True)
        sys.exit(1)

    click.echo(f"   已解析 {len(data.get('slides', []))} 页")

    click.echo("② 构建 PPTX...")
    try:
        build(data, output)
    except Exception as e:
        click.echo(f"Error: 构建失败 — {e}", err=True)
        sys.exit(1)

    click.echo(f"✓ 往返完成 — {output}")


@main.command("validate")
@click.argument("input", type=click.Path(exists=True, path_type=Path))
def cmd_validate(input: Path) -> None:
    """校验 JSON 文件是否符合 CNPPT 中间格式。"""
    try:
        data = json.loads(input.read_text(encoding="utf-8"))
    except json.JSONDecodeError as e:
        click.echo(f"❌ 非合法 JSON — {e}", err=True)
        sys.exit(1)

    try:
        validate_data(data)
    except Exception as e:
        click.echo(f"❌ Schema 校验失败 — {e}", err=True)
        sys.exit(1)

    slides_count = len(data.get("slides", []))
    shapes_total = sum(len(s.get("shapes", [])) for s in data.get("slides", []))
    click.echo(f"✓ 校验通过 — {slides_count} 页, {shapes_total} 个元素")