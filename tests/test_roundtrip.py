"""端到端往返测试 — PPTX → JSON → PPTX → JSON，验证数据一致性。

核心测试策略：
1. 对每个 PPTX fixture，执行 parse → build → parse 循环
2. 比较首次和末次解析的 JSON，排除自动分配/计算字段
3. 确保关键数据（文本、类型、位置、格式）在往返中不丢失
"""

from __future__ import annotations

import io
import tempfile
from pathlib import Path
from typing import Any

import pytest
from cnppt.parser import parse
from cnppt.builder import build
from cnppt.validate import validate


# ── 辅助函数 ────────────────────────────────────────────────


def _roundtrip_parse(data: dict[str, Any]) -> dict[str, Any]:
    """执行 build → parse 循环，返回重新解析的 dict。"""
    with tempfile.NamedTemporaryFile(suffix=".pptx", delete=False) as f:
        tmppath = f.name
    try:
        build(data, tmppath)
        return parse(tmppath)
    finally:
        Path(tmppath).unlink(missing_ok=True)


def _strip_shape(sd: dict[str, Any]) -> dict[str, Any]:
    """去除自动分配/计算的字段，只保留内容相关的字段。"""
    out = {}
    for k, v in sd.items():
        # 跳过自动生成字段
        if k.startswith("_") or k in ("name",):
            continue
        if k == "p":
            out[k] = [_strip_paragraph(p) for p in v]
        elif k == "rows":
            out[k] = [
                {"cells": [{"text": c.get("text", ""), **{ck: cv for ck, cv in c.items() if ck != "text"}} for c in r.get("cells", [])]}
                for r in v
            ]
        elif k == "bbox":
            out[k] = {bk: bv for bk, bv in v.items()}
        else:
            out[k] = v
    return out


def _strip_paragraph(pd: dict[str, Any]) -> dict[str, Any]:
    """去除段落中自动分配的字段。"""
    out: dict[str, Any] = {}
    for k, v in pd.items():
        if k.startswith("_"):
            continue
        if k == "r":
            out[k] = [{rk: rv for rk, rv in rd.items() if not rk.startswith("_")} for rd in v]
        else:
            out[k] = v
    return out


def _strip_slide(sd: dict[str, Any]) -> dict[str, Any]:
    """去除 slide 中自动计算的字段。"""
    out: dict[str, Any] = {"index": sd["index"]}
    for k, v in sd.items():
        if k.startswith("_") or k in ("name",):
            continue
        if k == "shapes":
            out[k] = [_strip_shape(s) for s in v]
        else:
            out[k] = v
    return out


def _strip_doc(data: dict[str, Any]) -> dict[str, Any]:
    """去除整个文档中自动计算的字段。"""
    out: dict[str, Any] = {}
    for k, v in data.items():
        if k.startswith("_"):
            continue
        if k == "slides":
            out[k] = [_strip_slide(s) for s in v]
        else:
            out[k] = v
    return out


# ── 往返测试 ────────────────────────────────────────────────


def test_roundtrip_text_box(pptx_text_box_only_bytes):
    """文本框往返不丢失文本内容。"""
    d1 = parse(io.BytesIO(pptx_text_box_only_bytes))
    validate(d1)
    d2 = _roundtrip_parse(d1)
    validate(d2)

    s1 = _strip_doc(d1)
    s2 = _strip_doc(d2)
    assert s1 == s2, f"Roundtrip mismatch:\n  original: {s1}\n  result:   {s2}"


def test_roundtrip_rich_text(pptx_rich_text_bytes):
    """富文本（多段落、粗体斜体、颜色）往返不丢失格式。"""
    d1 = parse(io.BytesIO(pptx_rich_text_bytes))
    validate(d1)
    d2 = _roundtrip_parse(d1)
    validate(d2)

    s1 = _strip_doc(d1)
    s2 = _strip_doc(d2)
    # 比较段落文本和格式
    shapes1 = s1["slides"][0]["shapes"]
    shapes2 = s2["slides"][0]["shapes"]
    assert len(shapes1) == len(shapes2)

    # 第一个 shape（文本框）
    p1 = shapes1[0]["p"]
    p2 = shapes2[0]["p"]
    assert len(p1) == len(p2)
    # 比较第一个段落
    assert p1[0]["r"] == p2[0]["r"]
    # 比较第二个段落（多 run）
    assert p1[1]["r"] == p2[1]["r"]


def test_roundtrip_multi_shape(pptx_shapes_bytes):
    """多形状页面往返：shape 数量、类型、表格内容一致。"""
    d1 = parse(io.BytesIO(pptx_shapes_bytes))
    validate(d1)
    d2 = _roundtrip_parse(d1)
    validate(d2)

    shapes1 = d1["slides"][0]["shapes"]
    shapes2 = d2["slides"][0]["shapes"]
    assert len(shapes1) == len(shapes2)

    types1 = sorted(s["type"] for s in shapes1)
    types2 = sorted(s["type"] for s in shapes2)
    assert types1 == types2

    # 验证表格数据
    tables1 = [s for s in shapes1 if s["type"] == "table"]
    tables2 = [s for s in shapes2 if s["type"] == "table"]
    assert len(tables1) == len(tables2)
    if tables1:
        cells1 = [[c["text"] for c in r["cells"]] for r in tables1[0]["rows"]]
        cells2 = [[c["text"] for c in r["cells"]] for r in tables2[0]["rows"]]
        assert cells1 == cells2


def test_roundtrip_fill_and_line(pptx_shapes_bytes):
    """往返后填充和边框颜色不丢失。"""
    d1 = parse(io.BytesIO(pptx_shapes_bytes))
    d2 = _roundtrip_parse(d1)

    # 找到有 fill 的 shape
    for s1 in d1["slides"][0]["shapes"]:
        if s1.get("fill", {}).get("color"):
            f1_color = s1["fill"]["color"]
            # 在 d2 中找同名 shape（通过 type + fill.color 匹配）
            for s2 in d2["slides"][0]["shapes"]:
                if s2.get("fill", {}).get("color") == f1_color:
                    assert s2["fill"]["type"] == s1["fill"]["type"]
                    break
            else:
                pytest.fail(f"Fill color {f1_color} not found in roundtrip output")


def test_roundtrip_overlap(pptx_overlap_bytes):
    """重叠页面往返：shape 数量和 overlap 检测保留。"""
    d1 = parse(io.BytesIO(pptx_overlap_bytes))
    validate(d1)
    d2 = _roundtrip_parse(d1)
    validate(d2)

    assert len(d1["slides"][0]["shapes"]) == len(d2["slides"][0]["shapes"])
    # overlaps 应在往返后仍被检测到
    assert "_overlaps" in d2["slides"][0]


def test_roundtrip_multi_slide(pptx_multi_slide_bytes):
    """多页 PPTX 往返：页数一致。"""
    d1 = parse(io.BytesIO(pptx_multi_slide_bytes))
    validate(d1)
    d2 = _roundtrip_parse(d1)
    validate(d2)

    assert len(d1["slides"]) == len(d2["slides"])
    for i in range(len(d1["slides"])):
        assert d1["slides"][i]["index"] == d2["slides"][i]["index"]


def test_roundtrip_dimensions_preserved(pptx_text_box_only_bytes):
    """幻灯片尺寸在往返中保留。"""
    d1 = parse(io.BytesIO(pptx_text_box_only_bytes))
    d2 = _roundtrip_parse(d1)
    assert d2.get("width") == d1.get("width")
    assert d2.get("height") == d1.get("height")


def test_roundtrip_empty_slide(empty_pptx_bytes):
    """空白 slide 往返。"""
    d1 = parse(io.BytesIO(empty_pptx_bytes))
    validate(d1)
    d2 = _roundtrip_parse(d1)
    validate(d2)
    assert len(d1["slides"]) == len(d2["slides"])
    assert d1["slides"][0]["shapes"] == d2["slides"][0]["shapes"]


def test_roundtrip_output_valid(pptx_shapes_bytes):
    """往返后的 JSON 仍然通过 schema 校验。"""
    d1 = parse(io.BytesIO(pptx_shapes_bytes))
    d2 = _roundtrip_parse(d1)
    validate(d2)  # 不抛异常 = 通过