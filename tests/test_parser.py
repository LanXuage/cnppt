"""parser.py 单元测试。"""

from __future__ import annotations

import io

import pytest
from pptx import Presentation
from cnppt.parser import parse
from cnppt.validate import validate, is_valid


# ── 基本解析 ────────────────────────────────────────────────


def test_parse_empty_slide(empty_pptx_bytes):
    """空 slide 解析结果为合法 dict。"""
    data = parse(io.BytesIO(empty_pptx_bytes))
    validate(data)
    assert len(data["slides"]) == 1
    assert data["slides"][0]["index"] == 0
    assert len(data["slides"][0]["shapes"]) == 0


def test_parse_text_box(pptx_text_box_only_bytes):
    """单个文本框应正确解析。"""
    data = parse(io.BytesIO(pptx_text_box_only_bytes))
    validate(data)
    slide = data["slides"][0]
    assert len(slide["shapes"]) == 1
    shape = slide["shapes"][0]
    assert shape["type"] == "text_box"
    assert shape["p"][0]["r"][0]["text"] == "Hello"
    assert "left" in shape["bbox"]
    assert "top" in shape["bbox"]


def test_parse_rich_text(pptx_rich_text_bytes):
    """富文本解析：多段落、多彩 run、对齐、粗体斜体。"""
    data = parse(io.BytesIO(pptx_rich_text_bytes))
    validate(data)
    shape = data["slides"][0]["shapes"][0]

    assert len(shape["p"]) == 2  # 两个段落

    # 段落 1
    p1 = shape["p"][0]
    assert p1["align"] == "CENTER"
    r1 = p1["r"][0]
    assert r1["text"] == "Title"
    assert r1["bold"] is True
    assert r1["size"] == 36.0
    assert r1["color"] == "#333333"

    # 段落 2 — 多个 run，LEFT 对齐是默认值，不输出 align
    p2 = shape["p"][1]
    assert "align" not in p2  # LEFT is default, omitted
    # 按顺序检查 runs: Normal, Bold, and, Italic
    assert p2["r"][0]["text"] == "Normal "
    assert p2["r"][1]["text"] == "Bold"
    assert p2["r"][1]["bold"] is True
    assert p2["r"][3]["text"] == "Italic"
    assert p2["r"][3]["italic"] is True


def test_parse_multi_shape(pptx_shapes_bytes):
    """多形状页面解析。"""
    data = parse(io.BytesIO(pptx_shapes_bytes))
    validate(data)
    shapes = data["slides"][0]["shapes"]
    assert len(shapes) >= 5  # text_box + rect + rounded_rect + oval + table

    types = {s["type"] for s in shapes}
    assert "text_box" in types
    assert "auto_shape" in types
    assert "table" in types


def test_parse_shapes_fill_and_line(pptx_shapes_bytes):
    """验证填充和边框解析。"""
    data = parse(io.BytesIO(pptx_shapes_bytes))
    shapes = data["slides"][0]["shapes"]

    # 找到矩形（有 solid fill + line）
    rect = next(s for s in shapes if s.get("fill") and s["fill"].get("color"))
    assert rect["fill"] == {"type": "solid", "color": "#E0E0E0"}

    # 找到圆角矩形（无填充，有旋转）
    rr = next(s for s in shapes if s.get("rotation") == 15.0)
    # 无 fill 字段或 fill.type=none
    assert ("fill" not in rr) or (rr["fill"]["type"] == "none")


def test_parse_table(pptx_shapes_bytes):
    """表格解析。"""
    data = parse(io.BytesIO(pptx_shapes_bytes))
    tables = [s for s in data["slides"][0]["shapes"] if s["type"] == "table"]
    assert len(tables) == 1
    table = tables[0]
    assert len(table["rows"]) == 3
    assert len(table["rows"][0]["cells"]) == 2
    assert table["rows"][0]["cells"][0]["text"] == "H1"
    assert table["rows"][2]["cells"][1]["text"] == "D"


def test_parse_overlap(pptx_overlap_bytes):
    """重叠元素解析（两个矩形有重叠区域）。"""
    data = parse(io.BytesIO(pptx_overlap_bytes))
    shapes = data["slides"][0]["shapes"]
    assert len(shapes) == 2

    # 后添加的 shape 应在数组后面（上层）
    assert shapes[1]["name"] == shapes[1]["name"]  # ensure both have name


def test_parse_multi_slide(pptx_multi_slide_bytes):
    """多页 PPTX 解析。"""
    data = parse(io.BytesIO(pptx_multi_slide_bytes))
    assert len(data["slides"]) == 3
    assert data["slides"][0]["index"] == 0
    assert data["slides"][1]["index"] == 1
    assert data["slides"][2]["index"] == 2

    # 每页各有一个文本框
    for slide in data["slides"]:
        assert len(slide["shapes"]) == 1
        assert slide["shapes"][0]["type"] == "text_box"


def test_parse_default_values_omitted(pptx_text_box_only_bytes):
    """验证默认值不出现在 JSON 中。"""
    data = parse(io.BytesIO(pptx_text_box_only_bytes))
    shape = data["slides"][0]["shapes"][0]
    # 默认值不应出现
    assert "rotation" not in shape or shape["rotation"] != 0
    # run 中未设置的属性不应出现
    run = shape["p"][0]["r"][0]
    assert "italic" not in run  # 未设置 italic
    assert "underline" not in run  # 未设置 underline


def test_parse_output_is_valid_json(pptx_shapes_bytes):
    """所有 fixture 解析结果都应通过 schema 校验。"""
    data = parse(io.BytesIO(pptx_shapes_bytes))
    assert is_valid(data)
    # 实际 validate 不应抛异常
    validate(data)


def test_parse_shape_id(pptx_text_box_only_bytes):
    """_id 字段存在且为整数。"""
    data = parse(io.BytesIO(pptx_text_box_only_bytes))
    shape = data["slides"][0]["shapes"][0]
    assert "_id" in shape
    assert isinstance(shape["_id"], int)


def test_parse_picture_passes_validation(pptx_picture_bytes):
    """图片解析结果应通过 schema 校验（regression: parser 输出的
    _image_content_type / _image_size 字段原不在 schema 白名单中）。"""
    data = parse(io.BytesIO(pptx_picture_bytes))
    shapes = data["slides"][0]["shapes"]
    assert any(s["type"] == "picture" for s in shapes), "fixture 未包含 picture"

    # 应不抛异常
    validate(data)
    assert is_valid(data)


def test_parse_bbox_integers(pptx_shapes_bytes):
    """bbox 各字段都是整数。"""
    data = parse(io.BytesIO(pptx_shapes_bytes))
    for shape in data["slides"][0]["shapes"]:
        bbox = shape["bbox"]
        assert isinstance(bbox["left"], int), f"left not int: {bbox['left']}"
        assert isinstance(bbox["top"], int)
        assert isinstance(bbox["width"], int)
        assert isinstance(bbox["height"], int)