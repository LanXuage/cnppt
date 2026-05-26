"""builder.py 单元测试 — dict → PPTX 构建。"""

from __future__ import annotations

import io
import tempfile
from pathlib import Path

import pytest
from pptx import Presentation
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE
from cnppt.builder import build, build_from_json
from cnppt.parser import parse
from cnppt.validate import validate, is_valid


def pptx_from_data(data: dict) -> Presentation:
    """将 dict 构建为 PPTX 并重新打开返回 Presentation 对象。"""
    buf = io.BytesIO()
    tmp = Presentation()
    # 使用临时文件方式避免内存保存格式差异
    with tempfile.NamedTemporaryFile(suffix=".pptx", delete=False) as f:
        tmppath = f.name
    try:
        build(data, tmppath)
        return Presentation(tmppath)
    finally:
        Path(tmppath).unlink(missing_ok=True)


# ── 基本构建 ────────────────────────────────────────────────


def test_build_empty_doc(json_doc_simple):
    """最小文档构建不抛异常。"""
    prs = pptx_from_data(json_doc_simple)
    assert len(prs.slides) == 1


def test_build_with_dimensions():
    """自定义幻灯片尺寸。"""
    data = {"width": 10000000, "height": 5000000, "slides": [{"index": 0, "shapes": []}]}
    prs = pptx_from_data(data)
    assert prs.slide_width == 10000000
    assert prs.slide_height == 5000000


# ── 文本框 ──────────────────────────────────────────────────


def test_build_text_box(json_slide_text_box):
    """文本框应包含正确文本。"""
    data = {"slides": [json_slide_text_box]}
    prs = pptx_from_data(data)
    slide = prs.slides[0]
    assert len(slide.shapes) == 1
    sh = slide.shapes[0]
    assert sh.has_text_frame
    assert sh.text_frame.paragraphs[0].runs[0].text == "Hello"


def test_build_text_box_position(json_slide_text_box):
    """文本框位置正确。"""
    data = {"slides": [json_slide_text_box]}
    prs = pptx_from_data(data)
    sh = prs.slides[0].shapes[0]
    assert sh.left == 914400
    assert sh.top == 914400


# ── 富文本 ──────────────────────────────────────────────────


def test_build_rich_text():
    """富文本格式：多个 paragraph、多 run、bold、color。"""
    data = {
        "slides": [
            {
                "index": 0,
                "shapes": [
                    {
                        "type": "text_box",
                        "bbox": {"left": 0, "top": 0, "width": 3000000, "height": 2000000},
                        "p": [
                            {"align": "CENTER", "r": [
                                {"text": "Title", "size": 36, "bold": True, "color": "#FF0000"}
                            ]},
                            {"r": [
                                {"text": "Normal "},
                                {"text": "Bold", "bold": True},
                            ]},
                        ],
                    }
                ],
            }
        ]
    }
    prs = pptx_from_data(data)
    tf = prs.slides[0].shapes[0].text_frame

    # 第一段
    p0 = tf.paragraphs[0]
    r0 = p0.runs[0]
    assert r0.text == "Title"
    assert r0.font.bold is True
    assert r0.font.size == 457200  # 36 pt in EMU

    # 第二段
    p1 = tf.paragraphs[1]
    assert p1.runs[0].text == "Normal "
    assert p1.runs[1].text == "Bold"
    assert p1.runs[1].font.bold is True


# ── 自选图形 ────────────────────────────────────────────────


def test_build_auto_shape():
    """自选图形应包含正确子类型。"""
    data = {
        "slides": [
            {
                "index": 0,
                "shapes": [
                    {
                        "type": "auto_shape",
                        "subtype": "ROUNDED_RECTANGLE",
                        "bbox": {"left": 0, "top": 0, "width": 1000, "height": 1000},
                    }
                ],
            }
        ]
    }
    prs = pptx_from_data(data)
    sh = prs.slides[0].shapes[0]
    assert sh.auto_shape_type == MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE


# ── 填充和边框 ──────────────────────────────────────────────


def test_build_solid_fill():
    """纯色填充。"""
    data = {
        "slides": [
            {
                "index": 0,
                "shapes": [
                    {
                        "type": "auto_shape",
                        "subtype": "RECTANGLE",
                        "bbox": {"left": 0, "top": 0, "width": 1000, "height": 1000},
                        "fill": {"type": "solid", "color": "#58A6FF"},
                    }
                ],
            }
        ]
    }
    prs = pptx_from_data(data)
    sh = prs.slides[0].shapes[0]
    # 检查填充是否存在（python-pptx 的 fill API 不轻易暴露 color 字符串）
    assert sh.fill.type is not None


def test_build_line():
    """边框。"""
    data = {
        "slides": [
            {
                "index": 0,
                "shapes": [
                    {
                        "type": "auto_shape",
                        "subtype": "RECTANGLE",
                        "bbox": {"left": 0, "top": 0, "width": 1000, "height": 1000},
                        "line": {"width": 25400, "color": "#FF0000"},  # 2pt = 25400 EMU
                    }
                ],
            }
        ]
    }
    prs = pptx_from_data(data)
    sh = prs.slides[0].shapes[0]
    assert sh.line.width == 25400


def test_build_rotation():
    """旋转角度。"""
    data = {
        "slides": [
            {
                "index": 0,
                "shapes": [
                    {
                        "type": "auto_shape",
                        "subtype": "RECTANGLE",
                        "bbox": {"left": 0, "top": 0, "width": 1000, "height": 1000},
                        "rotation": 45.0,
                    }
                ],
            }
        ]
    }
    prs = pptx_from_data(data)
    sh = prs.slides[0].shapes[0]
    assert sh.rotation == 45.0


# ── 表格 ────────────────────────────────────────────────────


def test_build_table():
    """表格构建。"""
    data = {
        "slides": [
            {
                "index": 0,
                "shapes": [
                    {
                        "type": "table",
                        "bbox": {"left": 0, "top": 0, "width": 4000, "height": 2000},
                        "col_widths": [2000, 2000],
                        "rows": [
                            {"cells": [{"text": "A", "bold": True}, {"text": "B"}]},
                            {"cells": [{"text": "C"}, {"text": "D"}]},
                        ],
                    }
                ],
            }
        ]
    }
    prs = pptx_from_data(data)
    sh = prs.slides[0].shapes[0]
    assert sh.has_table
    table = sh.table
    assert len(table.rows) == 2
    assert table.cell(0, 0).text == "A"
    assert table.cell(0, 1).text == "B"
    assert table.cell(1, 0).text == "C"
    assert table.cell(1, 1).text == "D"


# ── 忽略 _ 字段 ─────────────────────────────────────────────


def test_builder_ignores_underscore_fields():
    """builder 应忽略 _overlaps / _gaps / _comment 等字段。"""
    data = {
        "slides": [
            {
                "index": 0,
                "shapes": [
                    {
                        "type": "text_box",
                        "bbox": {"left": 0, "top": 0, "width": 100, "height": 100},
                        "p": [{"r": [{"text": "test"}]}],
                        "_id": 999,
                        "_comment": "should be ignored",
                    }
                ],
                "_overlaps": [{"above": 1, "below": 2}],
                "_gaps": [{"a": 1, "b": 2, "dir": "h", "gap": 100}],
            }
        ]
    }
    # 不应抛异常
    prs = pptx_from_data(data)
    assert prs.slides[0].shapes[0].text_frame.paragraphs[0].runs[0].text == "test"


# ── 往返（JSON 级别） ───────────────────────────────────────


def test_build_then_parse_text():
    """构建后重新解析，JSON 数据应一致（忽略 _id 等自动分配字段）。"""
    data = {
        "slides": [
            {
                "index": 0,
                "layout": "Blank",
                "shapes": [
                    {
                        "type": "text_box",
                        "bbox": {"left": 914400, "top": 914400, "width": 3657600, "height": 914400},
                        "p": [{"r": [{"text": "Roundtrip", "size": 24, "bold": True}]}],
                    }
                ],
            }
        ]
    }
    prs = pptx_from_data(data)

    with tempfile.NamedTemporaryFile(suffix=".pptx", delete=False) as f:
        tmppath = f.name
    try:
        build(data, tmppath)
        parsed = parse(tmppath)
    finally:
        Path(tmppath).unlink(missing_ok=True)

    shape = parsed["slides"][0]["shapes"][0]
    assert shape["type"] == "text_box"
    assert shape["p"][0]["r"][0]["text"] == "Roundtrip"
    assert shape["p"][0]["r"][0]["bold"] is True


def test_build_multi_slide(json_doc_multi_slide):
    """多 slide 构建。"""
    prs = pptx_from_data(json_doc_multi_slide)
    assert len(prs.slides) == 2


# ── 错误处理 ────────────────────────────────────────────────


def test_build_invalid_data_raises():
    """非法数据应抛出校验错误。"""
    with pytest.raises(Exception):
        build({"wrong": "data"}, "/tmp/test.pptx")