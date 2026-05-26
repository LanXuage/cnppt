"""共享测试 fixture — 用 python-pptx 在内存中构造测试数据。

策略：
- 不需要外部 .pptx 文件作为 fixture，全部用代码动态构造。
- 每个 fixture 是一个最小但完整的 PPTX（含 1-2 页 slide），方便单元测试针对性验证。
- 同时也提供预构造的 JSON dict fixture，方便 builder 测试直接使用。
"""

from __future__ import annotations

import json
import io
import tempfile
from pathlib import Path
from typing import Any

import pytest
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE, MSO_AUTO_SHAPE_TYPE
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor
from pptx.util import Inches, Pt

from cnppt.validate import get_schema


# ── schema fixture ──────────────────────────────────────────


@pytest.fixture(scope="session")
def schema() -> dict[str, Any]:
    """加载内置 JSON Schema。"""
    return get_schema()


# ── PPTX 构造 helper ────────────────────────────────────────


def _make_prs() -> Presentation:
    """创建一个最小 Presentation，带 blank layout 的 slide。"""
    prs = Presentation()
    blank = next(lo for lo in prs.slide_layouts if lo.name == "Blank")
    prs.slides.add_slide(blank)
    return prs


def _pptx_bytes(prs: Presentation) -> bytes:
    """将 Presentation 保存到内存 bytes。"""
    buf = io.BytesIO()
    prs.save(buf)
    buf.seek(0)
    return buf.getvalue()


# ── PPTX fixtures ───────────────────────────────────────────


@pytest.fixture
def empty_pptx_bytes() -> bytes:
    """单张空白 slide 的 PPTX bytes。"""
    return _pptx_bytes(_make_prs())


@pytest.fixture
def pptx_text_box_only_bytes() -> bytes:
    """一张只包含一个简单文本框的 PPTX bytes。"""
    prs = _make_prs()
    slide = prs.slides[0]
    tb = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(4), Inches(1))
    tb.text_frame.paragraphs[0].add_run().text = "Hello"
    return _pptx_bytes(prs)


@pytest.fixture
def pptx_rich_text_bytes() -> bytes:
    """一张包含富文本（多段落、多彩 run、对齐）的 PPTX bytes。"""
    prs = _make_prs()
    slide = prs.slides[0]

    # 文本框：多个段落、丰富格式
    tb = slide.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(9), Inches(3))
    tf = tb.text_frame

    # 段落 1 — 居中、大标题
    p1 = tf.paragraphs[0]
    p1.alignment = PP_ALIGN.CENTER
    r1 = p1.add_run()
    r1.text = "Title"
    r1.font.size = Pt(36)
    r1.font.bold = True
    r1.font.color.rgb = RGBColor(0x33, 0x33, 0x33)

    # 段落 2 — 左对齐、正文
    p2 = tf.add_paragraph()
    p2.alignment = PP_ALIGN.LEFT
    r2 = p2.add_run()
    r2.text = "Normal "
    r2.font.size = Pt(18)
    r3 = p2.add_run()
    r3.text = "Bold"
    r3.font.bold = True
    r3.font.size = Pt(18)
    r4 = p2.add_run()
    r4.text = " and "
    r4.font.size = Pt(18)
    r5 = p2.add_run()
    r5.text = "Italic"
    r5.font.italic = True
    r5.font.size = Pt(18)

    return _pptx_bytes(prs)


@pytest.fixture
def pptx_shapes_bytes() -> bytes:
    """一张包含多种形状类型的 PPTX bytes。"""
    prs = _make_prs()
    slide = prs.slides[0]

    # 文本框
    tb = slide.shapes.add_textbox(Inches(0.5), Inches(0.2), Inches(5), Inches(0.6))
    tb.text_frame.paragraphs[0].add_run().text = "Text Box"

    # 矩形（有填充和边框）
    r = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE,
                               Inches(0.5), Inches(1.0), Inches(3), Inches(2))
    r.fill.solid()
    r.fill.fore_color.rgb = RGBColor(0xE0, 0xE0, 0xE0)
    r.line.color.rgb = RGBColor(0x33, 0x33, 0x33)
    r.line.width = Pt(2)

    # 圆角矩形（无填充）
    rr = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE,
                                Inches(4), Inches(1.0), Inches(3), Inches(2))
    rr.fill.background()  # explicit no-fill
    rr.rotation = 15.0

    # 椭圆形
    oval = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.OVAL,
                                  Inches(0.5), Inches(3.3), Inches(2), Inches(2))
    oval.fill.solid()
    oval.fill.fore_color.rgb = RGBColor(0x58, 0xA6, 0xFF)

    # Table
    tbl_shape = slide.shapes.add_table(3, 2, Inches(3), Inches(3.3), Inches(4), Inches(1.5))
    tbl_shape.table.cell(0, 0).text = "H1"
    tbl_shape.table.cell(0, 1).text = "H2"
    tbl_shape.table.cell(1, 0).text = "A"
    tbl_shape.table.cell(1, 1).text = "B"
    tbl_shape.table.cell(2, 0).text = "C"
    tbl_shape.table.cell(2, 1).text = "D"

    return _pptx_bytes(prs)


@pytest.fixture
def pptx_overlap_bytes() -> bytes:
    """两张元素有重叠的 PPTX bytes。"""
    prs = _make_prs()
    slide = prs.slides[0]

    # 底层大矩形
    bg = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE,
                                Inches(1), Inches(1), Inches(6), Inches(4))
    bg.fill.solid()
    bg.fill.fore_color.rgb = RGBColor(0xAA, 0xBB, 0xCC)

    # 顶层小矩形，局部覆盖在大矩形右上角
    fg = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE,
                                Inches(5), Inches(0.5), Inches(3), Inches(2))
    fg.fill.solid()
    fg.fill.fore_color.rgb = RGBColor(0xFF, 0x00, 0x00)

    return _pptx_bytes(prs)


@pytest.fixture
def pptx_picture_bytes() -> bytes:
    """一张包含图片的 PPTX bytes。"""
    # 内存中生成一张极简 PNG（1x1 透明像素）
    png_bytes = bytes([
        0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A,
        0x00, 0x00, 0x00, 0x0D, 0x49, 0x48, 0x44, 0x52,
        0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01,
        0x08, 0x02, 0x00, 0x00, 0x00, 0x90, 0x77, 0x53,
        0xDE, 0x00, 0x00, 0x00, 0x0C, 0x49, 0x44, 0x41,
        0x54, 0x08, 0xD7, 0x63, 0x68, 0x00, 0x00, 0x00,
        0x82, 0x00, 0x81, 0x00, 0x00, 0x00, 0x00, 0x49,
        0x45, 0x4E, 0x44, 0xAE, 0x42, 0x60, 0x82,
    ])
    with tempfile.NamedTemporaryFile(suffix=".png", delete=False) as f:
        png_path = f.name
        f.write(png_bytes)

    prs = _make_prs()
    slide = prs.slides[0]
    slide.shapes.add_picture(png_path, Inches(1), Inches(1), Inches(2), Inches(1))

    result = _pptx_bytes(prs)
    Path(png_path).unlink()
    return result


@pytest.fixture
def pptx_multi_slide_bytes() -> bytes:
    """含 3 张 slide 的 PPTX bytes。"""
    prs = _make_prs()

    # Slide 1
    tb = prs.slides[0].shapes.add_textbox(Inches(1), Inches(1), Inches(3), Inches(1))
    tb.text_frame.paragraphs[0].add_run().text = "Slide 1"

    # Slide 2
    blank = prs.slide_layouts[6]
    s2 = prs.slides.add_slide(blank)
    tb2 = s2.shapes.add_textbox(Inches(1), Inches(1), Inches(3), Inches(1))
    tb2.text_frame.paragraphs[0].add_run().text = "Slide 2"

    # Slide 3
    s3 = prs.slides.add_slide(blank)
    tb3 = s3.shapes.add_textbox(Inches(1), Inches(1), Inches(3), Inches(1))
    tb3.text_frame.paragraphs[0].add_run().text = "Slide 3"

    return _pptx_bytes(prs)


# ── JSON dict fixtures (for builder tests) ──────────────────


@pytest.fixture
def json_slide_empty() -> dict[str, Any]:
    """最小合法 slide dict。"""
    return {"index": 0, "shapes": []}


@pytest.fixture
def json_slide_text_box() -> dict[str, Any]:
    """含一个文本框的 slide dict。"""
    return {
        "index": 0,
        "shapes": [
            {
                "type": "text_box",
                "name": "My Text",
                "bbox": {"left": 914400, "top": 914400, "width": 3657600, "height": 914400},
                "p": [
                    {"align": "LEFT", "r": [{"text": "Hello"}]}
                ],
            }
        ],
    }


@pytest.fixture
def json_doc_simple() -> dict[str, Any]:
    """最小合法完整文档。"""
    return {
        "slides": [{"index": 0, "shapes": []}],
    }


@pytest.fixture
def json_doc_multi_slide() -> dict[str, Any]:
    """含 2 个 slide 的完整文档。"""
    return {
        "width": 12192000,
        "height": 6858000,
        "slides": [
            {"index": 0, "shapes": [], "layout": "Blank"},
            {
                "index": 1,
                "shapes": [
                    {
                        "type": "text_box",
                        "bbox": {"left": 0, "top": 0, "width": 1000, "height": 1000},
                        "p": [{"r": [{"text": "Text"}]}],
                    }
                ],
            },
        ],
    }