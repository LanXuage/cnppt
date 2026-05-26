"""spatial.py 单元测试 — overlaps & gaps 纯函数。"""

from __future__ import annotations

import io

import pytest
from cnppt.parser import parse
from cnppt.spatial import compute


# ── 纯函数测试 ──────────────────────────────────────────────


def make_shape(_id: int, left: int, top: int, width: int, height: int, z: int = 0):
    """快捷创建测试 shape dict。"""
    return {
        "_id": _id,
        "bbox": {"left": left, "top": top, "width": width, "height": height},
        "z": z,
    }


class TestDetectOverlaps:
    """overlap 检测测试。"""

    def test_no_overlap(self):
        """完全分离的两个矩形 — 无重叠。"""
        shapes = [
            make_shape(1, 0, 0, 100, 100),
            make_shape(2, 200, 0, 100, 100),
        ]
        info: dict = {}
        compute(info, shapes)
        assert "_overlaps" not in info

    def test_partial_overlap(self):
        """部分重叠 — 检测到并记录重叠区域。"""
        shapes = [
            make_shape(1, 0, 0, 200, 200, z=1),  # bottom
            make_shape(2, 100, 100, 200, 200, z=2),  # top
        ]
        info: dict = {}
        compute(info, shapes)
        assert "_overlaps" in info
        o = info["_overlaps"][0]
        assert o["above"] == 2
        assert o["below"] == 1
        assert o["region"]["width"] == 100
        assert o["region"]["height"] == 100

    def test_full_containment(self):
        """一个完全包含另一个 — region 等于被包含的。"""
        shapes = [
            make_shape(1, 0, 0, 500, 500, z=1),  # large bottom
            make_shape(2, 100, 100, 100, 100, z=2),  # small top
        ]
        info: dict = {}
        compute(info, shapes)
        o = info["_overlaps"][0]
        assert o["above"] == 2
        assert o["below"] == 1
        assert o["region"] == {"left": 100, "top": 100, "width": 100, "height": 100}

    def test_z_implicit(self):
        """无 z 字段时，按数组顺序（后者在上）。"""
        shapes = [
            {"_id": 1, "bbox": {"left": 0, "top": 0, "width": 200, "height": 200}},  # bottom
            {"_id": 2, "bbox": {"left": 100, "top": 100, "width": 200, "height": 200}},  # top
        ]
        info: dict = {}
        compute(info, shapes)
        assert info["_overlaps"][0]["above"] == 2
        assert info["_overlaps"][0]["below"] == 1


class TestDetectGaps:
    """gap 检测测试。"""

    def test_vertical_gap(self):
        """上下排列且水平投影重叠 — 垂直间距。"""
        shapes = [
            make_shape(1, 0, 0, 200, 100),
            make_shape(2, 0, 200, 200, 100),
        ]
        info: dict = {}
        compute(info, shapes)
        assert "_gaps" in info
        g = info["_gaps"][0]
        assert g["a"] == 1
        assert g["b"] == 2
        assert g["dir"] == "v"
        assert g["gap"] == 100  # 200 - (0+100)

    def test_horizontal_gap(self):
        """左右排列且垂直投影重叠 — 水平间距。"""
        shapes = [
            make_shape(1, 0, 0, 100, 200),
            make_shape(2, 200, 0, 100, 200),
        ]
        info: dict = {}
        compute(info, shapes)
        assert "_gaps" in info
        g = info["_gaps"][0]
        assert g["dir"] == "h"
        assert g["gap"] == 100  # 200 - 100

    def test_no_projection_overlap(self):
        """投影不重叠 — 不记录间距。"""
        shapes = [
            make_shape(1, 0, 0, 100, 100),
            make_shape(2, 200, 200, 100, 100),  # diagonal, no projection overlap
        ]
        info: dict = {}
        compute(info, shapes)
        assert "_gaps" not in info  # no projection overlap in either axis

    def test_overlapping_shapes_no_gap(self):
        """重叠的形状不产生间隙。"""
        shapes = [
            make_shape(1, 0, 0, 200, 200),
            make_shape(2, 100, 100, 200, 200),
        ]
        info: dict = {}
        compute(info, shapes)
        assert "_gaps" not in info


# ── 集成测试 — 通过 parser 验证 spatial_info ─────────────────


def test_parser_output_includes_spatial(pptx_overlap_bytes):
    """parser 输出应包含 spatial_info。"""
    data = parse(io.BytesIO(pptx_overlap_bytes))
    slide = data["slides"][0]
    assert "_overlaps" in slide

    shapes = slide["shapes"]
    assert len(shapes) == 2
    o = slide["_overlaps"][0]

    # 后添加的 shape（数组末尾）= 上层
    assert o["above"] == shapes[1]["_id"]
    assert o["below"] == shapes[0]["_id"]


def test_parser_spatial_empty_slide(empty_pptx_bytes):
    """空白 slide 不产生 spatial_info。"""
    data = parse(io.BytesIO(empty_pptx_bytes))
    slide = data["slides"][0]
    assert "_overlaps" not in slide
    assert "_gaps" not in slide


def test_parser_single_shape_no_spatial(pptx_text_box_only_bytes):
    """仅一个 shape — 无 overlaps 无 gaps。"""
    data = parse(io.BytesIO(pptx_text_box_only_bytes))
    slide = data["slides"][0]
    assert "_overlaps" not in slide
    assert "_gaps" not in slide