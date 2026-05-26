"""中间格式 dict → PPTX 构建器。

将符合 schema.json 定义的 dict 还原为 PPTX 文件。

Usage:
    from cnppt.builder import build
    build(data, "output.pptx")

    # 也从 JSON 字符串构建
    build_from_json(json_str, "output.pptx")
"""

from __future__ import annotations

import re
from pathlib import Path
from typing import Any

from pptx import Presentation
from pptx.enum.dml import MSO_THEME_COLOR
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE, MSO_SHAPE_TYPE
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor
from pptx.util import Pt
from cnppt.validate import validate, from_json


# ── 公开 API ─────────────────────────────────────────────────


def build(data: dict[str, Any], output_path: str | Path) -> None:
    """将中间格式 dict 构建为 PPTX 文件。

    Args:
        data: 符合 schema.json 的 dict。
        output_path: 输出 .pptx 文件路径。
    """
    validate(data)
    builder = PresentationBuilder(data)
    builder.save(Path(output_path))


def build_from_json(json_str: str, output_path: str | Path) -> None:
    """从 JSON 字符串构建 PPTX 文件。

    Args:
        json_str: 符合 schema 的 JSON 字符串。
        output_path: 输出 .pptx 文件路径。
    """
    data = from_json(json_str)
    build(data, output_path)


# ── hex → RGB ─────────────────────────────────────────────────


_HEX_RE = re.compile(r"^#([0-9A-Fa-f]{2})([0-9A-Fa-f]{2})([0-9A-Fa-f]{2})")


def _hex_to_rgb(hex_color: str) -> RGBColor:
    """将 #RRGGBB 字符串转为 python-pptx RGBColor。"""
    m = _HEX_RE.match(hex_color)
    if not m:
        raise ValueError(f"Invalid hex color: {hex_color}")
    return RGBColor(int(m.group(1), 16), int(m.group(2), 16), int(m.group(3), 16))


# ── 对齐映射 ─────────────────────────────────────────────────


_ALIGN_REV: dict[str, int] = {
    "LEFT": PP_ALIGN.LEFT,
    "CENTER": PP_ALIGN.CENTER,
    "RIGHT": PP_ALIGN.RIGHT,
    "JUSTIFY": PP_ALIGN.JUSTIFY,
    "DISTRIBUTE": PP_ALIGN.DISTRIBUTE,
}

_AUTO_SHAPE_MAP: dict[str, MSO_AUTO_SHAPE_TYPE] = {}
for _name in dir(MSO_AUTO_SHAPE_TYPE):
    if not _name.startswith("_") and _name.isupper():
        _AUTO_SHAPE_MAP[_name] = getattr(MSO_AUTO_SHAPE_TYPE, _name)


# ── 主构建器 ─────────────────────────────────────────────────


class PresentationBuilder:
    """dict → PPTX 构建器。"""

    def __init__(self, data: dict[str, Any]) -> None:
        self._data = data

    def save(self, path: Path) -> None:
        """构建并保存 PPTX。"""
        prs = Presentation()

        # 幻灯片尺寸
        if "width" in self._data:
            prs.slide_width = self._data["width"]
        if "height" in self._data:
            prs.slide_height = self._data["height"]

        # 获取 blank layout（仅用于形状创建，不保留原始版式）
        blank_layout = next(
            (lo for lo in prs.slide_layouts if lo.name == "Blank"),
            prs.slide_layouts[0],  # fallback
        )

        for slide_data in self._data.get("slides", []):
            slide = prs.slides.add_slide(blank_layout)

            # 背景色
            if slide_data.get("bg_color"):
                try:
                    bg = slide.background
                    bg.fill.solid()
                    bg.fill.fore_color.rgb = _hex_to_rgb(slide_data["bg_color"])
                except Exception:
                    pass

            # 构建形状
            for shape_data in slide_data.get("shapes", []):
                self._build_shape(slide, shape_data)

        prs.save(str(path))

    # ── Shape 分派 ──────────────────────────────────────────

    def _build_shape(self, slide, sd: dict[str, Any]) -> None:
        """根据 type 分派到具体构建方法。"""
        stype = sd.get("type", "text_box")

        if stype == "table":
            shape = self._add_table(slide, sd)
        elif stype == "picture":
            shape = self._add_picture(slide, sd)
        elif stype == "group":
            shape = self._add_group(slide, sd)
        elif stype == "auto_shape":
            shape = self._add_auto_shape(slide, sd)
        else:  # text_box, placeholder, or unknown → text box
            shape = self._add_text_box(slide, sd)

        # 公共属性（旋转、填充、边框）
        self._apply_common_props(shape, sd)

        # 文本填充
        if sd.get("p"):
            self._apply_paragraphs(shape.text_frame, sd["p"])

    # ── 文本形状 ────────────────────────────────────────────

    def _add_text_box(self, slide, sd: dict[str, Any]):
        """添加文本框。"""
        b = sd["bbox"]
        return slide.shapes.add_textbox(b["left"], b["top"], b["width"], b["height"])

    def _add_auto_shape(self, slide, sd: dict[str, Any]):
        """添加自选图形。"""
        b = sd["bbox"]
        subtype = sd.get("subtype", "RECTANGLE")
        ast = _AUTO_SHAPE_MAP.get(subtype, MSO_AUTO_SHAPE_TYPE.RECTANGLE)
        return slide.shapes.add_shape(ast, b["left"], b["top"], b["width"], b["height"])

    # ── 表格 ────────────────────────────────────────────────

    def _add_table(self, slide, sd: dict[str, Any]):
        """添加表格。"""
        rows_data = sd.get("rows", [])
        n_rows = len(rows_data)
        n_cols = max((len(r.get("cells", [])) for r in rows_data), default=1)
        b = sd["bbox"]

        shape = slide.shapes.add_table(n_rows, n_cols, b["left"], b["top"], b["width"], b["height"])
        table = shape.table

        for ri, row_data in enumerate(rows_data):
            for ci, cell_data in enumerate(row_data.get("cells", [])):
                if ci >= n_cols:
                    break
                cell = table.cell(ri, ci)
                cell.text = cell_data.get("text", "")

                # 单元格字体
                tf = cell.text_frame
                if tf.paragraphs and tf.paragraphs[0].runs:
                    run = tf.paragraphs[0].runs[0]
                    if cell_data.get("bold"):
                        run.font.bold = True
                    if cell_data.get("color"):
                        run.font.color.rgb = _hex_to_rgb(cell_data["color"])
                    if cell_data.get("size"):
                        run.font.size = Pt(cell_data["size"])
                    if cell_data.get("font"):
                        run.font.name = cell_data["font"]

                # 单元格对齐
                align = cell_data.get("align")
                if align and tf.paragraphs:
                    tf.paragraphs[0].alignment = _ALIGN_REV.get(align)

                # 单元格背景
                if cell_data.get("fill"):
                    try:
                        cell.fill.solid()
                        cell.fill.fore_color.rgb = _hex_to_rgb(cell_data["fill"])
                    except Exception:
                        pass

        # 列宽
        if sd.get("col_widths"):
            for ci, w in enumerate(sd["col_widths"]):
                if ci < n_cols and w > 0:
                    table.columns[ci].width = w

        return shape

    # ── 图片 ────────────────────────────────────────────────

    def _add_picture(self, slide, sd: dict[str, Any]):
        """添加图片。"""
        b = sd["bbox"]
        src = sd.get("src", "")
        if src and Path(src).exists():
            return slide.shapes.add_picture(
                src, b["left"], b["top"], b["width"], b["height"]
            )
        # 无有效路径时放一个空白占位框
        shape = slide.shapes.add_shape(
            MSO_AUTO_SHAPE_TYPE.RECTANGLE,
            b["left"], b["top"], b["width"], b["height"],
        )
        shape.fill.background()
        return shape

    # ── 组合 ────────────────────────────────────────────────

    def _add_group(self, slide, sd: dict[str, Any]):
        """添加组合形状（递归）。"""
        # python-pptx 1.x 不支持通过 API 创建 group
        # v1 策略：将子形状作为独立形状添加到幻灯片上（group 坐标相对于 slide）
        b = sd["bbox"]
        for child in sd.get("shapes", []):
            # 调整子形状坐标：相对 group → 相对于 slide
            child_bbox = child.get("bbox", {})
            child_copy = dict(child)
            if child_bbox:
                child_copy["bbox"] = {
                    "left": b["left"] + child_bbox.get("left", 0),
                    "top": b["top"] + child_bbox.get("top", 0),
                    "width": child_bbox.get("width", 0),
                    "height": child_bbox.get("height", 0),
                }
            self._build_shape(slide, child_copy)

        # 返回一个占位 shape（group 本身不可创建）
        return None

    # ── 公共属性 ────────────────────────────────────────────

    def _apply_common_props(self, shape, sd: dict[str, Any]) -> None:
        """应用旋转、翻转、填充、边框。"""
        if shape is None:
            return

        # 旋转
        if sd.get("rotation"):
            shape.rotation = sd["rotation"]

        # 翻转（python-pptx 可能没有直接的 flip 属性，用旋转替代）
        # v1 暂不实现 flip

        # 填充
        fill_data = sd.get("fill")
        if fill_data:
            self._apply_fill(shape, fill_data)

        # 边框
        line_data = sd.get("line")
        if line_data:
            self._apply_line(shape, line_data)

    def _apply_fill(self, shape, fd: dict[str, Any]) -> None:
        """应用填充。"""
        ftype = fd.get("type", "solid")

        if ftype == "none":
            try:
                shape.fill.background()
            except Exception:
                pass
            return

        if ftype == "solid" and fd.get("color"):
            try:
                shape.fill.solid()
                shape.fill.fore_color.rgb = _hex_to_rgb(fd["color"])
            except Exception:
                pass
            return

        if ftype == "gradient":
            # v1: 简单渐变（angle + 两端色），不处理多 stop
            try:
                shape.fill.gradient()
                if fd.get("angle"):
                    shape.fill.gradient_angle = fd["angle"]
            except Exception:
                pass
            return

    def _apply_line(self, shape, ld: dict[str, Any]) -> None:
        """应用边框。"""
        try:
            width = ld.get("width", 0)
            if width and width > 0:
                shape.line.width = width
            if ld.get("color"):
                shape.line.color.rgb = _hex_to_rgb(ld["color"])
        except Exception:
            pass

    def _apply_paragraphs(self, tf, p_list: list[dict[str, Any]]) -> None:
        """将段落列表填入 TextFrame。"""
        for pi, pd in enumerate(p_list):
            if pi == 0:
                para = tf.paragraphs[0]
            else:
                para = tf.add_paragraph()

            # 对齐
            align = pd.get("align")
            if align:
                para.alignment = _ALIGN_REV.get(align)

            # 缩进
            if pd.get("level"):
                para.level = pd["level"]

            # runs
            runs = pd.get("r", [])
            for ri, rd in enumerate(runs):
                if ri == 0:
                    run = para.runs[0] if para.runs else para.add_run()
                else:
                    run = para.add_run()
                run.text = rd.get("text", "")

                if rd.get("font"):
                    run.font.name = rd["font"]
                if rd.get("size"):
                    run.font.size = Pt(rd["size"])
                if rd.get("bold"):
                    run.font.bold = True
                if rd.get("italic"):
                    run.font.italic = True
                if rd.get("underline"):
                    run.font.underline = True
                if rd.get("strike"):
                    run.font.strikethrough = True
                if rd.get("color"):
                    run.font.color.rgb = _hex_to_rgb(rd["color"])
                if rd.get("href"):
                    try:
                        run.hyperlink.address = rd["href"]
                    except Exception:
                        pass

        # 清理空段落（add_paragraph 会自动创建一个空段落，若无 run 则删掉引用）
        # 确保第一段至少有一个 run
        if not tf.paragraphs[0].runs:
            tf.paragraphs[0].add_run().text = ""