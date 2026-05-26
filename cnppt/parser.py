"""PPTX → 中间格式 dict 解析器。

使用 python-pptx 读取 PPTX 文件，将其转换为符合 schema.json 定义的 dict。

Usage:
    from cnppt.parser import parse

    # 从文件路径解析
    data = parse("input.pptx")

    # 从 bytes 解析（用于测试的 BytesIO）
    import io
    data = parse(io.BytesIO(pptx_bytes))
"""

from __future__ import annotations

import io
import re
from pathlib import Path
from typing import Any, BinaryIO
from os import PathLike

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor

from cnppt.spatial import compute as _compute_spatial


# ── 公开 API ─────────────────────────────────────────────────


def parse(src: str | Path | BinaryIO) -> dict[str, Any]:
    """将 PPTX 文件解析为中间格式 dict。

    Args:
        src: PPTX 文件路径 (str/Path) 或已打开的 BytesIO。

    Returns:
        符合 schema.json 定义的 dict。
    """
    prs = Presentation(src)
    return PresentationParser(prs).parse()


# ── 对齐/颜色映射表 ─────────────────────────────────────────


_ALIGN_MAP: dict[int, str] = {
    PP_ALIGN.LEFT: "LEFT",
    PP_ALIGN.CENTER: "CENTER",
    PP_ALIGN.RIGHT: "RIGHT",
    PP_ALIGN.JUSTIFY: "JUSTIFY",
    PP_ALIGN.DISTRIBUTE: "DISTRIBUTE",
}


def _rgb_to_hex(color: RGBColor | None) -> str | None:
    """将 python-pptx RGBColor 转为 #RRGGBB 字符串。"""
    if color is None:
        return None
    return f"#{color[0]:02X}{color[1]:02X}{color[2]:02X}"


def _safe_rgb(attr_callable) -> str | None:
    """安全获取 .rgb 属性，失败返回 None。"""
    try:
        return _rgb_to_hex(attr_callable())
    except (AttributeError, TypeError, ValueError):
        return None


def _safe_attr(attr_callable, default=None):
    """安全获取属性值，失败返回 default。"""
    try:
        return attr_callable()
    except (AttributeError, TypeError, ValueError):
        return default


# ── 主解析器 ────────────────────────────────────────────────


class PresentationParser:
    """PPTX Presentation → dict 解析器。

    采用 visit 模式：对每种 shape 类型分派到专门的解析方法。
    """

    def __init__(self, prs: Presentation) -> None:
        self._prs = prs

    def parse(self) -> dict[str, Any]:
        """执行完整解析。"""
        data: dict[str, Any] = {"slides": []}

        # 仅当尺寸非默认值时才输出
        if self._prs.slide_width:
            data["width"] = self._prs.slide_width
        if self._prs.slide_height:
            data["height"] = self._prs.slide_height

        for idx, slide in enumerate(self._prs.slides):
            data["slides"].append(self._parse_slide(slide, idx))

        return data

    # ── Slide ────────────────────────────────────────────────

    def _parse_slide(self, slide, idx: int) -> dict[str, Any]:
        sd: dict[str, Any] = {"index": idx, "shapes": []}

        # 版式名称
        try:
            if slide.slide_layout:
                sd["layout"] = slide.slide_layout.name
        except (AttributeError, Exception):
            pass

        # 背景色
        bg_color = _safe_rgb(lambda: slide.background.fill.fore_color.rgb)
        if bg_color:
            sd["bg_color"] = bg_color

        # 备注
        try:
            notes = slide.notes_slide.notes_text_frame.text
            if notes.strip():
                sd["notes"] = notes.strip()
        except (AttributeError, Exception):
            pass

        # 形状（按 z-order，数组顺序即渲染顺序）
        for shape in slide.shapes:
            parsed = self._parse_shape(shape)
            if parsed is not None:
                sd["shapes"].append(parsed)

        # 空间关系分析
        if sd["shapes"]:
            spatial_info: dict[str, Any] = {}
            _compute_spatial(spatial_info, sd["shapes"])
            if spatial_info:
                sd.update(spatial_info)

        return sd

    # ── Shape 分派 ──────────────────────────────────────────

    def _parse_shape(self, shape) -> dict[str, Any] | None:
        """visit 模式分派入口。"""
        shape_type = shape.shape_type

        # 占位符（特殊处理，可能包含文本）
        if shape.is_placeholder:
            return self._parse_placeholder(shape)

        try:
            handler = {
                MSO_SHAPE_TYPE.PICTURE: self._parse_picture,
                MSO_SHAPE_TYPE.GROUP: self._parse_group,
                MSO_SHAPE_TYPE.TABLE: self._parse_table,
            }.get(shape_type)
        except (AttributeError, KeyError):
            handler = None

        if handler:
            return handler(shape)

        # text_box / auto_shape / 其他 → 走通用文本形状解析
        return self._parse_text_shape(shape)

    # ── 通用形状属性 ────────────────────────────────────────

    def _base_shape(self, shape) -> dict[str, Any]:
        """提取所有形状的公共属性。"""
        sd: dict[str, Any] = {
            "_id": shape.shape_id,
            "name": shape.name,
            "bbox": {
                "left": shape.left,
                "top": shape.top,
                "width": shape.width,
                "height": shape.height,
            },
        }
        if shape.rotation != 0:
            sd["rotation"] = shape.rotation

        # Fill
        fill_info = self._parse_fill(shape)
        if fill_info:
            sd["fill"] = fill_info

        # Line
        line_info = self._parse_line(shape)
        if line_info:
            sd["line"] = line_info

        return sd

    def _parse_fill(self, shape) -> dict[str, Any] | None:
        """解析填充样式。仅 SOLID 和 GRADIENT 输出。"""
        try:
            ft = shape.fill.type
        except Exception:
            return None

        if ft is None:
            return None

        from pptx.enum.dml import MSO_FILL_TYPE
        if ft == MSO_FILL_TYPE.SOLID:
            color = _safe_rgb(lambda: shape.fill.fore_color.rgb)
            if color:
                return {"type": "solid", "color": color}
            return None
        elif ft == MSO_FILL_TYPE.GRADIENT:
            # v1: 渐变类型检测，但不提取 stops（API 复杂）
            return {"type": "gradient"}

        return None  # BACKGROUND / TEXTURED / PICTURE / None → 不输出

    def _parse_line(self, shape) -> dict[str, Any] | None:
        """解析边框样式。"""
        try:
            width = shape.line.width
            if width is None or width == 0:
                return None
            # 检查是否有实际颜色填充
            if shape.line.fill.type is None:
                return None
        except Exception:
            return None

        line: dict[str, Any] = {"width": width}

        color = _safe_rgb(lambda: shape.line.color.rgb)
        if color:
            line["color"] = color

        # dash style
        try:
            dash_map = {
                1: "solid",
                2: "dash",
                3: "dot",
                4: "dash_dot",
                5: "long_dash",
            }
            line["dash"] = dash_map.get(shape.line.dash_style, "solid")
        except Exception:
            pass

        return line

    # ── 文本形状 ────────────────────────────────────────────

    def _parse_text_shape(self, shape) -> dict[str, Any]:
        """解析 text_box / auto_shape。"""
        sd = self._base_shape(shape)

        # 类型判断
        # auto_shape_type 属性在非 auto_shape 上抛 ValueError
        sd["type"] = "text_box"  # 默认
        try:
            at = shape.auto_shape_type
            if at is not None:
                sd["type"] = "auto_shape"
                try:
                    sd["subtype"] = at.name
                except AttributeError:
                    sd["subtype"] = str(at)
        except (ValueError, AttributeError):
            pass  # 保持 text_box

        # 段落文本
        if shape.has_text_frame:
            paragraphs = self._parse_text_frame(shape.text_frame)
            if paragraphs:
                sd["p"] = paragraphs

        return sd

    def _parse_text_frame(self, tf) -> list[dict[str, Any]]:
        """解析 TextFrame → 段落列表。"""
        result: list[dict[str, Any]] = []
        for para in tf.paragraphs:
            pd = self._parse_paragraph(para)
            if pd and pd["r"]:  # 仅保留有文本内容的段落
                result.append(pd)
        return result

    def _parse_paragraph(self, para) -> dict[str, Any] | None:
        """解析单个 Paragraph。"""
        runs = []
        for run in para.runs:
            rd = self._parse_run(run)
            if rd["text"] or len(para.runs) == 1:
                # 保留空 run（可能是单一占位 run），也保留有内容的 run
                runs.append(rd)
            # 跳过无文本的额外空 run

        if not runs:
            return None

        pd: dict[str, Any] = {"r": runs}

        # 对齐（仅非默认值输出）
        try:
            if para.alignment is not None:
                align = _ALIGN_MAP.get(para.alignment)
                if align and align != "LEFT":
                    pd["align"] = align
        except Exception:
            pass

        # 缩进级别
        try:
            if para.level is not None and para.level > 0:
                pd["level"] = para.level
        except Exception:
            pass

        # 项目符号
        try:
            if para.bullet is not None and para.bullet:
                pd["bullet"] = True
        except Exception:
            pass

        # 段落间距
        spacing = self._parse_paragraph_spacing(para)
        if spacing:
            pd["spacing"] = spacing

        return pd

    def _parse_paragraph_spacing(self, para) -> dict[str, Any] | None:
        """解析段前/段后/行间距。"""
        s: dict[str, Any] = {}
        try:
            if para.space_before is not None and para.space_before > 0:
                s["before"] = para.space_before
        except Exception:
            pass
        try:
            if para.space_after is not None and para.space_after > 0:
                s["after"] = para.space_after
        except Exception:
            pass
        try:
            if para.line_spacing is not None and para.line_spacing != 1.0:
                s["line"] = para.line_spacing
        except Exception:
            pass
        return s if s else None

    def _parse_run(self, run) -> dict[str, Any]:
        """解析单个 Run。"""
        rd: dict[str, Any] = {"text": run.text}

        font = run.font

        # 字体名称
        fname = _safe_attr(lambda: font.name)
        if fname:
            rd["font"] = fname

        # 字号（EMU → pt）
        fsize = _safe_attr(lambda: font.size)
        if fsize is not None:
            rd["size"] = round(fsize / 12700, 1)

        # 粗体
        bold = _safe_attr(lambda: font.bold)
        if bold:
            rd["bold"] = True

        # 斜体
        italic = _safe_attr(lambda: font.italic)
        if italic:
            rd["italic"] = True

        # 下划线
        underline = _safe_attr(lambda: font.underline)
        if underline:
            rd["underline"] = True

        # 删除线
        strike = _safe_attr(lambda: font.strikethrough)
        if strike:
            rd["strike"] = True

        # 文字颜色
        fc = _safe_rgb(lambda: font.color.rgb)
        if fc:
            rd["color"] = fc

        # 超链接
        try:
            if run.hyperlink and run.hyperlink.address:
                rd["href"] = run.hyperlink.address
        except Exception:
            pass

        return rd

    # ── 占位符 ──────────────────────────────────────────────

    def _parse_placeholder(self, shape) -> dict[str, Any]:
        """解析占位符形状。"""
        sd = self._base_shape(shape)
        sd["type"] = "placeholder"

        try:
            ph_type = shape.placeholder_format.type
            _PP_MAP = {
                1: "TITLE", 2: "BODY", 3: "CENTER_TITLE", 4: "SUBTITLE",
                5: "CONTENT", 6: "PICTURE", 7: "TABLE", 8: "CHART",
                9: "DATE", 10: "FOOTER", 11: "SLIDE_NUMBER",
            }
            sd["role"] = _PP_MAP.get(ph_type, str(ph_type))
        except Exception:
            pass

        # 可能包含文本
        if shape.has_text_frame:
            paragraphs = self._parse_text_frame(shape.text_frame)
            if paragraphs:
                sd["p"] = paragraphs

        return sd

    # ── 表格 ────────────────────────────────────────────────

    def _parse_table(self, shape) -> dict[str, Any]:
        """解析表格形状。"""
        sd = self._base_shape(shape)
        sd["type"] = "table"

        table = shape.table
        rows = []
        for row in table.rows:
            cells = []
            for cell in row.cells:
                cd: dict[str, Any] = {"text": cell.text}

                # 尝试获取单元格字体格式（取第一个 run）
                try:
                    tf = cell.text_frame
                    if tf.paragraphs and tf.paragraphs[0].runs:
                        font = tf.paragraphs[0].runs[0].font
                        if _safe_attr(lambda: font.bold):
                            cd["bold"] = True
                        fc = _safe_rgb(lambda: font.color.rgb)
                        if fc:
                            cd["color"] = fc
                        fs = _safe_attr(lambda: font.size)
                        if fs is not None:
                            cd["size"] = round(fs / 12700, 1)
                        fn = _safe_attr(lambda: font.name)
                        if fn:
                            cd["font"] = fn

                    # 对齐
                    if tf.paragraphs and tf.paragraphs[0].alignment:
                        align = _ALIGN_MAP.get(tf.paragraphs[0].alignment)
                        if align and align != "LEFT":
                            cd["align"] = align
                except Exception:
                    pass

                # 单元格背景色
                try:
                    bgc = _safe_rgb(lambda: cell.fill.fore_color.rgb)
                    if bgc:
                        cd["fill"] = bgc
                except Exception:
                    pass

                cells.append(cd)
            rows.append({"cells": cells})

        sd["rows"] = rows

        # 列宽
        try:
            widths = [col.width for col in table.columns if col.width > 0]
            if widths:
                sd["col_widths"] = widths
        except Exception:
            pass

        return sd

    # ── 图片 ────────────────────────────────────────────────

    def _parse_picture(self, shape) -> dict[str, Any]:
        """解析图片形状。"""
        sd = self._base_shape(shape)
        sd["type"] = "picture"

        # 提取图片信息
        try:
            img = shape.image
            # 记录内容类型和大小，但不嵌入 base64（太大）
            sd["_image_content_type"] = img.content_type
            sd["_image_size"] = len(img.blob)
        except Exception:
            pass

        # 用户需手动指定 src 路径（或通过导出功能生成）
        sd["src"] = ""
        return sd

    # ── 组合 ────────────────────────────────────────────────

    def _parse_group(self, shape) -> dict[str, Any]:
        """递归解析组合形状。"""
        sd = self._base_shape(shape)
        sd["type"] = "group"

        children = []
        for child in shape.shapes:
            parsed = self._parse_shape(child)
            if parsed is not None:
                children.append(parsed)
        sd["shapes"] = children
        return sd