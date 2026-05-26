"""空间分析模块 — overlaps & gaps 纯函数计算。

不依赖 python-pptx，仅操作 shape dict 中的 bbox 和 z 字段。

Algorithm:
  overlaps: 两两比较所有 shape 的 bbox，如相交则记录上层/下层/重叠区域。
  gaps: 对投影重叠的相邻非重叠 shape 对，记录最近的水平/垂直间距。
"""

from __future__ import annotations

from typing import Any


def compute(spatial_info: dict[str, Any], shapes: list[dict[str, Any]]) -> None:
    """计算并填充 spatial_info 到 slide dict 中（原地修改）。

    Args:
        spatial_info: slide 级的 spatial_info dict（会被修改）。
        shapes: 该 slide 的 shapes 列表。
    """
    overlaps = _detect_overlaps(shapes)
    if overlaps:
        spatial_info["_overlaps"] = overlaps

    gaps = _detect_gaps(shapes)
    if gaps:
        spatial_info["_gaps"] = gaps


# ── bbox helper ─────────────────────────────────────────────


def _bb(shape: dict[str, Any]) -> tuple[int, int, int, int]:
    """提取 bbox 为 (left, top, right, bottom)。"""
    b = shape["bbox"]
    return (b["left"], b["top"], b["left"] + b["width"], b["top"] + b["height"])


def _intersect_region(
    a: tuple[int, int, int, int], b: tuple[int, int, int, int]
) -> dict[str, int] | None:
    """计算两个 bbox 的交集，不相交返回 None。"""
    l = max(a[0], b[0])
    t = max(a[1], b[1])
    r = min(a[2], b[2])
    d = min(a[3], b[3])
    if l < r and t < d:
        return {"left": l, "top": t, "width": r - l, "height": d - t}
    return None


# ── overlaps ────────────────────────────────────────────────


def _detect_overlaps(shapes: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """检测所有重叠关系。"""
    overlaps: list[dict[str, Any]] = []
    for i, sa in enumerate(shapes):
        if "bbox" not in sa:
            continue
        bb_a = _bb(sa)
        for j, sb in enumerate(shapes[i + 1 :], start=i + 1):
            if "bbox" not in sb:
                continue
            bb_b = _bb(sb)
            region = _intersect_region(bb_a, bb_b)
            if region is None:
                continue
            # 确定谁上谁下：z 值大的在上，无 z 时用数组索引
            za = sa.get("z", i)
            zb = sb.get("z", j)
            if za >= zb:
                above_id, below_id = sa.get("_id"), sb.get("_id")
            else:
                above_id, below_id = sb.get("_id"), sa.get("_id")
            overlaps.append({
                "above": above_id,
                "below": below_id,
                "region": region,
            })
    return overlaps


# ── gaps ────────────────────────────────────────────────────


def _detect_gaps(shapes: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """检测投影重叠的相邻元素之间的间距。

    仅计算水平或垂直方向上投影重叠的 shape 对：
    - 垂直间距：A 在 B 上方，且水平投影有交集
    - 水平间距：A 在 B 左侧，且垂直投影有交集
    """
    all_gaps: list[dict[str, Any]] = []
    n = len(shapes)

    for i in range(n):
        sa = shapes[i]
        if "bbox" not in sa or "_id" not in sa:
            continue
        al, at, ar, ab = _bb(sa)
        id_a = sa["_id"]

        for j in range(i + 1, n):
            sb = shapes[j]
            if "bbox" not in sb or "_id" not in sb:
                continue
            bl, bt, br, bb = _bb(sb)
            id_b = sb["_id"]

            # 水平投影是否重叠
            h_overlap = al < br and ar > bl
            # 垂直投影是否重叠
            v_overlap = at < bb and ab > bt

            # A 在 B 上方
            if ab <= bt and h_overlap:
                all_gaps.append({
                    "a": id_a, "b": id_b, "dir": "v",
                    "gap": bt - ab,
                })
            # B 在 A 上方
            elif bb <= at and h_overlap:
                all_gaps.append({
                    "a": id_b, "b": id_a, "dir": "v",
                    "gap": at - bb,
                })

            # A 在 B 左侧
            if ar <= bl and v_overlap:
                all_gaps.append({
                    "a": id_a, "b": id_b, "dir": "h",
                    "gap": bl - ar,
                })
            # B 在 A 左侧
            elif br <= al and v_overlap:
                all_gaps.append({
                    "a": id_b, "b": id_a, "dir": "h",
                    "gap": al - br,
                })

    # 去重：对同一个 (a, b, dir) 只保留 gap 最小的
    deduped: dict[tuple, dict[str, Any]] = {}
    for g in all_gaps:
        key = (g["a"], g["b"], g["dir"])
        if key not in deduped or g["gap"] < deduped[key]["gap"]:
            deduped[key] = g

    return sorted(deduped.values(), key=lambda g: (g["dir"], g["gap"]))