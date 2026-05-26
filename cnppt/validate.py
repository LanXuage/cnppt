"""JSON 中间格式的校验与序列化工具。

以 schema.json 为单一事实来源，提供校验、序列化、反序列化等能力。
"""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any

import jsonschema

# schema.json 与本文件同目录
_SCHEMA_PATH = Path(__file__).parent / "schema.json"
_schema_cache: dict | None = None


def get_schema() -> dict:
    """加载内置的 JSON Schema 定义。

    Returns:
        已加载的 schema dict。首次调用时从文件读取，后续返回缓存。
    """
    global _schema_cache
    if _schema_cache is None:
        with open(_SCHEMA_PATH, encoding="utf-8") as f:
            _schema_cache = json.load(f)
    return _schema_cache


def validate(data: dict[str, Any]) -> None:
    """校验 JSON 数据是否符合中间格式 schema。

    Args:
        data: 待校验的 dict。

    Raises:
        jsonschema.ValidationError: 数据不符合 schema 时抛出。
    """
    jsonschema.validate(data, get_schema())


def is_valid(data: dict[str, Any]) -> bool:
    """检查 JSON 数据是否符合中间格式 schema（不抛异常版本）。

    Args:
        data: 待检查的 dict。

    Returns:
        True 表示合法，False 表示不合法。
    """
    try:
        validate(data)
        return True
    except jsonschema.ValidationError:
        return False


def to_json(data: dict[str, Any], indent: int = 2) -> str:
    """将中间格式 dict 序列化为 JSON 字符串。

    Args:
        data: 符合 schema 的 dict。
        indent: 缩进空格数。传入 None 为紧凑输出。

    Returns:
        格式化（或紧凑）的 JSON 字符串。
    """
    return json.dumps(data, ensure_ascii=False, indent=indent)


def from_json(text: str) -> dict[str, Any]:
    """从 JSON 字符串反序列化并校验。

    Args:
        text: JSON 字符串。

    Returns:
        校验通过的 dict。

    Raises:
        jsonschema.ValidationError: JSON 解析成功但不符合 schema。
        json.JSONDecodeError: 非合法 JSON。
    """
    data = json.loads(text)
    validate(data)
    return data