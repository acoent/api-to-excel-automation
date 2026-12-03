"""Select and normalize records from a JSON payload."""

import json
import math
from typing import Any

from .config import Field

Cell = str | int | float | bool | None


def get_path(value: Any, path: str) -> Any:
    if not path:
        return value
    for key in path.split("."):
        if not isinstance(value, dict):
            return None
        value = value.get(key)
    return value


def extract_records(payload: Any, path: str) -> list[dict]:
    records = get_path(payload, path)
    if not isinstance(records, list) or any(not isinstance(row, dict) for row in records):
        raise ValueError(f"Expected an array of objects at {path or '<root>'}")
    return records


def normalize(records: list[dict], fields: tuple[Field, ...]) -> list[tuple[Cell, ...]]:
    return [tuple(normalize_value(get_path(record, f.path), f) for f in fields)
            for record in records]


def normalize_value(value: Any, field: Field) -> Cell:
    if isinstance(value, float) and not math.isfinite(value):
        raise ValueError(f"Non-finite number in field {field.path}")
    if isinstance(value, int) and not isinstance(value, bool) and abs(value) >= 10**15:
        value = str(value)
    if isinstance(value, (list, dict)):
        value = json.dumps(value, ensure_ascii=False, separators=(",", ":"), allow_nan=False)
    if field.format == "text" and value is not None:
        value = str(value)
    if isinstance(value, str) and len(value) > 32_767:
        raise ValueError(f"Field {field.path} exceeds the Excel cell character limit")
    return value
