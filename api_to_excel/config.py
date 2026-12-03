"""JSON settings for selecting API data and laying out a report."""

import json
from dataclasses import dataclass
from pathlib import Path
from typing import Any
from urllib.parse import urlsplit


@dataclass(frozen=True)
class Field:
    path: str
    header: str
    format: str = "general"


@dataclass(frozen=True)
class Pagination:
    limit_param: str = "limit"
    offset_param: str = "skip"
    page_size: int = 50
    max_pages: int = 100
    start_offset: int = 0
    total_path: str | None = None

    def __post_init__(self) -> None:
        for key in (self.limit_param, self.offset_param):
            if not isinstance(key, str) or not key.strip():
                raise ValueError("Pagination parameter names must be non-empty strings")
        if self.limit_param == self.offset_param:
            raise ValueError("Pagination parameter names must differ")
        check_int(self.page_size, "page_size")
        check_int(self.max_pages, "max_pages")
        check_int(self.start_offset, "start_offset", minimum=0)
        if self.total_path is not None:
            check_path(self.total_path)


@dataclass(frozen=True)
class Settings:
    endpoint: str
    params: dict[str, str | int | float]
    records_path: str
    fields: tuple[Field, ...]
    pagination: Pagination | None
    title: str
    group_by: str | None
    sum_field: str | None
    sum_label: str
    timeout_seconds: int
    retries: int


def check_int(value: object, name: str, minimum: int = 1) -> None:
    if type(value) is not int or value < minimum:
        raise ValueError(f"{name} must be an integer >= {minimum}")


def check_path(value: object, allow_root: bool = False) -> None:
    if allow_root and value == "":
        return
    if not isinstance(value, str) or any(not part for part in value.split(".")):
        raise ValueError("JSON paths must contain non-empty dot-separated keys")


def invalid_constant(value: str) -> Any:
    raise ValueError(f"Invalid JSON number: {value}")


def read_json(path: Path) -> Any:
    return json.loads(path.read_text(encoding="utf-8-sig"), parse_constant=invalid_constant)


def load_settings(path: Path) -> Settings:
    data = read_json(path)
    if not isinstance(data, dict):
        raise ValueError("Configuration must be a JSON object")
    endpoint = data.get("endpoint")
    if not isinstance(endpoint, str):
        raise ValueError("endpoint must be an HTTP(S) URL")
    url = urlsplit(endpoint)
    if (url.scheme not in {"http", "https"} or not url.hostname
            or url.username is not None or "?" in endpoint or "#" in endpoint):
        raise ValueError("Use an HTTP(S) endpoint without credentials, query or fragment")
    if url.port == 0:
        raise ValueError("endpoint port must be positive")

    params = data.get("params", {})
    if not isinstance(params, dict) or any(type(v) not in (str, int, float)
                                            for v in params.values()):
        raise ValueError("params must map names to string or numeric values")
    records_path = data.get("records_path", "")
    check_path(records_path, allow_root=True)

    field_specs = data.get("fields")
    if not isinstance(field_specs, list) or not 1 <= len(field_specs) <= 16_383:
        raise ValueError("Provide 1 to 16,383 field definitions")
    fields = tuple(Field(**spec) for spec in field_specs)
    for field in fields:
        check_path(field.path)
        if not isinstance(field.header, str) or not field.header.strip() or len(field.header) > 255:
            raise ValueError("Field headers must contain 1 to 255 characters")
        if field.format not in ("general", "integer", "decimal", "usd", "text"):
            raise ValueError(f"Unsupported format for {field.header}")
    if len({f.header.casefold() for f in fields}) != len(fields):
        raise ValueError("Field headers must be unique")

    options = data.get("pagination")
    pagination = Pagination(**options) if options is not None else None
    if pagination and {pagination.limit_param, pagination.offset_param} & params.keys():
        raise ValueError("Set pagination values in pagination, outside params")
    group_by = data.get("group_by")
    sum_field = data.get("sum_field")
    if group_by is not None and group_by not in [f.path for f in fields]:
        raise ValueError("group_by must refer to a selected field path")
    if sum_field is not None and (group_by is None or not any(
        f.path == sum_field and f.format != "text" for f in fields
    )):
        raise ValueError("sum_field needs group_by and a selected numeric field")

    title = data.get("title", "API data report")
    sum_label = data.get("sum_label", "Total")
    for label in (title, sum_label):
        if not isinstance(label, str) or not label.strip() or len(label) > 100:
            raise ValueError("title and sum_label must contain 1 to 100 characters")
    timeout = data.get("timeout_seconds", 10)
    retries = data.get("retries", 3)
    check_int(timeout, "timeout_seconds")
    check_int(retries, "retries", minimum=0)
    if retries > 6:
        raise ValueError("retries must be between 0 and 6")
    return Settings(endpoint, params, records_path, fields, pagination, title,
                    group_by, sum_field, sum_label, timeout, retries)
