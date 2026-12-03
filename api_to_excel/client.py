"""Retrieve JSON with bounded retries and optional offset pagination."""

import http.client
import json
import logging
import time
from datetime import datetime, timezone
from email.utils import parsedate_to_datetime
from typing import Any
from urllib.error import HTTPError, URLError
from urllib.parse import urlencode
from urllib.request import Request, urlopen

from .config import Settings, invalid_constant
from .data import extract_records, get_path

LOG = logging.getLogger(__name__)
RETRYABLE = {408, 429, 500, 502, 503, 504}
MAX_RETRY_WAIT = 30


class FetchError(Exception):
    """The API request failed or could not yield a complete report."""


def retry_delay(header: str | None, attempt: int) -> float:
    if header:
        try:
            if header.isascii() and header.isdecimal():
                return int(header)
            timestamp = parsedate_to_datetime(header)
            if timestamp.tzinfo is None:
                timestamp = timestamp.replace(tzinfo=timezone.utc)
            return max(0, (timestamp - datetime.now(timezone.utc)).total_seconds())
        except (ValueError, TypeError, OverflowError):
            pass
    return min(MAX_RETRY_WAIT, 2**attempt)


def fetch_json(settings: Settings, params: dict) -> Any:
    url = settings.endpoint + (f"?{urlencode(params)}" if params else "")
    request = Request(url, headers={"Accept": "application/json",
                                    "User-Agent": "api-to-excel-automation/1.0"})
    for attempt in range(settings.retries + 1):
        retry_after = None
        try:
            with urlopen(request, timeout=settings.timeout_seconds) as response:
                return json.loads(response.read(), parse_constant=invalid_constant)
        except HTTPError as error:
            status = error.code
            retry_after = error.headers.get("Retry-After") if error.headers else None
            error.close()
            failure = f"HTTP {status}"
            if status not in RETRYABLE:
                raise FetchError(failure) from None
        except (URLError, OSError, http.client.HTTPException) as error:
            reason = getattr(error, "reason", error)
            failure = ("Request timed out" if isinstance(reason, TimeoutError)
                       else f"Network request failed ({type(reason).__name__})")
        except (ValueError, RecursionError):
            raise FetchError("API response contains invalid JSON") from None

        if attempt == settings.retries:
            raise FetchError(f"{failure} after {attempt + 1} attempt(s)")
        delay = retry_delay(retry_after, attempt)
        if delay > MAX_RETRY_WAIT:
            raise FetchError(f"{failure}: server requested a retry in {delay:.0f}s "
                             f"(maximum wait {MAX_RETRY_WAIT}s)")
        LOG.warning("%s. Retrying in %.1fs (%d/%d)", failure, delay,
                    attempt + 1, settings.retries)
        time.sleep(delay)
    raise AssertionError("Retry loop exited unexpectedly")


def fetch_records(settings: Settings) -> list[dict]:
    pagination = settings.pagination
    if pagination is None:
        return extract_records(fetch_json(settings, settings.params), settings.records_path)

    offset = pagination.start_offset
    records: list[dict] = []
    for page in range(1, pagination.max_pages + 1):
        parameters = {**settings.params, pagination.limit_param: pagination.page_size,
                      pagination.offset_param: offset}
        payload = fetch_json(settings, parameters)
        batch = extract_records(payload, settings.records_path)
        LOG.info("Page %d at offset %d returned %d records", page, offset, len(batch))
        if len(batch) > pagination.page_size:
            raise FetchError("API returned more records than the requested page size")
        records.extend(batch)
        offset += len(batch)
        if pagination.total_path is None:
            if len(batch) < pagination.page_size:
                return records
            continue

        total = get_path(payload, pagination.total_path)
        if type(total) is not int or total < 0:
            raise FetchError(f"Expected a non-negative integer at {pagination.total_path}")
        if offset >= total:
            if batch and offset > total:
                raise FetchError("API returned records beyond its reported total")
            return records
        if not batch:
            raise FetchError("API returned an empty page before its reported total")

    raise FetchError(f"Pagination exceeded {pagination.max_pages} pages")
