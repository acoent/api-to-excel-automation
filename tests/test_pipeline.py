"""Tests run offline using the standard library and the project dependency."""

import io
import json
import unittest
from dataclasses import replace
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch
from urllib.error import HTTPError
from urllib.parse import parse_qs, urlsplit
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from api_to_excel.__main__ import main
from api_to_excel.client import FetchError, fetch_json, fetch_records, retry_delay
from api_to_excel.config import Field, load_settings
from api_to_excel.data import extract_records, normalize
from api_to_excel.report import write_report

ROOT = Path(__file__).resolve().parents[1]
CONFIG = ROOT / "examples/catalog.json"
SAMPLE = ROOT / "examples/sample-products.json"
NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"


def cell_value(archive: ZipFile, sheet: ET.Element, address: str):
    cell = sheet.find(f".//{NS}c[@r='{address}']")
    value = cell.findtext(f"{NS}v") if cell is not None else None
    if value is None:
        return None
    if cell.attrib.get("t") == "s":
        strings = ET.fromstring(archive.read("xl/sharedStrings.xml"))
        return "".join(strings[int(value)].itertext())
    return value


class DataTests(unittest.TestCase):
    def test_nested_paths_nulls_arrays_and_numeric_types(self):
        fields = (Field("spec.size", "Size"), Field("spec.tags", "Tags"),
                  Field("missing.name", "Name"), Field("id", "Identifier", "text"),
                  Field("zero", "Zero"))
        records = [{"spec": {"size": 2.5, "tags": ["a", "b"]}, "id": 125, "zero": 0}]
        self.assertEqual(normalize(records, fields), [(2.5, '["a","b"]', None, "125", 0)])

    def test_root_and_nested_record_paths(self):
        records = [{"id": 1}]
        self.assertEqual(extract_records(records, ""), records)
        self.assertEqual(extract_records({"data": {"items": records}}, "data.items"), records)

    def test_rejects_invalid_payload_shape(self):
        for payload in ({}, {"items": {}}, {"items": [1]}):
            with self.subTest(payload=payload), self.assertRaisesRegex(ValueError, "items"):
                extract_records(payload, "items")

    def test_config_rejects_pagination_param_collision(self):
        with TemporaryDirectory() as directory:
            path = Path(directory) / "config.json"
            data = json.loads(CONFIG.read_text(encoding="utf-8"))
            data["params"]["skip"] = 10
            path.write_text(json.dumps(data), encoding="utf-8")
            with self.assertRaisesRegex(ValueError, "pagination"):
                load_settings(path)


class ClientTests(unittest.TestCase):
    def setUp(self):
        settings = load_settings(CONFIG)
        self.settings = replace(settings, pagination=replace(settings.pagination, page_size=2))

    @patch("api_to_excel.client.urlopen")
    def test_get_encodes_parameters_and_sets_timeout(self, request):
        request.return_value = io.BytesIO(b'{"products":[]}')
        self.assertEqual(fetch_json(self.settings, {"q": "desk & lamp"}), {"products": []})
        url = request.call_args.args[0].full_url
        self.assertEqual(parse_qs(urlsplit(url).query), {"q": ["desk & lamp"]})
        self.assertEqual(request.call_args.kwargs["timeout"], 10)

    @patch("api_to_excel.client.fetch_json")
    def test_pagination_stops_at_total_and_preserves_query_parameters(self, fetch):
        fetch.side_effect = [{"products": [{"id": 1}, {"id": 2}], "total": 3},
                             {"products": [{"id": 3}], "total": 3}]
        self.assertEqual(fetch_records(self.settings), [{"id": 1}, {"id": 2}, {"id": 3}])
        self.assertEqual([call.args[1]["skip"] for call in fetch.call_args_list], [0, 2])
        self.assertEqual(fetch.call_args.args[1]["limit"], 2)
        self.assertEqual(fetch.call_args.args[1]["sortBy"], "id")

    @patch("api_to_excel.client.fetch_json")
    def test_without_total_stops_at_short_page(self, fetch):
        settings = replace(self.settings,
                           pagination=replace(self.settings.pagination, total_path=None))
        fetch.side_effect = [{"products": [{"id": 1}, {"id": 2}]}, {"products": []}]
        self.assertEqual(len(fetch_records(settings)), 2)
        self.assertEqual(fetch.call_count, 2)

    @patch("api_to_excel.client.fetch_json")
    def test_single_request_mode(self, fetch):
        fetch.return_value = {"products": [{"id": 1}]}
        self.assertEqual(fetch_records(replace(self.settings, pagination=None)), [{"id": 1}])
        fetch.assert_called_once()
        self.assertNotIn("skip", fetch.call_args.args[1])

    @patch("api_to_excel.client.fetch_json")
    def test_pagination_guard_blocks_partial_response(self, fetch):
        fetch.return_value = {"products": [{"id": 1}], "total": 4}
        settings = replace(self.settings,
                           pagination=replace(self.settings.pagination, max_pages=1))
        with self.assertRaisesRegex(FetchError, "exceeded"):
            fetch_records(settings)

    @patch("api_to_excel.client.fetch_json")
    def test_empty_page_before_total_is_an_error(self, fetch):
        fetch.return_value = {"products": [], "total": 4}
        with self.assertRaisesRegex(FetchError, "empty page"):
            fetch_records(self.settings)

    @patch("api_to_excel.client.time.sleep")
    @patch("api_to_excel.client.urlopen")
    def test_rate_limit_respects_retry_after(self, request, sleep):
        request.side_effect = [HTTPError(self.settings.endpoint, 429, "", {"Retry-After": "2"}, None),
                               io.BytesIO(b'{"products": []}')]
        with self.assertLogs("api_to_excel.client", "WARNING"):
            self.assertEqual(fetch_json(self.settings, {}), {"products": []})
        sleep.assert_called_once_with(2)

    def test_retry_after_date_and_invalid_header(self):
        self.assertEqual(retry_delay("Wed, 21 Oct 2015 07:28:00 GMT", 0), 0)
        self.assertEqual(retry_delay("sometime later", 2), 4)

    @patch("api_to_excel.client.time.sleep")
    @patch("api_to_excel.client.urlopen")
    def test_timeout_retries_are_bounded(self, request, sleep):
        request.side_effect = TimeoutError()
        with self.assertLogs("api_to_excel.client", "WARNING"):
            with self.assertRaisesRegex(FetchError, "timed out after 2 attempt"):
                fetch_json(replace(self.settings, retries=1), {})
        self.assertEqual(request.call_count, 2)
        sleep.assert_called_once_with(1)

    @patch("api_to_excel.client.time.sleep")
    @patch("api_to_excel.client.urlopen")
    def test_long_rate_limit_wait_fails_without_early_retry(self, request, sleep):
        request.side_effect = HTTPError(self.settings.endpoint, 429, "", {"Retry-After": "60"}, None)
        with self.assertRaisesRegex(FetchError, "server requested a retry"):
            fetch_json(self.settings, {})
        request.assert_called_once()
        sleep.assert_not_called()

    @patch("api_to_excel.client.urlopen")
    def test_permanent_http_error_is_not_retried(self, request):
        request.side_effect = HTTPError(self.settings.endpoint, 404, "", {}, None)
        with self.assertRaisesRegex(FetchError, "HTTP 404"):
            fetch_json(self.settings, {})
        request.assert_called_once()

    @patch("api_to_excel.client.urlopen")
    def test_invalid_json_fails_without_retry(self, request):
        request.return_value = io.BytesIO(b"<html>service unavailable</html>")
        with self.assertRaisesRegex(FetchError, "invalid JSON"):
            fetch_json(self.settings, {})
        request.assert_called_once()


class WorkbookTests(unittest.TestCase):
    def test_offline_cli_output_reconciles_to_source(self):
        records = json.loads(SAMPLE.read_text(encoding="utf-8"))["products"]
        with TemporaryDirectory() as directory, self.assertLogs("api_to_excel", "INFO"):
            output = Path(directory) / "nested" / "output.xlsx"
            result = main(["--config", str(CONFIG), "--offline", str(SAMPLE),
                           "--output", str(output)])
            self.assertEqual(result, 0)
            with ZipFile(output) as archive:
                workbook = ET.fromstring(archive.read("xl/workbook.xml"))
                self.assertEqual([s.attrib["name"] for s in workbook.iter(f"{NS}sheet")],
                                 ["Summary", "Details"])
                summary, details = [ET.fromstring(archive.read(f"xl/worksheets/sheet{i}.xml"))
                                    for i in (1, 2)]
                self.assertEqual(int(cell_value(archive, summary, "C6")), len(records))
                self.assertEqual(cell_value(archive, details, "C8"), records[0]["title"])
                self.assertEqual(float(cell_value(archive, details, "H8")),
                                 records[0]["dimensions"]["width"])
                count = sum(int(cell_value(archive, summary, f"C{row}"))
                            for row in range(14, 20))
                stock = sum(int(cell_value(archive, summary, f"D{row}"))
                            for row in range(14, 20))
                self.assertEqual(count, len(records))
                self.assertEqual(stock, sum(row["stock"] for row in records))
                self.assertEqual(details.find(f"{NS}autoFilter").get("ref"), "B7:H37")
                self.assertEqual(next(details.iter(f"{NS}pane")).get("topLeftCell"), "C8")

    def test_formula_and_url_like_strings_remain_text(self):
        settings = replace(load_settings(CONFIG), fields=(Field("name", "Name"),),
                           group_by=None, sum_field=None)
        with TemporaryDirectory() as directory:
            output = Path(directory) / "text.xlsx"
            write_report(output, settings, [("=1+1",), ("https://example.com",),
                                            ("{=1+1}",)], offline=True)
            with ZipFile(output) as archive:
                detail = ET.fromstring(archive.read("xl/worksheets/sheet2.xml"))
                self.assertEqual(cell_value(archive, detail, "B8"), "=1+1")
                self.assertEqual(cell_value(archive, detail, "B9"), "https://example.com")
                self.assertEqual(cell_value(archive, detail, "B10"), "{=1+1}")
                self.assertIsNone(detail.find(f".//{NS}f"))
                self.assertIsNone(detail.find(f".//{NS}hyperlinks"))

    def test_report_failure_preserves_existing_workbook(self):
        settings = load_settings(CONFIG)
        with TemporaryDirectory() as directory:
            output = Path(directory) / "report.xlsx"
            write_report(output, settings, [], offline=True)
            original = output.read_bytes()
            with self.assertRaisesRegex(ValueError, "non-numeric"):
                write_report(output, settings, [(None, None, "Office", None, 1, "bad", 2)],
                             offline=True)
            self.assertEqual(output.read_bytes(), original)
            self.assertEqual(list(output.parent.iterdir()), [output])

    def test_bad_offline_response_exits_without_output(self):
        with TemporaryDirectory() as directory, self.assertLogs("api_to_excel", "ERROR"):
            fixture = Path(directory) / "bad.json"
            fixture.write_text('{"products":[false]}', encoding="utf-8")
            output = Path(directory) / "bad.xlsx"
            self.assertEqual(main(["--config", str(CONFIG), "--offline", str(fixture),
                                   "--output", str(output)]), 1)
            self.assertFalse(output.exists())
