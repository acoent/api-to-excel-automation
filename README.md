# API-to-Excel Reporting Automation

A self-directed portfolio demonstration for teams that need a recurring Excel report from an API. The included example turns a product catalog into a stock summary by category and a filterable product sheet. Running the same configuration again replaces the manual work of fetching pages, extracting fields, and formatting the workbook.

![Summary worksheet screenshot from Microsoft Excel](previews/summary.png)

![Details worksheet screenshot from Microsoft Excel](previews/details.png)


Try the offline sample from the repository root after [setting up the environment](#run-the-demo).

```powershell
.\.venv\Scripts\python.exe -m api_to_excel --offline examples/sample-products.json --output reports/catalog-offline.xlsx
```

## Run the demo

Requires Python 3.10 or later. The only third-party runtime dependency is XlsxWriter.

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
```

On macOS or Linux, use `python3` to create the environment and `.venv/bin/python` to run the remaining commands. Run commands from the project folder.

### Offline sample

The bundled JSON contains 30 fictional products across six categories. After dependency installation, this run works without internet access. Run the offline command shown above.


Open the generated file or the [included example workbook](examples/sample-catalog.xlsx). **Summary** shows export counts and category stock totals. **Details** has native filters, frozen headers and SKU column, numeric prices and stock, and width extracted from a nested JSON object.

### Live API

The default configuration uses the public [DummyJSON Products API](https://dummyjson.com/docs/products). It uses a public GET endpoint with no key and retrieves all pages of the selected fields.

```powershell
.\.venv\Scripts\python.exe -m api_to_excel --config examples/catalog.json --output reports/catalog-live.xlsx
```

The CLI reports page progress, row counts, missing-column warnings, retries, and the output path. Errors return exit code 1. A failed run keeps any previously generated workbook at the destination intact. A successful run replaces it. Close the file in Excel before regenerating it if Excel is holding it open.

## Adapt it to another API

Copy [examples/catalog.json](examples/catalog.json), edit the copy, and pass it with `--config`.

| Setting | What it controls |
| --- | --- |
| `endpoint` | HTTP(S) GET endpoint. Put query parameters in `params`. |
| `params` | Query parameter names and string or numeric values, such as a search term or sort order. |
| `records_path` | Dot-separated path to the record array, such as `data.items`. Use `""` for a top-level array. |
| `fields` | Ordered columns, each with a `path`, display `header`, and optional `format`. Formats are `general`, `integer`, `decimal`, `usd`, and `text`. |
| `pagination` | Set API-specific `offset_param`, `limit_param`, and `page_size`. Optionally set `start_offset`, `max_pages`, and `total_path`. Set it to `null` or omit it for a single request. |
| `group_by`, `sum_field`, `sum_label` | Optional grouping and numeric sum using selected field paths. Omit the sum to show counts by group. Omit grouping for export metadata only. |
| `title`, `timeout_seconds`, `retries` | Workbook title, network timeout, and retries per request after the first attempt. |

For example, `{"path":"dimensions.width","header":"Width","format":"decimal"}` puts a nested numeric field in a sortable column. Missing and null values become blank cells. Arrays and objects selected as fields become JSON text. Numeric formats preserve the JSON value type, so APIs that send numeric strings should provide numeric JSON for sums. Use `text` for identifiers that must retain their written form.

With `total_path`, pagination uses the reported count and rejects an early empty page. Without it, pagination ends at the first short or empty page. Configure the page size within the API's own limit. Retryable responses include HTTP 429, 408, 500, 502, 503, and 504. The client uses backoff for transient failures and honors valid `Retry-After` delays up to 30 seconds. Longer requested waits end the run with an error so the client does not retry early.

## Test

```powershell
.\.venv\Scripts\python.exe -m unittest discover -s tests -v
```

Tests exercise request construction, pagination, timeouts, rate limits, malformed responses, nested field mapping, XLSX structure, safe text-cell writing, and preserving existing output when a report fails. The suite runs without internet access.

## Files

| Path | Contents |
| --- | --- |
| `api_to_excel/` | CLI, configuration, API client, field normalization, and workbook writer |
| `examples/catalog.json` | Live and offline demo configuration |
| `examples/sample-products.json` | Fictional offline input |
| `examples/sample-catalog.xlsx` | Generated sample workbook |
| `tests/test_pipeline.py` | Offline automated tests |
| `previews/` | Two screenshots of the example workbook open in Microsoft Excel |
| `PORTFOLIO.md` | Upwork copy and publishing instructions |

## Scope

The tool is intended for small, in-memory GET exports. It supports offset/limit pagination and single-response APIs. Cursor pagination, signed requests, and flattening arrays into multiple rows need source-specific code. The Summary captures one run. Rerun the CLI to update it. Detail filters affect what Excel displays, while the Summary keeps the totals from the full export. Live values depend on the public demo endpoint at run time.
