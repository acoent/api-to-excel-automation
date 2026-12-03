"""Run with python -m api_to_excel."""

import argparse
import logging
from pathlib import Path

from .client import FetchError, fetch_records
from .config import load_settings, read_json
from .data import extract_records, normalize
from .report import write_report

LOG = logging.getLogger("api_to_excel")


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Export public REST API data to Excel")
    parser.add_argument("--config", type=Path, default=Path("examples/catalog.json"),
                        help="JSON report configuration")
    parser.add_argument("--offline", type=Path, metavar="JSON",
                        help="use a local JSON response instead of the API")
    parser.add_argument("--output", type=Path, default=Path("reports/catalog.xlsx"),
                        help="output XLSX path")
    args = parser.parse_args(argv)
    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)-7s %(message)s",
                        datefmt="%H:%M:%S")

    try:
        if args.output.suffix.lower() != ".xlsx":
            raise ValueError("--output must end in .xlsx")
        settings = load_settings(args.config)
        if args.offline is not None:
            LOG.info("Reading offline input %s", args.offline.name)
            records = extract_records(read_json(args.offline), settings.records_path)
        else:
            LOG.info("Retrieving live API data")
            records = fetch_records(settings)
        rows = normalize(records, settings.fields)
        LOG.info("Normalized %d records across %d fields", len(rows), len(settings.fields))
        if rows:
            missing = [field.path for column, field in enumerate(settings.fields)
                       if all(row[column] is None for row in rows)]
            if missing:
                LOG.warning("Selected fields with no values: %s", ", ".join(missing))
        write_report(args.output, settings, rows, offline=args.offline is not None)
        LOG.info("Saved %s", args.output)
    except (FetchError, OSError, ValueError, TypeError, RecursionError) as error:
        LOG.error("%s", error)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
