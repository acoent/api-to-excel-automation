"""Create a summary and filterable detail sheet from normalized records."""

import logging
import os
from collections import Counter, defaultdict
from datetime import datetime, timezone
from pathlib import Path
from tempfile import NamedTemporaryFile

from xlsxwriter import Workbook
from xlsxwriter.exceptions import XlsxWriterException

from .config import Settings
from .data import Cell

LOG = logging.getLogger(__name__)
FORMATS = {"general": "General", "integer": "#,##0", "decimal": "#,##0.00",
           "usd": '"$"#,##0.00', "text": "@"}
NAVY = "#233B50"
BLUE = "#336B87"
PALE = "#EDF4F8"
INK = "#202F3D"
RULE = "#B6CDD9"
FONT = "Aptos"
DETAIL_HEADER = 6  # Zero-based row index (Excel row 7).


def write_report(output: Path, settings: Settings, rows: list[tuple[Cell, ...]],
                 offline: bool) -> None:
    if len(rows) > 1_048_576 - DETAIL_HEADER - 1:
        raise ValueError("Record count exceeds Excel's worksheet capacity")
    output.parent.mkdir(parents=True, exist_ok=True)
    with NamedTemporaryFile(dir=output.parent, suffix=".xlsx", delete=False) as temp:
        draft = Path(temp.name)
    try:
        with Workbook(draft, {"strings_to_formulas": False, "strings_to_urls": False}) as book:
            book.set_properties({"title": settings.title, "comments": "Portfolio demonstration"})
            book.formats[0].set_font_name(FONT)
            summary = book.add_worksheet("Summary")
            details = book.add_worksheet("Details")

            def fmt(**properties):
                return book.add_format({"font_name": FONT, "font_size": 10,
                                        "font_color": INK, "valign": "vcenter", **properties})

            title = fmt(font_size=14, bold=True, font_color=NAVY, bottom=1, bottom_color=RULE)
            subtitle = fmt(font_color=BLUE, italic=True)
            guide = fmt(font_color="#536575")
            section = fmt(bg_color=PALE, bold=True, font_color=NAVY)
            heading = fmt(bg_color=NAVY, font_color="#FFFFFF", bold=True, align="center",
                          right=1, right_color="#FFFFFF")
            key = fmt(bold=True)
            link = fmt(font_color=BLUE, underline=True)
            text_formats = [fmt(bg_color=color) for color in ("#FFFFFF", "#F2F6F8")]
            field_formats = [
                [fmt(num_format=code, bg_color=color) for color in ("#FFFFFF", "#F2F6F8")]
                for code in (FORMATS[field.format] for field in settings.fields)
            ]
            count_formats = [fmt(num_format="#,##0", bg_color=color)
                             for color in ("#FFFFFF", "#F2F6F8")]

            for sheet, label, last_col in ((summary, settings.title, 4),
                                           (details, "Exported records",
                                            len(settings.fields))):
                sheet.hide_gridlines(2)
                sheet.set_column(0, 0, 2)
                sheet.set_default_row(14)
                sheet.set_row(1, 23)
                sheet.write_string(1, 1, label, title)
                for col in range(2, last_col + 1):
                    sheet.write_blank(1, col, None, title)
                sheet.write_string(2, 1, sheet.name, subtitle)
                sheet.set_landscape()
                sheet.set_paper(9)
                sheet.set_margins(.25, .25, .25, .25)
                sheet.fit_to_pages(1, 0)

            widths = [29, 20, 22, 28]
            for col, width in enumerate(widths, 1):
                summary.set_column(col, col, width)
            summary.write_string("B5", "Portfolio demonstration", section)
            for col in range(2, 5):
                summary.write_blank(4, col, None, section)
            summary.write_row("B6", ["Records exported", len(rows)], key)
            summary.write_row("B7", ["Fields exported", len(settings.fields)], key)
            summary.write_string("B8", "Data source", key)
            if offline:
                summary.write_string("C8", "Fictional offline sample", guide)
            else:
                summary.write_url("C8", settings.endpoint, link, "Live API endpoint")
            generated = datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M UTC")
            summary.write_string("B9", "Generated (UTC)", key)
            summary.write_string("C9", generated, guide)

            last_summary = 11
            if settings.group_by is not None:
                last_summary = write_groups(summary, settings, rows, section, heading,
                                            text_formats, count_formats, field_formats)
            summary.write_string(last_summary, 1,
                                 "Snapshot totals reflect the records exported by this run.", guide)
            summary.print_area(1, 1, last_summary, 4)

            details.write_string("B5", "Use column filters to review the exported records.", guide)
            for col, field in enumerate(settings.fields, 1):
                sample = (len(str(row[col - 1])) for row in rows if row[col - 1] is not None)
                width = min(50, max(13, len(field.header) + 5, max(sample, default=0) + 2))
                details.set_column(col, col, width)
                details.write_string(DETAIL_HEADER, col, field.header, heading)
            details.set_row(DETAIL_HEADER, 19)
            for index, row in enumerate(rows):
                stripe = index % 2
                for col, value in enumerate(row):
                    write_cell = details.write_string if isinstance(value, str) else details.write
                    write_cell(DETAIL_HEADER + 1 + index, col + 1, value,
                               field_formats[col][stripe])
            if rows:
                details.autofilter(DETAIL_HEADER, 1, DETAIL_HEADER + len(rows),
                                   len(settings.fields))
            else:
                details.write_string(DETAIL_HEADER + 1, 1, "No records returned.", guide)
            details.freeze_panes(DETAIL_HEADER + 1, 2)
            details.repeat_rows(0, DETAIL_HEADER)
            details.print_area(1, 1, DETAIL_HEADER + max(1, len(rows)),
                               len(settings.fields))
        os.replace(draft, output)
    except XlsxWriterException as error:
        raise ValueError(f"Could not write Excel workbook: {error}") from error
    finally:
        draft.unlink(missing_ok=True)


def write_groups(sheet, settings: Settings, rows: list[tuple[Cell, ...]], section, heading,
                 text_formats, count_formats, field_formats) -> int:
    paths = [field.path for field in settings.fields]
    group_col = paths.index(settings.group_by)
    sum_col = next((i for i, field in enumerate(settings.fields)
                    if field.path == settings.sum_field and field.format != "text"), None)
    counts: Counter[str] = Counter()
    sums: defaultdict[str, int | float] = defaultdict(int)
    for row in rows:
        raw_group = row[group_col]
        group = "(Blank)" if raw_group is None or raw_group == "" else str(raw_group)
        counts[group] += 1
        if sum_col is not None:
            value = row[sum_col]
            if value is not None:
                if type(value) not in (int, float):
                    raise ValueError(f"Summary field {settings.sum_field} contains non-numeric data")
                sums[group] += value
    LOG.info("Summarized %d groups", len(counts))

    right_col = 3 if sum_col is not None else 2
    sheet.write_string("B11", f"Records by {settings.fields[group_col].header.lower()}", section)
    for col in range(2, right_col + 1):
        sheet.write_blank(10, col, None, section)
    headers = [settings.fields[group_col].header, "Records"]
    if sum_col is not None:
        headers.append(settings.sum_label)
    for col, header in enumerate(headers, 1):
        sheet.write_string(12, col, header, heading)
    sheet.set_row(12, 17)
    row_index = 13
    for group, count in sorted(counts.items(), key=lambda item: (-item[1], item[0].casefold())):
        stripe = (row_index - 13) % 2
        sheet.write_string(row_index, 1, group, text_formats[stripe])
        sheet.write_number(row_index, 2, count, count_formats[stripe])
        if sum_col is not None:
            total = sums.get(group)
            sheet.write(row_index, 3, total, field_formats[sum_col][stripe])
        row_index += 1
    return row_index + 1
