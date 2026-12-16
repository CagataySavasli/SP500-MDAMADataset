#!/usr/bin/env python3
"""Convert all Refinitiv SDC grid-export PDFs in ma_data into one Excel workbook."""

from __future__ import annotations

import argparse
import logging
import re
import sys
from datetime import date, datetime
from pathlib import Path
from typing import Any

import pandas as pd
import pymupdf
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

PROJECT_ROOT = Path(__file__).resolve().parents[1]
DEFAULT_INPUT_DIR = PROJECT_ROOT / "ma_data"
DEFAULT_OUTPUT = PROJECT_ROOT / "data" / "refinitiv_ma_deals.xlsx"

# Column edges normalized to the 842-point landscape layout used by SDC GridExport.
REFERENCE_WIDTH = 842.0
REFERENCE_EDGES = [
    70.0,
    126.0,
    177.0,
    213.0,
    265.0,
    317.0,
    362.0,
    414.0,
    465.0,
    516.0,
    565.0,
    612.0,
    671.0,
    723.0,
    746.0,
    842.0,
]
TABLE_TOP = 55.0
TABLE_BOTTOM_MARGIN = 28.0
HEADERS = [
    "sdc_deal_number",
    "date_announced",
    "rank_date",
    "rank_value_usd_millions",
    "target_full_name",
    "target_macro_industry",
    "target_mid_industry",
    "target_nation",
    "acquiror_full_name",
    "acquiror_macro_industry",
    "acquiror_mid_industry",
    "acquiror_nation",
    "target_financial_advisors_name",
    "acquiror_financial_advisors_name",
    "acquiror_primary_ticker_symbol",
    "target_primary_ticker_symbol",
]
REQUIRED_HEADERS = {
    "sdc_deal_number",
    "date_announced",
    "target_full_name",
    "acquiror_full_name",
}
DEAL_NUMBER_RE = re.compile(r"^\d{6,14}$")
LOG = logging.getLogger("convert_refinitiv_pdfs")


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input-dir", type=Path, default=DEFAULT_INPUT_DIR)
    parser.add_argument("--output", type=Path, default=DEFAULT_OUTPUT)
    parser.add_argument(
        "--recursive",
        action="store_true",
        help="Also scan nested directories under the input folder.",
    )
    return parser.parse_args()


def _column_index(x: float, edges: list[float]) -> int:
    for index, edge in enumerate(edges):
        if x < edge:
            return index
    return len(edges) - 1


def _parse_export_time(document: pymupdf.Document, pdf_path: Path) -> datetime:
    first_page = document[0].get_text("text")
    match = re.search(
        r"([A-Z][a-z]+ \d{1,2}, \d{4})\s+(\d{1,2}:\d{2}:\d{2})",
        first_page,
    )
    if match:
        try:
            return datetime.strptime(
                f"{match.group(1)} {match.group(2)}", "%B %d, %Y %H:%M:%S"
            )
        except ValueError:
            pass

    match = re.search(
        r"([A-Z][a-z]+_\d{1,2}_\d{4})_(\d{1,2})_(\d{2})_(\d{2})",
        pdf_path.stem,
    )
    if match:
        try:
            return datetime.strptime(
                f"{match.group(1)} {match.group(2)}:{match.group(3)}:{match.group(4)}",
                "%B_%d_%Y %H:%M:%S",
            )
        except ValueError:
            pass
    return datetime.fromtimestamp(pdf_path.stat().st_mtime)


def _page_edges(page: pymupdf.Page) -> list[float]:
    scale = page.rect.width / REFERENCE_WIDTH
    return [edge * scale for edge in REFERENCE_EDGES]


def _row_anchors(
    words: list[tuple[Any, ...]], edges: list[float], page_height: float
) -> list[tuple[float, str]]:
    anchors: dict[float, str] = {}
    first_edge = edges[0]
    for word in words:
        x0, y0, x1, y1, text = word[:5]
        normalized = re.sub(r"[,\s]", "", str(text))
        if (
            x0 < first_edge
            and TABLE_TOP <= (y0 + y1) / 2 < page_height - TABLE_BOTTOM_MARGIN
            and DEAL_NUMBER_RE.fullmatch(normalized)
        ):
            anchors[(y0 + y1) / 2] = normalized
    return sorted(anchors.items())


def _row_cells(
    words: list[tuple[Any, ...]],
    anchors: list[tuple[float, str]],
    edges: list[float],
    page_height: float,
) -> list[dict[str, str]]:
    if not anchors:
        return []
    anchor_y = [row[0] for row in anchors]
    midpoints = [
        (anchor_y[index] + anchor_y[index + 1]) / 2
        for index in range(len(anchor_y) - 1)
    ]
    cells: list[list[list[tuple[float, float, str]]]] = [
        [[] for _ in HEADERS] for _ in anchors
    ]

    for word in words:
        x0, y0, x1, y1, text = word[:5]
        x_center = (x0 + x1) / 2
        y_center = (y0 + y1) / 2
        if y_center < TABLE_TOP or y_center >= page_height - TABLE_BOTTOM_MARGIN:
            continue
        row_index = 0
        while row_index < len(midpoints) and y_center >= midpoints[row_index]:
            row_index += 1
        column_index = _column_index(x_center, edges)
        cells[row_index][column_index].append((y_center, x0, str(text)))

    records: list[dict[str, str]] = []
    for row_index, (_, deal_number) in enumerate(anchors):
        record: dict[str, str] = {}
        for column_index, header in enumerate(HEADERS):
            words_in_cell = sorted(cells[row_index][column_index])
            record[header] = " ".join(word for _, _, word in words_in_cell).strip()
        record["sdc_deal_number"] = deal_number
        records.append(record)
    return records


def _parse_date(value: str) -> date | str | None:
    if not value or value.strip().upper() in {"NA", "N/A", "NULL"}:
        return None
    try:
        return datetime.strptime(value.strip(), "%m/%d/%Y").date()
    except ValueError:
        return value.strip()


def _parse_amount(value: str) -> float | str | None:
    if not value or value.strip().upper() in {"NA", "N/A", "NULL"}:
        return None
    normalized = value.replace(",", "").replace("$", "").strip()
    try:
        return float(normalized)
    except ValueError:
        return value.strip()


def extract_pdf(pdf_path: Path) -> tuple[list[dict[str, Any]], dict[str, Any], list[dict[str, Any]]]:
    """Extract row records from all tabular pages of one PDF."""
    records: list[dict[str, Any]] = []
    issues: list[dict[str, Any]] = []
    document = pymupdf.open(pdf_path)
    page_count = len(document)
    export_time = _parse_export_time(document, pdf_path)
    pages_with_rows = 0

    try:
        for page_number, page in enumerate(document, start=1):
            words = page.get_text("words")
            edges = _page_edges(page)
            anchors = _row_anchors(words, edges, page.rect.height)
            if not anchors:
                # Ignore blank/non-table pages, but keep a record for review.
                issues.append(
                    {
                        "source_pdf": pdf_path.name,
                        "source_page": page_number,
                        "issue": "No SDC deal-number row anchors found",
                    }
                )
                continue
            rows = _row_cells(words, anchors, edges, page.rect.height)
            pages_with_rows += 1
            for record in rows:
                record["date_announced"] = _parse_date(record["date_announced"])
                record["rank_date"] = _parse_date(record["rank_date"])
                record["rank_value_usd_millions"] = _parse_amount(
                    record["rank_value_usd_millions"]
                )
                record["source_pdf"] = pdf_path.name
                record["source_page"] = page_number
                record["_export_time"] = export_time
                if not record["date_announced"] or not isinstance(
                    record["date_announced"], date
                ):
                    issues.append(
                        {
                            "source_pdf": pdf_path.name,
                            "source_page": page_number,
                            "sdc_deal_number": record["sdc_deal_number"],
                            "issue": (
                                "Unparseable announcement date: "
                                f"{record['date_announced']!r}"
                            ),
                        }
                    )
                records.append(record)
    finally:
        document.close()

    source = {
        "source_pdf": pdf_path.name,
        "export_timestamp": export_time,
        "page_count": page_count,
        "pages_with_rows": pages_with_rows,
        "parsed_rows": len(records),
    }
    return records, source, issues


def merge_duplicate_deals(
    records: list[dict[str, Any]],
) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    """Deduplicate by SDC deal number, preferring newer records and filling blanks."""
    grouped: dict[str, list[dict[str, Any]]] = {}
    for record in records:
        grouped.setdefault(record["sdc_deal_number"], []).append(record)

    merged: list[dict[str, Any]] = []
    conflicts: list[dict[str, Any]] = []
    for deal_number, versions in grouped.items():
        versions.sort(key=lambda row: row["_export_time"])
        preferred = dict(versions[-1])
        sources = sorted({row["source_pdf"] for row in versions})
        pages = sorted(
            {f"{row['source_pdf']}:{row['source_page']}" for row in versions}
        )
        for header in HEADERS:
            nonempty = [
                row[header]
                for row in versions
                if row.get(header) is not None
                and str(row.get(header)).strip()
                and str(row.get(header)).strip().upper() not in {"NA", "N/A", "NULL"}
            ]
            distinct = {str(value) for value in nonempty}
            if len(distinct) > 1:
                conflicts.append(
                    {
                        "sdc_deal_number": deal_number,
                        "column": header,
                        "values_by_export": " | ".join(
                            f"{row['source_pdf']}={row[header]}"
                            for row in versions
                            if row.get(header) is not None
                            and str(row.get(header)).strip()
                        ),
                        "resolution": "Latest export value; missing values filled from earlier export",
                    }
                )
            if preferred.get(header) is None or not str(preferred.get(header, "")).strip():
                for row in reversed(versions[:-1]):
                    if row.get(header) is not None and str(row[header]).strip():
                        preferred[header] = row[header]
                        break
        preferred["source_files"] = "; ".join(sources)
        preferred["source_pages"] = "; ".join(pages)
        preferred["duplicate_source_rows"] = len(versions)
        preferred.pop("_export_time", None)
        merged.append(preferred)
    merged.sort(
        key=lambda row: (
            row["date_announced"] if isinstance(row["date_announced"], date) else date.max,
            row["sdc_deal_number"],
        )
    )
    return merged, conflicts


def _write_sheet(
    workbook: Workbook,
    title: str,
    headers: list[str],
    rows: list[dict[str, Any]],
) -> None:
    sheet = workbook.create_sheet(title)
    sheet.append(headers)
    for row in rows:
        sheet.append([row.get(header) for header in headers])
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    sheet.sheet_view.showGridLines = False
    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E78")
        cell.alignment = Alignment(wrap_text=True, vertical="center")
    sheet.row_dimensions[1].height = 36
    for column_index, header in enumerate(headers, start=1):
        values = [str(header)]
        for row in rows[:200]:
            value = row.get(header)
            if value is not None:
                values.append(str(value))
        width = min(max(max(map(len, values), default=12) + 2, 12), 42)
        sheet.column_dimensions[get_column_letter(column_index)].width = width
    if rows:
        table = Table(
            displayName=f"{title.replace(' ', '')}Table",
            ref=sheet.dimensions,
        )
        table.tableStyleInfo = TableStyleInfo(
            name="TableStyleMedium2",
            showFirstColumn=False,
            showLastColumn=False,
            showRowStripes=True,
            showColumnStripes=False,
        )
        sheet.add_table(table)
    for row_index in range(2, sheet.max_row + 1):
        for header in ("date_announced", "rank_date", "export_timestamp"):
            if header in headers:
                cell = sheet.cell(row_index, headers.index(header) + 1)
                if cell.value is not None:
                    cell.number_format = "yyyy-mm-dd"
        if "rank_value_usd_millions" in headers:
            sheet.cell(
                row_index, headers.index("rank_value_usd_millions") + 1
            ).number_format = "#,##0.00"


def write_workbook(
    output: Path,
    deals: list[dict[str, Any]],
    sources: list[dict[str, Any]],
    issues: list[dict[str, Any]],
    conflicts: list[dict[str, Any]],
) -> None:
    workbook = Workbook()
    workbook.remove(workbook.active)
    deal_headers = [
        *HEADERS,
        "source_files",
        "source_pages",
        "duplicate_source_rows",
    ]
    source_headers = [
        "source_pdf",
        "export_timestamp",
        "page_count",
        "pages_with_rows",
        "parsed_rows",
    ]
    issue_headers = ["source_pdf", "source_page", "sdc_deal_number", "issue"]
    conflict_headers = [
        "sdc_deal_number",
        "column",
        "values_by_export",
        "resolution",
    ]
    _write_sheet(workbook, "Deals", deal_headers, deals)
    _write_sheet(workbook, "Sources", source_headers, sources)
    _write_sheet(workbook, "Parse QA", issue_headers, issues)
    _write_sheet(workbook, "Duplicate QA", conflict_headers, conflicts)

    output.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output)


def main() -> int:
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s %(levelname)s %(name)s: %(message)s",
    )
    args = parse_args()
    try:
        if not args.input_dir.is_dir():
            raise FileNotFoundError(f"PDF input directory not found: {args.input_dir}")
        pattern = "**/*.pdf" if args.recursive else "*.pdf"
        pdf_files = sorted(path for path in args.input_dir.glob(pattern) if path.is_file())
        if not pdf_files:
            raise FileNotFoundError(f"No PDF files found in {args.input_dir}")

        all_records: list[dict[str, Any]] = []
        source_rows: list[dict[str, Any]] = []
        issues: list[dict[str, Any]] = []
        for path in pdf_files:
            LOG.info("Reading %s", path)
            records, source, file_issues = extract_pdf(path)
            all_records.extend(records)
            source_rows.append(source)
            issues.extend(file_issues)
            LOG.info(
                "Extracted %s rows from %s pages (%s pages with table rows)",
                source["parsed_rows"],
                source["page_count"],
                source["pages_with_rows"],
            )
        if not all_records:
            raise ValueError("No deal rows were parsed from the PDFs")

        deals, conflicts = merge_duplicate_deals(all_records)
        if not REQUIRED_HEADERS.issubset(deals[0]):
            raise ValueError("Parsed table is missing required Refinitiv columns")
        write_workbook(args.output, deals, source_rows, issues, conflicts)
        duplicate_rows = len(all_records) - len(deals)
        LOG.info(
            "Wrote %s unique deals from %s source rows (%s duplicate rows merged) to %s",
            len(deals),
            len(all_records),
            duplicate_rows,
            args.output,
        )
        if issues:
            LOG.warning("%s parse QA issue(s) are listed in the workbook", len(issues))
        if conflicts:
            LOG.warning("%s duplicate field conflict(s) are listed in the workbook", len(conflicts))
        return 0
    except (FileNotFoundError, OSError, ValueError, pymupdf.FileDataError) as exc:
        LOG.error("Refinitiv PDF conversion failed: %s", exc)
        return 1


if __name__ == "__main__":
    sys.exit(main())
