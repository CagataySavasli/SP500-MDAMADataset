#!/usr/bin/env python3
"""Label SEC MD&A filings with Refinitiv SDC deal rows from the Excel workbook."""

from __future__ import annotations

import argparse
import logging
import re
import sys
from bisect import bisect_right
from datetime import date, timedelta
from pathlib import Path
from typing import Any

import pandas as pd

PROJECT_ROOT = Path(__file__).resolve().parents[1]
DEFAULT_FILINGS = PROJECT_ROOT / "data" / "sp500_mda_dataset.parquet"
DEFAULT_EXCEL = PROJECT_ROOT / "data" / "refinitiv_ma_deals.xlsx"
DEFAULT_OUTPUT = PROJECT_ROOT / "data" / "sp500_mda_refinitiv_labeled.parquet"
REQUIRED_FILINGS = {"cik", "ticker", "company_name", "filing_date"}
REQUIRED_DEALS = {
    "acquiror_primary_ticker_symbol",
    "target_primary_ticker_symbol",
}
LABEL_COLUMNS = {
    "ma_label_90d",
    "ma_event_90d",
    "ma_event_date",
    "days_to_ma_event",
    "ma_deal_id",
    "ma_party_role",
    "ma_target_name",
    "ma_acquiror_name",
    "ma_event_count_90d",
    "ma_data_source",
    "ma_coverage_start",
    "ma_coverage_end",
    "ma_label_status",
}
ANNOUNCED_DATE_COLUMNS = ("date_announced", "data_announced")
DEAL_DETAIL_COLUMNS = {
    "sdc_deal_number",
    "target_full_name",
    "acquiror_full_name",
}
WINDOW_DAYS = 90
NOT_AVAILABLE = {"", "NA", "N/A", "NONE", "NULL", "NAN", "-", "--"}
LOG = logging.getLogger("label_mda_with_refinitiv")


def normalize_ticker(value: Any) -> str:
    """Normalize a ticker value from SEC or Refinitiv without losing leading zeros."""
    if pd.isna(value):
        return ""
    text = str(value).strip().upper()
    text = re.sub(r"\.0$", "", text)
    if text in NOT_AVAILABLE:
        return ""
    return re.sub(r"\s+", "", text).replace(".", "-")


def normalize_cik(value: Any) -> str:
    """Normalize a CIK to ten digits, rejecting malformed values."""
    if pd.isna(value):
        raise ValueError("Filing data contains a missing CIK")
    cik = re.sub(r"\.0$", "", str(value).strip())
    if not cik.isdigit() or len(cik) > 10:
        raise ValueError(f"Invalid SEC CIK: {value!r}")
    return cik.zfill(10)


def load_deals(excel_path: Path) -> tuple[pd.DataFrame, date, date]:
    """Load a worksheet containing announced dates and both party tickers."""
    if not excel_path.is_file():
        raise FileNotFoundError(f"Refinitiv Excel workbook not found: {excel_path}")
    workbook = pd.ExcelFile(excel_path)
    sheet_names = sorted(
        workbook.sheet_names, key=lambda name: (name != "Deals", name.casefold())
    )
    deals = None
    missing_columns: set[str] = set()
    for sheet_name in sheet_names:
        candidate = pd.read_excel(workbook, sheet_name=sheet_name, dtype=object)
        date_column = next(
            (column for column in ANNOUNCED_DATE_COLUMNS if column in candidate.columns),
            None,
        )
        missing = REQUIRED_DEALS - set(candidate.columns)
        if date_column is None:
            missing.add("date_announced (or data_announced)")
        if missing:
            missing_columns = missing
            continue
        deals = candidate.rename(columns={date_column: "date_announced"})
        break
    if deals is None:
        raise ValueError(
            "Refinitiv Excel has no worksheet with required columns: "
            f"{sorted(missing_columns)}"
        )
    if deals.empty:
        raise ValueError("Refinitiv Excel Deals sheet is empty")
    has_deal_ids = "sdc_deal_number" in deals.columns
    for column in DEAL_DETAIL_COLUMNS - set(deals.columns):
        deals[column] = pd.NA

    deals = deals.copy()
    if has_deal_ids:
        deal_ids = deals["sdc_deal_number"].astype("string").str.strip()
        if deal_ids.isna().any() or deal_ids.eq("").any():
            raise ValueError("Refinitiv data contains missing SDC deal numbers")
        if deal_ids.duplicated().any():
            raise ValueError("Refinitiv workbook contains duplicate SDC deal numbers")
    else:
        deal_ids = pd.Series(
            (str(index + 1) for index in range(len(deals))), index=deals.index
        )
    deals["_deal_id"] = deal_ids
    deals["_announced_date"] = pd.to_datetime(
        deals["date_announced"], errors="coerce"
    ).dt.date
    invalid = deals["_announced_date"].isna()
    if invalid.any():
        examples = deals.loc[invalid, "sdc_deal_number"].astype(str).head(5).tolist()
        raise ValueError(
            f"{int(invalid.sum())} Refinitiv deal(s) have invalid announcement dates; "
            f"example SDC numbers: {examples}."
        )
    deals["_acquiror_ticker"] = deals["acquiror_primary_ticker_symbol"].map(
        normalize_ticker
    )
    deals["_target_ticker"] = deals["target_primary_ticker_symbol"].map(
        normalize_ticker
    )
    start = deals["_announced_date"].min()
    end = deals["_announced_date"].max()
    return deals, start, end


def label_filings(
    filings: pd.DataFrame, deals: pd.DataFrame, coverage_start: date, coverage_end: date
) -> pd.DataFrame:
    """Label filings from matching Refinitiv party tickers in the next 90 days."""
    deals_by_ticker: dict[str, list[dict[str, Any]]] = {}
    for deal in deals.to_dict(orient="records"):
        deal_id = str(deal["_deal_id"])
        for ticker, role in (
            (deal["_acquiror_ticker"], "acquiror"),
            (deal["_target_ticker"], "target"),
        ):
            if ticker:
                deals_by_ticker.setdefault(ticker, []).append(
                    {**deal, "_deal_id": deal_id, "_role": role}
                )
    for ticker_deals in deals_by_ticker.values():
        ticker_deals.sort(
            key=lambda row: (row["_announced_date"], str(row["_deal_id"]))
        )

    labels: list[dict[str, Any]] = []
    for row in filings.itertuples(index=False):
        cik = normalize_cik(getattr(row, "cik"))
        ticker = normalize_ticker(getattr(row, "ticker"))
        filing_date = pd.to_datetime(getattr(row, "filing_date"), errors="coerce")
        if pd.isna(filing_date):
            raise ValueError(f"Invalid filing_date in row for CIK {cik}")
        filing_day = filing_date.date()
        window_end = filing_day + timedelta(days=WINDOW_DAYS)
        ticker_deals = deals_by_ticker.get(ticker, [])
        announced_dates = [deal["_announced_date"] for deal in ticker_deals]
        first_candidate = bisect_right(announced_dates, filing_day)
        last_candidate = bisect_right(announced_dates, window_end)
        matching = ticker_deals[first_candidate:last_candidate]

        label: dict[str, Any] = {
            "ma_label_90d": 0,
            "ma_event_90d": 0,
            "ma_event_date": pd.NA,
            "days_to_ma_event": pd.NA,
            "ma_deal_id": pd.NA,
            "ma_party_role": pd.NA,
            "ma_target_name": pd.NA,
            "ma_acquiror_name": pd.NA,
            "ma_event_count_90d": len(matching),
            "ma_data_source": "Refinitiv SDC",
            "ma_coverage_start": coverage_start,
            "ma_coverage_end": coverage_end,
            "ma_label_status": "no_matching_deal",
        }
        if matching:
            deal = matching[0]
            role = deal["_role"]
            label.update(
                {
                    "ma_label_90d": 1 if role == "target" else 2,
                    "ma_event_90d": 1,
                    "ma_event_date": deal["_announced_date"],
                    "days_to_ma_event": (
                        deal["_announced_date"] - filing_day
                    ).days,
                    "ma_deal_id": deal["_deal_id"],
                    "ma_party_role": role,
                    "ma_target_name": deal["target_full_name"],
                    "ma_acquiror_name": deal["acquiror_full_name"],
                    "ma_label_status": "positive_deal_match",
                }
            )
        labels.append(label)
    return pd.DataFrame(labels, index=filings.index)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--filings", type=Path, default=DEFAULT_FILINGS)
    parser.add_argument("--excel", type=Path, default=DEFAULT_EXCEL)
    parser.add_argument("--output", type=Path, default=DEFAULT_OUTPUT)
    parser.add_argument("--export-csv", action="store_true")
    return parser.parse_args()


def main() -> int:
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s %(levelname)s %(name)s: %(message)s",
    )
    args = parse_args()
    try:
        if not args.filings.is_file():
            raise FileNotFoundError(f"Filing Parquet not found: {args.filings}")
        filings = pd.read_parquet(args.filings)
        missing = REQUIRED_FILINGS - set(filings.columns)
        if missing:
            raise ValueError(f"Filing Parquet is missing columns: {sorted(missing)}")
        if filings.empty:
            raise ValueError("Filing Parquet contains no rows")
        filings = filings.copy()
        filings["cik"] = filings["cik"].map(normalize_cik)
        deals, coverage_start, coverage_end = load_deals(args.excel)
        LOG.info(
            "Loaded %s Refinitiv deals covering %s through %s",
            len(deals),
            coverage_start,
            coverage_end,
        )
        labels = label_filings(filings, deals, coverage_start, coverage_end)
        existing = [column for column in LABEL_COLUMNS if column in filings.columns]
        if existing:
            LOG.warning("Replacing existing Refinitiv labels: %s", existing)
            filings = filings.drop(columns=existing)
        labeled = pd.concat([filings, labels], axis=1)
        labeled["ma_label_90d"] = pd.array(
            labeled["ma_label_90d"], dtype="Int8"
        )
        labeled["ma_event_90d"] = pd.array(labeled["ma_event_90d"], dtype="Int8")
        labeled["ma_event_count_90d"] = pd.array(
            labeled["ma_event_count_90d"], dtype="Int32"
        )
        labeled["days_to_ma_event"] = pd.array(
            labeled["days_to_ma_event"], dtype="Int16"
        )
        for column in (
            "ma_event_date",
            "ma_deal_id",
            "ma_party_role",
            "ma_target_name",
            "ma_acquiror_name",
            "ma_data_source",
            "ma_label_status",
        ):
            labeled[column] = pd.array(labeled[column], dtype="string")
        labeled["ma_coverage_start"] = pd.to_datetime(
            labeled["ma_coverage_start"]
        )
        labeled["ma_coverage_end"] = pd.to_datetime(
            labeled["ma_coverage_end"]
        )
        args.output.parent.mkdir(parents=True, exist_ok=True)
        labeled.to_parquet(args.output, index=False, compression="zstd")
        if args.export_csv:
            labeled.to_csv(args.output.with_suffix(".csv"), index=False)
        LOG.info("Wrote %s labeled filings to %s", len(labeled), args.output)
        LOG.info(
            "Label statuses: %s",
            labeled["ma_label_status"].value_counts(dropna=False).to_dict(),
        )
        return 0
    except (FileNotFoundError, OSError, ValueError, pd.errors.ParserError) as exc:
        LOG.error("Refinitiv labeling failed: %s", exc)
        return 1


if __name__ == "__main__":
    sys.exit(main())
