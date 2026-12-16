#!/usr/bin/env python3
"""Download SEC 10-K/10-Q filings and extract their MD&A sections."""

from __future__ import annotations

import argparse
import hashlib
import json
import logging
import os
import re
import sys
import time
from datetime import date
from pathlib import Path
from typing import Any, Iterator

import pandas as pd
import requests
from bs4 import BeautifulSoup
from tqdm import tqdm

PROJECT_ROOT = Path(__file__).resolve().parents[1]
DEFAULT_INPUT = PROJECT_ROOT / "src" / "sp500_by_year.json"
DEFAULT_OUTPUT = PROJECT_ROOT / "data" / "sp500_mda_dataset.parquet"
SEC_TICKERS_URL = "https://www.sec.gov/files/company_tickers.json"
SEC_SUBMISSIONS_URL = "https://data.sec.gov/submissions/CIK{cik}.json"
SEC_ARCHIVES_URL = "https://www.sec.gov/Archives/edgar/data"
REQUEST_TIMEOUT = 30
MIN_REQUEST_INTERVAL = 1 / 8
DATA_COLUMNS = [
    "company_name",
    "ticker",
    "cik",
    "form_type",
    "fiscal_quarter",
    "filing_date",
    "period_of_report",
    "accession_number",
    "mda_text",
]

LOG = logging.getLogger("extract_mda")


class SecClient:
    """Small synchronous SEC client with global per-process pacing and retries."""

    def __init__(self, user_agent: str) -> None:
        self.session = requests.Session()
        self.session.headers.update(
            {
                "User-Agent": user_agent,
                "Accept-Encoding": "gzip, deflate",
            }
        )
        self.last_request_at = 0.0

    def get(self, url: str) -> requests.Response:
        for attempt in range(6):
            elapsed = time.monotonic() - self.last_request_at
            if elapsed < MIN_REQUEST_INTERVAL:
                time.sleep(MIN_REQUEST_INTERVAL - elapsed)
            self.last_request_at = time.monotonic()
            response = self.session.get(url, timeout=REQUEST_TIMEOUT)
            if response.status_code not in (429, 503):
                response.raise_for_status()
                return response

            if attempt == 5:
                response.raise_for_status()
            retry_after = response.headers.get("Retry-After")
            try:
                delay = float(retry_after) if retry_after else 2**attempt
            except ValueError:
                delay = 2**attempt
            delay = min(max(delay, 0.5), 60)
            LOG.warning(
                "SEC returned HTTP %s; retrying in %.1f seconds (attempt %s/6)",
                response.status_code,
                delay,
                attempt + 1,
            )
            time.sleep(delay)
        raise RuntimeError(f"SEC request failed after retries: {url}")

    def get_json(self, url: str) -> dict[str, Any]:
        payload = self.get(url).json()
        if not isinstance(payload, dict):
            raise ValueError(f"Expected a JSON object from SEC: {url}")
        return payload


def validate_user_agent(value: str | None) -> str:
    """Require a non-placeholder SEC-compliant name and email User-Agent."""
    user_agent = (value or "").strip()
    if (
        not user_agent
        or "@" not in user_agent
        or not re.search(r"\S+\s+\S+@\S+\.\S+", user_agent)
        or "example.com" in user_agent.lower()
        or "placeholder" in user_agent.lower()
    ):
        raise ValueError(
            "Set SEC_USER_AGENT to a real 'Name email@domain' value or pass "
            "--user-agent. The example contact@example.com is only a placeholder."
        )
    return user_agent


def normalize_ticker(ticker: str) -> str:
    """Normalize common SEC/company ticker punctuation variants."""
    return re.sub(r"\s+", "", ticker.strip().upper()).replace(".", "-")


def load_ticker_map(client: SecClient) -> dict[str, tuple[str, str]]:
    """Return normalized ticker -> (zero-padded CIK, SEC-listed company name)."""
    response = client.get(SEC_TICKERS_URL)
    payload = response.json()
    if not isinstance(payload, dict):
        raise ValueError("Unexpected SEC company_tickers.json format")

    result: dict[str, tuple[str, str]] = {}
    for company in payload.values():
        if not isinstance(company, dict):
            continue
        ticker = str(company.get("ticker", "")).strip()
        cik = company.get("cik_str")
        title = str(company.get("title", "")).strip()
        if ticker and cik is not None:
            result[normalize_ticker(ticker)] = (str(cik).zfill(10), title)
    return result


def _submission_rows(section: dict[str, Any]) -> Iterator[dict[str, Any]]:
    """Convert SEC's parallel submissions arrays to row dictionaries."""
    fields = (
        "accessionNumber",
        "filingDate",
        "reportDate",
        "form",
        "primaryDocument",
    )
    arrays = {field: section.get(field) or [] for field in fields}
    row_count = max((len(values) for values in arrays.values()), default=0)
    for index in range(row_count):
        yield {
            field: values[index] if index < len(values) else None
            for field, values in arrays.items()
        }


def _history_overlaps(
    history_file: dict[str, Any], start_year: int, end_year: int
) -> bool:
    filing_from = str(history_file.get("filingFrom", ""))
    filing_to = str(history_file.get("filingTo", ""))
    return not (
        (filing_to and filing_to[:4].isdigit() and int(filing_to[:4]) < start_year)
        or (filing_from and filing_from[:4].isdigit() and int(filing_from[:4]) > end_year)
    )


def get_company_filings(
    client: SecClient, cik: str, start_year: int, end_year: int
) -> tuple[str, list[dict[str, Any]]]:
    """Fetch company submissions, including historical files overlapping the range."""
    submissions = client.get_json(SEC_SUBMISSIONS_URL.format(cik=cik))
    entity_name = str(submissions.get("name") or submissions.get("entityName") or "")
    filings = submissions.get("filings", {})
    recent = filings.get("recent", {}) if isinstance(filings, dict) else {}
    rows = list(_submission_rows(recent))
    history_files = filings.get("files", []) if isinstance(filings, dict) else []

    for history_file in history_files:
        if not _history_overlaps(history_file, start_year, end_year):
            continue
        filename = history_file.get("name")
        if not filename:
            continue
        historical = client.get_json(
            f"https://data.sec.gov/submissions/{filename}"
        )
        rows.extend(_submission_rows(historical))

    unique: dict[str, dict[str, Any]] = {}
    for row in rows:
        accession = row.get("accessionNumber")
        filing_date = row.get("filingDate")
        form = row.get("form")
        if not accession or not filing_date or form not in ("10-K", "10-Q"):
            continue
        try:
            filed_year = date.fromisoformat(str(filing_date)).year
        except ValueError:
            continue
        if start_year <= filed_year <= end_year:
            unique[str(accession)] = row
    return entity_name, list(unique.values())


def filing_document_url(cik: str, accession: str, document: str) -> str:
    """Build the SEC archive URL for a filing's primary document."""
    return (
        f"{SEC_ARCHIVES_URL}/{int(cik)}/{accession.replace('-', '')}/"
        f"{document.lstrip('/')}"
    )


def _is_numeric_cell(text: str) -> bool:
    compact = re.sub(r"\s+", "", text)
    return bool(compact) and bool(
        re.fullmatch(r"[$€£()\-–—+,\d.%]+", compact)
    )


def clean_filing_text(document: str) -> str:
    """Remove non-content HTML and numeric-heavy tables while preserving prose."""
    soup = BeautifulSoup(document, "lxml")
    for node in soup.select("script, style, noscript, ix\\:header, ix\\:hidden"):
        if node.parent is not None:
            node.decompose()
    for node in list(soup.find_all(True)):
        # Decomposing a hidden parent clears attrs on its descendants too.
        if node.parent is None:
            continue
        style = node.get("style", "")
        if node.has_attr("hidden") or re.search(
            r"(?:display\s*:\s*none|visibility\s*:\s*hidden)", style, re.I
        ):
            node.decompose()

    for table in list(soup.find_all("table")):
        cells = [cell.get_text(" ", strip=True) for cell in table.find_all(["td", "th"])]
        if len(cells) >= 8 and sum(map(_is_numeric_cell, cells)) / len(cells) >= 0.8:
            table.decompose()

    text = soup.get_text("\n")
    lines = [re.sub(r"\s+", " ", line).strip() for line in text.splitlines()]
    return "\n".join(line for line in lines if line)


ITEM_LINE = re.compile(
    r"^\s*(?:part\s+i\s*[,.:—–-]?\s*)?item\s+(\d+[a-z]?)\b",
    re.IGNORECASE,
)


def extract_mda(text: str, form_type: str) -> str:
    """Extract the longest plausible MD&A span between the required item headings."""
    target = "7" if form_type == "10-K" else "2"
    end_items = {"7a", "8"} if form_type == "10-K" else {"3", "4"}
    lines = text.splitlines()
    candidates: list[tuple[int, int]] = []
    headings: list[tuple[int, str]] = []

    for index, line in enumerate(lines):
        match = ITEM_LINE.match(line)
        if match:
            headings.append((index, match.group(1).lower()))

    for position, (line_index, item) in enumerate(headings):
        if item != target:
            continue
        end_index = len(lines)
        for next_line, next_item in headings[position + 1 :]:
            if next_item in end_items:
                end_index = next_line
                break
        candidate = "\n".join(lines[line_index:end_index]).strip()
        if len(candidate) >= 200:
            candidates.append((len(candidate), line_index))

    if not candidates:
        return ""
    _, start_index = max(candidates)
    end_index = len(lines)
    found_start = False
    for line_index, item in headings:
        if line_index == start_index:
            found_start = True
            continue
        if found_start and item in end_items:
            end_index = line_index
            break
    return "\n".join(lines[start_index:end_index]).strip()


def fiscal_quarter(form_type: str, period_of_report: str | None) -> str:
    """Provide a calendar-quarter fallback; annual reports are FY."""
    if form_type == "10-K":
        return "FY"
    if not period_of_report:
        return ""
    try:
        month = date.fromisoformat(period_of_report).month
    except ValueError:
        return ""
    return f"Q{min((month - 1) // 3 + 1, 3)}"


def assign_fiscal_quarters(records: list[dict[str, str]]) -> None:
    """Use each company's 10-K period ends to classify 10-Q fiscal quarters."""
    annual_ends: dict[str, list[date]] = {}
    for record in records:
        if record["form_type"] != "10-K" or not record["period_of_report"]:
            continue
        try:
            annual_end = date.fromisoformat(record["period_of_report"])
        except ValueError:
            continue
        annual_ends.setdefault(record["cik"], []).append(annual_end)

    for record in records:
        if record["form_type"] != "10-Q" or not record["period_of_report"]:
            continue
        try:
            report_end = date.fromisoformat(record["period_of_report"])
        except ValueError:
            continue
        anchors = sorted(set(annual_ends.get(record["cik"], [])))
        prior = [anchor for anchor in anchors if anchor < report_end]
        following = [anchor for anchor in anchors if anchor > report_end]
        if prior:
            months_after_year_end = (
                (report_end.year - prior[-1].year) * 12
                + report_end.month
                - prior[-1].month
                + (report_end.day - prior[-1].day) / 30.44
            )
            quarter = round(months_after_year_end / 3)
        elif following:
            months_before_year_end = (
                (following[0].year - report_end.year) * 12
                + following[0].month
                - report_end.month
                + (following[0].day - report_end.day) / 30.44
            )
            quarter = 4 - round(months_before_year_end / 3)
        else:
            quarter = int(record["fiscal_quarter"][1:]) if record["fiscal_quarter"] else 1
        record["fiscal_quarter"] = f"Q{min(max(quarter, 1), 3)}"


def checkpoint_path(directory: Path, year: int, ticker: str) -> Path:
    ticker_hash = hashlib.sha1(ticker.encode("utf-8")).hexdigest()[:10]
    return directory / f"{year}_{ticker_hash}.json"


def write_checkpoint(path: Path, year: int, ticker: str, records: list[dict[str, str]]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary = path.with_suffix(".tmp")
    temporary.write_text(
        json.dumps(
            {"year": year, "ticker": ticker, "records": records},
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )
    os.replace(temporary, path)


def read_checkpoints(directory: Path) -> list[dict[str, str]]:
    records: list[dict[str, str]] = []
    if not directory.exists():
        return records
    for path in sorted(directory.glob("*.json")):
        payload = json.loads(path.read_text(encoding="utf-8"))
        records.extend(payload.get("records", []))
    return records


def write_dataset(records: list[dict[str, str]], output_path: Path, export_csv: bool) -> None:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    frame = pd.DataFrame(records, columns=DATA_COLUMNS)
    if not frame.empty:
        frame = frame.drop_duplicates(
            subset=["cik", "accession_number"], keep="last"
        ).sort_values(["filing_date", "ticker", "accession_number"])
    frame.to_parquet(output_path, index=False)
    LOG.info("Wrote %s filings to %s", len(frame), output_path)
    if export_csv:
        csv_path = output_path.with_suffix(".csv")
        frame.to_csv(csv_path, index=False)
        LOG.info("Wrote CSV export to %s", csv_path)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input", type=Path, default=DEFAULT_INPUT)
    parser.add_argument("--output", type=Path, default=DEFAULT_OUTPUT)
    parser.add_argument("--start-year", type=int)
    parser.add_argument("--end-year", type=int)
    parser.add_argument(
        "--limit-tickers",
        type=int,
        help="Process at most this many tickers per year (useful for testing).",
    )
    parser.add_argument("--user-agent", help="SEC User-Agent; overrides SEC_USER_AGENT.")
    parser.add_argument("--export-csv", action="store_true")
    parser.add_argument(
        "--checkpoint-dir",
        type=Path,
        default=PROJECT_ROOT / "data" / "checkpoints" / "extract",
    )
    return parser.parse_args()


def main() -> int:
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s %(levelname)s %(name)s: %(message)s",
    )
    args = parse_args()
    try:
        user_agent = validate_user_agent(args.user_agent or os.getenv("SEC_USER_AGENT"))
        if args.limit_tickers is not None and args.limit_tickers < 1:
            raise ValueError("--limit-tickers must be a positive integer")
        if not args.input.is_file():
            raise FileNotFoundError(
                f"Constituent input not found: {args.input}. Provide the historical "
                "S&P 500 membership JSON at src/sp500_by_year.json or pass --input."
            )
        constituents = json.loads(args.input.read_text(encoding="utf-8"))
        if not isinstance(constituents, dict) or not constituents:
            raise ValueError("Input JSON must be a non-empty object keyed by year")
        years = sorted(int(year) for year in constituents)
        start_year = args.start_year if args.start_year is not None else years[0]
        end_year = args.end_year if args.end_year is not None else years[-1]
        if start_year > end_year:
            raise ValueError("--start-year must be less than or equal to --end-year")

        selected: dict[int, list[str]] = {}
        for year in years:
            if not start_year <= year <= end_year:
                continue
            tickers = constituents[str(year)]
            if not isinstance(tickers, list):
                raise ValueError(f"Constituents for {year} must be a JSON array")
            selected[year] = [str(ticker).strip() for ticker in tickers if str(ticker).strip()]
            if args.limit_tickers is not None:
                selected[year] = selected[year][: args.limit_tickers]
        if not selected:
            raise ValueError("No constituent years fall within the requested range")

        client = SecClient(user_agent)
        ticker_map = load_ticker_map(client)
        failures: list[str] = []
        for year, tickers in selected.items():
            LOG.info("Processing %s: %s constituent tickers", year, len(tickers))
            for ticker in tqdm(tickers, desc=f"{year}", unit="ticker"):
                checkpoint = checkpoint_path(args.checkpoint_dir, year, ticker)
                if checkpoint.exists():
                    continue
                mapped = ticker_map.get(normalize_ticker(ticker))
                if not mapped:
                    message = f"{year} {ticker}: no CIK mapping in SEC ticker file"
                    LOG.error(message)
                    failures.append(message)
                    continue
                cik, sec_ticker_name = mapped
                try:
                    company_name, filings = get_company_filings(
                        client, cik, year, year
                    )
                    company_name = company_name or sec_ticker_name
                    records: list[dict[str, str]] = []
                    for filing in filings:
                        accession = str(filing["accessionNumber"])
                        primary_document = filing.get("primaryDocument")
                        if not primary_document:
                            LOG.warning(
                                "%s %s: filing %s has no primaryDocument",
                                year,
                                ticker,
                                accession,
                            )
                            continue
                        document_url = filing_document_url(
                            cik, accession, str(primary_document)
                        )
                        document = client.get(document_url).text
                        cleaned = clean_filing_text(document)
                        form_type = str(filing["form"])
                        mda_text = extract_mda(cleaned, form_type)
                        if not mda_text:
                            LOG.warning(
                                "%s %s: could not locate MD&A in %s (%s)",
                                year,
                                ticker,
                                accession,
                                form_type,
                            )
                        period = str(filing.get("reportDate") or "")
                        records.append(
                            {
                                "company_name": company_name,
                                "ticker": ticker,
                                "cik": cik,
                                "form_type": form_type,
                                "fiscal_quarter": fiscal_quarter(form_type, period),
                                "filing_date": str(filing["filingDate"]),
                                "period_of_report": period,
                                "accession_number": accession,
                                "mda_text": mda_text,
                            }
                        )
                    write_checkpoint(checkpoint, year, ticker, records)
                except (requests.RequestException, ValueError, KeyError, OSError) as exc:
                    message = f"{year} {ticker} (CIK {cik}): {exc}"
                    LOG.exception("Failed processing %s", message)
                    failures.append(message)

        all_records = read_checkpoints(args.checkpoint_dir)
        assign_fiscal_quarters(all_records)
        write_dataset(all_records, args.output, args.export_csv)
        if failures:
            LOG.error("%s ticker(s) failed; see errors above and rerun to retry", len(failures))
            return 1
        return 0
    except (ValueError, FileNotFoundError, requests.RequestException) as exc:
        LOG.error("%s", exc)
        return 2


if __name__ == "__main__":
    sys.exit(main())
