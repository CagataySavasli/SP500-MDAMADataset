# Historical S&P 500 MD&A and M&A Event Dataset

A Python pipeline for collecting SEC filings, extracting Management's
Discussion and Analysis (MD&A), and labeling filings with Refinitiv SDC M&A
deal data.

## Data sources

- **Historical S&P 500 constituents:** `src/sp500_by_year.json` is generated
  using the [SP500-YearlyConstituents project](https://github.com/CagataySavasli/SP500-YearlyConstituents).
  It maps calendar years to ticker lists and determines which companies are
  included in the sample.
- **SEC filings:** 10-K and 10-Q filing documents and company/submission
  metadata are retrieved from the [U.S. Securities and Exchange Commission](https://www.sec.gov/).
- **M&A deals:** Refinitiv SDC GridExport PDFs are obtained manually from the
  [Refinitiv Workspace Screener](https://workspace.refinitiv.com/web/Apps/ScreenerApp/?screenName=MASRCH#?screenName=MASRCH).
  A Refinitiv Workspace account and applicable data access are required. Check
  Refinitiv's terms before using or sharing exported data.

## Repository contents and data handling

- `src/extract_mda.py` downloads filing data and extracts MD&A sections.
- `src/convert_refinitiv_pdfs.py` combines local Refinitiv PDF exports into an
  Excel workbook.
- `src/label_mda_with_refinitiv.py` matches filings to deal announcements and
  writes labels.
- `src/sp500_by_year.json` provides annual constituent tickers.

Downloaded PDFs, Refinitiv workbooks, and generated Parquet/CSV datasets are
excluded from Git. Keep Refinitiv exports local unless your data license
explicitly permits redistribution. Place source PDFs in `ma_data/`; generated
datasets are written to `data/`.

## Setup

Python and the packages listed in `requirements.txt` are required. From the
repository root:

```bash
python -m venv .venv
source .venv/bin/activate
python -m pip install -r requirements.txt
```

The SEC extractor requires a descriptive name and working email address in its
User-Agent. Set one before running the extractor:

```bash
export SEC_USER_AGENT="Research Project analyst@your-institution.edu"
```

Alternatively, pass `--user-agent "Name email@institution.edu"` to
`extract_mda.py`. Do not use a placeholder address. Requests are paced to no
more than eight per second, with retries for HTTP 429/503 responses.

## Run the pipeline

Run each step from the repository root.

### 1. Extract SEC MD&A filings

```bash
python src/extract_mda.py
```

The default input is `src/sp500_by_year.json`; output is
`data/sp500_mda_dataset.parquet`. Useful options:

```bash
python src/extract_mda.py --start-year 2010 --end-year 2012 --limit-tickers 5
python src/extract_mda.py --input /path/to/sp500_by_year.json --export-csv
```

`--limit-tickers` is applied separately to each selected year. Checkpoints are
saved under `data/checkpoints/extract/` and completed ticker/year checkpoints
are skipped on later runs. The output is rebuilt from available checkpoints,
so a run restricted by year can still include previously completed years.

### 2. Convert Refinitiv PDF exports

Save Refinitiv SDC GridExport PDFs in `ma_data/`, then run:

```bash
python src/convert_refinitiv_pdfs.py
```

The default output is `data/refinitiv_ma_deals.xlsx`. To select another input
folder or output path:

```bash
python src/convert_refinitiv_pdfs.py \
  --input-dir /path/to/refinitiv-pdfs \
  --output data/refinitiv_ma_deals.xlsx
```

The workbook includes a `Deals` sheet and source, parse-quality, and duplicate
review sheets. The parser reads text positions from GridExport PDFs; it does
not OCR scanned/image-only PDFs. Review the quality sheets after conversion.

### 3. Label filings

```bash
python src/label_mda_with_refinitiv.py
```

By default, the labeler reads `data/sp500_mda_dataset.parquet` and
`data/refinitiv_ma_deals.xlsx`, then writes
`data/sp500_mda_refinitiv_labeled.parquet`. It accepts a `Deals` worksheet or
another worksheet with `date_announced` (or `data_announced`),
`acquiror_primary_ticker_symbol`, and `target_primary_ticker_symbol`.
Deal IDs and party names are optional. Add `--export-csv` to also write a CSV
next to the Parquet output.

## Label definitions

A deal matches when its announcement falls in the strict interval
`filing_date < announcement_date <= filing_date + 90 days`. The first matching
deal by announcement date is used for the event details and categorical label.

| `ma_label_90d` | Meaning |
| --- | --- |
| `0` | No matching party ticker in the 90-day window |
| `1` | Filing company's ticker is the deal target (merge class) |
| `2` | Filing company's ticker is the acquiror (acquisition class) |

These classes are based on the filing company's role in the Refinitiv row;
they are not an independent Refinitiv transaction-type classification.
`ma_event_90d` is a binary event indicator. The output preserves filing columns
and adds event date, days to event, deal ID, party role, party names (when
available), number of matched events, data source, workbook date coverage, and
label status. A zero means no ticker match was found in the supplied workbook;
it does not guarantee that the workbook covers every deal in that period.

## Extraction notes and limitations

- Tickers are mapped with SEC's current `company_tickers.json`; historical
  constituent membership does not make that SEC mapping point-in-time. A
  delisted or renamed ticker missing from the SEC mapping needs a verified
  historical ticker-to-CIK resolution.
- Only forms exactly `10-K` and `10-Q` are included. Filing dates are preserved
  separately from report-period dates.
- MD&A section selection is heuristic because filing formats vary. Inspect
  extracted text for research use; filings without a detected section remain
  in the dataset with empty `mda_text`.
- Fiscal quarter assignment uses the nearest annual report-period end when
  available, with a calendar-quarter fallback. Fiscal calendars can differ
  from calendar quarters.
- Large historical SEC runs can take substantial time. Follow the SEC's
  current fair-access guidance and use a real contact address.

## License

No license is currently included. Add a license before publishing if you want
to grant others permission to reuse the code. A license for this repository
does not grant rights to Refinitiv data or other third-party materials.
