<<<<<<< HEAD
# TradeLens

TradeLens combines MetaTrader 5 CSV exports and Indian broker Excel P&L statements into a normalized trade ledger, calculates performance, checks discipline rules and writes a short report.

## Requirements
- Python 3.10+
- Dependencies in `requirements.txt`

## Setup and run
```bash
python -m venv .venv
# Windows: .venv\Scripts\activate
# macOS/Linux: source .venv/bin/activate
pip install -r requirements.txt
python run.py --data sample/data --rules sample/rules.json --out output
```

The output directory contains `trades.csv`, `summary.json`, `violations.csv` and `report.md`. The report uses a local template, so the program works without API keys or network access.

## Tests
```bash
pytest -q
```

## Design notes
- MT5 close timestamps are parsed as UTC and converted to IST before grouping by day.
- MT5 balance/deposit/withdrawal rows are skipped.
- Duplicate MT5 tickets across exports are kept once.
- Broker workbook header rows are discovered by matching required column names; blank and Total rows are ignored.
- Monetary calculations use `Decimal` and are rounded to two decimal places.
- Rule limits are read from `rules.json`, not hardcoded.

## Improvements with more time
Add structured logging and a validation report for malformed source rows; support additional broker export layouts and currencies; add property-based tests; and optionally support an LLM provider behind a timeout and a deterministic offline fallback.
=======
# -TradeLens-Assignment
 TradeLens assignment - processed 60 unique trades
>>>>>>> b645780d1a960c36f27f85f63abcd07b90a50fa2
