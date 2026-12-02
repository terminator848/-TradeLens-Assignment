# TradeLens-Assignment

Trade reconciliation pipeline that processes 60 unique trades.

## How to Run

Install dependencies:
py -m pip install -r requirements.txt

Run pipeline:
py run.py --data sample/data --rules sample/rules.json --out output

Run tests:
py -m pytest -q

## Results
- Processed 60 unique trades
- Outputs written to output folder
- 4 tests passed [100%]

## Tech Stack
- Python 3.15
- pandas, openpyxl, pytest

## Author
Aastik Negi (terminator848)
