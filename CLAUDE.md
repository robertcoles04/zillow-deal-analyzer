# Zillow Deal Analyzer

Scrapes Zillow rental/investment property listings and generates an interactive Excel workbook with live formulas for deal analysis.

## Usage

```bash
# Scrape Zillow and build workbook
python main.py --location "Tampa, FL" --output deal_analysis.xlsx

# Import from CSV instead of scraping
python main.py --csv my_properties.csv --output deal_analysis.xlsx

# Run scraper only
python scraper.py --location "33601" --output scraped_data.json

# Build workbook from existing data
python excel_builder.py scraped_data.json --output deal_analysis.xlsx

# Recalculate formulas (requires Excel + pywin32)
python scripts/recalc.py deal_analysis.xlsx
```

## CSV Format

When using `--csv`, the file needs these columns:
`address, price, beds, baths, sqft, rent_estimate, url`

Optional: `property_type`

## Project Files

- `main.py` -- CLI entry point, orchestrates scrape + build
- `scraper.py` -- Zillow scraper (Apify) + CSV import
- `.env` -- API token (APIFY_TOKEN), gitignored
- `excel_builder.py` -- openpyxl workbook with live Excel formulas
- `scripts/recalc.py` -- Windows COM automation to force-recalculate formulas
- `scraped_data.json` -- intermediate data (generated, gitignored)

## Tech Stack

Python 3, apify-client, python-dotenv, openpyxl, pandas

## Workbook Structure

- **Assumptions sheet** -- editable inputs (vacancy, rates, down payment, etc.) with named ranges
- **Property Data sheet** -- raw listing data, editable (yellow cells)
- **Analysis sheet** -- all live Excel formulas referencing Assumptions via named ranges

Change any assumption value and all Analysis calculations update automatically.

## Setup

1. Add your Apify token to `.env`: `APIFY_TOKEN=your_token_here`
2. `pip install -r requirements.txt`

The scraper uses the `maxcopell/zillow-scraper` Apify actor which handles all anti-blocking. If Apify is unavailable, use `--csv` to manually import data.
