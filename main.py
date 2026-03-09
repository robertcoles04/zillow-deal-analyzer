"""
Zillow Deal Analyzer

Usage:
  python main.py --location "Tampa, FL" --output deal_analysis.xlsx
  python main.py --csv my_properties.csv --output deal_analysis.xlsx
"""

import argparse
import sys

from dotenv import load_dotenv
load_dotenv()

from scraper import scrape, import_csv
from excel_builder import build_workbook


def main():
    parser = argparse.ArgumentParser(description="Zillow Deal Analyzer")
    group = parser.add_mutually_exclusive_group(required=True)
    group.add_argument("--location", type=str, help="City/state or zip code to search")
    group.add_argument("--csv", type=str, help="Path to CSV file for manual import")
    parser.add_argument("--output", default="deal_analysis.xlsx", help="Output Excel file")
    parser.add_argument("--data-file", default="scraped_data.json", help="Intermediate JSON file")
    args = parser.parse_args()

    # Step 1: Get property data
    if args.csv:
        import_csv(args.csv, args.data_file)
    else:
        scrape(args.location, args.data_file)

    # Step 2: Build the Excel workbook
    build_workbook(args.data_file, args.output)


if __name__ == "__main__":
    main()
