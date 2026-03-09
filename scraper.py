"""Zillow property listing scraper via Apify + CSV import fallback."""

import argparse
import json
import os
import re
import sys
from pathlib import Path

import pandas as pd
from apify_client import ApifyClient


def _parse_price(raw: str | int | float | None) -> int | None:
    if raw is None:
        return None
    if isinstance(raw, (int, float)):
        return int(raw)
    cleaned = re.sub(r"[^\d]", "", str(raw))
    return int(cleaned) if cleaned else None


def _location_to_slug(location: str) -> str:
    """Convert a location string to a Zillow URL slug.

    'Tampa, FL' -> 'tampa-fl'
    '32601' -> '32601'
    """
    slug = location.lower().strip()
    slug = re.sub(r"[,]+", "", slug)
    slug = re.sub(r"\s+", "-", slug)
    slug = re.sub(r"[^a-z0-9-]", "", slug)
    return slug


CITY_BOUNDS = {
    "gainesville-fl": {"west": -82.5616, "east": -82.1862, "south": 29.5877, "north": 29.7367},
    "tampa-fl": {"west": -82.6389, "east": -82.2543, "south": 27.8213, "north": 28.1713},
    "orlando-fl": {"west": -81.5781, "east": -81.1387, "south": 28.3523, "north": 28.6153},
    "jacksonville-fl": {"west": -81.8476, "east": -81.3891, "south": 30.1036, "north": 30.5855},
    "miami-fl": {"west": -80.3252, "east": -80.1316, "south": 25.7090, "north": 25.8560},
}


def _build_search_url(location: str) -> str:
    """Build a Zillow search URL with searchQueryState for the Apify actor."""
    import json as _json
    import urllib.parse

    slug = _location_to_slug(location)

    # Use known bounds or default wide bounds
    bounds = CITY_BOUNDS.get(slug, {
        "west": -82.56, "east": -82.19, "south": 29.59, "north": 29.74,
    })

    query_state = {
        "isMapVisible": True,
        "isListVisible": True,
        "mapBounds": bounds,
        "filterState": {
            "sortSelection": {"value": "days"},
            "isAllHomes": {"value": True},
        },
        "usersSearchTerm": location,
    }
    encoded = urllib.parse.quote(_json.dumps(query_state, separators=(",", ":")))
    return f"https://www.zillow.com/{slug}/?searchQueryState={encoded}"


def scrape(location: str, output_path: str = "scraped_data.json"):
    """Scrape Zillow listings for a location using Apify and save to JSON."""
    token = os.getenv("APIFY_TOKEN")
    if not token:
        print("ERROR: APIFY_TOKEN not set. Add it to .env file.")
        sys.exit(1)

    client = ApifyClient(token)
    search_url = _build_search_url(location)

    print(f"Scraping Zillow listings for: {location}")
    print(f"Search URL: {search_url}")
    print("Running Apify Zillow scraper (this may take 1-2 minutes)...")

    run_input = {
        "searchUrls": [{"url": search_url}],
    }

    try:
        run = client.actor("maxcopell/zillow-scraper").call(run_input=run_input)
    except Exception as e:
        print(f"ERROR: Apify actor failed: {e}")
        print("Try using --csv to manually import data instead.")
        sys.exit(1)

    items = list(client.dataset(run["defaultDatasetId"]).iterate_items())
    print(f"Got {len(items)} listings from Apify")

    if not items:
        print("ERROR: No listings returned. Check if the location is valid.")
        sys.exit(1)

    # Normalize to our standard format
    properties = []
    for item in items:
        # Apify Zillow scraper returns varied field names — try common ones
        address = (
            item.get("address")
            or item.get("streetAddress")
            or item.get("addressStreet")
            or "Unknown"
        )
        # If address is a dict, extract full string
        if isinstance(address, dict):
            parts = [
                address.get("streetAddress", ""),
                address.get("city", ""),
                address.get("state", ""),
                address.get("zipcode", ""),
            ]
            address = ", ".join(p for p in parts if p)

        price = _parse_price(
            item.get("unformattedPrice")
            or item.get("price")
            or item.get("listPrice")
        )
        beds = item.get("beds") or item.get("bedrooms")
        baths = item.get("baths") or item.get("bathrooms")
        sqft = item.get("area") or item.get("livingArea") or item.get("sqft")
        rent_estimate = _parse_price(
            item.get("rentZestimate")
            or item.get("rent_estimate")
            or item.get("rentzestimate")
        )
        home_type = (
            item.get("homeType")
            or item.get("propertyType")
            or item.get("property_type")
            or ""
        )
        url = item.get("detailUrl") or item.get("url") or item.get("hdpUrl") or ""
        if url and not url.startswith("http"):
            url = "https://www.zillow.com" + url

        properties.append({
            "address": address,
            "price": price,
            "beds": beds,
            "baths": baths,
            "sqft": sqft,
            "rent_estimate": rent_estimate,
            "property_type": home_type,
            "url": url,
        })

    _save_json(properties, output_path)


def import_csv(csv_path: str, output_path: str = "scraped_data.json"):
    """Import property data from a CSV file and save as JSON."""
    path = Path(csv_path)
    if not path.exists():
        print(f"ERROR: CSV file not found: {csv_path}")
        sys.exit(1)

    df = pd.read_csv(path)
    required_cols = {"address", "price", "beds", "baths", "sqft", "rent_estimate"}
    missing = required_cols - set(df.columns.str.lower().str.strip())
    if missing:
        print(f"ERROR: CSV missing required columns: {missing}")
        print("Expected columns: address, price, beds, baths, sqft, rent_estimate, url")
        sys.exit(1)

    df.columns = df.columns.str.lower().str.strip()
    properties = []
    for _, row in df.iterrows():
        properties.append({
            "address": str(row.get("address", "")),
            "price": _parse_price(row.get("price")),
            "beds": row.get("beds"),
            "baths": row.get("baths"),
            "sqft": row.get("sqft"),
            "rent_estimate": _parse_price(row.get("rent_estimate")),
            "property_type": str(row.get("property_type", "")),
            "url": str(row.get("url", "")),
        })

    _save_json(properties, output_path)


def _save_json(properties: list[dict], output_path: str):
    """Save properties to JSON and print summary."""
    for prop in properties:
        for key, val in prop.items():
            if isinstance(val, float) and (val != val):  # NaN check
                prop[key] = None

    with open(output_path, "w") as f:
        json.dump(properties, f, indent=2)
    print(f"Saved {len(properties)} properties to {output_path}")


if __name__ == "__main__":
    from dotenv import load_dotenv
    load_dotenv()

    parser = argparse.ArgumentParser(description="Zillow Property Scraper")
    group = parser.add_mutually_exclusive_group(required=True)
    group.add_argument("--location", type=str, help="City/state or zip code to search")
    group.add_argument("--csv", type=str, help="Path to CSV file for manual import")
    parser.add_argument("--output", default="scraped_data.json", help="Output JSON file path")
    args = parser.parse_args()

    if args.csv:
        import_csv(args.csv, args.output)
    else:
        scrape(args.location, args.output)
