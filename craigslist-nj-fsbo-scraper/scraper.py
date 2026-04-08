"""
craigslist-nj-fsbo-scraper  |  scraper.py
==========================================
Pulls For Sale By Owner real estate listings from all NJ Craigslist regions.

Strategy:
  1. Pull public RSS feeds per region (no login, bot-resistant)
  2. Fetch each listing detail page to extract price, address, phone, bed/bath/sqft
  3. Deduplicate by URL across regions
  4. Export to a dated .xlsx workbook (new sheet per run) or .csv

Usage:
  python scraper.py                    # last 24 hrs → Excel
  python scraper.py --days 3           # last 3 days
  python scraper.py --csv              # save as CSV
  python scraper.py --output out.xlsx  # custom filename
  python scraper.py --delay 2.5        # slower request rate (safer)
  python scraper.py --no-detail        # RSS-only (faster, less data)
"""

import argparse
import re
import time
import xml.etree.ElementTree as ET
from datetime import datetime, timedelta, timezone
from urllib.parse import urlencode

import openpyxl
import pandas as pd
import requests
from bs4 import BeautifulSoup
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from config import (
    NJ_REGIONS,
    DEFAULT_DAYS_BACK,
    DEFAULT_DELAY,
    REQUEST_TIMEOUT,
    DESCRIPTION_MAX_CHARS,
    OUTPUT_DIR,
    HEADERS,
)

# ─────────────────────────────────────────────────────────────────────────────
# Regex patterns
# ─────────────────────────────────────────────────────────────────────────────

PHONE_RE = re.compile(
    r"""(?<!\d)
        (\+?1[\s.\-]?)?
        \(?\d{3}\)?
        [\s.\-]?
        \d{3}
        [\s.\-]?
        \d{4}
        (?!\d)
    """,
    re.VERBOSE,
)

ADDR_RE = re.compile(
    r"\d{1,5}\s+[A-Za-z0-9\s\.,'#\-]+"
    r"(?:St(?:reet)?|Ave(?:nue)?|Rd|Road|Blvd|Boulevard|Dr(?:ive)?|"
    r"Ln|Lane|Ct|Court|Pl(?:ace)?|Way|Pkwy|Parkway|Cir(?:cle)?|Terr?)"
    r"[\.,]?\s*(?:[A-Za-z\s]+,\s*NJ)?",
    re.IGNORECASE,
)

PRICE_RE = re.compile(r"\$[\d,]+(?:\.\d{2})?|\b\d[\d,]{3,}\b")


# ─────────────────────────────────────────────────────────────────────────────
# Helpers
# ─────────────────────────────────────────────────────────────────────────────

def clean_phone(raw: str) -> str:
    digits = re.sub(r"\D", "", raw)
    if digits.startswith("1") and len(digits) == 11:
        digits = digits[1:]
    if len(digits) == 10:
        return f"({digits[:3]}) {digits[3:6]}-{digits[6:]}"
    return raw.strip()


def extract_address(text: str) -> str:
    m = ADDR_RE.search(text)
    return m.group(0).strip() if m else ""


def extract_price(text: str) -> str:
    m = PRICE_RE.search(text)
    if m:
        raw = m.group(0).replace(",", "").lstrip("$")
        try:
            return f"${float(raw):,.0f}"
        except ValueError:
            pass
    return ""


def rss_url(region: str) -> str:
    params = {"sort": "date", "searchNearby": "0"}
    return f"https://{region}.craigslist.org/search/rea/index.rss?" + urlencode(params)


# ─────────────────────────────────────────────────────────────────────────────
# RSS parser
# ─────────────────────────────────────────────────────────────────────────────

def parse_rss(region: str, cutoff: datetime, session: requests.Session) -> list[dict]:
    """Pull the RSS feed for a region and return raw listing dicts."""
    listings = []
    try:
        r = session.get(rss_url(region), timeout=REQUEST_TIMEOUT)
        r.raise_for_status()
        root = ET.fromstring(r.content)
        channel = root.find("channel")
        if channel is None:
            return []

        for item in channel.findall("item"):
            link_el  = item.find("link")
            title_el = item.find("title")
            date_el  = item.find("pubDate")
            desc_el  = item.find("description")

            link  = (link_el.text  or "").strip()
            title = (title_el.text or "").strip()
            pub_raw = (date_el.text or "").strip()

            desc_snippet = ""
            if desc_el is not None and desc_el.text:
                desc_snippet = BeautifulSoup(desc_el.text, "html.parser").get_text(" ", strip=True)

            try:
                pub_dt = datetime.strptime(pub_raw, "%a, %d %b %Y %H:%M:%S %z")
            except Exception:
                pub_dt = datetime.now(timezone.utc)

            if pub_dt < cutoff:
                continue

            # Dealer posts include /d/ in the URL path
            is_owner = "/d/" not in link

            listings.append({
                "region":       region,
                "title":        title,
                "url":          link,
                "date_posted":  pub_dt.strftime("%Y-%m-%d %H:%M"),
                "rss_snippet":  desc_snippet[:200],
                "is_owner":     is_owner,
                "price_rss":    extract_price(title + " " + desc_snippet),
                "address_rss":  extract_address(title + " " + desc_snippet),
            })

    except Exception as e:
        print(f"  [!] RSS error ({region}): {e}")

    return listings


# ─────────────────────────────────────────────────────────────────────────────
# Detail page parser
# ─────────────────────────────────────────────────────────────────────────────

def fetch_detail(url: str, session: requests.Session) -> dict:
    """Fetch a listing page and extract structured fields."""
    result = {
        "phone": "", "address": "", "price": "",
        "bedrooms": "", "bathrooms": "", "sqft": "",
        "description": "", "neighborhood": "",
    }
    try:
        r = session.get(url, timeout=REQUEST_TIMEOUT)
        r.raise_for_status()
        soup = BeautifulSoup(r.text, "html.parser")

        # Price
        tag = soup.select_one(".price")
        if tag:
            result["price"] = tag.get_text(strip=True)

        # Address from map
        tag = soup.select_one(".mapaddress")
        if tag:
            result["address"] = tag.get_text(strip=True)

        # Neighborhood from subtitle
        tag = soup.select_one(".postingtitletext small")
        if tag:
            result["neighborhood"] = tag.get_text(strip=True).strip("()")

        # Bed / bath / sqft from attribute groups
        for span in soup.select(".attrgroup span"):
            txt = span.get_text(strip=True).lower()
            if "br" in txt or "bed" in txt:
                result["bedrooms"]  = re.sub(r"[^\d]", "", txt)
            elif "ba" in txt or "bath" in txt:
                result["bathrooms"] = re.sub(r"[^\d]", "", txt)
            elif "ft" in txt:
                result["sqft"]      = re.sub(r"[^\d]", "", txt)

        # Description body
        body = soup.select_one("#postingbody")
        if body:
            text = body.get_text(" ", strip=True)
            result["description"] = text[:DESCRIPTION_MAX_CHARS]

            # Phone from body text
            phones = PHONE_RE.findall(text)
            if phones:
                raw = "".join(phones[0]) if isinstance(phones[0], tuple) else phones[0]
                result["phone"] = clean_phone(raw)

            if not result["address"]:
                result["address"] = extract_address(text)
            if not result["price"]:
                result["price"] = extract_price(text)

        # Phone from tel: link
        if not result["phone"]:
            tel_tag = soup.find("a", href=re.compile(r"^tel:"))
            if tel_tag:
                result["phone"] = clean_phone(tel_tag["href"].replace("tel:", ""))

    except Exception as e:
        result["description"] = f"[fetch error: {e}]"

    return result


# ─────────────────────────────────────────────────────────────────────────────
# Main scrape orchestrator
# ─────────────────────────────────────────────────────────────────────────────

def scrape(days_back: int = DEFAULT_DAYS_BACK,
           delay: float = DEFAULT_DELAY,
           fetch_details: bool = True) -> pd.DataFrame:

    cutoff = datetime.now(timezone.utc) - timedelta(days=days_back)
    session = requests.Session()
    session.headers.update(HEADERS)

    all_listings = []
    seen_urls: set[str] = set()

    for region in NJ_REGIONS:
        print(f"\n→ [{region}] Fetching RSS...")
        raw = parse_rss(region, cutoff, session)
        owner_posts = [l for l in raw if l["is_owner"]]
        print(f"  {len(owner_posts)} owner listings  (of {len(raw)} total in feed)")

        for listing in owner_posts:
            if listing["url"] in seen_urls:
                continue
            seen_urls.add(listing["url"])

            detail: dict = {}
            if fetch_details:
                print(f"  ↳ {listing['title'][:65]}")
                detail = fetch_detail(listing["url"], session)
                time.sleep(delay)

            all_listings.append({
                "Date Posted":  listing["date_posted"],
                "Title":        listing["title"],
                "Price":        detail.get("price")        or listing["price_rss"],
                "Address":      detail.get("address")      or listing["address_rss"],
                "Neighborhood": detail.get("neighborhood") or "",
                "Bedrooms":     detail.get("bedrooms")     or "",
                "Bathrooms":    detail.get("bathrooms")    or "",
                "Sq Ft":        detail.get("sqft")         or "",
                "Phone":        detail.get("phone")        or "",
                "Region":       listing["region"],
                "Description":  detail.get("description")  or listing["rss_snippet"],
                "URL":          listing["url"],
            })

    df = pd.DataFrame(all_listings)
    if df.empty:
        print("\n[!] No listings found. Try --days 3 or run again later.")
        return df

    df = df.drop_duplicates(subset="URL")
    df = df.sort_values("Date Posted", ascending=False).reset_index(drop=True)
    print(f"\n✓ {len(df)} unique owner listings collected")
    return df


# ─────────────────────────────────────────────────────────────────────────────
# Excel export
# ─────────────────────────────────────────────────────────────────────────────

COLS = [
    "Date Posted", "Title", "Price", "Address", "Neighborhood",
    "Bedrooms", "Bathrooms", "Sq Ft", "Phone", "Region", "Description", "URL",
]

COL_WIDTHS = {
    "Date Posted": 18, "Title": 45, "Price": 14, "Address": 38,
    "Neighborhood": 22, "Bedrooms": 10, "Bathrooms": 10, "Sq Ft": 10,
    "Phone": 18, "Region": 14, "Description": 55, "URL": 55,
}

HDR_FILL  = PatternFill("solid", fgColor="1F4E79")
HDR_FONT  = Font(bold=True, color="FFFFFF", name="Arial", size=11)
ALT_FILL  = PatternFill("solid", fgColor="D6E4F0")
ROW_FILL  = PatternFill("solid", fgColor="FFFFFF")
LINK_FONT = Font(color="0563C1", underline="single", name="Arial", size=10)
BODY_FONT = Font(name="Arial", size=10)


def save_excel(df: pd.DataFrame, path: str) -> None:
    try:
        wb = openpyxl.load_workbook(path)
    except FileNotFoundError:
        wb = openpyxl.Workbook()
        if "Sheet" in wb.sheetnames:
            del wb["Sheet"]

    sheet_name = datetime.now().strftime("Run %m-%d %H:%M")
    ws = wb.create_sheet(title=sheet_name)

    # Header
    for ci, col in enumerate(COLS, 1):
        cell = ws.cell(row=1, column=ci, value=col)
        cell.font      = HDR_FONT
        cell.fill      = HDR_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.column_dimensions[get_column_letter(ci)].width = COL_WIDTHS.get(col, 18)

    ws.row_dimensions[1].height = 22
    ws.freeze_panes = "A2"

    # Data rows
    for ri, row in df.iterrows():
        er   = ri + 2
        fill = ALT_FILL if ri % 2 == 0 else ROW_FILL
        for ci, col in enumerate(COLS, 1):
            val  = row.get(col, "")
            cell = ws.cell(row=er, column=ci, value=val)
            cell.fill      = fill
            cell.alignment = Alignment(vertical="top", wrap_text=(col == "Description"))
            if col == "URL" and val:
                cell.hyperlink = val
                cell.font = LINK_FONT
            else:
                cell.font = BODY_FONT

    ws.auto_filter.ref = ws.dimensions

    # Summary sheet (created once, updated each run)
    if "Summary" not in wb.sheetnames:
        ws2 = wb.create_sheet("Summary", 0)
        ws2["A1"] = "NJ Craigslist FSBO Tracker"
        ws2["A1"].font = Font(bold=True, size=14, name="Arial")
        ws2.column_dimensions["A"].width = 42
    else:
        ws2 = wb["Summary"]

    ws2["A2"] = f"Last run:  {datetime.now().strftime('%Y-%m-%d %H:%M')}"
    ws2["A3"] = f"Listings:  {len(df)}"
    ws2["A4"] = f"Regions:   {', '.join(NJ_REGIONS)}"

    wb.save(path)
    print(f"✓ Saved → {path}  (sheet: '{sheet_name}')")


# ─────────────────────────────────────────────────────────────────────────────
# CLI entry point
# ─────────────────────────────────────────────────────────────────────────────

def main() -> None:
    parser = argparse.ArgumentParser(
        description="Scrape NJ Craigslist FSBO real estate listings"
    )
    parser.add_argument("--days",      type=int,   default=DEFAULT_DAYS_BACK,
                        help=f"Look back N days (default: {DEFAULT_DAYS_BACK})")
    parser.add_argument("--delay",     type=float, default=DEFAULT_DELAY,
                        help=f"Seconds between requests (default: {DEFAULT_DELAY})")
    parser.add_argument("--output",    type=str,   default="",
                        help="Custom output filename")
    parser.add_argument("--csv",       action="store_true",
                        help="Save as CSV instead of Excel")
    parser.add_argument("--no-detail", action="store_true",
                        help="Skip detail pages (faster, less data)")
    args = parser.parse_args()

    date_str = datetime.now().strftime("%Y-%m-%d")
    if args.output:
        out_path = args.output
    elif args.csv:
        out_path = f"{OUTPUT_DIR}/craigslist_nj_fsbo_{date_str}.csv"
    else:
        out_path = f"{OUTPUT_DIR}/craigslist_nj_fsbo_{date_str}.xlsx"

    print(f"\n{'='*58}")
    print(f"  NJ Craigslist FSBO Scraper")
    print(f"  Lookback : {args.days} day(s)")
    print(f"  Regions  : {', '.join(NJ_REGIONS)}")
    print(f"  Detail   : {'no (RSS only)' if args.no_detail else 'yes'}")
    print(f"  Output   : {out_path}")
    print(f"{'='*58}")

    df = scrape(
        days_back=args.days,
        delay=args.delay,
        fetch_details=not args.no_detail,
    )

    if df.empty:
        return

    if args.csv or out_path.endswith(".csv"):
        df[COLS].to_csv(out_path, index=False)
        print(f"✓ Saved → {out_path}")
    else:
        save_excel(df[COLS], out_path)


if __name__ == "__main__":
    main()
