"""
config.py  —  All tunable settings for the NJ Craigslist FSBO scraper.
Edit this file to change regions, request behavior, or output location.
"""

# ── NJ Craigslist subdomains to scrape ───────────────────────────────────────
# Add or remove regions here. Full list: https://www.craigslist.org/about/sites
NJ_REGIONS = [
    "newjersey",    # Central NJ / statewide
    "northjersey",  # Bergen, Passaic, Essex, Hudson
    "southjersey",  # Camden, Burlington, Gloucester, Atlantic
    "jerseyshore",  # Monmouth, Ocean
]

# ── Scrape behavior ───────────────────────────────────────────────────────────
DEFAULT_DAYS_BACK = 1        # How many days back to pull listings
DEFAULT_DELAY     = 1.5      # Seconds between detail page requests (be polite)
REQUEST_TIMEOUT   = 12       # HTTP request timeout in seconds

# ── Data settings ─────────────────────────────────────────────────────────────
DESCRIPTION_MAX_CHARS = 500  # Truncate listing description to this length

# ── Output ────────────────────────────────────────────────────────────────────
OUTPUT_DIR = "output"        # Folder where Excel/CSV files are saved

# ── Request headers (mimics a real browser) ──────────────────────────────────
HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept-Language": "en-US,en;q=0.9",
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
}
