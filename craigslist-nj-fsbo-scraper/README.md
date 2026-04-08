# 🏠 NJ Craigslist FSBO Scraper

A Python scraper that pulls **For Sale By Owner** real estate listings from all New Jersey Craigslist regions and exports them to a formatted Excel workbook or CSV — ready for daily prospecting.

---

## What It Collects

| Field | Source |
|---|---|
| Date Posted | RSS feed |
| Title | RSS feed |
| **Price** | Detail page → RSS fallback |
| **Address** | Detail page map tag → body text regex |
| Neighborhood | Detail page subtitle |
| **Bedrooms / Bathrooms / Sq Ft** | Detail page attributes |
| **Phone Number** | Body text regex + `tel:` link detection |
| Region | NJ subdomain |
| Description | First 500 chars of listing body |
| URL | Clickable hyperlink in Excel |

---

## NJ Regions Covered

| Subdomain | Counties |
|---|---|
| `newjersey` | Central NJ / statewide |
| `northjersey` | Bergen, Passaic, Essex, Hudson |
| `southjersey` | Camden, Burlington, Gloucester, Atlantic |
| `jerseyshore` | Monmouth, Ocean |

Regions are configured in `config.py` — easy to add/remove.

---

## Setup

**Requirements:** Python 3.10+

```bash
# 1. Clone the repo
git clone https://github.com/YOUR_USERNAME/craigslist-nj-fsbo-scraper.git
cd craigslist-nj-fsbo-scraper

# 2. (Recommended) Create a virtual environment
python -m venv venv
source venv/bin/activate       # macOS/Linux
venv\Scripts\activate          # Windows

# 3. Install dependencies
pip install -r requirements.txt

# 4. Create output folder
mkdir output
```

---

## Usage

```bash
# Basic run — last 24 hours, saves to output/craigslist_nj_fsbo_YYYY-MM-DD.xlsx
python scraper.py

# Look back 3 days (good for first run)
python scraper.py --days 3

# Save as CSV instead of Excel
python scraper.py --csv

# Custom output filename
python scraper.py --output my_leads.xlsx

# Slower request rate (more polite, less likely to get blocked)
python scraper.py --delay 2.5

# RSS-only mode — skip detail pages (faster, but no phone/bed/bath)
python scraper.py --no-detail
```

---

## Excel Output

Each run **appends a new timestamped sheet** to the daily file — your run history stays intact.

- ✅ Auto-filter on all columns
- ✅ Alternating row colors
- ✅ Clickable URL hyperlinks
- ✅ Summary tab with run metadata
- ✅ Frozen header row

---

## How to Automate (Daily Cron)

### macOS / Linux

```bash
crontab -e

# Add this line to run every morning at 8:00 AM:
0 8 * * * cd /path/to/craigslist-nj-fsbo-scraper && source venv/bin/activate && python scraper.py >> scraper.log 2>&1
```

### Windows Task Scheduler

1. Open Task Scheduler → Create Basic Task
2. Trigger: Daily at 8:00 AM
3. Action: Start a program
   - Program: `C:\path\to\venv\Scripts\python.exe`
   - Arguments: `scraper.py`
   - Start in: `C:\path\to\craigslist-nj-fsbo-scraper`

### n8n Workflow (self-hosted)

1. **Cron node** → trigger daily
2. **Execute Command node** → `python /path/to/scraper.py`
3. **Email node** → attach the output `.xlsx`

---

## Project Structure

```
craigslist-nj-fsbo-scraper/
├── scraper.py          # Main scraper logic
├── config.py           # All settings (regions, delay, output path, etc.)
├── requirements.txt    # Python dependencies
├── .gitignore
├── README.md
└── output/             # Generated Excel/CSV files (git-ignored)
```

---

## How It Works

```
┌─────────────────────────────────────────────────────┐
│  For each NJ region (4 total)                       │
│                                                     │
│  1. Fetch RSS feed                                  │
│     craigslist.org/search/rea/index.rss             │
│     → Up to 120 listings, sorted by newest         │
│                                                     │
│  2. Filter to owner posts only                      │
│     (dealer URLs contain /d/ — excluded)            │
│                                                     │
│  3. Deduplicate across regions by URL               │
│                                                     │
│  4. For each listing, fetch detail page             │
│     → Extract: price, address, phone,               │
│       bedrooms, bathrooms, sqft, description        │
│     → Polite delay between requests                 │
│                                                     │
│  5. Export to Excel or CSV                          │
└─────────────────────────────────────────────────────┘
```

---

## Notes on Phone Numbers

Craigslist only displays a phone number if the **seller chose to include it** in their listing body. The scraper extracts any phone number it finds in the text using regex. Listings where the seller didn't write their number will have a blank Phone field.

---

## Troubleshooting

| Issue | Fix |
|---|---|
| `No listings found` | Try `--days 3`; Craigslist RSS can be sparse on slow days |
| `403` errors | Increase `--delay 3` or wait and retry |
| Missing address/phone | Seller didn't include them in the post |
| Excel file won't open | Delete the `.xlsx` and rerun; file may be corrupted |

---

## Disclaimer

This tool is for personal research and lead generation only. Use responsibly and in accordance with [Craigslist's Terms of Use](https://www.craigslist.org/about/terms.of.use). Do not use for spam or mass outreach.
