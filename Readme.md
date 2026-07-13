# Company Enrichment Pipeline

This dataset was enriched using an automated Python pipeline (`enrich.py`).

## How It Works

The script reads `Assessment - HP.xlsx` and enriches each row with the following approach:

1. **Company Name** — If missing from the input, it is resolved by scraping the company's website (via `og:site_name` or page title). The `input-company-name` column is updated in-place; no separate column is added.
2. **LinkedIn URL** — First looks for a LinkedIn link in the company website's own footer/header. Falls back to a DuckDuckGo `site:linkedin.com/company` search if not found.
3. **CEO / Founder Name** — Checks the company's `/about`, `/team`, or `/leadership` pages first. Falls back to a DuckDuckGo search and parses the result snippets and pages using regex patterns.

## Fields Enriched

| Column | Description |
|---|---|
| `input-company-name` | Updated in-place if blank in the original input |
| `linkedin_url` | Company LinkedIn page URL |
| `ceo_or_founder` | Name of the CEO or Founder |

## Requirements

No API keys are required. Install dependencies with:

```bash
pip install ddgs beautifulsoup4 requests pandas openpyxl python-dotenv
```

## Usage

```bash
python enrich.py
```

- Output is saved to `output.xlsx` (falls back to `output.csv` if the Excel file is open/locked).
- The script is **resumable** — if interrupted, re-running it will skip rows that are already fully enriched.
- Checkpoints are saved every 10 rows.

## Notes

- Uses **DuckDuckGo** for web searches (no API key, no rate-limit issues like Google).
- Sleep intervals of ~3 seconds between searches are used to be respectful to servers.
- The Gemini API key in `.env` is **not used** by this script and can be ignored.