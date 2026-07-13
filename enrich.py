import os
import re
import time
import traceback
import warnings

warnings.filterwarnings("ignore", category=RuntimeWarning)

import pandas as pd
import requests
from bs4 import BeautifulSoup
from ddgs import DDGS
from dotenv import load_dotenv

load_dotenv()

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------
INPUT_FILE = "Assessment - HP.xlsx"
OUTPUT_FILE = "output.xlsx"
OUTPUT_CSV = "output.csv"       # Fallback if xlsx is locked
SEARCH_SLEEP = 3                # Seconds between DuckDuckGo searches (avoid rate limits)
CHECKPOINT_EVERY = 10

OUTPUT_FIELDS = ["linkedin_url", "ceo_or_founder"]

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/120.0.0.0 Safari/537.36"
    ),
    "Accept-Language": "en-US,en;q=0.9",
}


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------
def normalize_domain(raw) -> str:
    if raw is None or (isinstance(raw, float) and pd.isna(raw)):
        return ""
    d = str(raw).strip().lower()
    d = re.sub(r"^https?://", "", d)
    d = re.sub(r"^www\.", "", d)
    d = d.split("/")[0]
    return d


def looks_like_domain(s) -> bool:
    if not s or (isinstance(s, float) and pd.isna(s)):
        return False
    s = str(s).strip().lower()
    return bool(re.match(r"^[a-z0-9.-]+\.[a-z]{2,}$", s)) and " " not in s


def safe_str(val) -> str:
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    return str(val).strip()


def safe_save(df, xlsx_path, csv_path):
    """Save to xlsx, fallback to csv if the file is locked."""
    try:
        df.to_excel(xlsx_path, index=False)
    except PermissionError:
        print(f"    (!) {xlsx_path} locked, saving to {csv_path}")
        df.to_csv(csv_path, index=False, encoding="utf-8-sig")
    except Exception as e:
        print(f"    (!) Save error: {e}, saving to {csv_path}")
        df.to_csv(csv_path, index=False, encoding="utf-8-sig")


def ddg_search(query, max_results=5):
    """DuckDuckGo text search wrapper with rate limit handling."""
    for attempt in range(3):
        try:
            with DDGS() as ddgs:
                results = list(ddgs.text(query, max_results=max_results))
            return results
        except Exception as e:
            err_str = str(e).lower()
            if "ratelimit" in err_str or "429" in err_str or "too many" in err_str:
                wait = 10 * (attempt + 1)
                print(f"    DDG rate limited, waiting {wait}s...")
                time.sleep(wait)
                continue
        print(f"    DDG search error: {e}")
        return []


# ---------------------------------------------------------------------------
# 1. Resolve company name from website
# ---------------------------------------------------------------------------
def resolve_company_name_from_site(domain: str) -> str:
    if not domain:
        return ""
    url = f"https://{domain}"
    try:
        resp = requests.get(url, headers=HEADERS, timeout=8, allow_redirects=True)
        if resp.status_code != 200:
            return ""
        soup = BeautifulSoup(resp.text, "html.parser")

        # og:site_name is the most reliable
        og = soup.find("meta", property="og:site_name")
        if og and og.get("content", "").strip():
            return og["content"].strip()

        # Title tag
        title = soup.find("title")
        if title and title.string:
            t = title.string.strip()
            for sep in [" | ", " - ", " -- ", " :: "]:
                if sep in t:
                    candidate = t.split(sep)[0].strip()
                    if 2 < len(candidate) < 60:
                        return candidate
            if len(t) < 60:
                return t
    except Exception:
        pass
    return ""


# ---------------------------------------------------------------------------
# 2. Find LinkedIn URL via DuckDuckGo
# ---------------------------------------------------------------------------
def find_linkedin_url(company_name: str, domain: str) -> str:
    search_term = company_name if company_name else domain
    if not search_term:
        return ""

    # DuckDuckGo supports site: operator
    query = f"site:linkedin.com/company {search_term}"
    results = ddg_search(query, max_results=3)

    for r in results:
        link = r.get("href", "") or r.get("link", "")
        if "linkedin.com/company/" in link and "/jobs" not in link and "/posts" not in link:
            m = re.match(r"(https?://(?:www\.)?linkedin\.com/company/[^/?#]+)", link)
            if m:
                return m.group(1)

    time.sleep(SEARCH_SLEEP)
    return ""


# ---------------------------------------------------------------------------
# 3. Find CEO/Founder via DuckDuckGo snippets + page scraping
# ---------------------------------------------------------------------------
def find_ceo_founder(company_name: str, domain: str) -> str:
    search_term = company_name if company_name else domain
    if not search_term:
        return ""

    # Try 1: scrape company's own about/team page first (no search needed)
    person = scrape_about_page(domain)
    if person:
        return person

    # Try 2: DuckDuckGo search
    query = f"{search_term} CEO OR founder"
    results = ddg_search(query, max_results=5)

    # Check DuckDuckGo snippets (fast, no extra requests)
    for r in results:
        snippet = r.get("body", "") or r.get("snippet", "")
        title = r.get("title", "")
        combined = f"{title} {snippet}"
        person = extract_person_from_text(combined)
        if person:
            return person

    # Scrape top result pages if snippets didn't work
    for r in results[:2]:
        link = r.get("href", "") or r.get("link", "")
        if not link:
            continue
        skip = ["youtube.com", "facebook.com", "twitter.com", "x.com",
                "instagram.com", "tiktok.com", "reddit.com", "linkedin.com"]
        if any(s in link for s in skip):
            continue
        person = scrape_person_from_page(link)
        if person:
            return person

    time.sleep(SEARCH_SLEEP)
    return ""


def scrape_about_page(domain: str) -> str:
    """Try scraping company's own about/team/leadership page."""
    if not domain:
        return ""
    about_paths = ["/about", "/about-us", "/team", "/leadership", "/our-team", "/company"]
    for path in about_paths:
        try:
            resp = requests.get(f"https://{domain}{path}", headers=HEADERS, timeout=5, allow_redirects=True)
            if resp.status_code == 200:
                text = BeautifulSoup(resp.text, "html.parser").get_text(" ", strip=True)
                person = extract_person_from_text(text)
                if person:
                    return person
        except Exception:
            pass
    return ""


# Broader name pattern: handles McDowell, O'Brien, De Silva, etc.
NAME_WORD = r"(?:[A-Z][a-z]+(?:'[A-Z]?[a-z]+)?|[A-Z]\.?|Mc[A-Z][a-z]+|O'[A-Z][a-z]+|De [A-Z][a-z]+|Van [A-Z][a-z]+)"
NAME_PAT = rf"{NAME_WORD}(?:\s{NAME_WORD}){{1,3}}"

FALSE_POSITIVES = {
    "The Company", "Our Team", "About Us", "Read More",
    "Learn More", "Sign Up", "Log In", "Contact Us",
    "Privacy Policy", "Terms Of", "All Rights", "Click Here",
    "View More", "See More", "Find Out", "Get Started",
    "Executive Team", "Board Of", "Our Leadership",
    "Contact Information", "Wikipedia", "The Founder", "General Partner",
    "Values Patients", "Rhode Island", "Travel Weekly", "Experience Trap",
}

def extract_person_from_text(text: str) -> str:
    """Extract a CEO/founder name from text using regex patterns."""
    patterns = [
        # "Name, CEO" or "Name is the CEO"
        rf"({NAME_PAT})\s*(?:,\s*|\s+is\s+(?:the\s+)?|\s*\|\s*)(?:CEO|Chief Executive Officer|Founder|Co-[Ff]ounder|Managing Director)",
        # "CEO: Name" or "CEO - Name"
        rf"(?:CEO|Chief Executive Officer|Founder|Co-[Ff]ounder|Managing Director)[:\s\-]+({NAME_PAT})",
        # "founded by Name"
        rf"(?:[Ff]ounded|[Cc]o-[Ff]ounded)\s+by\s+({NAME_PAT})",
        # "CEO Name" at start of snippet
        rf"^(?:CEO|Founder)\s+({NAME_PAT})",
    ]

    for pat in patterns:
        m = re.search(pat, text)
        if m:
            name = m.group(1).strip()
            # Remove trailing punctuation
            name = re.sub(r'[,;.]+$', '', name).strip()
            words = name.split()
            if 2 <= len(words) <= 4:
                if name not in FALSE_POSITIVES and not any(fp in name for fp in FALSE_POSITIVES):
                    return name
    return ""


def scrape_person_from_page(url: str) -> str:
    """Scrape a webpage for CEO/founder name."""
    try:
        resp = requests.get(url, headers=HEADERS, timeout=5, allow_redirects=True)
        if resp.status_code != 200:
            return ""
        text = BeautifulSoup(resp.text, "html.parser").get_text(" ", strip=True)
        return extract_person_from_text(text)
    except Exception:
        pass
    return ""


# ---------------------------------------------------------------------------
# 4. Also check company website for LinkedIn link
# ---------------------------------------------------------------------------
def find_linkedin_on_website(domain: str) -> str:
    """Scrape the company's own website for a LinkedIn link in footer/header."""
    if not domain:
        return ""
    try:
        resp = requests.get(f"https://{domain}", headers=HEADERS, timeout=8, allow_redirects=True)
        if resp.status_code != 200:
            return ""
        soup = BeautifulSoup(resp.text, "html.parser")
        for a in soup.find_all("a", href=True):
            href = a["href"]
            if "linkedin.com/company/" in href:
                m = re.match(r"(https?://(?:www\.)?linkedin\.com/company/[^/?#]+)", href)
                if m:
                    return m.group(1)
    except Exception:
        pass
    return ""


# ---------------------------------------------------------------------------
# Main enrichment for a single row
# ---------------------------------------------------------------------------
def enrich_row(company_raw: str, domain: str) -> dict:
    company_name = ""
    linkedin_url = ""
    ceo_or_founder = ""

    # Step 1: Determine company name
    if company_raw and not looks_like_domain(company_raw):
        company_name = company_raw
    else:
        company_name = resolve_company_name_from_site(domain)
        if not company_name and domain:
            company_name = domain.split(".")[0].capitalize()

    # Step 2: LinkedIn URL -- first try the company's own website, then DDG
    linkedin_url = find_linkedin_on_website(domain)
    if not linkedin_url:
        linkedin_url = find_linkedin_url(company_name, domain)

    time.sleep(SEARCH_SLEEP)

    # Step 3: CEO/Founder
    ceo_or_founder = find_ceo_founder(company_name, domain)

    return {
        "resolved_company_name": company_name,
        "linkedin_url": linkedin_url,
        "ceo_or_founder": ceo_or_founder,
    }


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------
print(f"Reading input from {INPUT_FILE}...")
df = pd.read_excel(INPUT_FILE)

for field in OUTPUT_FIELDS:
    if field not in df.columns:
        df[field] = ""

# Resume from previous output
if os.path.exists(OUTPUT_FILE):
    try:
        df_prev = pd.read_excel(OUTPUT_FILE)
        resumed = 0
        for field in OUTPUT_FIELDS:
            if field in df_prev.columns:
                for i in range(min(len(df), len(df_prev))):
                    prev_val = df_prev.at[i, field] if field in df_prev.columns else ""
                    if not pd.isna(prev_val) and str(prev_val).strip():
                        df.at[i, field] = prev_val
                        resumed += 1
        if resumed > 0:
            print(f"Resumed {resumed} values from previous output")
    except Exception as e:
        print(f"Could not read previous output: {e} -- starting fresh")
elif os.path.exists(OUTPUT_CSV):
    try:
        df_prev = pd.read_csv(OUTPUT_CSV)
        resumed = 0
        for field in OUTPUT_FIELDS:
            if field in df_prev.columns:
                for i in range(min(len(df), len(df_prev))):
                    prev_val = df_prev.at[i, field] if field in df_prev.columns else ""
                    if not pd.isna(prev_val) and str(prev_val).strip():
                        df.at[i, field] = prev_val
                        resumed += 1
        if resumed > 0:
            print(f"Resumed {resumed} values from {OUTPUT_CSV}")
    except Exception as e:
        print(f"Could not read {OUTPUT_CSV}: {e} -- starting fresh")

total = len(df)
print(f"Total rows: {total}")
print(f"Method: DuckDuckGo search + website scraping")
print("-" * 60)

domain_cache = {}
rows_done = 0
rows_skipped = 0

for i, row in df.iterrows():
    company_raw = safe_str(row.get("input-company-name", ""))
    domain_raw = safe_str(row.get("input-company-domain", ""))
    domain = normalize_domain(domain_raw)

    if not company_raw and not domain:
        rows_skipped += 1
        continue

    # Skip fully filled rows
    needs_work = False
    for field in OUTPUT_FIELDS:
        val = row.get(field, "")
        if pd.isna(val) or str(val).strip() == "":
            needs_work = True
            break
    if not company_raw:
        needs_work = True

    if not needs_work:
        rows_skipped += 1
        continue

    display = company_raw if company_raw else domain
    print(f"\n[{i + 1}/{total}] {display}")

    cache_key = domain if domain else company_raw.lower()
    if cache_key in domain_cache:
        result = domain_cache[cache_key]
        print("  (cache hit)")
    else:
        try:
            result = enrich_row(company_raw, domain)
            domain_cache[cache_key] = result
        except Exception:
            print("  FAILED:")
            traceback.print_exc()
            result = {"resolved_company_name": "", "linkedin_url": "", "ceo_or_founder": ""}

    # Update input-company-name in place if it was missing
    if not company_raw and result.get("resolved_company_name"):
        df.at[i, "input-company-name"] = result["resolved_company_name"]

    for field in OUTPUT_FIELDS:
        current = df.at[i, field]
        if pd.isna(current) or str(current).strip() == "":
            df.at[i, field] = result.get(field, "")

    filled = []
    if not company_raw and result.get("resolved_company_name"):
        filled.append("company_name")
    filled.extend([f for f in OUTPUT_FIELDS if result.get(f)])
    print(f"  -> {', '.join(filled) if filled else 'no data found'}")

    rows_done += 1

    if rows_done % CHECKPOINT_EVERY == 0:
        safe_save(df, OUTPUT_FILE, OUTPUT_CSV)
        print(f"\n  ** Checkpoint ({rows_done} rows done) **\n")

# Final save
safe_save(df, OUTPUT_FILE, OUTPUT_CSV)

print("\n" + "=" * 60)
print(f"Done! Processed: {rows_done}, Skipped: {rows_skipped}")
print(f"Output: {OUTPUT_FILE}")
print("=" * 60)