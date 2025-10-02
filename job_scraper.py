#!/usr/bin/env python3
"""
Job fetcher: API-first (Lever, Greenhouse, SmartRecruiters, Workable, Recruitee, Ashby) with scrape fallback.

- Inputs are HARD-CODED in CONFIG.
- Keyword logic: AND-of-ORs over subsets (each subset requires >=1 hit).
- Output columns: company, position_title, position_id, location, link
- Deduping:
    1) Prefer 'position_id' if present (scoped by provider)
    2) Else normalized composite (company, title, location, url)
- CSV behavior: DOES NOT REWRITE. Reads existing CSV (if any) and appends only new rows.
- Excel (.xlsx): Merges and rewrites (append-in-place is unreliable for xlsx).

Dependencies:
    pip install requests beautifulsoup4 pandas openpyxl
"""

from __future__ import annotations
import os
import re
import json
import time
from typing import Dict, List, Optional, Iterable, Tuple
from urllib.parse import urlparse
import requests
from bs4 import BeautifulSoup
import pandas as pd

# ============================ CONFIG (edit these) ============================

# Companies to search. Each item can be:
#  - A careers URL (preferred; helps provider detection)
#  - A company slug (for ATSes like Lever/Greenhouse/Workable/Ashby/Recruitee/SmartRecruiters)
COMPANIES: List[str] = [
    "https://www.notion.com/careers",
    #"https://boards.greenhouse.io/figma",
    #"https://careers.smartrecruiters.com/Cloudflare",
    #"https://apply.workable.com/datadog/",
    #"https://jobs.ashbyhq.com/duolingo",
    #"https://cloudflare.recruitee.com",  # example Recruitee tenant
    #"openai",  # slug (try all providers + scrape heuristics)
]

# Keyword subsets: AND over subsets, OR within each subset
# Example: must match one of ["internship","intern","co-op"] AND
#          one of ["software engineering","machine learning","data science"]
KEYWORD_SUBSETS: List[List[str]] = [
    ["internship", "intern", "co-op"],
    ["software engineer", "machine learning", "data science"],
    #["USA", "United States"],
]

# Choose .csv (recommended for incremental appends) or .xlsx (will merge & rewrite)
OUTPUT_PATH = "positions.csv"

# Network settings
USER_AGENT = "Mozilla/5.0 (compatible; JobFetcher/2.0; +https://example.com)"
TIMEOUT = 20
SLEEP_BETWEEN_COMPANIES_SEC = 0.8

# ============================================================================

Session = requests.Session()
Session.headers.update({"User-Agent": USER_AGENT})


# ------------------------------ Utilities -----------------------------------

def looks_like_url(s: str) -> bool:
    return s.startswith("http://") or s.startswith("https://")


def normalize_slug(s: str) -> str:
    slug = s.strip().lower()
    slug = re.sub(r"https?://", "", slug)
    slug = re.sub(r"[^\w\-\/\.]", "-", slug)
    slug = slug.strip("-")
    return slug


def guess_company_from_url(url: str) -> str:
    try:
        host = urlparse(url).netloc.lower()
        host = host.replace("www.", "")
        # For subdomains like company.recruitee.com or company.workable.com, take first label
        return host.split(".")[0]
    except Exception:
        return "unknown"


def keyword_match(texts: Iterable[str], subsets: List[List[str]]) -> bool:
    """Return True if for each subset at least one keyword is present (case-insensitive)."""
    blob = " ".join([t for t in texts if t]).lower()
    blob = re.sub(r"\s+", " ", blob)
    for subset in subsets:
        if not any(kw.lower() in blob for kw in subset):
            return False
    return True


def uniq_key(job: Dict) -> Tuple:
    """Create a dedupe key for a job dict (uses position_id if present)."""
    pid = (str(job.get("position_id") or "")).strip()
    provider = job.get("source", "")
    if pid:
        return ("id", provider, pid)
    title = (job.get("position_title") or "").strip().lower()
    loc = (job.get("location") or "").strip().lower()
    url = (job.get("link") or "").strip().lower()
    company = (job.get("company") or "").strip().lower()
    return ("mix", company, title, loc, url)


def to_output_row(company: str, title: Optional[str], job_id: Optional[str], location: Optional[str],
                  url: Optional[str], description: Optional[str], source: str) -> Dict:
    return {
        "company": company,
        "position_title": title,
        "position_id": job_id,
        "location": location,
        "link": url,
        "description": description,   # kept only for filtering; dropped before write
        "source": source,             # kept in-memory; not written to CSV
    }


# --------------------------- API fetchers (preferred) ------------------------

def fetch_lever(slug: str) -> List[Dict]:
    url = f"https://api.lever.co/v0/postings/{slug}?mode=json"
    try:
        r = Session.get(url, timeout=TIMEOUT)
        if r.status_code != 200:
            return []
        out = []
        for p in r.json():
            out.append(to_output_row(
                company=slug,
                title=p.get("text"),
                job_id=p.get("id"),
                location=(p.get("categories") or {}).get("location"),
                url=p.get("hostedUrl") or p.get("applyUrl"),
                description=p.get("descriptionPlain") or p.get("description"),
                source="lever_api",
            ))
        return out
    except Exception:
        return []


def fetch_greenhouse(slug: str) -> List[Dict]:
    url = f"https://boards-api.greenhouse.io/v1/boards/{slug}/jobs?content=true"
    try:
        r = Session.get(url, timeout=TIMEOUT)
        if r.status_code != 200:
            return []
        jobs = r.json().get("jobs", [])
        out = []
        for j in jobs:
            offices = j.get("offices") or []
            loc = None
            if offices:
                loc = (offices[0] or {}).get("name")
            out.append(to_output_row(
                company=slug,
                title=j.get("title"),
                job_id=j.get("id"),
                location=loc,
                url=j.get("absolute_url"),
                description=j.get("content"),
                source="greenhouse_api",
            ))
        return out
    except Exception:
        return []


def fetch_smartrecruiters(slug: str) -> List[Dict]:
    """
    SmartRecruiters public API (common pattern):
        https://api.smartrecruiters.com/v1/companies/{slug}/postings?limit=100&offset=0
    The careers site often looks like: https://careers.smartrecruiters.com/{slug}
    """
    url = f"https://api.smartrecruiters.com/v1/companies/{slug}/postings?limit=200&offset=0"
    try:
        r = Session.get(url, timeout=TIMEOUT)
        if r.status_code != 200:
            return []
        content = r.json().get("content", [])
        out = []
        for p in content:
            title = p.get("name")
            job_id = p.get("id") or p.get("refNumber")
            link = (p.get("applyUrl") or p.get("jobAd") or {}).get("applyUrl") if isinstance(p.get("jobAd"), dict) else p.get("applyUrl")
            loc = None
            loc_obj = p.get("location") or {}
            if isinstance(loc_obj, dict):
                pieces = [loc_obj.get("city"), loc_obj.get("region"), loc_obj.get("country")]
                loc = ", ".join([x for x in pieces if x])
            out.append(to_output_row(
                company=slug,
                title=title,
                job_id=job_id,
                location=loc,
                url=link,
                description=None,
                source="smartrecruiters_api",
            ))
        return out
    except Exception:
        return []


def fetch_workable(slug: str) -> List[Dict]:
    """
    Workable public JSON used by 'apply.workable.com':
        https://apply.workable.com/api/v3/accounts/{slug}/jobs?limit=100
    Careers sites may also be at https://{slug}.workable.com (redirects to apply.workable.com).
    """
    url = f"https://apply.workable.com/api/v3/accounts/{slug}/jobs?limit=200"
    try:
        r = Session.get(url, timeout=TIMEOUT)
        if r.status_code != 200:
            return []
        results = r.json().get("results", [])
        out = []
        for j in results:
            title = j.get("title")
            job_id = j.get("shortcode") or j.get("id")
            link = j.get("url") or (("https://apply.workable.com/" + slug + "/j/" + str(job_id)) if job_id else None)
            loc = None
            locs = j.get("locations") or []
            if isinstance(locs, list) and locs:
                l0 = locs[0] or {}
                pieces = [l0.get("city"), l0.get("region"), l0.get("country")]
                loc = ", ".join([x for x in pieces if x])
            out.append(to_output_row(
                company=slug,
                title=title,
                job_id=job_id,
                location=loc,
                url=link,
                description=None,
                source="workable_api",
            ))
        return out
    except Exception:
        return []


def fetch_recruitee(slug: str) -> List[Dict]:
    """
    Recruitee public JSON:
        https://{slug}.recruitee.com/api/offers/?scope=active
    """
    # Normalize host-only slug (strip scheme, path)
    host = slug
    if looks_like_url(slug):
        host = urlparse(slug).netloc
    if "." not in host:
        host = f"{host}.recruitee.com"
    url = f"https://{host}/api/offers/?scope=active"
    try:
        r = Session.get(url, timeout=TIMEOUT)
        if r.status_code != 200:
            return []
        offers = r.json().get("offers", [])
        out = []
        for o in offers:
            title = o.get("title")
            job_id = o.get("id") or o.get("slug")
            # Careers URL sometimes provided as 'careers_url' or 'url'
            link = o.get("careers_url") or o.get("url")
            loc = None
            locs = o.get("locations") or []
            if isinstance(locs, list) and locs:
                l0 = locs[0] or {}
                pieces = [l0.get("city"), l0.get("region"), l0.get("country")]
                loc = ", ".join([x for x in pieces if x])
            out.append(to_output_row(
                company=host.split(".")[0],
                title=title,
                job_id=job_id,
                location=loc,
                url=link,
                description=None,
                source="recruitee_api",
            ))
        return out
    except Exception:
        return []


def fetch_ashby(slug: str) -> List[Dict]:
    """
    Ashby: many orgs expose JSON at:
        https://jobs.ashbyhq.com/{slug}.json
    If not available, falls back to scrape.
    """
    url = f"https://jobs.ashbyhq.com/{slug}.json"
    try:
        r = Session.get(url, timeout=TIMEOUT)
        if r.status_code != 200:
            return []
        data = r.json()
        # Some orgs deliver {"jobs": [...]} or a flat list; handle both
        jobs = data.get("jobs") if isinstance(data, dict) else data
        if jobs is None:
            return []
        out = []
        for j in jobs:
            title = j.get("title") or j.get("jobTitle")
            job_id = j.get("id") or j.get("jobId") or j.get("slug")
            link = j.get("url") or j.get("jobUrl")
            loc = None
            # locations can be list/str in various shapes
            loc_field = j.get("location") or j.get("locations")
            if isinstance(loc_field, list) and loc_field:
                loc = ", ".join([str(x) for x in loc_field if x])
            elif isinstance(loc_field, str):
                loc = loc_field
            out.append(to_output_row(
                company=slug,
                title=title,
                job_id=job_id,
                location=loc,
                url=link,
                description=j.get("description"),
                source="ashby_api",
            ))
        return out
    except Exception:
        return []


# ------------------------------ Scrape fallback ------------------------------

def parse_jsonld_jobs(soup: BeautifulSoup, base_url: str) -> List[Dict]:
    jobs = []
    for tag in soup.find_all("script", type="application/ld+json"):
        try:
            data = json.loads(tag.string or "")
        except Exception:
            continue
        items = data if isinstance(data, list) else [data]
        for item in items:
            t = item.get("@type") or item.get("type")
            if isinstance(t, list):
                is_job = any(tt.lower() == "jobposting" for tt in t if isinstance(tt, str))
            else:
                is_job = isinstance(t, str) and t.lower() == "jobposting"
            if not is_job:
                continue
            title = item.get("title")
            url = item.get("hiringOrganization", {}).get("sameAs") or item.get("url") or base_url
            job_id = item.get("identifier")
            if isinstance(job_id, dict):
                job_id = job_id.get("value") or job_id.get("@value")
            location = None
            if "jobLocation" in item:
                jl = item["jobLocation"]
                if isinstance(jl, dict):
                    location = (jl.get("address") or {}).get("addressLocality")
                elif isinstance(jl, list) and jl:
                    location = ((jl[0] or {}).get("address") or {}).get("addressLocality")
            desc = item.get("description")
            jobs.append(to_output_row(
                company=guess_company_from_url(base_url),
                title=title,
                job_id=job_id,
                location=location,
                url=url,
                description=desc,
                source="jsonld_scrape",
            ))
    return jobs


def scan_links_for_jobs(soup: BeautifulSoup, base_url: str) -> List[Dict]:
    jobs = []
    for a in soup.find_all("a", href=True):
        text = " ".join(a.stripped_strings)[:300]
        href = a["href"]
        if href.startswith("/"):
            parsed = urlparse(base_url)
            href = f"{parsed.scheme}://{parsed.netloc}{href}"
        if re.search(r"(job|careers?|positions?|openings?|opportunity|apply)", href, re.I) or \
           re.search(r"(job|intern|apply|engineer|science|developer)", text, re.I):
            jobs.append(to_output_row(
                company=guess_company_from_url(base_url),
                title=text or None,
                job_id=None,
                location=None,
                url=href,
                description=None,
                source="link_scan",
            ))
    return jobs


def scrape_url(url: str) -> List[Dict]:
    try:
        r = Session.get(url, timeout=TIMEOUT)
        if r.status_code != 200:
            return []
        soup = BeautifulSoup(r.text, "html.parser")
        jobs = parse_jsonld_jobs(soup, url)
        if not jobs:
            jobs = scan_links_for_jobs(soup, url)
        return jobs
    except Exception:
        return []


def scrape_common_board_urls(slug: str) -> List[Dict]:
    urls = [
        f"https://jobs.lever.co/{slug}",
        f"https://boards.greenhouse.io/{slug}",
        f"https://careers.smartrecruiters.com/{slug}",
        f"https://apply.workable.com/{slug}/",
        f"https://jobs.ashbyhq.com/{slug}",
        f"https://{slug}.recruitee.com",
        f"https://careers.{slug}.com",
        f"https://{slug}.workable.com",
        f"https://careers.{slug}.io",
        f"https://{slug}.jobs",
        f"https://{slug}.com/careers",
        f"https://{slug}.com/jobs",
    ]
    out: List[Dict] = []
    for u in urls:
        out += scrape_url(u)
        if out:
            break
    return out


# --------------------------- Provider-aware routing --------------------------

def try_all_for_company(entry: str) -> List[Dict]:
    """
    API-first by detected provider, else try all known APIs by slug, then scrape.
    """
    results: List[Dict] = []

    if looks_like_url(entry):
        parsed = urlparse(entry)
        host = parsed.netloc.lower()
        path = parsed.path.strip("/")
        parts = [p for p in path.split("/") if p]

        # Provider-targeted based on host
        if "lever.co" in host:
            slug = parts[0] if parts else guess_company_from_url(entry)
            results += fetch_lever(slug)

        elif "greenhouse.io" in host:
            slug = parts[0] if parts else guess_company_from_url(entry)
            results += fetch_greenhouse(slug)

        elif "smartrecruiters.com" in host:
            # careers.smartrecruiters.com/{slug}
            slug = parts[0] if parts else guess_company_from_url(entry)
            results += fetch_smartrecruiters(slug)

        elif "workable.com" in host:
            # apply.workable.com/{slug} OR {slug}.workable.com
            slug = parts[0] if parts else guess_company_from_url(entry)
            results += fetch_workable(slug)

        elif "ashbyhq.com" in host:
            # jobs.ashbyhq.com/{slug}
            slug = parts[0] if parts else guess_company_from_url(entry)
            results += fetch_ashby(slug)

        elif "recruitee.com" in host:
            # {slug}.recruitee.com
            sub = host.split(".")[0]
            results += fetch_recruitee(sub)

        # If API didn’t return anything, scrape the given URL
        if not results:
            results += scrape_url(entry)
        if not results:
            # As a last resort, try common board URLs by guessed slug
            slug = guess_company_from_url(entry)
            results += try_all_by_slug(slug)

    else:
        # Treat as slug; try all provider APIs
        slug = normalize_slug(entry)
        results += try_all_by_slug(slug)

    return results


def try_all_by_slug(slug: str) -> List[Dict]:
    results: List[Dict] = []
    # Try all known APIs for this slug
    for fetcher in (fetch_lever, fetch_greenhouse, fetch_smartrecruiters, fetch_workable, fetch_recruitee, fetch_ashby):
        results += fetcher(slug)
        if results:
            break
    # If still nothing, scrape common URLs
    if not results:
        results += scrape_common_board_urls(slug)
    return results


# ----------------------------- Persistence (I/O) -----------------------------

CSV_COLUMNS = ["company", "position_title", "position_id", "location", "link"]

def load_existing_keys_from_csv(path: str) -> Tuple[pd.DataFrame, set]:
    if not os.path.exists(path):
        return pd.DataFrame(columns=CSV_COLUMNS), set()
    try:
        df = pd.read_csv(path)
    except Exception:
        # Fallback: try semicolon or tab
        try:
            df = pd.read_csv(path, sep=";")
        except Exception:
            df = pd.read_csv(path, sep="\t")
    # Ensure required cols exist
    for c in CSV_COLUMNS:
        if c not in df.columns:
            df[c] = None
    # Build key set
    keys = set()
    for _, row in df.iterrows():
        job = {
            "company": str(row.get("company") or ""),
            "position_title": str(row.get("position_title") or ""),
            "position_id": "" if pd.isna(row.get("position_id")) else str(row.get("position_id")),
            "location": str(row.get("location") or ""),
            "link": str(row.get("link") or ""),
            "source": "",  # not in CSV
        }
        keys.add(uniq_key(job))
    return df, keys


def append_rows_to_csv(path: str, rows: List[Dict]) -> int:
    """Append new rows to CSV without rewriting; write header if file does not exist."""
    df = pd.DataFrame(rows)[CSV_COLUMNS]
    file_exists = os.path.exists(path)
    df.to_csv(path, mode="a" if file_exists else "w", header=not file_exists, index=False)
    return len(df)


def merge_write_excel(path: str, new_rows: List[Dict]) -> int:
    """Excel: read existing, merge/dedupe, rewrite file."""
    if os.path.exists(path):
        existing = pd.read_excel(path)
    else:
        existing = pd.DataFrame(columns=CSV_COLUMNS)
    combined = pd.concat([existing, pd.DataFrame(new_rows)[CSV_COLUMNS]], ignore_index=True)
    # Drop duplicates by our composite logic (approximation for Excel path)
    combined = combined.drop_duplicates(subset=["position_id", "company", "position_title", "location", "link"], keep="first")
    combined.to_excel(path, index=False)
    return len(combined) - len(existing)


# --------------------------------- Main --------------------------------------

def main():
    all_new_rows: List[Dict] = []
    seen_runtime = set()

    # If CSV: build existing key set (no rewrite)
    existing_keys = set()
    if OUTPUT_PATH.lower().endswith(".csv"):
        _, existing_keys = load_existing_keys_from_csv(OUTPUT_PATH)

    for entry in COMPANIES:
        print(f"\n=== Searching: {entry} ===")
        jobs = try_all_for_company(entry)
        print(f"  Found {len(jobs)} raw postings")

        kept: List[Dict] = []
        for j in jobs:
            # Prepare fields for filter + output mapping
            title = j.get("position_title") or j.get("title") or j.get("position_title")
            desc = j.get("description")
            loc = j.get("location")
            url = j.get("link")
            company = j.get("company") or (entry if not looks_like_url(entry) else guess_company_from_url(entry))
            pid = j.get("position_id") or j.get("job_id")
            source = j.get("source") or "unknown"

            # Build candidate row
            row = to_output_row(
                company=company,
                title=title,
                job_id=pid,
                location=loc,
                url=url,
                description=desc,
                source=source
            )

            # Keyword filtering (AND-of-ORs across subsets)
            if not keyword_match([company, title or "", desc or "", loc or "", url or ""], KEYWORD_SUBSETS):
                continue

            # Normalize URL that starts with //
            if row["link"] and row["link"].startswith("//"):
                row["link"] = "https:" + row["link"]

            # Runtime dedupe
            k = uniq_key(row)
            if k in seen_runtime:
                continue

            # Skip if already in existing CSV (when writing CSV)
            if OUTPUT_PATH.lower().endswith(".csv") and k in existing_keys:
                continue

            seen_runtime.add(k)
            kept.append(row)

        print(f"  Kept {len(kept)} after filtering & dedupe")
        all_new_rows.extend(kept)
        time.sleep(SLEEP_BETWEEN_COMPANIES_SEC)

    # If nothing new, we're done
    if not all_new_rows:
        print("\nNo NEW matching positions to add.")
        return

    # Drop in-memory only fields before writing
    for r in all_new_rows:
        r.pop("description", None)
        r.pop("source", None)

    # Write/append
    if OUTPUT_PATH.lower().endswith(".csv"):
        added = append_rows_to_csv(OUTPUT_PATH, all_new_rows)
        print(f"\nAppended {added} new rows to CSV: {OUTPUT_PATH}")
    elif OUTPUT_PATH.lower().endswith(".xlsx"):
        added = merge_write_excel(OUTPUT_PATH, all_new_rows)
        print(f"\nMerged {added} new rows into Excel: {OUTPUT_PATH}")
    else:
        # Default to CSV behavior if unknown extension
        added = append_rows_to_csv(OUTPUT_PATH, all_new_rows)
        print(f"\nAppended {added} new rows to CSV: {OUTPUT_PATH}")


if __name__ == "__main__":
    main()
