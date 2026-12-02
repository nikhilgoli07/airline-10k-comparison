"""Minimal SEC EDGAR client for the XBRL "company facts" API.

SEC fair-access rules: identify yourself with a User-Agent and stay under
10 requests/second. Set SEC_USER_AGENT to "Your Name your.email@example.com".
Responses are cached to data/raw so the pipeline is reproducible offline.
"""

import json
import os
import time

import requests

from config import RAW_DIR

BASE = "https://data.sec.gov/api/xbrl/companyfacts/CIK{cik}.json"
USER_AGENT = os.environ.get("SEC_USER_AGENT", "airline-10k-comparison research@example.com")


def get_company_facts(cik: str, refresh: bool = False) -> dict:
    RAW_DIR.mkdir(parents=True, exist_ok=True)
    path = RAW_DIR / f"CIK{cik}.json"
    if path.exists() and not refresh:
        return json.loads(path.read_text(encoding="utf-8"))

    resp = requests.get(BASE.format(cik=cik), headers={"User-Agent": USER_AGENT}, timeout=30)
    resp.raise_for_status()
    path.write_text(resp.text, encoding="utf-8")
    time.sleep(0.2)  # stay well under SEC's rate limit
    return resp.json()


def filing_url(cik: str, accession: str) -> str:
    """Link to the filing index page for an accession number."""
    return (f"https://www.sec.gov/Archives/edgar/data/{int(cik)}/"
            f"{accession.replace('-', '')}/{accession}-index.htm")
