"""Turn raw XBRL company facts into a clean annual panel with full lineage.

Rules:
  * Only facts from 10-K / 10-K/A filings.
  * Duration items must cover a full fiscal year (350-380 days).
  * When several 10-Ks report the same period (each 10-K repeats prior years),
    keep the most recently filed value, so restatements win.
"""

import datetime as dt

import pandas as pd

from config import COMPANIES, FIRST_FY, LAST_FY, TAG_MAP, ZERO_IF_MISSING
from edgar_client import filing_url, get_company_facts


def _annual_series(facts: dict, tag: str, period_type: str) -> dict:
    """Return {fiscal_year: fact} for one tag, latest filing wins."""
    node = facts.get("us-gaap", {}).get(tag)
    if not node or "USD" not in node["units"]:
        return {}
    out = {}
    for f in node["units"]["USD"]:
        if f.get("form") not in ("10-K", "10-K/A"):
            continue
        end = dt.date.fromisoformat(f["end"])
        if period_type == "duration":
            if "start" not in f:
                continue
            days = (end - dt.date.fromisoformat(f["start"])).days
            if not 350 <= days <= 380:
                continue
        elif "start" in f:
            continue
        fy = end.year  # all ten peers have December fiscal year-ends
        if not FIRST_FY <= fy <= LAST_FY:
            continue
        if fy not in out or f["filed"] > out[fy]["filed"]:
            out[fy] = f
    return out


def _resolve(facts: dict, candidates: list, period_type: str) -> dict:
    """For each year pick the first candidate tag (or tag-sum) with data."""
    resolved = {}
    for cand in candidates:
        if isinstance(cand, tuple):
            parts = [_annual_series(facts, t, period_type) for t in cand]
            years = set.intersection(*(set(p) for p in parts)) if parts else set()
            series = {
                y: {
                    "val": sum(p[y]["val"] for p in parts),
                    "accn": max(p[y]["accn"] for p in parts),
                    "filed": max(p[y]["filed"] for p in parts),
                    "tag": " + ".join(cand),
                }
                for y in years
            }
        else:
            series = {y: {**f, "tag": cand} for y, f in _annual_series(facts, cand, period_type).items()}
        for y, f in series.items():
            resolved.setdefault(y, f)
    return resolved


def build_panel() -> tuple[pd.DataFrame, pd.DataFrame]:
    """Return (wide panel in $ millions, long lineage table)."""
    rows, lineage = [], []
    for ticker, (cik, name, model) in COMPANIES.items():
        facts = get_company_facts(cik)["facts"]
        by_field = {fld: _resolve(facts, tags, ptype) for fld, (ptype, tags) in TAG_MAP.items()}
        for fy in range(FIRST_FY, LAST_FY + 1):
            row = {"ticker": ticker, "company": name, "model": model, "fiscal_year": fy}
            for fld, series in by_field.items():
                f = series.get(fy)
                if f is None:
                    row[fld] = 0.0 if fld in ZERO_IF_MISSING else None
                    continue
                row[fld] = f["val"] / 1e6
                lineage.append({
                    "ticker": ticker, "fiscal_year": fy, "field": fld, "xbrl_tag": f["tag"],
                    "value_usd_mm": f["val"] / 1e6, "accession": f["accn"],
                    "filed": f["filed"], "source_url": filing_url(cik, f["accn"]),
                })
            rows.append(row)

    panel = pd.DataFrame(rows)
    # Total debt = current + noncurrent long-term debt (incl. finance leases where
    # the company tags them together). Operating leases are excluded throughout.
    panel["total_debt"] = panel["debt_noncurrent"] + panel["debt_current"]
    panel["cash_and_sti"] = panel["cash"] + panel["short_term_investments"]
    return panel, pd.DataFrame(lineage)
