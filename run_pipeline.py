"""End-to-end pipeline: EDGAR -> clean panel -> metrics -> charts -> Excel.

Usage:
    python run_pipeline.py            # uses cached EDGAR JSON in data/raw
    python run_pipeline.py --refresh  # re-download from SEC
"""

import argparse
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent / "src"))

from build_workbook import build_workbook  # noqa: E402
from charts import make_all  # noqa: E402
from config import COMPANIES, LAST_FY, OUTPUT_DIR, PROCESSED_DIR, REPORT_DIR  # noqa: E402
from edgar_client import get_company_facts  # noqa: E402
from extract import build_panel  # noqa: E402
from metrics import compute_metrics, peer_summary  # noqa: E402
from recalc_excel import recalc  # noqa: E402

WORKBOOK = OUTPUT_DIR / "Airline_10K_Peer_Comparison.xlsx"


def takeaway_paragraphs() -> list[str]:
    """Reuse the markdown write-up as the workbook's Takeaway tab."""
    md = (REPORT_DIR / "analyst_takeaway.md").read_text(encoding="utf-8")
    out = []
    for line in md.splitlines():
        line = line.strip()
        if not line or line.startswith("!["):
            continue
        line = line.replace("**", "")
        if line.startswith("- "):
            line = "•  " + line[2:]
        out.append("#" + line.lstrip("#") if line.startswith("#") else line)
    return out[1:]  # drop the H1 (the sheet already has a title)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--refresh", action="store_true", help="re-download company facts from SEC")
    args = ap.parse_args()

    if args.refresh:
        for cik, *_ in COMPANIES.values():
            get_company_facts(cik, refresh=True)

    panel, lineage = build_panel()
    metrics = compute_metrics(panel)

    PROCESSED_DIR.mkdir(parents=True, exist_ok=True)
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    panel.to_csv(PROCESSED_DIR / "financials_panel.csv", index=False)
    lineage.to_csv(PROCESSED_DIR / "xbrl_lineage.csv", index=False)
    metrics.to_csv(PROCESSED_DIR / "metrics.csv", index=False)
    print(peer_summary(metrics, LAST_FY).round(3).to_string())

    make_all(metrics)
    build_workbook(panel, lineage, takeaway_paragraphs(), WORKBOOK)
    if recalc(WORKBOOK):
        print(f"Recalculated in Excel: {WORKBOOK}")
    else:
        print(f"Wrote {WORKBOOK} (open in Excel to calculate)")


if __name__ == "__main__":
    main()
