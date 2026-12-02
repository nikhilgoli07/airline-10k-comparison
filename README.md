# U.S. Airline 10-K Financial Comparison

**Python · pandas · SEC EDGAR XBRL API · openpyxl · Excel · matplotlib**

This project pulls seven years of audited 10-K financials (FY2019–FY2025) for ten U.S. airlines straight from the SEC's XBRL API. It standardizes inconsistent tagging across filers and calculates growth, margin, leverage and cash-flow metrics in Python. The output is a formula-driven Excel peer comparison with an analyst write-up.

**Deliverables**
- [`output/Airline_10K_Peer_Comparison.xlsx`](output/Airline_10K_Peer_Comparison.xlsx): the interactive Excel comparison
- [`reports/analyst_takeaway.md`](reports/analyst_takeaway.md): a one-page analyst takeaway

---

## Headline finding

> The ten carriers brought in **$240B of revenue in FY2025, 31% above 2019**, but operating income fell from **$20.1B to $13.0B**. **Delta and United now earn 81% of the group's operating profit and generate all of its free cash flow.** The other eight carriers burned a combined $3.2B.

![Operating margin FY2019 vs FY2025](output/charts/operating_margin_2019_vs_latest.png)

| | |
|---|---|
| ![Revenue index](output/charts/revenue_index.png) | ![FCF margin](output/charts/fcf_margin_latest.png) |

You can read the full write-up in [reports/analyst_takeaway.md](reports/analyst_takeaway.md).

---

## Peer set

| Ticker | Company | Model |
|---|---|---|
| DAL, UAL, AAL | Delta, United, American | Network |
| LUV | Southwest | Low-cost |
| ALK, JBLU | Alaska Air Group, JetBlue | Hybrid |
| ALGT, ULCC, SNCY | Allegiant, Frontier, Sun Country | Ultra-low-cost |
| SKYW | SkyWest | Regional (capacity-purchase) |

## What's in the workbook

| Tab | Contents |
|---|---|
| **Comparison** | A one-page dashboard. A yellow **fiscal-year selector** drives the whole tab: ranked metrics, peer median and average, heat-mapped margins, and four charts that redraw for the chosen year. |
| **Takeaway** | The analyst write-up. |
| **Trends** | Company × year grids built with `INDEX/MATCH` (revenue index, operating margin, FCF margin, net debt / EBITDA, debt / assets), plus line charts. |
| **Metrics** | 16 ratios for 70 company-years. Every value is a live Excel formula (no pasted numbers). |
| **Raw_Data** | The reported inputs (blue font), each linked to its source 10-K. |
| **Sources** | ~800 rows of data lineage: the XBRL tag, accession number, filing date and EDGAR link behind every input. |

The workbook follows standard banking formatting: blue for inputs, black for formulas, green for cross-sheet links, yellow for adjustable cells, and negatives in parentheses. It also guards against divide-by-zero and "not meaningful" ratios, such as debt/equity when equity is negative.

## Metrics

| Category | Metrics |
|---|---|
| Growth | YoY revenue growth, revenue CAGR (base FY → selected FY), revenue indexed to FY2019 |
| Profitability | Operating, net and EBITDA margin (EBITDA = operating income + D&A) |
| Leverage | Total debt, net debt, debt / equity, debt / assets, net debt / EBITDA |
| Cash flow | Free cash flow (CFO − capex), FCF margin, cash conversion (CFO / EBITDA), capex / revenue |

## How it works

```
SEC EDGAR companyfacts API ──► edgar_client.py   (cached JSON, SEC-compliant User-Agent, rate-limited)
                           ──► extract.py        (10-K filter, full-year periods, restatement-aware, tag fallback)
                           ──► metrics.py        (pandas ratios, n.m. handling)
                           ──► build_workbook.py (openpyxl: formulas, formatting, charts, data validation)
                           ──► recalc_excel.py   (Excel recalculates via COM so values are cached)
                           ──► tests/            (Excel formulas cross-checked against pandas, 595 cells)
```

**The hard part: standardizing XBRL.** Airlines don't tag the same line item the same way, and some change tags from year to year. For example, SkyWest switched revenue tags after 2019, Alaska split capex across three tags after 2023, and American reports its cash under `Cash` instead of the standard tag. To handle this, `config.py` gives each field an ordered list of candidate tags, with tag sums where a company splits a line. For each company-year the extractor takes the first tag that has data, keeps the **most recently filed** value so restatements win, and logs which tag it used to the Sources tab.

**Verification.** `pytest` runs eight checks:
- Spot checks against the face of the 10-Ks
- Accounting identities
- Lineage completeness for every input
- **Recalculated Excel output matches the pandas calculation to 1e-9 on all 595 numeric metric cells**
- No `#` errors anywhere in the workbook

## Run it

```bash
pip install -r requirements.txt
python run_pipeline.py            # first run downloads filings to data/raw (cached after)
python run_pipeline.py --refresh  # re-download from SEC (set SEC_USER_AGENT="Your Name you@email.com")
pytest -q
```

If desktop Excel (Windows) is installed, the pipeline recalculates the workbook automatically. If not, open the file in Excel and the formulas calculate on load.

## Project structure

```
airline-10k-comparison/
├── run_pipeline.py
├── src/
│   ├── config.py           peer set, years, XBRL tag map
│   ├── edgar_client.py     SEC API access + caching
│   ├── extract.py          annual panel + lineage
│   ├── metrics.py          ratio calculations
│   ├── build_workbook.py   Excel model
│   ├── charts.py           README/report charts
│   └── recalc_excel.py
├── tests/test_pipeline.py
├── data/raw/               cached SEC company-facts JSON (git-ignored, downloaded on first run)
├── data/processed/         financials_panel.csv, metrics.csv, xbrl_lineage.csv
├── output/                 workbook + charts
└── reports/analyst_takeaway.md
```

## Limitations

- The figures are GAAP as reported. Special items (impairments, labor-contract charges) are not adjusted out.
- Debt excludes operating leases. This understates leverage for lease-heavy carriers, Frontier most of all.
- Frontier and Sun Country IPO'd in 2021, so there is no FY2019 balance sheet for them in any 10-K.
- Spirit is excluded because of its two Chapter 11 filings. Hawaiian appears inside Alaska from September 2024.

---

## Resume entry

**U.S. Airline 10-K Financial Comparison** | *Python, pandas, Excel, SEC EDGAR API*
- Built a Python pipeline that pulls 7 years of 10-K data for 10 U.S. airlines from SEC EDGAR's XBRL API and standardizes inconsistent filer tagging with a fallback tag map and full source-to-filing lineage for 800+ data points.
- Calculated 16 growth, margin, leverage and free-cash-flow metrics in pandas, then built a formula-driven Excel model with a fiscal-year selector, peer rankings, conditional formatting and dynamic charts.
- Validated the Excel model against Python with automated tests covering 595 formula cells.
- Wrote an analyst takeaway showing that Delta and United produced 81% of peer operating profit in FY2025 while 6 of 10 carriers had negative free cash flow.
