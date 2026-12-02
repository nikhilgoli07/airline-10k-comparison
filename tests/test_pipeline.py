"""Checks on the extracted data and a cross-check of the Excel formulas against Python.

Run:  pytest -q
"""

import math
import sys
from pathlib import Path

import pandas as pd
import pytest
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

from config import COMPANIES, FIRST_FY, LAST_FY  # noqa: E402
from extract import build_panel  # noqa: E402
from metrics import compute_metrics  # noqa: E402

WORKBOOK = ROOT / "output" / "Airline_10K_Peer_Comparison.xlsx"


@pytest.fixture(scope="module")
def data():
    panel, lineage = build_panel()
    return panel, lineage, compute_metrics(panel)


def test_panel_shape(data):
    panel, _, _ = data
    assert len(panel) == len(COMPANIES) * (LAST_FY - FIRST_FY + 1)


def test_income_statement_complete(data):
    panel, _, _ = data
    cols = ["revenue", "operating_income", "net_income", "d_and_a", "operating_cash_flow", "capex"]
    assert panel[cols].notna().all().all()


def test_known_values(data):
    """Spot-check against the face of the 10-Ks (USD millions)."""
    panel, _, _ = data
    p = panel.set_index(["ticker", "fiscal_year"])
    assert p.loc[("DAL", 2019), "revenue"] == pytest.approx(47007, abs=1)
    assert p.loc[("UAL", 2023), "operating_income"] == pytest.approx(4211, abs=1)
    assert p.loc[("LUV", 2019), "net_income"] == pytest.approx(2300, abs=1)


def test_accounting_identities(data):
    _, _, m = data
    assert (m.ebitda - (m.operating_income + m.d_and_a)).abs().max() < 1e-9
    assert (m.free_cash_flow - (m.operating_cash_flow - m.capex)).abs().max() < 1e-9


def test_every_input_has_lineage(data):
    panel, lineage, _ = data
    reported = panel.drop(columns=["ticker", "company", "model", "fiscal_year", "total_debt",
                                   "cash_and_sti", "short_term_investments"]).notna().sum().sum()
    assert len(lineage[lineage.field != "short_term_investments"]) == reported


def test_negative_equity_is_not_meaningful(data):
    _, _, m = data
    aal = m[(m.ticker == "AAL")]
    assert (aal.total_equity < 0).all() and aal.debt_to_equity.isna().all()


@pytest.mark.skipif(not WORKBOOK.exists(), reason="run run_pipeline.py first")
def test_excel_matches_python(data):
    """Excel formulas (recalculated by Excel) must reproduce the pandas metrics."""
    _, _, m = data
    wb = load_workbook(WORKBOOK, data_only=True)
    ws = wb["Metrics"]
    hdr = {c.value: c.column for c in ws[5]}
    if ws.cell(row=6, column=hdr["Operating Margin"]).value is None:
        pytest.skip("workbook not recalculated (needs Excel)")
    pairs = {
        "Revenue Growth YoY": "revenue_growth", "Operating Margin": "operating_margin",
        "Net Margin": "net_margin", "EBITDA Margin": "ebitda_margin", "FCF Margin": "fcf_margin",
        "Net Debt ($mm)": "net_debt", "Debt / Equity": "debt_to_equity",
        "Net Debt / EBITDA": "net_debt_to_ebitda", "Revenue Index (Base FY = 100)": "revenue_index_2019",
    }
    py = m.set_index(["ticker", "fiscal_year"])
    checked = 0
    for r in range(6, ws.max_row + 1):
        t, fy = ws.cell(row=r, column=hdr["Ticker"]).value, ws.cell(row=r, column=hdr["Fiscal Year"]).value
        if t is None:
            continue
        for xl_col, py_col in pairs.items():
            xv, pv = ws.cell(row=r, column=hdr[xl_col]).value, py.loc[(t, fy), py_col]
            if isinstance(xv, str) or xv is None:  # "", "n.m."
                assert pv is None or (isinstance(pv, float) and math.isnan(pv)), (t, fy, xl_col, xv, pv)
            else:
                assert xv == pytest.approx(pv, rel=1e-9, abs=1e-9), (t, fy, xl_col)
                checked += 1
    print(f"\n{checked} Excel cells matched")
    assert checked > 500


@pytest.mark.skipif(not WORKBOOK.exists(), reason="run run_pipeline.py first")
def test_no_excel_errors():
    wb = load_workbook(WORKBOOK, data_only=True)
    errors = [f"{ws.title}!{c.coordinate}={c.value}" for ws in wb for row in ws.iter_rows() for c in row
              if isinstance(c.value, str) and c.value.startswith("#")]
    assert not errors, errors[:10]
