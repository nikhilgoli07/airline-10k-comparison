"""Financial ratios: growth, margins, leverage, cash flow.

Conventions
  * EBITDA = operating income + D&A (reported, unadjusted).
  * FCF = operating cash flow - capex.
  * Ratios with a non-positive denominator (negative equity, negative EBITDA)
    are "not meaningful" and set to NaN rather than producing a misleading number.
"""

import numpy as np
import pandas as pd


def _safe_div(num: pd.Series, den: pd.Series, positive_den: bool = False) -> pd.Series:
    den = den.astype(float)
    bad = den.isna() | (den == 0) | ((den <= 0) if positive_den else False)
    return (num / den.where(~bad)).astype(float)


def compute_metrics(panel: pd.DataFrame) -> pd.DataFrame:
    df = panel.sort_values(["ticker", "fiscal_year"]).copy()
    g = df.groupby("ticker")

    # Growth
    df["revenue_growth"] = g["revenue"].pct_change(fill_method=None)
    base = df[df.fiscal_year == df.fiscal_year.min()].set_index("ticker")["revenue"]
    df["revenue_index_2019"] = 100 * df["revenue"] / df["ticker"].map(base)

    # Margins
    df["ebitda"] = df["operating_income"] + df["d_and_a"]
    df["operating_margin"] = _safe_div(df["operating_income"], df["revenue"])
    df["net_margin"] = _safe_div(df["net_income"], df["revenue"])
    df["ebitda_margin"] = _safe_div(df["ebitda"], df["revenue"])

    # Leverage
    df["net_debt"] = df["total_debt"] - df["cash_and_sti"]
    df["debt_to_equity"] = _safe_div(df["total_debt"], df["total_equity"], positive_den=True)
    df["debt_to_assets"] = _safe_div(df["total_debt"], df["total_assets"])
    df["net_debt_to_ebitda"] = _safe_div(df["net_debt"], df["ebitda"], positive_den=True)

    # Cash flow
    df["free_cash_flow"] = df["operating_cash_flow"] - df["capex"]
    df["fcf_margin"] = _safe_div(df["free_cash_flow"], df["revenue"])
    df["cash_conversion"] = _safe_div(df["operating_cash_flow"], df["ebitda"], positive_den=True)
    df["capex_intensity"] = _safe_div(df["capex"], df["revenue"])
    return df


def revenue_cagr(df: pd.DataFrame, start: int, end: int) -> pd.Series:
    s = df[df.fiscal_year == start].set_index("ticker")["revenue"]
    e = df[df.fiscal_year == end].set_index("ticker")["revenue"]
    return (e / s) ** (1 / (end - start)) - 1


def peer_summary(df: pd.DataFrame, year: int) -> pd.DataFrame:
    cols = ["company", "model", "revenue", "revenue_growth", "operating_margin", "net_margin",
            "ebitda_margin", "fcf_margin", "net_debt_to_ebitda", "debt_to_equity",
            "revenue_index_2019"]
    out = df[df.fiscal_year == year].set_index("ticker")[cols]
    return out.replace([np.inf, -np.inf], np.nan)
