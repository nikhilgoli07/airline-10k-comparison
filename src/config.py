"""Project configuration: peer set, analysis window, and the XBRL tag map.

The tag map is the heart of the extraction. Companies tag the same line item
differently (and change tags over time), so every field has an ordered list of
candidate US-GAAP tags. For each company-year we take the first tag that has a
value and record which one was used, so every number is traceable to a filing.
"""

from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
RAW_DIR = ROOT / "data" / "raw"
PROCESSED_DIR = ROOT / "data" / "processed"
OUTPUT_DIR = ROOT / "output"
CHART_DIR = OUTPUT_DIR / "charts"
REPORT_DIR = ROOT / "reports"

FIRST_FY = 2019  # pre-COVID baseline
LAST_FY = 2025   # latest full 10-K cycle (filed Jan-Feb 2026)

# Ticker -> (CIK, display name, business model)
COMPANIES = {
    "DAL":  ("0000027904", "Delta Air Lines",       "Network"),
    "UAL":  ("0000100517", "United Airlines",       "Network"),
    "AAL":  ("0000006201", "American Airlines",     "Network"),
    "LUV":  ("0000092380", "Southwest Airlines",    "Low-cost"),
    "ALK":  ("0000766421", "Alaska Air Group",      "Hybrid"),
    "JBLU": ("0001158463", "JetBlue Airways",       "Hybrid"),
    "ALGT": ("0001362468", "Allegiant Travel",      "Ultra-low-cost"),
    "ULCC": ("0001670076", "Frontier Group",        "Ultra-low-cost"),
    "SNCY": ("0001743907", "Sun Country Airlines",  "Ultra-low-cost"),
    "SKYW": ("0000793733", "SkyWest",               "Regional"),
}

# field -> (period type, ordered candidate tags)
# A candidate may be a tuple of tags, meaning "sum these" (used when a company
# reports capex split across several lines instead of one total).
TAG_MAP = {
    "revenue": ("duration", [
        "Revenues",
        "RevenueFromContractWithCustomerExcludingAssessedTax",
        "RevenueFromContractWithCustomerIncludingAssessedTax",
    ]),
    "operating_income": ("duration", ["OperatingIncomeLoss"]),
    "net_income": ("duration", ["NetIncomeLoss", "ProfitLoss"]),
    "d_and_a": ("duration", [
        "DepreciationAndAmortization",
        "DepreciationDepletionAndAmortization",
    ]),
    "operating_cash_flow": ("duration", ["NetCashProvidedByUsedInOperatingActivities"]),
    "capex": ("duration", [
        "PaymentsToAcquireProductiveAssets",
        "PaymentsToAcquirePropertyPlantAndEquipment",
        ("PaymentsForFlightEquipment",
         "PaymentsToAcquireOtherPropertyPlantAndEquipment",
         "PaymentsToAcquireOtherProductiveAssets"),
    ]),
    "total_assets": ("instant", ["Assets"]),
    "total_equity": ("instant", ["StockholdersEquity"]),
    "cash": ("instant", ["CashAndCashEquivalentsAtCarryingValue", "Cash"]),
    "short_term_investments": ("instant", [
        "ShortTermInvestments",
        "MarketableSecuritiesCurrent",
        "AvailableForSaleSecuritiesDebtSecuritiesCurrent",
    ]),
    "debt_noncurrent": ("instant", [
        "LongTermDebtNoncurrent",
        "LongTermDebtAndCapitalLeaseObligations",
    ]),
    "debt_current": ("instant", [
        "LongTermDebtCurrent",
        "LongTermDebtAndCapitalLeaseObligationsCurrent",
        "DebtCurrent",
    ]),
}

# Fields where "not reported" can safely be treated as zero.
ZERO_IF_MISSING = {"short_term_investments"}
