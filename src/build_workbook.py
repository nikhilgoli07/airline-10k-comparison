"""Build the Excel comparison workbook.

Design principle: Python only writes the *reported inputs* (blue font) into
Raw_Data. Every ratio in the workbook is a live Excel formula, so a reviewer can
audit any number, change an input, or switch the fiscal year on the Comparison
tab and watch everything (including the charts) update.
"""

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.data_source import NumFmt
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.comments import Comment
from openpyxl.drawing.line import LineProperties
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation

from config import COMPANIES, FIRST_FY, LAST_FY

# ---------------------------------------------------------------- styling
FONT = "Arial"
BLUE, BLACK, GREEN, GREY = "0000FF", "000000", "008000", "666666"
NAVY = "1F3864"
F_TITLE = Font(name=FONT, size=14, bold=True, color=NAVY)
F_SUB = Font(name=FONT, size=9, italic=True, color=GREY)
F_HDR = Font(name=FONT, size=9, bold=True, color="FFFFFF")
F_INPUT = Font(name=FONT, size=9, color=BLUE)
F_CALC = Font(name=FONT, size=9, color=BLACK)
F_LINK = Font(name=FONT, size=9, color=GREEN)
F_BODY = Font(name=FONT, size=10)
F_BOLD = Font(name=FONT, size=10, bold=True)
FILL_HDR = PatternFill("solid", fgColor=NAVY)
FILL_KEY = PatternFill("solid", fgColor="FFFF00")
FILL_BAND = PatternFill("solid", fgColor="F2F2F2")
THIN = Side(style="thin", color="BFBFBF")
B_TOP = Border(top=Side(style="thin", color=BLACK))

USD = '#,##0;(#,##0);"-"'
PCT = '0.0%;(0.0%);"-"'
MULT = '0.0"x";(0.0"x");"-"'
IDX = '0.0;(0.0);"-"'
YEAR = "0"

# Chart colours: fixed categorical order (validated palette), never cycled.
SERIES = ["257DE0", "F47230", "00B894", "F2A600", "EE7FAC", "008A17", "6A4CE2", "EC4647"]

TICKERS = list(COMPANIES)
N_YEARS = LAST_FY - FIRST_FY + 1
FIRST_ROW = 6                                # first data row on Raw_Data / Metrics
LAST_ROW = FIRST_ROW + len(TICKERS) * N_YEARS - 1


def _header(ws, row, labels, widths=None):
    for i, lab in enumerate(labels, start=1):
        c = ws.cell(row=row, column=i, value=lab)
        c.font, c.fill = F_HDR, FILL_HDR
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = 30
    if widths:
        for i, w in enumerate(widths, start=1):
            ws.column_dimensions[L(i)].width = w


def _title(ws, title, subtitle):
    ws["A1"] = title
    ws["A1"].font = F_TITLE
    ws["A2"] = subtitle
    ws["A2"].font = F_SUB
    ws.sheet_view.showGridLines = False


def _style_chart(ch, title, y_title=None, y_fmt=None):
    ch.title = title
    ch.title.overlay = False
    ch.roundedCorners = False
    ch.style = 2
    ch.height, ch.width = 8, 16
    if ch.legend is not None:
        ch.legend.overlay = False
        ch.legend.position = "b"
    if hasattr(ch, "x_axis"):
        ch.x_axis.delete = False
        ch.y_axis.delete = False
        ch.y_axis.majorGridlines.spPr = GraphicalProperties(ln=LineProperties(solidFill="E7E7E7"))
        if y_title:
            ch.y_axis.title = y_title
        if y_fmt:
            ch.y_axis.numFmt = NumFmt(formatCode=y_fmt, sourceLinked=False)
    return ch


# ---------------------------------------------------------------- sheets
RAW_COLS = [  # (header, panel field, width)
    ("Key", None, 11), ("Ticker", "ticker", 7), ("Company", "company", 20),
    ("Model", "model", 13), ("Fiscal Year", "fiscal_year", 7),
    ("Revenue ($mm)", "revenue", 11), ("Operating Income ($mm)", "operating_income", 11),
    ("Net Income ($mm)", "net_income", 11), ("D&A ($mm)", "d_and_a", 10),
    ("Operating Cash Flow ($mm)", "operating_cash_flow", 11), ("Capex ($mm)", "capex", 10),
    ("Total Assets ($mm)", "total_assets", 11), ("Shareholders' Equity ($mm)", "total_equity", 12),
    ("Cash & Equivalents ($mm)", "cash", 11), ("Short-term Investments ($mm)", "short_term_investments", 12),
    ("LT Debt, Noncurrent ($mm)", "debt_noncurrent", 11), ("LT Debt, Current ($mm)", "debt_current", 11),
    ("Source 10-K (latest filing reporting this year)", "source_url", 60),
]
R = {field: L(i) for i, (_, field, _) in enumerate(RAW_COLS, start=1) if field}


def raw_sheet(wb, panel, lineage):
    ws = wb.create_sheet("Raw_Data")
    _title(ws, "Raw Data — as reported in 10-K XBRL filings (USD millions)",
           "Blue = hardcoded input pulled from SEC EDGAR company-facts API by Python. "
           "Blank = not reported in a 10-K for that year (Frontier and Sun Country IPO'd in 2021). "
           "Tag used for every value is on the Sources tab.")
    _header(ws, 5, [h for h, _, _ in RAW_COLS], [w for _, _, w in RAW_COLS])

    rev_src = lineage[lineage.field == "revenue"].set_index(["ticker", "fiscal_year"])["source_url"]
    df = panel.sort_values(["ticker", "fiscal_year"], key=lambda s: s.map(TICKERS.index) if s.name == "ticker" else s)
    for r, (_, rec) in enumerate(df.iterrows(), start=FIRST_ROW):
        ws.cell(row=r, column=1, value=f'={R["ticker"]}{r}&"|"&{R["fiscal_year"]}{r}').font = F_CALC
        for c, (_, field, _) in enumerate(RAW_COLS[1:], start=2):
            if field == "source_url":
                url = rev_src.get((rec.ticker, rec.fiscal_year))
                cell = ws.cell(row=r, column=c, value=url)
                if url:
                    cell.hyperlink = url
                cell.font = Font(name=FONT, size=8, color=BLUE, underline="single")
                continue
            val = rec[field]
            cell = ws.cell(row=r, column=c, value=None if val != val else val)  # NaN -> blank
            cell.font = F_INPUT
            if field == "fiscal_year":
                cell.number_format = YEAR
            elif field not in ("ticker", "company", "model"):
                cell.number_format = USD
        if (r - FIRST_ROW) // N_YEARS % 2:
            for c in range(1, len(RAW_COLS) + 1):
                ws.cell(row=r, column=c).fill = FILL_BAND
    ws.freeze_panes = "F6"
    ws.auto_filter.ref = f"A5:{L(len(RAW_COLS))}{LAST_ROW}"
    ws.cell(row=LAST_ROW + 2, column=1, value=(
        "Source: SEC EDGAR XBRL company-facts API (data.sec.gov/api/xbrl/companyfacts). "
        "When several 10-Ks report the same year, the most recently filed value is used so restatements win."
    )).font = F_SUB
    ws["F5"].comment = Comment("Revenues if tagged, else RevenueFromContractWithCustomer (ex/incl. assessed tax).", "Model")
    ws["K5"].comment = Comment("PaymentsToAcquireProductiveAssets; else PP&E purchases; Alaska FY24-25 = flight "
                               "equipment + other PP&E + other productive assets (sums to its reported total).", "Model")
    ws["P5"].comment = Comment("Excludes operating lease liabilities. Includes finance leases where the company "
                               "tags them in the same line (AAL, LUV, JBLU).", "Model")
    return ws


MET_COLS = [  # (header, formula template using {r} and raw column letters, number format, width)
    ("Key", "=Raw_Data!A{r}", None, 11),
    ("Ticker", "=Raw_Data!B{r}", None, 7),
    ("Model", "=Raw_Data!D{r}", None, 13),
    ("Fiscal Year", "=Raw_Data!E{r}", YEAR, 7),
    ("Revenue ($mm)", "=Raw_Data!F{r}", USD, 10),
    ("Revenue Growth YoY", '=IF(AND(B{r}=B{p},N(E{p})<>0),E{r}/E{p}-1,"")', PCT, 9),
    ("Revenue Index (Base FY = 100)", '=IFERROR(E{r}/SUMIFS($E:$E,$B:$B,B{r},$D:$D,Comparison!$E$5)*100,"")', IDX, 10),
    ("Operating Income ($mm)", "=Raw_Data!G{r}", USD, 10),
    ("Operating Margin", '=IF(E{r}>0,H{r}/E{r},"")', PCT, 9),
    ("Net Income ($mm)", "=Raw_Data!H{r}", USD, 10),
    ("Net Margin", '=IF(E{r}>0,J{r}/E{r},"")', PCT, 9),
    ("EBITDA ($mm)", '=Raw_Data!G{r}+Raw_Data!I{r}', USD, 10),
    ("EBITDA Margin", '=IF(E{r}>0,L{r}/E{r},"")', PCT, 9),
    ("Operating Cash Flow ($mm)", "=Raw_Data!J{r}", USD, 10),
    ("Capex ($mm)", "=Raw_Data!K{r}", USD, 10),
    ("Free Cash Flow ($mm)", "=N{r}-O{r}", USD, 10),
    ("FCF Margin", '=IF(E{r}>0,P{r}/E{r},"")', PCT, 9),
    ("Total Debt ($mm)", '=IF(COUNT(Raw_Data!P{r}:Q{r})<2,"",Raw_Data!P{r}+Raw_Data!Q{r})', USD, 10),
    ("Cash + ST Inv. ($mm)", '=IF(COUNT(Raw_Data!N{r})=0,"",Raw_Data!N{r}+Raw_Data!O{r})', USD, 10),
    ("Net Debt ($mm)", '=IF(COUNT(R{r},S{r})<2,"",R{r}-S{r})', USD, 10),
    ("Shareholders' Equity ($mm)", "=Raw_Data!M{r}", USD, 11),
    ("Debt / Equity", '=IF(COUNT(R{r})=0,"",IF(U{r}<=0,"n.m.",R{r}/U{r}))', MULT, 8),
    ("Debt / Assets", '=IF(COUNT(R{r},Raw_Data!L{r})<2,"",R{r}/Raw_Data!L{r})', PCT, 8),
    ("Net Debt / EBITDA", '=IF(COUNT(T{r})=0,"",IF(L{r}<=0,"n.m.",T{r}/L{r}))', MULT, 9),
    ("Cash Conversion (OCF / EBITDA)", '=IF(L{r}<=0,"n.m.",N{r}/L{r})', PCT, 10),
    ("Capex / Revenue", '=IF(E{r}>0,O{r}/E{r},"")', PCT, 9),
]
M = {h: L(i) for i, (h, *_rest) in enumerate(MET_COLS, start=1)}


def metrics_sheet(wb):
    ws = wb.create_sheet("Metrics")
    _title(ws, "Metrics — every value is a live formula on Raw_Data",
           "Green = link to Raw_Data, black = calculation. 'n.m.' = not meaningful (negative equity or "
           "negative EBITDA). EBITDA = operating income + D&A. FCF = operating cash flow − capex.")
    _header(ws, 5, [h for h, *_ in MET_COLS], [w for *_, w in MET_COLS])
    for r in range(FIRST_ROW, LAST_ROW + 1):
        for c, (_, tmpl, fmt, _) in enumerate(MET_COLS, start=1):
            cell = ws.cell(row=r, column=c, value=tmpl.format(r=r, p=r - 1))
            plain_link = tmpl.startswith("=Raw_Data!") and "+" not in tmpl
            cell.font = F_LINK if plain_link else F_CALC
            if fmt:
                cell.number_format = fmt
                cell.alignment = Alignment(horizontal="right")
            if (r - FIRST_ROW) // N_YEARS % 2:
                cell.fill = FILL_BAND
    ws.freeze_panes = "E6"
    ws.auto_filter.ref = f"A5:{L(len(MET_COLS))}{LAST_ROW}"
    return ws


CMP_COLS = [  # (header, Metrics column header or special, number format, width)
    ("Ticker", None, None, 8), ("Company", None, None, 20), ("Model", None, None, 13),
    ("Revenue ($mm)", "Revenue ($mm)", USD, 11),
    ("Revenue Growth YoY", "Revenue Growth YoY", PCT, 9),
    ("Revenue CAGR (Base FY → Selected FY)", "CAGR", PCT, 11),
    ("Revenue vs Base FY (Index)", "Revenue Index (Base FY = 100)", IDX, 10),
    ("Operating Margin", "Operating Margin", PCT, 9),
    ("Net Margin", "Net Margin", PCT, 9),
    ("EBITDA Margin", "EBITDA Margin", PCT, 9),
    ("FCF Margin", "FCF Margin", PCT, 9),
    ("Net Debt / EBITDA", "Net Debt / EBITDA", MULT, 9),
    ("Debt / Equity", "Debt / Equity", MULT, 8),
    ("Debt / Assets", "Debt / Assets", PCT, 8),
    ("Op. Margin Rank (1 = best)", "RANK", "0", 9),
]
CMP_TOP = 9  # header row of the comparison table


def comparison_sheet(wb):
    ws = wb.create_sheet("Comparison", 1)
    _title(ws, "U.S. Airline Peer Comparison — 10-K Financials",
           "Change the yellow cell to compare any fiscal year from "
           f"FY{FIRST_FY} to FY{LAST_FY}. Every figure and chart on this tab updates.")
    ws["B4"], ws["E4"] = "Selected fiscal year", LAST_FY
    ws["B5"], ws["E5"] = "Base fiscal year (pre-COVID)", FIRST_FY
    for a in ("B4", "B5"):
        ws[a].font = F_BOLD
    for a in ("E4", "E5"):
        ws[a].font = Font(name=FONT, size=10, bold=True, color=BLUE)
        ws[a].fill = FILL_KEY
        ws[a].number_format = YEAR
        ws[a].alignment = Alignment(horizontal="center")
    ws["F4"] = f"← input ({FIRST_FY}–{LAST_FY})"
    ws["F5"] = "← input; anchors the revenue index and CAGR"
    ws["F4"].font = ws["F5"].font = F_SUB
    dv = DataValidation(type="whole", operator="between", formula1=str(FIRST_FY), formula2=str(LAST_FY),
                        showErrorMessage=True, error=f"Enter a year between {FIRST_FY} and {LAST_FY}.")
    ws.add_data_validation(dv)
    dv.add("E4")
    dv.add("E5")
    ws["B7"] = '="FY"&E4&" snapshot  ·  USD millions  ·  ranked within the 10-airline peer set"'
    ws["B7"].font = F_BOLD

    for i, (h, *_rest, w) in enumerate(CMP_COLS, start=1):
        c = ws.cell(row=CMP_TOP, column=i + 1, value=h)
        c.font, c.fill = F_HDR, FILL_HDR
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[L(i + 1)].width = w
    ws.column_dimensions["A"].width = 2
    ws.row_dimensions[CMP_TOP].height = 42

    first, last = CMP_TOP + 1, CMP_TOP + len(TICKERS)
    col = {h: L(i + 1) for i, (h, *_rest) in enumerate(CMP_COLS, start=1)}
    for r, t in enumerate(TICKERS, start=first):
        ws[f"B{r}"] = t
        ws[f"B{r}"].font = Font(name=FONT, size=9, bold=True, color=BLUE)
        ws[f"C{r}"] = COMPANIES[t][1]
        ws[f"D{r}"] = COMPANIES[t][2]
        ws[f"C{r}"].font = ws[f"D{r}"].font = F_INPUT
        key = f'$B{r}&"|"&$E$4'
        for h, src, fmt, _ in CMP_COLS[3:]:
            c = col[h]
            if src == "CAGR":
                f = (f'=IFERROR((SUMIFS(Metrics!$E:$E,Metrics!$B:$B,$B{r},Metrics!$D:$D,$E$4)/'
                     f'SUMIFS(Metrics!$E:$E,Metrics!$B:$B,$B{r},Metrics!$D:$D,$E$5))^(1/($E$4-$E$5))-1,"")')
            elif src == "RANK":
                f = f'=IFERROR(RANK({col["Operating Margin"]}{r},{col["Operating Margin"]}${first}:{col["Operating Margin"]}${last},0),"")'
            else:
                f = (f'=IFERROR(INDEX(Metrics!${M[src]}:${M[src]},MATCH({key},Metrics!$A:$A,0)),"n/a")')
            cell = ws[f"{c}{r}"]
            cell.value = f
            cell.font = F_LINK if src not in ("CAGR", "RANK") else F_CALC
            cell.number_format = fmt
            cell.alignment = Alignment(horizontal="right")

    # Peer statistics (MEDIAN/AVERAGE skip "n.m." text automatically)
    for i, label in enumerate(["Peer median", "Peer average"]):
        r = last + 1 + i
        ws[f"B{r}"] = label
        ws[f"B{r}"].font = F_BOLD
        for h, src, fmt, _ in CMP_COLS[3:-1]:
            c = col[h]
            fn = "MEDIAN" if i == 0 else "AVERAGE"
            ws[f"{c}{r}"] = f"=IFERROR({fn}({c}{first}:{c}{last}),\"\")"
            ws[f"{c}{r}"].number_format = fmt
            ws[f"{c}{r}"].font = Font(name=FONT, size=9, bold=True)
        for cc in range(2, len(CMP_COLS) + 2):
            ws.cell(row=r, column=cc).border = B_TOP if i == 0 else Border()

    # Heat-map the margin columns (red = weak, green = strong) within each column.
    for h in ("Operating Margin", "Net Margin", "EBITDA Margin", "FCF Margin", "Revenue CAGR (Base FY → Selected FY)"):
        rng = f"{col[h]}{first}:{col[h]}{last}"
        ws.conditional_formatting.add(rng, ColorScaleRule(
            start_type="min", start_color="F8CBAD", mid_type="percentile", mid_value=50,
            mid_color="FFFFFF", end_type="max", end_color="A9D08E"))
    rng = f"{col['Net Debt / EBITDA']}{first}:{col['Net Debt / EBITDA']}{last}"
    ws.conditional_formatting.add(rng, ColorScaleRule(
        start_type="min", start_color="A9D08E", mid_type="percentile", mid_value=50,
        mid_color="FFFFFF", end_type="max", end_color="F8CBAD"))

    note = last + 4
    notes = [
        "Notes",
        "n.m. = not meaningful: Debt/Equity with negative shareholders' equity (AAL), Net Debt/EBITDA with negative EBITDA (ULCC FY25).",
        "Blank or n/a = not available: Frontier (ULCC) and Sun Country (SNCY) were private before 2021, so FY2019 balance sheets were never filed in a 10-K.",
        "Debt excludes operating lease liabilities, so asset-light lessors (ULCC, SNCY) look less levered than an EV-based view would show.",
        "Alaska FY2025 includes a full year of Hawaiian Airlines (acquired Sept 2024), which inflates its YoY growth.",
        "Charts treat n.m./n/a as zero; read the table for those carriers.",
    ]
    for i, n in enumerate(notes):
        ws[f"B{note + i}"] = n
        ws[f"B{note + i}"].font = F_BOLD if i == 0 else F_SUB

    # Dynamic charts driven by the snapshot table
    cats = Reference(ws, min_col=2, min_row=first, max_row=last)
    anchor_row = note + len(notes) + 1
    specs = [
        ("Operating Margin", "Operating margin by carrier (selected FY)", "0%", "B"),
        ("FCF Margin", "Free cash flow margin (selected FY)", "0%", "J"),
        ("Net Debt / EBITDA", "Net debt / EBITDA (selected FY; lower = stronger)", '0.0"x"', "B"),
        ("Revenue vs Base FY (Index)", "Revenue vs base FY (base = 100)", "0", "J"),
    ]
    for i, (h, title, fmt, anchor_col) in enumerate(specs):
        ch = BarChart()
        ch.type = "col"
        ci = list(col).index(h) + 2
        ch.add_data(Reference(ws, min_col=ci, min_row=CMP_TOP, max_row=last), titles_from_data=True)
        ch.set_categories(cats)
        ch.legend = None
        ch.gapWidth = 60
        s = ch.series[0]
        s.graphicalProperties.solidFill = SERIES[0]
        s.graphicalProperties.line.noFill = True
        s.invertIfNegative = False
        s.dLbls = DataLabelList()
        s.dLbls.showVal = True
        s.dLbls.numFmt = fmt if fmt != "0%" else "0.0%"
        for attr in ("showSerName", "showCatName", "showLegendKey", "showPercent"):
            setattr(s.dLbls, attr, False)
        _style_chart(ch, title, y_fmt=fmt)
        ch.x_axis.tickLblPos = "low"  # keep carrier names clear of negative bars
        ws.add_chart(ch, f"{anchor_col}{anchor_row + (i // 2) * 17}")
    ws.freeze_panes = f"A{CMP_TOP + 1}"
    return ws


def trends_sheet(wb):
    ws = wb.create_sheet("Trends")
    _title(ws, f"Trends FY{FIRST_FY}–FY{LAST_FY} — pulled from Metrics by INDEX/MATCH",
           "Each grid is company × year. Charts split the peer set into two groups so each line keeps a distinct colour.")
    ws.column_dimensions["A"].width = 2
    ws.column_dimensions["B"].width = 22
    for i in range(N_YEARS):
        ws.column_dimensions[L(3 + i)].width = 9

    blocks = [
        ("Revenue Index (Base FY = 100)", "Revenue index (FY2019 = 100)", IDX),
        ("Operating Margin", "Operating margin", PCT),
        ("FCF Margin", "Free cash flow margin", PCT),
        ("Net Debt / EBITDA", "Net debt / EBITDA", MULT),
        ("Debt / Assets", "Debt / assets", PCT),
    ]
    row = 4
    tops = {}
    for src, label, fmt in blocks:
        ws.cell(row=row, column=2, value=label).font = F_BOLD
        hdr = row + 1
        ws.cell(row=hdr, column=2, value="Carrier")
        for i in range(N_YEARS):
            ws.cell(row=hdr, column=3 + i, value=FIRST_FY + i).number_format = YEAR
        for c in range(2, 3 + N_YEARS):
            cell = ws.cell(row=hdr, column=c)
            cell.font, cell.fill = F_HDR, FILL_HDR
            cell.alignment = Alignment(horizontal="center")
        for j, t in enumerate(TICKERS):
            r = hdr + 1 + j
            ws.cell(row=r, column=2, value=f"{t} – {COMPANIES[t][1]}").font = F_INPUT
            for i in range(N_YEARS):
                yc = L(3 + i)
                f = (f'=IFERROR(INDEX(Metrics!${M[src]}:${M[src]},'
                     f'MATCH("{t}|"&{yc}${hdr},Metrics!$A:$A,0)),"n/a")')
                cell = ws.cell(row=r, column=3 + i, value=f)
                cell.font, cell.number_format = F_LINK, fmt
                cell.alignment = Alignment(horizontal="right")
        tops[src] = hdr
        row = hdr + len(TICKERS) + 3

    groups = [("Large carriers", TICKERS[:4]), ("Mid-size, ULCC & regional", TICKERS[4:])]
    chart_specs = [("Revenue Index (Base FY = 100)", "Revenue recovery vs FY2019 (=100)", "0"),
                   ("Operating Margin", "Operating margin", "0%")]
    anchor_col = L(3 + N_YEARS + 1)
    for k, (src, title, fmt) in enumerate(chart_specs):
        hdr = tops[src]
        for g, (gname, members) in enumerate(groups):
            ch = LineChart()
            for idx, t in enumerate(members):
                r = hdr + 1 + TICKERS.index(t)
                ch.add_data(Reference(ws, min_col=2, max_col=2 + N_YEARS, min_row=r), from_rows=True, titles_from_data=True)
                s = ch.series[-1]
                s.graphicalProperties.line.solidFill = SERIES[idx]
                s.graphicalProperties.line.width = 22000  # ~1.75pt
                s.marker.symbol = "circle"
                s.marker.size = 5
                s.marker.graphicalProperties.solidFill = SERIES[idx]
                s.marker.graphicalProperties.line.solidFill = SERIES[idx]
                s.smooth = False
            ch.set_categories(Reference(ws, min_col=3, max_col=2 + N_YEARS, min_row=hdr))
            _style_chart(ch, f"{title} — {gname}", y_fmt=fmt)
            ch.x_axis.tickLblPos = "low"
            ws.add_chart(ch, f"{anchor_col}{4 + (k * 2 + g) * 17}")
    return ws


def sources_sheet(wb, lineage):
    ws = wb.create_sheet("Sources")
    _title(ws, "Data lineage — the exact XBRL tag and filing behind every input",
           "One row per company × year × field. Click a link to open the 10-K filing index on SEC EDGAR.")
    cols = [("Ticker", 8), ("Fiscal Year", 8), ("Field", 22), ("XBRL Tag (us-gaap)", 58),
            ("Value ($mm)", 11), ("Accession #", 22), ("Filed", 11), ("Filing link", 70)]
    _header(ws, 4, [c for c, _ in cols], [w for _, w in cols])
    lin = lineage.sort_values(["ticker", "fiscal_year", "field"],
                              key=lambda s: s.map(TICKERS.index) if s.name == "ticker" else s)
    for r, rec in enumerate(lin.itertuples(index=False), start=5):
        vals = [rec.ticker, rec.fiscal_year, rec.field, rec.xbrl_tag, rec.value_usd_mm,
                rec.accession, rec.filed, rec.source_url]
        for c, v in enumerate(vals, start=1):
            cell = ws.cell(row=r, column=c, value=v)
            cell.font = F_INPUT
        ws.cell(row=r, column=2).number_format = YEAR
        ws.cell(row=r, column=5).number_format = USD
        ws.cell(row=r, column=8).hyperlink = rec.source_url
        ws.cell(row=r, column=8).font = Font(name=FONT, size=8, color=BLUE, underline="single")
    ws.freeze_panes = "A5"
    ws.auto_filter.ref = f"A4:H{4 + len(lin)}"
    return ws


def text_sheet(wb, name, title, paragraphs, index=None):
    ws = wb.create_sheet(name, index) if index is not None else wb.create_sheet(name)
    _title(ws, title, "")
    ws.column_dimensions["A"].width = 2
    ws.column_dimensions["B"].width = 120
    r = 3
    for p in paragraphs:
        cell = ws.cell(row=r, column=2, value=p.lstrip("#").strip() if p.startswith("#") else p)
        if p.startswith("#"):
            cell.font = Font(name=FONT, size=11, bold=True, color=NAVY)
        else:
            cell.font = F_BODY
            cell.alignment = Alignment(wrap_text=True, vertical="top")
            if len(p) > 120:
                ws.row_dimensions[r].height = 14 * (len(p) // 110 + 1)
        r += 1
    return ws


COVER = [
    "# Purpose",
    f"Side-by-side comparison of ten U.S. airlines on growth, profitability, leverage and cash generation, "
    f"FY{FIRST_FY}–FY{LAST_FY}, built entirely from 10-K data filed with the SEC.",
    "",
    "# How the workbook is organised",
    "Comparison — one-page peer snapshot. Change the yellow fiscal-year cell and the table, rankings, heat-map and charts all update.",
    "Trends — company × year grids and line charts for revenue recovery, margins, cash flow and leverage.",
    "Metrics — every ratio, one row per company-year, as live Excel formulas on Raw_Data.",
    "Raw_Data — the reported figures (USD millions) pulled from SEC EDGAR by the Python pipeline.",
    "Sources — the exact XBRL tag, accession number and filing link behind every input.",
    "Takeaway — the analyst write-up.",
    "",
    "# Colour legend",
    "Blue text = hardcoded input from a filing · Black text = calculation · Green text = link to another tab · Yellow fill = input you can change.",
    "",
    "# Definitions",
    "EBITDA = operating income + depreciation & amortization (as reported, no adjustments for special items).",
    "Free cash flow = cash from operations − capital expenditures (incl. aircraft purchases and pre-delivery deposits).",
    "Total debt = long-term debt incl. current maturities (and finance leases where tagged together); excludes operating leases.",
    "Net debt = total debt − cash & equivalents − short-term investments.",
    "",
    "# Caveats",
    "Figures are GAAP as reported, so one-off items (special charges, union contract ratification bonuses, impairments) are not stripped out.",
    "XBRL tagging varies by filer; the Sources tab shows which tag was used for each value so any choice can be checked against the 10-K.",
    "Spirit Airlines is excluded: it filed for Chapter 11 twice (2024, 2025) and is not a comparable going concern. Hawaiian is included within Alaska from Sept 2024.",
]


def build_workbook(panel, lineage, takeaway_paragraphs, path):
    wb = Workbook()
    wb.remove(wb.active)
    raw_sheet(wb, panel, lineage)
    metrics_sheet(wb)
    comparison_sheet(wb)
    trends_sheet(wb)
    text_sheet(wb, "Takeaway", "Analyst takeaway", takeaway_paragraphs)
    sources_sheet(wb, lineage)
    text_sheet(wb, "Cover", "U.S. Airline 10-K Financial Comparison", COVER, index=0)
    order = ["Cover", "Comparison", "Takeaway", "Trends", "Metrics", "Raw_Data", "Sources"]
    wb._sheets = [wb[n] for n in order]
    wb.active = 1
    for ws in wb.worksheets:
        ws.sheet_view.tabSelected = ws.title == "Comparison"
    wb.save(path)
