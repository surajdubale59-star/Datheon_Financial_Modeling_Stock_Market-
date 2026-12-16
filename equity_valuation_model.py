#!/usr/bin/env python3
"""
Automated Equity Valuation & Financial Statement Teardown (DCF + WACC + Multiples)
---------------------------------------------------------------------------------
Builds an Excel workbook (live formulas) for Apple, Microsoft and Reliance Industries:
  Summary | AAPL | MSFT | RELIANCE | Multiples | Notes

Usage
  python equity_valuation_model.py                     # uses the built-in FY2022-FY2026 dataset
  python equity_valuation_model.py --source yfinance   # pulls statements live via yfinance (needs internet)
  python equity_valuation_model.py --out my_model.xlsx

Everything in the workbook after the raw inputs (KPIs, WACC, FCFF, DCF, sensitivity,
multiples) is an Excel formula, so changing a blue/yellow cell re-computes the model.
"""
import argparse
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter as L
from openpyxl.formatting.rule import CellIsRule
from openpyxl.chart import BarChart, Reference

# ----------------------------------------------------------------------------
# 1. BUILT-IN DATASET  (see 'Notes' sheet for sources and which cells are estimates)
# ----------------------------------------------------------------------------
YEARS = ["FY2022", "FY2023", "FY2024", "FY2025", "FY2026"]
N = None  # marker for "not available"

COMPANIES = {
    "AAPL": dict(
        name="Apple Inc.", sheet="AAPL", yf="AAPL", currency="USD", unit="USD millions",
        share_unit="millions", fy_end="late September", scale=1e6, share_scale=1e6,
        ebitda_input=False, years=YEARS,
        data=dict(
            revenue=[394328, 383285, 391035, 416161, 478834],
            ebit=[119437, 114301, 123216, 133050, 158063],
            da=[11104, 11519, 11445, 11698, 13423],
            pbt=[119103, 113736, 123485, 132729, 159237],
            tax=[19300, 16741, 29749, 20719, 27062],
            ni=[99803, 96995, 93736, 112010, 132175],
            debt=[120069, 111088, 106629, 98657, 80111],
            cash=[169109, 162099, 156650, 132420, 136935],
            equity=[50672, 62146, 56950, 73733, 112093],
            cfo=[122151, 110543, 118254, 111482, 145097],
            capex=[10708, 10959, 9447, 12715, 9041],
        ),
        est=set(),
        notes=dict(
            revenue="Total net sales. FY2025-26: Apple Q4 FY26 release (2 Nov 2026).",
            ebit="GAAP operating income.",
            tax="FY2024 includes a one-off ~$10bn EU State Aid charge (hence the high effective tax rate).",
            debt="Commercial paper + current term debt + non-current term debt.",
            cash="Cash + current + non-current marketable securities.",
            capex="Payments for acquisition of property, plant and equipment.",
        ),
        price=350.46, shares=14532.259, rf=0.0425, erp=0.045, beta=1.10, kd=0.045, tax_rate=0.17,
        g=0.03, g5=0.04, da5=0.027, capex5=0.027, nwc=0.0, nci=0,
        mkt_note=dict(
            price="AAPL close/last ~8 Dec 2026 (Robinhood quote). Update to live price.",
            shares="Shares outstanding at 26 Sep 2026 (14,532,259 thousand).",
            rf="ASSUMPTION: US 10-yr Treasury ~4.25%. Update to current yield.",
            erp="ASSUMPTION: US equity risk premium 4.5%.",
            beta="ASSUMPTION: ~1.10 (check Yahoo/yfinance 5-yr monthly beta).",
            kd="ASSUMPTION: pre-tax cost of debt on Apple term debt.",
            tax_rate="Normalised tax rate (FY26 effective rate ~17%).",
            g="ASSUMPTION: long-run nominal growth (<= risk-free rate).",
            g5="ASSUMPTION: revenue growth fades from historical CAGR to this by Year 5.",
            da5="ASSUMPTION: D&A % revenue by Year 5 (FY26 actual 2.8%).",
            capex5="ASSUMPTION: Capex % revenue by Year 5 (FY26 actual 1.9%).",
            nwc="ASSUMPTION: investment in NWC as % of change in revenue.",
            nci="Apple has no material non-controlling interest.",
        ),
    ),
    "MSFT": dict(
        name="Microsoft Corporation", sheet="MSFT", yf="MSFT", currency="USD", unit="USD millions",
        share_unit="millions", fy_end="30 June", scale=1e6, share_scale=1e6,
        ebitda_input=False, years=YEARS,
        data=dict(
            revenue=[198270, 211915, 245122, 281724, 331800],
            ebit=[83383, 88523, 109433, 128528, 155200],
            da=[14460, 13861, 22287, 34153, 50000],
            pbt=[83716, 89311, 107787, 123627, 166000],
            tax=[10978, 16950, 19651, 21795, 32251],
            ni=[72738, 72361, 88136, 101832, 133749],
            debt=[49781, 47237, 44937, 43151, 40262],
            cash=[104749, 111262, 75531, 94565, 78272],
            equity=[166542, 206223, 268477, 343479, 414367],
            cfo=[89035, 87582, 118548, 136162, 182900],
            capex=[23886, 28107, 44477, 64551, 115950],
        ),
        est={("da", 4), ("pbt", 4), ("tax", 4), ("debt", 4), ("cash", 4), ("equity", 4), ("revenue", 4)},
        notes=dict(
            revenue="FY2026 revenue $331.8bn (rounded to $0.1bn in press release).",
            ebit="GAAP operating income.",
            da="FY2026 D&A is an ESTIMATE (not retrieved) - replace from the FY26 10-K cash-flow statement.",
            pbt="FY2026 pre-tax income and tax are DERIVED: net income $133,749m + estimated tax; 9-month tax was $23,904m.",
            debt="Current + long-term debt (excl. leases). FY2026 = balance at 31 Mar 2026 (latest retrieved).",
            cash="Cash + short-term investments. FY2026 = balance at 31 Mar 2026 (latest retrieved).",
            equity="FY2026 = balance at 31 Mar 2026 (latest retrieved).",
            capex="Additions to property & equipment. FY2026 ~$115.95bn; FY2027 guided to ~$175bn.",
        ),
        price=467.05, shares=7429, rf=0.0425, erp=0.045, beta=1.06, kd=0.04, tax_rate=0.19,
        g=0.03, g5=0.09, da5=0.14, capex5=0.20, nwc=0.0, nci=0,
        mkt_note=dict(
            price="MSFT intraday ~8 Dec 2026 (Yahoo Finance). Update to live price.",
            shares="Shares outstanding ~7,429m (31 Mar 2026 10-Q).",
            rf="ASSUMPTION: US 10-yr Treasury ~4.25%. Update to current yield.",
            erp="ASSUMPTION: US equity risk premium 4.5%.",
            beta="Beta ~1.06 per M1/Yahoo style data; verify.",
            kd="ASSUMPTION: pre-tax cost of debt (AAA-rated).",
            tax_rate="Normalised tax rate (9M FY26 effective ~20%).",
            g="ASSUMPTION: long-run nominal growth.",
            g5="ASSUMPTION: Year-5 revenue growth after fade from 4-yr CAGR.",
            da5="ASSUMPTION: D&A % revenue Year 5 (FY26 est. ~15%).",
            capex5="ASSUMPTION: Capex % revenue Year 5 (FY26 actual ~35% - AI build-out; assumed to normalise).",
            nwc="ASSUMPTION: NWC investment % of change in revenue.",
            nci="No material non-controlling interest.",
        ),
    ),
    "RELIANCE": dict(
        name="Reliance Industries Ltd", sheet="RELIANCE", yf="RELIANCE.NS", currency="INR", unit="INR crore",
        share_unit="crore", fy_end="31 March", scale=1e7, share_scale=1e7,
        ebitda_input=True, years=YEARS,
        data=dict(
            revenue=[792756, 974864, 1000122, 1071174, 1175919],
            ebitda=[128523, 154338, 178290, 183422, 207911],
            da=[29797, 40303, 50832, 53136, 57688],
            pbt=[84142, 94464, 104340, 106017, 123162],
            tax=[16297, 20376, 25707, 25230, 27552],
            ni=[60705, 66702, 69621, 69648, 80775],
            debt=[N, N, 324622, 347530, 374421],
            cash=[N, N, 208341, 230447, 249704],
            equity=[645127, 668880, 742922, 795069, 867828],
            cfo=[110654, 115032, 158788, 178703, 192113],
            capex=[100145, 140988, 152883, 139967, 122916],
        ),
        est={("cash", 4)},
        notes=dict(
            revenue="Consolidated gross revenue (value of sales & services, incl. excise) - FY26 INR 11,75,919 cr.",
            ebitda="Reported consolidated EBITDA. FY2026 includes INR 8,924 cr one-off gain on sale of listed investments.",
            tax="Current + deferred tax expense.",
            ni="Net profit attributable to owners (after non-controlling interest). FY26 = 95,754 less NCI 14,979.",
            debt="Gross debt as reported by RIL. FY2022-23 not retrieved (shown n/a).",
            cash="Cash & equivalents incl. liquid investments. FY2026 = gross debt less reported net debt (INR 1,24,717 cr).",
            equity="Net worth attributable to owners.",
            cfo="Operating cash flow (consolidated cash-flow statement).",
            capex="Payments for property, plant & equipment per cash-flow statement.",
        ),
        price=1330.0, shares=1353.2, rf=0.066, erp=0.06, beta=0.95, kd=0.08, tax_rate=0.24,
        g=0.05, g5=0.08, da5=0.05, capex5=0.08, nwc=0.03, nci=225000,
        mkt_note=dict(
            price="RELIANCE (NSE) ~8 Dec 2026, day range INR 1,321-1,341. Update to live price.",
            shares="13,532 mm shares = 1,353.2 crore (share capital INR 13,532 cr at face value INR 10).",
            rf="ASSUMPTION: India 10-yr G-Sec ~6.6%. Update to current yield.",
            erp="ASSUMPTION: India equity risk premium 6.0%.",
            beta="ASSUMPTION: ~0.95; verify.",
            kd="ASSUMPTION: pre-tax cost of INR debt.",
            tax_rate="Normalised tax rate (FY26 effective ~22%; statutory 25.2%).",
            g="ASSUMPTION: long-run nominal INR growth.",
            g5="ASSUMPTION: Year-5 revenue growth after fade from 4-yr CAGR.",
            da5="ASSUMPTION: D&A % revenue Year 5 (FY26 actual 4.9%).",
            capex5="ASSUMPTION: Capex % revenue Year 5 (FY26 actual 10.5%; heavy 5G/new-energy build-out assumed to ease).",
            nwc="ASSUMPTION: NWC investment % of change in revenue.",
            nci="ESTIMATE: book value of non-controlling interests (Jio Platforms, Retail minorities) ~INR 2.25 lakh cr. Verify from the balance sheet.",
        ),
    ),
}

# ----------------------------------------------------------------------------
# 2. OPTIONAL: LIVE DATA FROM yfinance (replaces the statement rows, price, shares, beta)
# ----------------------------------------------------------------------------
def fetch_yfinance(key, c):
    import yfinance as yf  # pip install yfinance
    t = yf.Ticker(c["yf"])
    inc, bs, cf = t.financials, t.balance_sheet, t.cashflow

    def row(df, names, scale, absval=False):
        for nm in names:
            if nm in df.index:
                s = df.loc[nm].sort_index()  # ascending dates
                vals = [None if v != v else float(v) / scale for v in s.values]
                return [abs(v) if (absval and v is not None) else v for v in vals], list(s.index)
        return None, None

    sc = c["scale"]
    rev, dates = row(inc, ["Total Revenue", "Operating Revenue"], sc)
    n = len(rev)
    def pad(v):
        return v if v is not None else [None] * n
    def align(v):  # align on the same trailing n periods
        return None if v is None else v[-n:]
    ebit, _ = row(inc, ["Operating Income", "EBIT"], sc)
    da, _ = row(cf, ["Depreciation And Amortization", "Depreciation Amortization Depletion"], sc)
    pbt, _ = row(inc, ["Pretax Income"], sc)
    tax, _ = row(inc, ["Tax Provision"], sc)
    ni, _ = row(inc, ["Net Income Common Stockholders", "Net Income"], sc)
    debt, _ = row(bs, ["Total Debt"], sc)
    cash, _ = row(bs, ["Cash Cash Equivalents And Short Term Investments"], sc)
    eq, _ = row(bs, ["Stockholders Equity", "Common Stock Equity"], sc)
    cfo, _ = row(cf, ["Operating Cash Flow"], sc)
    capex, _ = row(cf, ["Capital Expenditure"], sc, absval=True)
    c = dict(c)
    c["years"] = [f"FY{d.year}" for d in dates]
    c["ebitda_input"] = False
    c["est"] = set()
    c["data"] = dict(revenue=rev, ebit=pad(align(ebit)), da=pad(align(da)), pbt=pad(align(pbt)),
                     tax=pad(align(tax)), ni=pad(align(ni)), debt=pad(align(debt)), cash=pad(align(cash)),
                     equity=pad(align(eq)), cfo=pad(align(cfo)), capex=pad(align(capex)))
    info = t.info or {}
    try:
        c["price"] = float(t.fast_info["last_price"])
    except Exception:
        pass
    if info.get("sharesOutstanding"):
        c["shares"] = info["sharesOutstanding"] / c["share_scale"]
    if info.get("beta"):
        c["beta"] = float(info["beta"])
    return c

# ----------------------------------------------------------------------------
# 3. STYLES
# ----------------------------------------------------------------------------
FN = "Arial"
BLUE, GREEN, BLACK, WHITE, GREY = "0000FF", "008000", "000000", "FFFFFF", "7F7F7F"
FILL_HDR = PatternFill("solid", fgColor="1F3864")
FILL_SEC = PatternFill("solid", fgColor="D9E1F2")
FILL_KEY = PatternFill("solid", fgColor="FFFF00")
FILL_EST = PatternFill("solid", fgColor="FCE4D6")
FILL_GOOD = PatternFill("solid", bgColor="C6EFCE", fgColor="C6EFCE")
FILL_BAD = PatternFill("solid", bgColor="FFC7CE", fgColor="FFC7CE")
NUM = '#,##0;(#,##0);"-"'
PCT = '0.0%;(0.0%);"-"'
MULT = '0.0"x"'
PS = '#,##0.00;(#,##0.00);"-"'
NOTE_COL = 9  # column I


def font(color=BLACK, bold=False, italic=False, size=10):
    return Font(name=FN, size=size, bold=bold, italic=italic, color=color)


def setc(ws, ref, value, fmt=None, color=BLACK, bold=False, fill=None, italic=False, align=None):
    cell = ws[ref]
    cell.value = value
    cell.font = font(color, bold, italic)
    if fmt:
        cell.number_format = fmt
    if fill:
        cell.fill = fill
    if align:
        cell.alignment = Alignment(horizontal=align)
    return cell


def section(ws, row, text, last_col=7):
    for col in range(1, last_col + 1):
        ws.cell(row=row, column=col).fill = FILL_SEC
    setc(ws, f"A{row}", text, bold=True, fill=FILL_SEC)


def header_row(ws, row, labels, first_col=2):
    ws.cell(row=row, column=1).fill = FILL_HDR
    for i, lab in enumerate(labels):
        cell = ws.cell(row=row, column=first_col + i, value=lab)
        cell.font = font(WHITE, True)
        cell.fill = FILL_HDR
        cell.alignment = Alignment(horizontal="center")


# ----------------------------------------------------------------------------
# 4. COMPANY SHEET
# ----------------------------------------------------------------------------
def build_company_sheet(wb, key, c):
    ws = wb.create_sheet(c["sheet"])
    n = len(c["years"])
    hc = [L(2 + i) for i in range(n)]
    first, last = hc[0], hc[-1]
    d = c["data"]
    est = c["est"]
    cur = c["currency"]

    ws.column_dimensions["A"].width = 46
    for col in range(2, 8):
        ws.column_dimensions[L(col)].width = 14
    ws.column_dimensions["H"].width = 3
    ws.column_dimensions[L(NOTE_COL)].width = 90

    setc(ws, "A1", f"{c['name']} ({key}) - Financial Statement Teardown & DCF Valuation", bold=True)
    ws["A1"].font = font(BLACK, True, size=13)
    setc(ws, "A2", f"Amounts in {c['unit']} (per-share values in {cur}); fiscal year ends {c['fy_end']}.", italic=True)
    setc(ws, "A3", "Colour code: blue = hard-coded input | black = formula | yellow fill = key assumption you can change | "
                   "orange fill = estimate / derived / latest-available (verify)", italic=True, color=GREY)

    # ---------- historical statements ----------
    header_row(ws, 5, c["years"])
    setc(ws, "A5", f"Fiscal year ending {c['fy_end']}", color=WHITE, bold=True, fill=FILL_HDR)
    setc(ws, f"{L(NOTE_COL)}5", "Notes / source", bold=True)

    def put_inputs(row, label, keyname, fmt=NUM):
        setc(ws, f"A{row}", label)
        vals = d[keyname]
        for i, col in enumerate(hc):
            v = vals[i]
            if v is None:
                setc(ws, f"{col}{row}", "n/a", color=GREY, align="right")
            else:
                setc(ws, f"{col}{row}", v, fmt, BLUE, fill=FILL_EST if (keyname, i) in est else None)
        if keyname in c["notes"]:
            setc(ws, f"{L(NOTE_COL)}{row}", c["notes"][keyname], italic=True, color=GREY)

    def put_formulas(row, label, fn, fmt=NUM, bold=False, start=0):
        setc(ws, f"A{row}", label, bold=bold)
        for i, col in enumerate(hc):
            if i < start:
                continue
            prev = hc[i - 1] if i > 0 else None
            setc(ws, f"{col}{row}", fn(col, prev), fmt, BLACK, bold=bold)

    section(ws, 6, "INCOME STATEMENT")
    put_inputs(7, "Revenue", "revenue")
    if c["ebitda_input"]:
        put_formulas(8, "EBIT (EBITDA - D&A)", lambda col, p: f"={col}10-{col}9")
        put_inputs(9, "Depreciation & amortisation", "da")
        put_inputs(10, "EBITDA", "ebitda")
    else:
        put_inputs(8, "EBIT (operating income)", "ebit")
        put_inputs(9, "Depreciation & amortisation", "da")
        put_formulas(10, "EBITDA (EBIT + D&A)", lambda col, p: f"={col}8+{col}9")
    put_inputs(11, "Pre-tax income", "pbt")
    put_inputs(12, "Income tax expense", "tax")
    put_inputs(13, "Net income attributable to shareholders", "ni")

    section(ws, 14, "BALANCE SHEET (selected items)")
    put_inputs(15, "Total debt", "debt")
    put_inputs(16, "Cash & investments", "cash")
    put_inputs(17, "Shareholders' equity", "equity")
    put_formulas(18, "Net debt / (net cash)",
                 lambda col, p: f'=IF(AND(ISNUMBER({col}15),ISNUMBER({col}16)),{col}15-{col}16,"n/a")')

    section(ws, 19, "CASH FLOW STATEMENT (selected items)")
    put_inputs(20, "Cash flow from operations (CFO)", "cfo")
    put_inputs(21, "Capital expenditure", "capex")
    put_formulas(22, "Free cash flow (CFO - capex)", lambda col, p: f"={col}20-{col}21", bold=True)

    section(ws, 23, "KEY PERFORMANCE INDICATORS")
    put_formulas(24, "Revenue growth", lambda col, p: f"={col}7/{p}7-1", PCT, start=1)
    put_formulas(25, "EBITDA margin", lambda col, p: f"={col}10/{col}7", PCT)
    put_formulas(26, "EBIT margin", lambda col, p: f"={col}8/{col}7", PCT)
    put_formulas(27, "Net profit margin", lambda col, p: f"={col}13/{col}7", PCT)
    put_formulas(28, "Effective tax rate", lambda col, p: f"={col}12/{col}11", PCT)
    put_formulas(29, "Return on equity (net income / year-end equity)", lambda col, p: f"={col}13/{col}17", PCT)
    put_formulas(30, "Debt-to-equity (x)", lambda col, p: f'=IF(ISNUMBER({col}15),{col}15/{col}17,"n/a")', MULT)
    put_formulas(31, "Net debt / EBITDA (x)", lambda col, p: f'=IF(ISNUMBER({col}18),{col}18/{col}10,"n/a")', MULT)
    put_formulas(32, "FCF margin", lambda col, p: f"={col}22/{col}7", PCT)
    put_formulas(33, "FCF conversion (FCF / net income)", lambda col, p: f"={col}22/{col}13", PCT)
    put_formulas(34, "Capex % of revenue", lambda col, p: f"={col}21/{col}7", PCT)
    put_formulas(35, "D&A % of revenue", lambda col, p: f"={col}9/{col}7", PCT)
    setc(ws, "A36", f"Revenue CAGR ({c['years'][0]} to {c['years'][-1]})", bold=True)
    setc(ws, "B36", f"=({last}7/{first}7)^(1/{n - 1})-1", PCT, bold=True)
    for r in range(25, 36):  # align n/a text
        for col in hc:
            ws[f"{col}{r}"].alignment = Alignment(horizontal="right")

    # ---------- market data & WACC ----------
    section(ws, 38, "MARKET DATA & WACC (CAPM)")
    mk = c["mkt_note"]

    def put_assump(row, label, val, fmt, notekey=None, formula=False, key_assump=True):
        setc(ws, f"A{row}", label)
        cell = setc(ws, f"B{row}", val, fmt, BLACK if formula else BLUE,
                    fill=FILL_KEY if (key_assump and not formula) else None)
        if notekey and notekey in mk:
            setc(ws, f"{L(NOTE_COL)}{row}", mk[notekey], italic=True, color=GREY)
        return cell

    put_assump(39, f"Current share price ({cur})", c["price"], PS, "price")
    put_assump(40, f"Shares outstanding ({c['share_unit']})", c["shares"], '#,##0.0', "shares")
    put_assump(41, "Risk-free rate", c["rf"], '0.00%', "rf")
    put_assump(42, "Equity risk premium", c["erp"], '0.00%', "erp")
    put_assump(43, "Equity beta", c["beta"], '0.00', "beta")
    put_assump(44, "Pre-tax cost of debt", c["kd"], '0.00%', "kd")
    put_assump(45, "Tax rate (debt shield and NOPAT)", c["tax_rate"], '0.0%', "tax_rate")
    put_assump(46, "Cost of equity = Rf + Beta x ERP", "=B41+B43*B42", '0.00%', formula=True)
    put_assump(47, "After-tax cost of debt = Kd x (1 - t)", "=B44*(1-B45)", '0.00%', formula=True)
    put_assump(48, f"Market capitalisation ({c['unit']})", "=B39*B40", NUM, formula=True)
    put_assump(49, f"Total debt, latest year ({c['unit']})", f"={last}15", NUM, formula=True)
    put_assump(50, "Weight of equity E/(D+E)", "=B48/(B48+B49)", PCT, formula=True)
    put_assump(51, "Weight of debt D/(D+E)", "=B49/(B48+B49)", PCT, formula=True)
    setc(ws, "A52", "WACC", bold=True)
    setc(ws, "B52", "=B50*B46+B51*B47", '0.00%', bold=True, fill=FILL_SEC)
    setc(ws, f"{L(NOTE_COL)}52", "Market-value weights for equity; book value of debt.", italic=True, color=GREY)

    # ---------- DCF assumptions ----------
    section(ws, 54, "DCF ASSUMPTIONS")
    put_assump(55, "Terminal growth rate (g)", c["g"], '0.00%', "g")
    put_assump(56, "Revenue growth in Year 5 (fade target)", c["g5"], '0.0%', "g5")
    cell = put_assump(57, "Forecast EBIT margin (default = 3-yr average)",
                      f"=AVERAGE({hc[-3]}26:{last}26)", PCT, formula=True)
    cell.fill = FILL_KEY
    setc(ws, f"{L(NOTE_COL)}57", "Formula default; overwrite with your own margin if you want a different view.",
         italic=True, color=GREY)
    put_assump(58, "D&A % of revenue in Year 5", c["da5"], '0.0%', "da5")
    put_assump(59, "Capex % of revenue in Year 5", c["capex5"], '0.0%', "capex5")
    put_assump(60, "NWC investment (% of change in revenue)", c["nwc"], '0.0%', "nwc")
    cell = put_assump(61, f"Non-controlling interest ({c['unit']})", c["nci"], NUM, "nci")
    if key == "RELIANCE":
        cell.fill = FILL_EST

    # ---------- FCFF projection ----------
    base_year = int(c["years"][-1].replace("FY", ""))
    section(ws, 63, "FREE CASH FLOW TO FIRM (FCFF) PROJECTION")
    header_row(ws, 64, [f"{c['years'][-1]}A"] + [f"FY{base_year + i}E" for i in range(1, 6)])
    setc(ws, "A64", f"Fiscal year ({c['unit']})", color=WHITE, bold=True, fill=FILL_HDR)
    pc = ["C", "D", "E", "F", "G"]
    setc(ws, "A65", "Period (t)")
    setc(ws, "B65", 0, '0', BLUE)
    for i, col in enumerate(pc, start=1):
        setc(ws, f"{col}65", i, '0', BLUE)
    lab = {66: "Revenue growth (fades from CAGR to Year-5 target)", 67: "Revenue", 68: "EBIT margin", 69: "EBIT",
           70: "Less: tax on EBIT", 71: "NOPAT", 72: "D&A % of revenue", 73: "Plus: D&A",
           74: "Capex % of revenue", 75: "Less: capex", 76: "Less: increase in NWC",
           77: "FCFF", 78: "Discount factor", 79: "PV of FCFF"}
    for r, t in lab.items():
        setc(ws, f"A{r}", t, bold=(r in (77, 79)))
    setc(ws, "B67", f"={last}7", NUM)
    for i, col in enumerate(pc):
        prev = "B" if i == 0 else pc[i - 1]
        setc(ws, f"{col}66", f"=$B$36+($B$56-$B$36)*({col}65-1)/4", PCT)
        setc(ws, f"{col}67", f"={prev}67*(1+{col}66)", NUM)
        setc(ws, f"{col}68", "=$B$57", PCT)
        setc(ws, f"{col}69", f"={col}67*{col}68", NUM)
        setc(ws, f"{col}70", f"={col}69*$B$45", NUM)
        setc(ws, f"{col}71", f"={col}69-{col}70", NUM)
        setc(ws, f"{col}72", f"=${last}$35+($B$58-${last}$35)*{col}65/5", PCT)
        setc(ws, f"{col}73", f"={col}67*{col}72", NUM)
        setc(ws, f"{col}74", f"=${last}$34+($B$59-${last}$34)*{col}65/5", PCT)
        setc(ws, f"{col}75", f"={col}67*{col}74", NUM)
        setc(ws, f"{col}76", f"=({col}67-{prev}67)*$B$60", NUM)
        setc(ws, f"{col}77", f"={col}71+{col}73-{col}75-{col}76", NUM, bold=True)
        setc(ws, f"{col}78", f"=1/(1+$B$52)^{col}65", '0.0000')
        setc(ws, f"{col}79", f"={col}77*{col}78", NUM, bold=True)
    setc(ws, f"{L(NOTE_COL)}66", "Year 1 = historical revenue CAGR; straight-line fade to the Year-5 target.", italic=True, color=GREY)
    setc(ws, f"{L(NOTE_COL)}78", "End-of-year discounting from the last reported fiscal year-end (no stub-period adjustment).",
         italic=True, color=GREY)

    # ---------- valuation ----------
    section(ws, 81, "VALUATION - DCF (Gordon-growth terminal value)")
    vrows = [
        (82, "Sum of PV of FCFF (Years 1-5)", "=SUM(C79:G79)", NUM),
        (83, "Terminal value at Year 5 = FCFF5 x (1+g) / (WACC - g)", "=G77*(1+B55)/(B52-B55)", NUM),
        (84, "PV of terminal value", "=B83*G78", NUM),
        (85, "Enterprise value", "=B82+B84", NUM),
        (86, "Less: net debt (latest year)", f"={last}18", NUM),
        (87, "Less: non-controlling interest", "=B61", NUM),
        (88, "Equity value", "=B85-B86-B87", NUM),
        (89, f"Shares outstanding ({c['share_unit']})", "=B40", '#,##0.0'),
        (90, f"FAIR VALUE PER SHARE ({cur})", "=B88/B89", PS),
        (91, f"Current share price ({cur})", "=B39", PS),
        (92, "UPSIDE / (DOWNSIDE) vs current price", "=B90/B91-1", PCT),
        (93, "Terminal value as % of enterprise value", "=B84/B85", PCT),
        (94, "Implied terminal EV / EBITDA (x)", "=B83/(G69+G73)", MULT),
    ]
    for r, t, f_, fm in vrows:
        big = r in (90, 92)
        setc(ws, f"A{r}", t, bold=big)
        setc(ws, f"B{r}", f_, fm, bold=big, fill=FILL_SEC if big else None)
    setc(ws, f"{L(NOTE_COL)}93", "Sanity checks: a very high TV share or an implied exit multiple far from today's multiple "
         "means the result leans on terminal assumptions.", italic=True, color=GREY)

    # ---------- sensitivity ----------
    def sens_header(r, title):
        section(ws, r, title)
    sens_header(96, f"SENSITIVITY: fair value per share ({cur}) - WACC (down) vs terminal growth (across)")
    setc(ws, "A97", "WACC  \\  terminal g", bold=True, align="right")
    steps = [-0.01, -0.005, 0, 0.005, 0.01]
    gcols = ["B", "C", "D", "E", "F"]
    for col, s in zip(gcols, steps):
        setc(ws, f"{col}97", f"=$B$55{s:+}" if s else "=$B$55", '0.0%', bold=True, align="center")
    for k, s in enumerate(steps):
        r = 98 + k
        setc(ws, f"A{r}", f"=$B$52{s:+}" if s else "=$B$52", '0.0%', bold=True, align="right")
        for col in gcols:
            f_ = (f"=(SUMPRODUCT($C$77:$G$77/(1+$A{r})^$C$65:$G$65)"
                  f"+$G$77*(1+{col}$97)/($A{r}-{col}$97)/(1+$A{r})^5-$B$86-$B$87)/$B$89")
            setc(ws, f"{col}{r}", f_, PS)
    setc(ws, "A103", "Check: centre cell equals fair value above")
    setc(ws, "B103", '=IF(ABS(D100-B90)<0.0001,"OK","CHECK")', bold=True)
    section(ws, 105, "SENSITIVITY: upside / (downside) vs current price")
    setc(ws, "A106", "WACC  \\  terminal g", bold=True, align="right")
    for col in gcols:
        setc(ws, f"{col}106", f"={col}97", '0.0%', bold=True, align="center")
    for k in range(5):
        r = 107 + k
        setc(ws, f"A{r}", f"=A{98 + k}", '0.0%', bold=True, align="right")
        for col in gcols:
            setc(ws, f"{col}{r}", f"={col}{98 + k}/$B$91-1", PCT)
    ws.conditional_formatting.add("B98:F102", CellIsRule(operator="greaterThanOrEqual", formula=["$B$91"], fill=FILL_GOOD))
    ws.conditional_formatting.add("B98:F102", CellIsRule(operator="lessThan", formula=["$B$91"], fill=FILL_BAD))
    ws.conditional_formatting.add("B107:F111", CellIsRule(operator="greaterThanOrEqual", formula=["0"], fill=FILL_GOOD))
    ws.conditional_formatting.add("B107:F111", CellIsRule(operator="lessThan", formula=["0"], fill=FILL_BAD))
    setc(ws, "A113", "Green = fair value above today's price; red = below.", italic=True, color=GREY)
    ws.freeze_panes = "B6"
    return last


# ----------------------------------------------------------------------------
# 5. SUMMARY, MULTIPLES, NOTES
# ----------------------------------------------------------------------------
def build_summary(wb, lasts):
    ws = wb["Summary"]
    ws.column_dimensions["A"].width = 26
    for col in "BCDEFGHIJK":
        ws.column_dimensions[col].width = 15
    ws["A1"].value = "Equity Valuation Dashboard - DCF fair value vs market price"
    ws["A1"].font = font(BLACK, True, size=14)
    setc(ws, "A2", "All numbers link to the company sheets (green). Change assumptions there (yellow cells) and this page updates. "
                   "Prices around 8 Dec 2026.", italic=True, color=GREY)
    heads = ["Company", "Ticker", "Currency", "Current price", "DCF fair value", "Upside / (downside)", "WACC",
             "Terminal g", "Hist. revenue CAGR", "Forecast EBIT margin", "Signal (+/-15% band)"]
    header_row(ws, 5, heads, first_col=1)
    ws.row_dimensions[5].height = 32
    for col in range(1, 12):
        ws.cell(row=5, column=col).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for i, (key, c) in enumerate(COMPANIES.items()):
        r = 6 + i
        s = c["sheet"]
        setc(ws, f"A{r}", c["name"])
        setc(ws, f"B{r}", key)
        setc(ws, f"C{r}", c["currency"])
        links = [("D", "B39", PS), ("E", "B90", PS), ("F", "B92", PCT), ("G", "B52", '0.0%'), ("H", "B55", '0.0%'),
                 ("I", "B36", PCT), ("J", "B57", PCT)]
        for col, ref, fm in links:
            setc(ws, f"{col}{r}", f"={s}!{ref}", fm, GREEN)
        setc(ws, f"K{r}", f'=IF(F{r}>0.15,"Undervalued",IF(F{r}<-0.15,"Overvalued","Fairly valued"))', bold=True)
    ws.conditional_formatting.add("F6:F8", CellIsRule(operator="greaterThanOrEqual", formula=["0"], fill=FILL_GOOD))
    ws.conditional_formatting.add("F6:F8", CellIsRule(operator="lessThan", formula=["0"], fill=FILL_BAD))

    setc(ws, "A10", "How to read this", bold=True)
    lines = [
        "1. Fair value = PV of 5 years of FCFF + PV of Gordon-growth terminal value, less net debt and minorities, divided by shares.",
        "2. WACC uses CAPM for cost of equity and after-tax cost of debt, weighted at market value of equity and book value of debt.",
        "3. Revenue growth starts at each company's 4-year historical CAGR and fades linearly to a Year-5 target (see yellow cells).",
        "4. Each company sheet has two 5x5 sensitivity grids (WACC vs terminal growth); green = above market price, red = below.",
        "5. A DCF is only as good as its inputs - see the Notes sheet for estimates, sources and limitations.",
    ]
    for i, t in enumerate(lines):
        setc(ws, f"A{11 + i}", t)

    ch = BarChart()
    ch.type = "col"
    ch.title = "DCF upside / (downside) vs current price"
    ch.y_axis.title = "Upside / (downside)"
    ch.y_axis.number_format = '0%'
    ch.add_data(Reference(ws, min_col=6, min_row=5, max_row=8), titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=2, min_row=6, max_row=8))
    ch.legend = None
    ch.roundedCorners = False
    ch.title.overlay = False
    ch.y_axis.title.overlay = False
    ch.x_axis.delete = False
    ch.y_axis.delete = False
    ch.height, ch.width = 8, 16
    ws.add_chart(ch, "A18")


def build_multiples(wb, lasts):
    ws = wb["Multiples"]
    ws.column_dimensions["A"].width = 44
    for col in "BCD":
        ws.column_dimensions[col].width = 18
    ws.column_dimensions["E"].width = 70
    ws["A1"].value = "Relative Valuation - trading multiples on latest fiscal year"
    ws["A1"].font = font(BLACK, True, size=14)
    setc(ws, "A2", "Each company is shown in its own currency/units, so only the ratios (multiples, margins, returns) are comparable.",
         italic=True, color=GREY)
    keys = list(COMPANIES.keys())
    header_row(ws, 4, keys)
    setc(ws, "A4", "Metric", color=WHITE, bold=True, fill=FILL_HDR)
    setc(ws, "E4", "Definition", bold=True)
    rows = [
        ("Currency", None, None, None),
        ("Share price", "B39", PS, "Current price"),
        ("Market capitalisation", "B48", NUM, "Price x shares (company units)"),
        ("Total debt", "{L}15", NUM, "Latest fiscal year"),
        ("Cash & investments", "{L}16", NUM, "Latest fiscal year"),
        ("Non-controlling interest", "B61", NUM, "Book value (Reliance estimated)"),
        ("Enterprise value", "=EV", NUM, "Market cap + debt - cash + NCI"),
        ("Revenue", "{L}7", NUM, "Latest fiscal year"),
        ("EBITDA", "{L}10", NUM, "Latest fiscal year"),
        ("EBIT", "{L}8", NUM, "Latest fiscal year"),
        ("Net income to shareholders", "{L}13", NUM, "Latest fiscal year"),
        ("Book equity", "{L}17", NUM, "Latest fiscal year"),
        ("Free cash flow", "{L}22", NUM, "CFO - capex, latest fiscal year"),
        ("Earnings per share", "=EPS", PS, "Net income / shares outstanding"),
        ("P/E (x)", "=PE", MULT, "Price / EPS"),
        ("EV / Revenue (x)", "=EVS", MULT, ""),
        ("EV / EBITDA (x)", "=EVE", MULT, ""),
        ("EV / EBIT (x)", "=EVB", MULT, ""),
        ("P/B (x)", "=PB", MULT, "Market cap / book equity"),
        ("FCF yield", "=FY", PCT, "FCF / market cap"),
        ("EBITDA margin", "=EM", PCT, ""),
        ("ROE", "=ROE", PCT, "Net income / year-end equity"),
        ("Net debt / EBITDA (x)", "=ND", MULT, ""),
        ("DCF upside / (downside)", "B92", PCT, "From each company sheet"),
    ]
    r0 = 5
    pos = {}
    for i, (lab, ref, fm, note) in enumerate(rows):
        pos[lab] = r0 + i
    for i, (lab, ref, fm, note) in enumerate(rows):
        r = r0 + i
        setc(ws, f"A{r}", lab, bold=lab in ("Enterprise value", "P/E (x)", "EV / EBITDA (x)"))
        if note:
            setc(ws, f"E{r}", note, italic=True, color=GREY)
        for j, key in enumerate(keys):
            col = L(2 + j)
            s = COMPANIES[key]["sheet"]
            lc = lasts[key]
            P = lambda lab_: f"{col}{pos[lab_]}"
            if lab == "Currency":
                setc(ws, f"{col}{r}", COMPANIES[key]["currency"], align="right")
                continue
            if ref.startswith("="):
                m = {
                    "=EV": f"={P('Market capitalisation')}+{P('Total debt')}-{P('Cash & investments')}+{P('Non-controlling interest')}",
                    "=EPS": f"={P('Net income to shareholders')}/{s}!B40",
                    "=PE": f"={P('Share price')}/{P('Earnings per share')}",
                    "=EVS": f"={P('Enterprise value')}/{P('Revenue')}",
                    "=EVE": f"={P('Enterprise value')}/{P('EBITDA')}",
                    "=EVB": f"={P('Enterprise value')}/{P('EBIT')}",
                    "=PB": f"={P('Market capitalisation')}/{P('Book equity')}",
                    "=FY": f"={P('Free cash flow')}/{P('Market capitalisation')}",
                    "=EM": f"={P('EBITDA')}/{P('Revenue')}",
                    "=ROE": f"={P('Net income to shareholders')}/{P('Book equity')}",
                    "=ND": f"=({P('Total debt')}-{P('Cash & investments')})/{P('EBITDA')}",
                }
                setc(ws, f"{col}{r}", m[ref], fm, BLACK, bold=lab in ("Enterprise value", "P/E (x)", "EV / EBITDA (x)"))
            else:
                setc(ws, f"{col}{r}", f"={s}!{ref.replace('{L}', lc)}", fm, GREEN)


def build_notes(wb):
    ws = wb["Notes"]
    ws.column_dimensions["A"].width = 150
    ws["A1"].value = "Notes, sources and limitations"
    ws["A1"].font = font(BLACK, True, size=14)
    lines = [
        ("DATA SOURCES", True),
        ("Apple FY2025-26: Apple Q4 FY2026 results release, 2 Nov 2026 (income statement, balance sheet, cash flow). FY2022-24: Apple 10-K filings.", False),
        ("Microsoft FY2026: Q4 FY26 earnings release (29 Jul 2026) for revenue, operating income, net income, CFO and capex; balance-sheet items at 31 Mar 2026 from the Q3 FY26 10-Q. FY2022-25: Microsoft 10-K filings.", False),
        ("Reliance FY2022-26: RIL media releases/annual reports (revenue, EBITDA, depreciation, tax, net worth, gross debt, net debt, capex disclosures); operating cash flow and capex from cash-flow statements via StockAnalysis/Yahoo.", False),
        ("Prices (~8 Dec 2026): Apple (Robinhood quote), Microsoft (Yahoo Finance), Reliance (NSE day range from broker pages). Refresh before using.", False),
        ("", False),
        ("ESTIMATES AND ITEMS TO VERIFY (orange cells)", True),
        ("Microsoft FY2026: D&A is an estimate; pre-tax income and tax are derived from reported net income plus estimated tax; debt, cash and equity are 31 Mar 2026 balances (latest retrieved), not 30 Jun 2026.", False),
        ("Reliance FY2026: cash is derived as gross debt less reported net debt. Non-controlling interest (INR 2.25 lakh crore) is an estimate. Gross debt/cash for FY2022-23 were not retrieved (n/a).", False),
        ("Apple and Microsoft FY2022-FY2024 figures were entered from the companies' filings as known to me and could not be re-opened in this session: spot-check them against the 10-Ks before submission.", False),
        ("Reliance revenue is the gross figure (includes excise duty); EBITDA FY2026 includes INR 8,924 crore of one-off gains. Apple FY2024 tax includes a one-off EU State Aid charge.", False),
        ("", False),
        ("MODEL ASSUMPTIONS (all editable, yellow cells)", True),
        ("Risk-free rate, equity risk premium, beta and cost of debt are my assumptions, not sourced quotes - replace with current 10-yr yields and a beta from your data provider.", False),
        ("Projection: revenue growth fades from the 4-year CAGR to a Year-5 target; EBIT margin = 3-year average; D&A and capex % of revenue move linearly from latest actual to Year-5 targets.", False),
        ("Discounting is end-of-year from the last fiscal year-end (no mid-year or stub adjustment). Terminal value uses Gordon growth on Year-5 FCFF.", False),
        ("", False),
        ("LIMITATIONS", True),
        ("DCF results are very sensitive to WACC and terminal growth (see sensitivity grids). Microsoft's capex step-up (guided ~$175bn for FY2027) and Reliance's conglomerate structure (sum-of-the-parts would be more apt) make single-stage DCFs especially rough.", False),
        ("This is an academic/learning model, not investment advice.", False),
        ("", False),
        ("REFRESHING THE DATA", True),
        ("Run  python equity_valuation_model.py --source yfinance  on a machine with internet to rebuild the workbook from live yfinance statements (yfinance returns ~4 fiscal years).", False),
    ]
    for i, (t, b) in enumerate(lines, start=3):
        setc(ws, f"A{i}", t, bold=b)
        ws[f"A{i}"].alignment = Alignment(wrap_text=True, vertical="top")


# ----------------------------------------------------------------------------
# 6. MAIN
# ----------------------------------------------------------------------------
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--source", choices=["builtin", "yfinance"], default="builtin")
    ap.add_argument("--out", default="DCF_Valuation_Model.xlsx")
    args = ap.parse_args()

    comps = {}
    for k, c in COMPANIES.items():
        comps[k] = fetch_yfinance(k, c) if args.source == "yfinance" else c
    COMPANIES.update(comps)

    wb = Workbook()
    wb.remove(wb.active)
    wb.create_sheet("Summary")
    lasts = {k: build_company_sheet(wb, k, c) for k, c in COMPANIES.items()}
    wb.create_sheet("Multiples")
    wb.create_sheet("Notes")
    build_summary(wb, lasts)
    build_multiples(wb, lasts)
    build_notes(wb)
    wb.save(args.out)
    print("saved", args.out)


if __name__ == "__main__":
    main()
