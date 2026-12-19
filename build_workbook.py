"""
Build the ASML DCF + comps workbook with live formulas.

Tabs: Assumptions, WACC, Historicals, Forecast, DCF (perpetuity and exit-multiple
terminal value), Scenarios (bear/base/bull, live), Sensitivity (two grids),
Charts, Comps, Sources.

Colour convention: blue = input you can change, green = link to another tab,
black = formula, yellow fill = the assumptions that move the answer most.
"""

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, LineChart, Reference, Series
import compute_model as cm

wb = openpyxl.Workbook()
ARIAL = "Arial"
BLUE = Font(name=ARIAL, color="0000FF")
GREEN = Font(name=ARIAL, color="008000")
BLACK = Font(name=ARIAL)
BOLD = Font(name=ARIAL, bold=True)
TITLE = Font(name=ARIAL, bold=True, size=14)
HEAD = Font(name=ARIAL, bold=True, color="FFFFFF")
NOTE = Font(name=ARIAL, italic=True, size=9, color="595959")
YELLOW = PatternFill("solid", fgColor="FFFF00")
HEADFILL = PatternFill("solid", fgColor="1F3864")
GREYFILL = PatternFill("solid", fgColor="D9D9D9")
PCT = "0.0%"
CUR = "#,##0"
MULT = "0.0x"


def put(ws, cell, value, font=BLACK, fmt=None, fill=None, align=None):
    c = ws[cell]
    c.value = value
    c.font = font
    if fmt:
        c.number_format = fmt
    if fill:
        c.fill = fill
    if align:
        c.alignment = Alignment(horizontal=align)
    return c


def col(i):  # 0 -> A
    return openpyxl.utils.get_column_letter(i + 1)


# =============================================================================
# Assumptions
# =============================================================================
a = wb.active
a.title = "Assumptions"
a.column_dimensions["A"].width = 34
a.column_dimensions["B"].width = 16
a.column_dimensions["C"].width = 52
put(a, "A1", "ASML Holding, DCF assumptions", TITLE)
put(a, "A2", "EUR millions unless noted. Blue cells are inputs.", NOTE)
rows = [
    ("Valuation date", "2026-12-09", None, "As-of date for price and rates"),
    ("Current share price (EUR)", 1200, CUR, "ASML, Euronext Amsterdam, approx 9 Dec 2026"),
    ("Shares outstanding (m)", 388, CUR, "Diluted, approx Dec 2026"),
    ("Net cash (EUR m)", 8632, CUR, "FY2025 cash + short-term investments less debt"),
    ("Base-year revenue, FY2025 (EUR m)", 32667, CUR, "FY2025 net sales (actual)"),
    ("Tax rate", 0.17, PCT, "Guided effective rate ~17%"),
    ("D&A, % of revenue", 0.032, PCT, "FY2025 D&A ~3.2% of sales"),
    ("Capex, % of revenue", 0.05, PCT, "FY2025 capex ~4.8% of sales"),
    ("Change in NWC, % of revenue growth", 0.10, PCT, "Working-capital intensity on incremental sales"),
    ("Terminal growth", 0.025, PCT, "Long-run, slightly above 2% inflation"),
]
r = 4
for label, val, fmt, note in rows:
    key = label.startswith(("Tax", "Change in NWC", "Terminal"))
    put(a, f"A{r}", label, BOLD)
    put(a, f"B{r}", val, BLUE, fmt, YELLOW if key else None)
    put(a, f"C{r}", note, NOTE)
    r += 1

PRICE, SHARES, NETCASH, BASEREV = "'Assumptions'!$B$5", "'Assumptions'!$B$6", "'Assumptions'!$B$7", "'Assumptions'!$B$8"
TAX, DAP, CAPP, NWCP, TGREF = "'Assumptions'!$B$9", "'Assumptions'!$B$10", "'Assumptions'!$B$11", "'Assumptions'!$B$12", "'Assumptions'!$B$13"

# =============================================================================
# WACC
# =============================================================================
w = wb.create_sheet("WACC")
w.column_dimensions["A"].width = 38
w.column_dimensions["B"].width = 12
w.column_dimensions["C"].width = 58
put(w, "A1", "Cost of capital", TITLE)
put(w, "A3", "Risk-free rate (German 10Y Bund)", BOLD); put(w, "B3", 0.032, BLUE, PCT)
put(w, "C3", "~3.2%, Dec 2026 (euro-area AAA benchmark, tradingeconomics)", NOTE)
put(w, "A4", "Equity beta", BOLD); put(w, "B4", 1.32, BLUE, "0.00", YELLOW)
put(w, "C4", "5-year monthly beta vs AEX/MSCI, financial data providers; raw betas run 1.3-1.5 by lookback", NOTE)
put(w, "A5", "Equity risk premium", BOLD); put(w, "B5", 0.05, BLUE, PCT, YELLOW)
put(w, "C5", "Mature-market ERP, Damodaran / KPMG Europe 2026", NOTE)
put(w, "A6", "Cost of equity", BOLD); put(w, "B6", "=B3+B4*B5", BLACK, PCT)
put(w, "A7", "WACC", BOLD); put(w, "B7", "=B6", BLACK, PCT, YELLOW)
put(w, "C7", "ASML holds net cash, so WACC is taken as the cost of equity", NOTE)
WACC = "'WACC'!$B$7"

# =============================================================================
# Historicals
# =============================================================================
h = wb.create_sheet("Historicals")
h.column_dimensions["A"].width = 26
for cc in "BCDEF":
    h.column_dimensions[cc].width = 12
put(h, "A1", "Historical financials (actual)", TITLE)
put(h, "A2", "EUR millions. Source: ASML annual reports and cash-flow statements. See Sources tab.", NOTE)
put(h, "A4", "EUR millions", HEAD, fill=HEADFILL)
for i, y in enumerate(["2021", "2022", "2023", "2024", "2025"]):
    put(h, f"{col(1+i)}4", y, HEAD, fill=HEADFILL, align="right")
hist = {
    "Revenue": [18611, 21173, 27559, 28263, 32667],
    "EBIT (operating income)": [6536, 6501, 9042, 9023, 11301],
    "D&A": [471, 584, 740, 919, 1030],
    "Capex (purchase of PP&E)": [901, 1230, 2156, 2067, 1574],
    "Net income": [5883, 5624, 7839, 7572, 9609],
}
r = 5
for label, vals in hist.items():
    put(h, f"A{r}", label, BOLD)
    for i, v in enumerate(vals):
        put(h, f"{col(1+i)}{r}", v, BLUE, CUR)
    r += 1
put(h, f"A{r}", "EBIT margin", BOLD)
for i in range(5):
    cl = col(1 + i); put(h, f"{cl}{r}", f"={cl}6/{cl}5", BLACK, PCT)
put(h, f"A{r+2}", "2022 capex is approximate (PP&E only, rounded).", NOTE)

# =============================================================================
# Forecast (base case, live)
# =============================================================================
f = wb.create_sheet("Forecast")
f.column_dimensions["A"].width = 24
for i in range(11):
    f.column_dimensions[col(1 + i)].width = 11
put(f, "A1", "Forecast, free cash flow to the firm (base case)", TITLE)
put(f, "A2", "EUR millions. Green = assumption links, blue = yearly inputs.", NOTE)
put(f, "A4", "EUR millions", HEAD, fill=HEADFILL)
for i, y in enumerate(["2025"] + [f"{yr}E" for yr in range(2026, 2036)]):
    put(f, f"{col(1+i)}4", y, HEAD, fill=HEADFILL, align="right")
growth = cm.BASE["growth"]
margin = cm.BASE["ebit_margin"]
put(f, "A5", "Revenue growth", BOLD)
for i, g in enumerate(growth):
    put(f, f"{col(2+i)}5", g, BLUE, PCT)
put(f, "A6", "Revenue", BOLD); put(f, "B6", f"={BASEREV}", GREEN, CUR)
for i in range(10):
    cl, pv = col(2 + i), col(1 + i); put(f, f"{cl}6", f"={pv}6*(1+{cl}5)", BLACK, CUR)
put(f, "A7", "EBIT margin", BOLD)
for i, m in enumerate(margin):
    put(f, f"{col(2+i)}7", m, BLUE, PCT)
put(f, "A8", "EBIT", BOLD)
for i in range(10):
    cl = col(2 + i); put(f, f"{cl}8", f"={cl}6*{cl}7", BLACK, CUR)
put(f, "A9", "NOPAT", BOLD)
for i in range(10):
    cl = col(2 + i); put(f, f"{cl}9", f"={cl}8*(1-{TAX})", BLACK, CUR)
put(f, "A10", "D&A", BOLD)
for i in range(10):
    cl = col(2 + i); put(f, f"{cl}10", f"={cl}6*{DAP}", BLACK, CUR)
put(f, "A11", "Capex", BOLD)
for i in range(10):
    cl = col(2 + i); put(f, f"{cl}11", f"=-{cl}6*{CAPP}", BLACK, CUR)
put(f, "A12", "Change in NWC", BOLD)
for i in range(10):
    cl, pv = col(2 + i), col(1 + i); put(f, f"{cl}12", f"=-({cl}6-{pv}6)*{NWCP}", BLACK, CUR)
put(f, "A13", "FCFF", BOLD, fill=GREYFILL)
for i in range(10):
    cl = col(2 + i); put(f, f"{cl}13", f"={cl}9+{cl}10+{cl}11+{cl}12", BOLD, CUR, GREYFILL)
FCFF_RANGE = "'Forecast'!$C$13:$L$13"
FCFF_LAST = "'Forecast'!$L$13"

# =============================================================================
# DCF (perpetuity + exit-multiple terminal value)
# =============================================================================
d = wb.create_sheet("DCF")
d.column_dimensions["A"].width = 32
for i in range(11):
    d.column_dimensions[col(1 + i)].width = 11
put(d, "A1", "Discounted cash flow", TITLE)
put(d, "A3", "WACC", BOLD); put(d, "B3", f"={WACC}", GREEN, PCT)
put(d, "A4", "Terminal growth", BOLD); put(d, "B4", f"={TGREF}", GREEN, PCT)
put(d, "A6", "Year", HEAD, fill=HEADFILL)
for i in range(10):
    put(d, f"{col(1+i)}6", f"{2026+i}E", HEAD, fill=HEADFILL, align="right")
put(d, "A7", "t (years)", BOLD)
for i in range(10):
    put(d, f"{col(1+i)}7", i + 1, BLACK, align="right")
put(d, "A8", "FCFF", BOLD)
for i in range(10):
    put(d, f"{col(1+i)}8", f"='Forecast'!{col(2+i)}13", GREEN, CUR)
put(d, "A9", "Discount factor", BOLD)
for i in range(10):
    cl = col(1 + i); put(d, f"{cl}9", f"=1/(1+$B$3)^{cl}7", BLACK, "0.000")
put(d, "A10", "PV of FCFF", BOLD)
for i in range(10):
    cl = col(1 + i); put(d, f"{cl}10", f"={cl}8*{cl}9", BLACK, CUR)
put(d, "A12", "Sum of PV of FCFF", BOLD); put(d, "B12", "=SUM(B10:K10)", BLACK, CUR)
put(d, "A14", "Method 1: perpetuity growth", BOLD, fill=GREYFILL)
put(d, "A15", "Terminal value (undiscounted)", BOLD); put(d, "B15", "=K8*(1+$B$4)/($B$3-$B$4)", BLACK, CUR)
put(d, "A16", "PV of terminal value", BOLD); put(d, "B16", "=B15*K9", BLACK, CUR)
put(d, "A17", "Enterprise value", BOLD); put(d, "B17", "=B12+B16", BLACK, CUR)
put(d, "A18", "Equity value", BOLD); put(d, "B18", f"=B17+{NETCASH}", BLACK, CUR)
put(d, "A19", "Value per share (EUR)", BOLD, fill=YELLOW); put(d, "B19", f"=B18/{SHARES}", BOLD, CUR, YELLOW)
put(d, "A20", "Terminal value, % of EV", BOLD); put(d, "B20", "=B16/B17", BLACK, PCT)

put(d, "A22", "Method 2: exit multiple (cross-check)", BOLD, fill=GREYFILL)
put(d, "A23", "Exit EV/EBITDA multiple", BOLD); put(d, "B23", 15, BLUE, MULT, YELLOW)
put(d, "C23", "mature-company multiple, below today's ~34x", NOTE)
put(d, "A24", "EBITDA, 2035E", BOLD); put(d, "B24", "='Forecast'!L8+'Forecast'!L10", GREEN, CUR)
put(d, "A25", "Terminal value (undiscounted)", BOLD); put(d, "B25", "=B23*B24", BLACK, CUR)
put(d, "A26", "PV of terminal value", BOLD); put(d, "B26", "=B25*K9", BLACK, CUR)
put(d, "A27", "Enterprise value", BOLD); put(d, "B27", "=B12+B26", BLACK, CUR)
put(d, "A28", "Equity value", BOLD); put(d, "B28", f"=B27+{NETCASH}", BLACK, CUR)
put(d, "A29", "Value per share (EUR)", BOLD, fill=YELLOW); put(d, "B29", f"=B28/{SHARES}", BOLD, CUR, YELLOW)

put(d, "A31", "Current price (EUR)", BOLD); put(d, "B31", f"={PRICE}", GREEN, CUR)
put(d, "A32", "Upside, perpetuity method", BOLD); put(d, "B32", "=B19/B31-1", BOLD, PCT)
put(d, "A33", "Upside, exit-multiple method", BOLD); put(d, "B33", "=B29/B31-1", BOLD, PCT)

# =============================================================================
# Scenarios (bear / base / bull, live)
# =============================================================================
sc = wb.create_sheet("Scenarios")
sc.column_dimensions["A"].width = 26
for i in range(11):
    sc.column_dimensions[col(1 + i)].width = 11
put(sc, "A1", "Scenarios", TITLE)
put(sc, "A2", "Base links to the DCF tab. Bear and bull are full projections below, computed live.", NOTE)


def scenario_block(top, name, growth, margin_list, tg):
    """Write a 10-year FCFF projection and return the value-per-share cell."""
    put(sc, f"A{top}", f"{name} case", BOLD, fill=GREYFILL)
    put(sc, f"A{top+1}", "Year", HEAD, fill=HEADFILL)
    for i, y in enumerate(["2025"] + [f"{yr}E" for yr in range(2026, 2036)]):
        put(sc, f"{col(1+i)}{top+1}", y, HEAD, fill=HEADFILL, align="right")
    put(sc, f"A{top+2}", "Revenue growth", BOLD)
    for i, g in enumerate(growth):
        put(sc, f"{col(2+i)}{top+2}", g, BLUE, PCT)
    put(sc, f"A{top+3}", "EBIT margin", BOLD)
    for i, m in enumerate(margin_list):
        put(sc, f"{col(2+i)}{top+3}", m, BLUE, PCT)
    put(sc, f"A{top+4}", "Revenue", BOLD); put(sc, f"B{top+4}", f"={BASEREV}", GREEN, CUR)
    for i in range(10):
        cl, pv = col(2 + i), col(1 + i)
        put(sc, f"{cl}{top+4}", f"={pv}{top+4}*(1+{cl}{top+2})", BLACK, CUR)
    put(sc, f"A{top+5}", "EBIT", BOLD)
    for i in range(10):
        cl = col(2 + i); put(sc, f"{cl}{top+5}", f"={cl}{top+4}*{cl}{top+3}", BLACK, CUR)
    put(sc, f"A{top+6}", "FCFF", BOLD)
    for i in range(10):
        cl, pv = col(2 + i), col(1 + i)
        put(sc, f"{cl}{top+6}",
            f"={cl}{top+5}*(1-{TAX})+{cl}{top+4}*{DAP}-{cl}{top+4}*{CAPP}-({cl}{top+4}-{pv}{top+4})*{NWCP}",
            BLACK, CUR)
    put(sc, f"A{top+7}", "WACC"); put(sc, f"B{top+7}", f"={WACC}", GREEN, PCT)
    put(sc, f"C{top+7}", "Terminal growth"); put(sc, f"D{top+7}", tg, BLUE, PCT)
    fr = f"C{top+6}:L{top+6}"
    put(sc, f"A{top+8}", "PV of FCFF"); put(sc, f"B{top+8}", f"=NPV(B{top+7},{fr})", BLACK, CUR)
    put(sc, f"A{top+9}", "Terminal value"); put(sc, f"B{top+9}", f"=L{top+6}*(1+D{top+7})/(B{top+7}-D{top+7})", BLACK, CUR)
    put(sc, f"A{top+10}", "PV terminal"); put(sc, f"B{top+10}", f"=B{top+9}/(1+B{top+7})^10", BLACK, CUR)
    put(sc, f"A{top+11}", "Enterprise value"); put(sc, f"B{top+11}", f"=B{top+8}+B{top+10}", BLACK, CUR)
    put(sc, f"A{top+12}", "Value per share (EUR)", BOLD, fill=YELLOW)
    put(sc, f"B{top+12}", f"=(B{top+11}+{NETCASH})/{SHARES}", BOLD, CUR, YELLOW)
    return f"'Scenarios'!$B${top+12}"


bear_cell = scenario_block(9, "Bear", cm.BEAR["growth"], [cm.BEAR["ebit_margin"]] * 10, cm.BEAR["tg"])
bull_cell = scenario_block(24, "Bull", cm.BULL["growth"], cm.BULL["ebit_margin"], cm.BULL["tg"])

# summary at top (after we know the cells)
put(sc, "A4", "Scenario", HEAD, fill=HEADFILL)
put(sc, "B4", "Fair value/share", HEAD, fill=HEADFILL, align="right")
put(sc, "C4", "vs price", HEAD, fill=HEADFILL, align="right")
put(sc, "A5", "Bear", BOLD); put(sc, "B5", f"={bear_cell}", BLACK, CUR); put(sc, "C5", f"=B5/{PRICE}-1", BLACK, PCT)
put(sc, "A6", "Base", BOLD); put(sc, "B6", "='DCF'!B19", GREEN, CUR); put(sc, "C6", f"=B6/{PRICE}-1", BLACK, PCT)
put(sc, "A7", "Bull", BOLD); put(sc, "B7", f"={bull_cell}", BLACK, CUR); put(sc, "C7", f"=B7/{PRICE}-1", BLACK, PCT)

# =============================================================================
# Sensitivity (two grids)
# =============================================================================
s = wb.create_sheet("Sensitivity")
s.column_dimensions["A"].width = 20
for cc in "BCDEFG":
    s.column_dimensions[cc].width = 11
put(s, "A1", "Sensitivity", TITLE)
# Grid 1: WACC x terminal growth (live formulas off the base FCFF row)
put(s, "A3", "Grid 1: value per share (EUR), WACC down the side, terminal growth across", BOLD)
put(s, "A4", "WACC \\ g", HEAD, fill=HEADFILL)
tgs = [0.015, 0.02, 0.025, 0.03, 0.035]
for j, t in enumerate(tgs):
    put(s, f"{col(1+j)}4", t, HEAD, PCT, HEADFILL, align="right")
waccs = [0.085, 0.09, 0.098, 0.105, 0.11]
for i, wv in enumerate(waccs):
    rr = 5 + i
    put(s, f"A{rr}", wv, BOLD, PCT)
    for j in range(5):
        cl = col(1 + j)
        formula = (f"=(NPV($A{rr},{FCFF_RANGE})"
                   f"+({FCFF_LAST}*(1+{cl}$4)/($A{rr}-{cl}$4))/(1+$A{rr})^10"
                   f"+{NETCASH})/{SHARES}")
        hit = abs(wv - 0.098) < 1e-9 and abs(tgs[j] - 0.025) < 1e-9
        put(s, f"{cl}{rr}", formula, BLACK, CUR, YELLOW if hit else None)

# Grid 2: revenue-growth shift x terminal EBIT margin (computed in Python)
put(s, "A12", "Grid 2: value per share (EUR), revenue-growth shift vs terminal EBIT margin", BOLD)
put(s, "A13", "computed at base-case WACC and terminal growth", NOTE)
shifts = [-0.03, -0.015, 0.0, 0.015, 0.03]
margins_term = [0.34, 0.36, 0.38, 0.40, 0.42]
put(s, "A14", "g shift \\ margin", HEAD, fill=HEADFILL)
for j, m in enumerate(margins_term):
    put(s, f"{col(1+j)}14", m, HEAD, PCT, HEADFILL, align="right")


def ramp(end, start=0.34, nramp=7, total=10):
    out = []
    for k in range(total):
        out.append(min(start + (end - start) * k / (nramp - 1), end) if k < nramp else end)
    return out


for i, sh in enumerate(shifts):
    rr = 15 + i
    put(s, f"A{rr}", sh, BOLD, "+0.0%;-0.0%")
    gpath = [max(g + sh, 0.0) for g in cm.BASE["growth"]]
    for j, m in enumerate(margins_term):
        val = cm.run(growth=gpath, ebit_margin=ramp(m))["per_share"]
        hit = abs(sh) < 1e-9 and abs(m - 0.40) < 1e-9
        put(s, f"{col(1+j)}{rr}", round(val), BLACK, CUR, YELLOW if hit else None)

# =============================================================================
# Charts
# =============================================================================
ch = wb.create_sheet("Charts")
ch.column_dimensions["A"].width = 28
for cc in "BCD":
    ch.column_dimensions[cc].width = 11
put(ch, "A1", "Charts", TITLE)

# ---- trajectory chart: revenue (bars) + FCFF (line), both on one axis --------
bar = BarChart()
bar.type = "col"; bar.title = "Revenue and FCFF, 2026E to 2035E (EUR m)"
bar.roundedCorners = False
bar.legend.overlay = False
bar.x_axis.delete = False; bar.y_axis.delete = False
bar.y_axis.title = "EUR millions"
bar.title.overlay = False; bar.y_axis.title.overlay = False
rev = Reference(f, min_col=3, max_col=12, min_row=6, max_row=6)
fcff = Reference(f, min_col=3, max_col=12, min_row=13, max_row=13)
cats = Reference(f, min_col=3, max_col=12, min_row=4, max_row=4)
bar.add_data(rev, from_rows=True, titles_from_data=False)
bar.series[0].tx = openpyxl.chart.series.SeriesLabel(v="Revenue")
bar.set_categories(cats)
line = LineChart()
line.add_data(fcff, from_rows=True, titles_from_data=False)
line.series[0].tx = openpyxl.chart.series.SeriesLabel(v="FCFF")
line.y_axis.delete = False
bar += line
bar.height = 8.5; bar.width = 17
ch.add_chart(bar, "A3")

# ---- tornado: floating bars (invisible base + visible spread) ----------------
put(ch, "A21", "Tornado: fair value per share under +/- swings (EUR)", BOLD)
put(ch, "A22", "variable", HEAD, fill=HEADFILL)
put(ch, "B22", "low", HEAD, fill=HEADFILL, align="right")
put(ch, "C22", "high", HEAD, fill=HEADFILL, align="right")
put(ch, "D22", "spread", HEAD, fill=HEADFILL, align="right")
base_ps = cm.run()["per_share"]
g = cm.BASE["growth"]
tornado = [
    ("Revenue growth +/-3pp",
     cm.run(growth=[max(x - 0.03, 0) for x in g])["per_share"],
     cm.run(growth=[x + 0.03 for x in g])["per_share"]),
    ("Terminal EBIT margin +/-3pp",
     cm.run(ebit_margin=ramp(0.37))["per_share"],
     cm.run(ebit_margin=ramp(0.43))["per_share"]),
    ("WACC +/-1pp",
     cm.run(wacc=0.108)["per_share"], cm.run(wacc=0.088)["per_share"]),
    ("Terminal growth +/-0.5pp",
     cm.run(tg=0.02)["per_share"], cm.run(tg=0.03)["per_share"]),
]
tornado.sort(key=lambda x: abs(x[2] - x[1]))   # smallest first so biggest sits on top
r = 23
for name, lo, hi in tornado:
    low, high = min(lo, hi), max(lo, hi)
    put(ch, f"A{r}", name, BLACK)
    put(ch, f"B{r}", round(low), BLACK, CUR)
    put(ch, f"C{r}", round(high), BLACK, CUR)
    put(ch, f"D{r}", round(high - low), BLACK, CUR)
    r += 1
put(ch, f"A{r+1}", f"Base case: EUR {round(base_ps):,} per share. Bars span the low-to-high range.", NOTE)

tor = BarChart()
tor.type = "bar"; tor.grouping = "stacked"; tor.overlap = 100
tor.title = "What moves fair value most"
tor.roundedCorners = False
tor.legend.overlay = False
tor.x_axis.delete = False; tor.y_axis.delete = False
tor.title.overlay = False
base_ref = Reference(ch, min_col=2, max_col=2, min_row=23, max_row=r - 1)   # low (hidden)
spread_ref = Reference(ch, min_col=4, max_col=4, min_row=23, max_row=r - 1)  # spread (shown)
tcats = Reference(ch, min_col=1, max_col=1, min_row=23, max_row=r - 1)
tor.add_data(base_ref, from_rows=False, titles_from_data=False)
tor.add_data(spread_ref, from_rows=False, titles_from_data=False)
tor.set_categories(tcats)
tor.series[0].graphicalProperties.noFill = True        # invisible base -> floating bars
tor.series[1].tx = openpyxl.chart.series.SeriesLabel(v="fair value range")
tor.x_axis.title = "EUR per share"; tor.x_axis.title.overlay = False
tor.legend = None
tor.height = 8; tor.width = 17
ch.add_chart(tor, "A20".replace("20", "36"))

# =============================================================================
# Comps
# =============================================================================
c = wb.create_sheet("Comps")
c.column_dimensions["A"].width = 24
for cc in "BCDE":
    c.column_dimensions[cc].width = 15
put(c, "A1", "Comparable companies (sanity check)", TITLE)
put(c, "A2", "Multiples approximate, multiple sources ~Nov-Dec 2026. Refresh before use.", NOTE)
put(c, "A4", "Company", HEAD, fill=HEADFILL); put(c, "B4", "Ticker", HEAD, fill=HEADFILL)
put(c, "C4", "EV/EBITDA", HEAD, fill=HEADFILL, align="right"); put(c, "D4", "Fwd P/E", HEAD, fill=HEADFILL, align="right")
for i, (name, tk, ev, pe) in enumerate([
    ("ASML (subject)", "ASML", 34, 33), ("Applied Materials", "AMAT", 21, 17),
    ("Lam Research", "LRCX", 23, 19), ("KLA Corporation", "KLAC", 24, 23),
    ("Tokyo Electron", "8035.T", 18, 20)]):
    r = 5 + i
    put(c, f"A{r}", name, BOLD if "subject" in name else BLACK); put(c, f"B{r}", tk)
    put(c, f"C{r}", ev, BLUE, MULT); put(c, f"D{r}", pe, BLUE, MULT)
put(c, "A11", "Peer median EV/EBITDA (ex-ASML)", BOLD); put(c, "B11", "=MEDIAN(C6:C9)", BLACK, MULT)
put(c, "A12", "ASML 2026E EBITDA", BOLD); put(c, "B12", "='Forecast'!C8+'Forecast'!C10", GREEN, CUR)
put(c, "A13", "Implied enterprise value", BOLD); put(c, "B13", "=B11*B12", BLACK, CUR)
put(c, "A14", "Implied value per share (EUR)", BOLD, fill=YELLOW); put(c, "B14", f"=(B13+{NETCASH})/{SHARES}", BOLD, CUR, YELLOW)
put(c, "A16", "ASML has always traded above the peer median because of its monopoly,", NOTE)
put(c, "A17", "so this understates it. The point is directional: it is the priciest name,", NOTE)
put(c, "A18", "the same message the DCF gives.", NOTE)

# =============================================================================
# Sources
# =============================================================================
src = wb.create_sheet("Sources")
src.column_dimensions["A"].width = 40
src.column_dimensions["B"].width = 82
put(src, "A1", "Sources", TITLE)
put(src, "A2", "Actuals from ASML filings. Market data as of ~9 Dec 2026, refresh before use.", NOTE)
for i, (k, v) in enumerate([
    ("Revenue, EBIT, net income 2021-2025", "ASML annual reports and Q4/FY releases (investor.asml.com)"),
    ("D&A, capex 2021-2025", "ASML consolidated cash-flow statements"),
    ("Effective tax rate ~17%", "ASML 2025 annual report"),
    ("Net cash FY2025 ~EUR 8.6bn", "ASML FY2025 balance sheet"),
    ("Shares ~388m", "ASML, diluted, Dec 2026"),
    ("Share price ~EUR 1,200", "Euronext Amsterdam quote, approx 9 Dec 2026"),
    ("Risk-free rate 3.2%", "German 10Y Bund, tradingeconomics, Dec 2026"),
    ("Equity beta ~1.3", "5-year monthly beta, financial data providers; range 1.3-1.5 by lookback"),
    ("Equity risk premium 5.0%", "Damodaran / KPMG Europe mature-market ERP 2026"),
    ("Peer multiples", "Approximate, multiple market-data sources Nov-Dec 2026"),
]):
    r = 4 + i
    put(src, f"A{r}", k, BOLD); put(src, f"B{r}", v, BLACK)

wb.calculation.fullCalcOnLoad = True   # so Excel/LibreOffice recalc on open
wb.save("ASML_DCF_Model.xlsx")
print("saved ASML_DCF_Model.xlsx")
