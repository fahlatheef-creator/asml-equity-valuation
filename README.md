# ASML: a fundamental valuation

A DCF and comparable-companies valuation of ASML Holding, built from the
company's own filings. The short version: at about €1,200 a share the stock looks
expensive on fundamentals. The base case puts fair value near €630, a bear case
near €410, a bull case near €900, and a peer-multiple cross-check near €830. Every
one of those sits below the market price.

That gap is the finding, not a mistake. ASML is the best business in its industry,
the only maker of EUV lithography machines, with net cash and margins most
companies would envy. The price just already pays for all of that and then some.
More than half the value in the base-case model sits in the terminal value, which
means the market is paying for what ASML looks like after 2035, not for the next
few years.

This is a self-directed project. The model and code were built with AI coding tools.

## What's in here

| File | What it is |
|------|-----------|
| `ASML_DCF_Model.xlsx` | The model: assumptions, WACC, historicals, forecast, DCF, scenarios, sensitivity, charts, comps, sources |
| `compute_model.py` | The same DCF in Python, the reference the workbook is checked against |
| `check_consistency.py` | Recalculates the workbook and asserts it matches the Python model |
| `build_workbook.py` | The script that builds the workbook |

## The workbook

Open `ASML_DCF_Model.xlsx`. Blue cells are inputs you can change, green cells link
to another tab, black cells are formulas, yellow cells are the assumptions that
move the answer most. Change a growth rate or the WACC and every downstream number
recalculates.

The tabs run in order:

- **Assumptions**: tax, capex, working capital, terminal growth, shares, net cash.
- **WACC**: risk-free rate, beta, equity risk premium. The beta is a 5-year monthly
  figure, around 1.3, with a note that raw betas run 1.3 to 1.5 by lookback. ASML
  holds net cash, so the cost of capital is taken as the cost of equity, about 9.8%.
- **Historicals**: five years of actuals from the filings.
- **Forecast**: a ten-year free-cash-flow build. Revenue grows to roughly €59bn by
  2030, the top of ASML's own 2030 range, and the operating margin climbs from 34%
  to 40% in line with the gross-margin expansion management guides to.
- **DCF**: discounts the cash flows and computes the terminal value two ways, a
  perpetuity growth method and an exit EV/EBITDA multiple, so the single biggest
  assumption is cross-checked rather than taken on faith.
- **Scenarios**: bear, base and bull, each a full live projection, with fair value
  for each. The base column links to the DCF tab so it can't drift.
- **Sensitivity**: two grids. Grid 1 is WACC against terminal growth, live formulas
  off the base cash flows. Grid 2 is revenue-growth shift against terminal margin,
  the two operating judgement calls.
- **Charts**: a revenue-and-FCFF trajectory, and a tornado ranking which assumption
  moves fair value most (revenue growth first, then WACC).
- **Comps**: peer median EV/EBITDA applied to ASML's EBITDA, as a cross-check.
- **Sources**: where each number comes from.

## Rebuilding and checking it

```bash
pip install openpyxl
python build_workbook.py       # writes the workbook
python check_consistency.py    # recalculates it and checks it against the Python model
```

`check_consistency.py` is the valuation's version of a test suite. It recalculates
the workbook with LibreOffice, reads the base, bear, bull and exit-multiple fair
values, and asserts each matches `compute_model.py` to within a euro. If someone
edits a formula and breaks the link to the assumptions, it goes red. It needs
LibreOffice on the path, or the workbook opened in Excel once to cache values.

To see the base case without opening Excel:

```bash
python compute_model.py
```

## Where the numbers come from

Revenue, margins, D&A, capex, net income and the tax rate are ASML actuals from the
2024 and 2025 annual reports and the quarterly cash-flow statements. The risk-free
rate is the German 10-year Bund around 3.2% as of December 2026. The beta is a
5-year monthly figure from the usual data providers, around 1.3. The equity risk
premium is a mature-market figure near 5%. The share price and the peer multiples
are market data as of early December 2026 and they move, so refresh them before you
lean on them. Every source is on the Sources tab.

## A few honest notes

The forward assumptions are judgement calls, not forecasts from ASML. The growth path, the margin ramp, the WACC and the
terminal growth all move the answer, and all can be changed in the workbook. The base case uses the top of ASML's own 2030 revenue range and still comes
out below the price. The bear, base and bull all sit below it too, and so does the
more generous exit-multiple terminal value, so the conclusion does not hang on one
set of assumptions.

The comps are a rough cross-check, not precision. ASML has always traded above its
peers because of the monopoly, so applying the peer median understates it. The point
is directional: ASML is the most expensive name in the group, the same message the
DCF gives.

This is a self-directed project on public data. It is not professional research and
not investment advice.

## What it covers

Building a DCF from filings, not a template. Free-cash-flow mechanics, CAPM and a
cost-of-capital build, two terminal-value methods, scenario analysis, two
sensitivity grids and a tornado, and a comps cross-check. It also sets
out the reasons the conclusion might be wrong, and includes a consistency check
between the workbook and the Python model.
