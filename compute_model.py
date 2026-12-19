"""
The ASML DCF in Python. This is the reference the Excel workbook is checked
against (see check_consistency.py). All figures in EUR millions unless noted.
Historicals are from ASML filings; the forward assumptions are judgement calls.
"""

# ---- base and balance-sheet facts -------------------------------------------
REV_2025 = 32667.0           # FY2025 net sales
NET_CASH = 8632.0            # FY2025 net cash
SHARES = 388.0               # diluted shares, approx Dec 2026
PRICE = 1200.0               # ASML Amsterdam, approx 9 Dec 2026 (EUR)

TAX = 0.17
DA_PCT = 0.032
CAPEX_PCT = 0.05
NWC_PCT_DELTA = 0.10
WACC = 0.098
EXIT_MULTIPLE = 15.0         # terminal EV/EBITDA, for the exit-multiple cross-check

# ---- the three scenarios ----------------------------------------------------
# growth is a 10-year path (2026E..2035E); ebit_margin is a scalar or a 10-year path.
BASE = dict(
    growth=[0.17, 0.14, 0.12, 0.11, 0.09, 0.08, 0.07, 0.06, 0.05, 0.04],
    ebit_margin=[0.340, 0.350, 0.360, 0.370, 0.380, 0.390, 0.400, 0.400, 0.400, 0.400],
    tg=0.025,
)
BULL = dict(
    growth=[0.20, 0.18, 0.16, 0.14, 0.12, 0.10, 0.09, 0.08, 0.07, 0.06],
    ebit_margin=[0.35, 0.37, 0.39, 0.41, 0.43, 0.44, 0.45, 0.45, 0.45, 0.45],
    tg=0.03,
)
BEAR = dict(
    growth=[0.12, 0.10, 0.08, 0.07, 0.06, 0.05, 0.04, 0.04, 0.03, 0.03],
    ebit_margin=0.33,
    tg=0.02,
)


def run(growth=None, ebit_margin=None, wacc=WACC, tg=None,
        capex_pct=CAPEX_PCT, nwc_pct=NWC_PCT_DELTA, da_pct=DA_PCT,
        exit_multiple=EXIT_MULTIPLE):
    growth = growth if growth is not None else BASE["growth"]
    ebit_margin = ebit_margin if ebit_margin is not None else BASE["ebit_margin"]
    tg = tg if tg is not None else BASE["tg"]
    margins = ebit_margin if isinstance(ebit_margin, list) else [ebit_margin] * len(growth)

    rev_prev = REV_2025
    pv_fcff = 0.0
    fcffs, ebitda_last = [], 0.0
    for t, g in enumerate(growth, start=1):
        rev = rev_prev * (1 + g)
        ebit = rev * margins[t - 1]
        da = rev * da_pct
        capex = rev * capex_pct
        dnwc = (rev - rev_prev) * nwc_pct
        fcff = ebit * (1 - TAX) + da - capex - dnwc
        fcffs.append(fcff)
        pv_fcff += fcff / (1 + wacc) ** t
        ebitda_last = ebit + da
        rev_prev = rev

    n = len(growth)
    tv_growth = fcffs[-1] * (1 + tg) / (wacc - tg)
    tv_exit = exit_multiple * ebitda_last
    pv_tv_growth = tv_growth / (1 + wacc) ** n
    pv_tv_exit = tv_exit / (1 + wacc) ** n

    def per_share(pv_tv):
        return (pv_fcff + pv_tv + NET_CASH) / SHARES

    return {
        "pv_fcff": pv_fcff,
        "per_share": per_share(pv_tv_growth),          # perpetuity-growth method (base)
        "per_share_exit": per_share(pv_tv_exit),       # exit-multiple method
        "ev": pv_fcff + pv_tv_growth,
        "tv_pct_ev": pv_tv_growth / (pv_fcff + pv_tv_growth),
        "upside": per_share(pv_tv_growth) / PRICE - 1,
        "ebitda_last": ebitda_last,
    }


def scenarios():
    return {k: run(**v) for k, v in (("bear", BEAR), ("base", BASE), ("bull", BULL))}


if __name__ == "__main__":
    s = scenarios()
    print("Scenario      value/share   vs price")
    for name in ("bear", "base", "bull"):
        r = s[name]
        print(f"  {name:<10} EUR {r['per_share']:>7,.0f}   {r['per_share']/PRICE-1:+.0%}")
    b = s["base"]
    print(f"\nBase perpetuity-growth : EUR {b['per_share']:,.0f}")
    print(f"Base exit-multiple     : EUR {b['per_share_exit']:,.0f}")
    print(f"Terminal value % of EV : {b['tv_pct_ev']:.0%}")
    print(f"Current price          : EUR {PRICE:,.0f}")
