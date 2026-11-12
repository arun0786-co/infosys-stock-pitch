"""Every number the deck shows, computed from the company file."""

from datetime import timedelta

import numpy as np
from dcf.load import load
from dcf.model import EXPLICIT, reverse_dcf, roll_forward, value
from dcf.report import analyse


def run(company_file="companies/infosys.toml") -> dict:
    co, cap, scenarios, cfg = load(company_file)
    an = analyse(co, cap, scenarios, cfg)
    res = {k: {m: float(np.asarray(v[m])) for m in ("per_share", "upside", "ev", "tv_share", "exit_multiple")}
           for k, v in an["results"].items()}
    h, q = cfg["history"], cfg["quarters"]
    rev, ebit, ni = (np.array(h[k]) for k in ("revenue", "ebit", "net_income"))
    fcf = np.array(h["cfo"]) - np.array(h["capex"])
    returned = np.array(h["dividends_paid"]) + np.array(h["buybacks"])
    mcap = co.price * co.shares
    base = scenarios["base"]
    fair = res["base"]["per_share"]

    # twelve-month target: today's value grown at the cost of equity, less the dividends expected on the way
    dps_12m = sum(d for _, d in co.dividends)
    in_a_year = co.valuation_date + timedelta(days=365)
    target = roll_forward(fair, cap.cost_of_equity, co.valuation_date, in_a_year, [(in_a_year, dps_12m)])

    ttm_ni = float(sum(q["net_income"][-4:]))
    ttm_ebit = float(sum(q["ebit"][-4:]))
    h1 = q["revenue"][-2] + q["revenue"][-1]
    run_rate_fy = h1 + 2 * q["revenue"][-1]          # second half equal to twice the latest quarter

    def alt(**kw):
        return float(value(co, cap, base, **kw)["per_share"])

    wacc = an["wacc"]
    risks = {
        "ai_deflation": res["bear"]["per_share"],
        "margin_down_1pt": alt(ebit_margin=base.ebit_margin - 0.01),
        "wacc_up_1pt": alt(wacc=wacc + 0.01),
        # base growth has about 3 points a year of rupee slide in years 2 to 5; take it out
        "rupee_flat": alt(growth=[base.growth[0]] + [g - 0.03 for g in base.growth[1:]]),
    }
    mc = an["mc"]["values"]
    return {
        "co": co, "cap": cap, "scenarios": scenarios, "cfg": cfg, "an": an,
        "price": co.price, "mcap": mcap, "ev_market": mcap - co.cash + co.debt + co.minority,
        "fair": fair, "upside": fair / co.price - 1, "target": float(target), "dps_12m": dps_12m,
        "total_return": (float(target) + dps_12m) / co.price - 1,
        "results": res, "wacc": wacc, "coe": cap.cost_of_equity,
        "implied_growth": an["implied_growth"],
        "implied_growth_bear_margin": reverse_dcf(co, cap, scenarios["bear"]),
        "cagr_3y": (rev[-1] / rev[0]) ** (1 / 3) - 1,
        "fy_growth": rev[-1] / rev[-2] - 1,
        "run_rate_growth": run_rate_fy / rev[-1] - 1, "h1_revenue": h1, "run_rate_revenue": run_rate_fy,
        "q_yoy": q["revenue"][-1] / q["revenue"][0] - 1,
        "margins": ebit / rev, "revenue": rev, "net_income": ni, "years": [int(y[:4]) for y in h["years"]],
        "fcf": fcf, "returned": returned, "dividends_paid": np.array(h["dividends_paid"]), "buybacks": np.array(h["buybacks"]),
        "payout_4y": returned.sum() / ni.sum(), "fcf_conversion_4y": fcf.sum() / ni.sum(),
        "fcf_yield": fcf[-1] / mcap, "div_yield": dps_12m / co.price,
        "pe": mcap / ttm_ni, "ev_ebit": (mcap - co.cash + co.debt + co.minority) / ttm_ebit,
        "net_cash": co.cash - co.debt, "net_cash_pct": (co.cash - co.debt) / mcap,
        "roe_note": ni[-1], "risks": risks,
        "mc_pct": np.percentile(mc, [5, 25, 50, 75, 95]), "mc_above": float(np.mean(mc > co.price)),
        "grids": an["grids"], "explicit_years": EXPLICIT, "peers": cfg["peers"],
    }
