"""python -m pitch [company file] [output dir]: deck, dcf workbook and a one-page summary."""

import sys
from pathlib import Path

import numpy as np
from dcf.excel import build as build_workbook

from .analysis import run
from .deck import build, pc, rs


def main(company_file="companies/infosys.toml", out_dir="output"):
    a = run(company_file)
    out = Path(out_dir)
    out.mkdir(parents=True, exist_ok=True)
    n = build(a, out / "infosys_pitch.pptx")
    an = a["an"]
    static = {"scenarios": an["results"], "implied_growth": an["implied_growth"], "mc_percentiles": a["mc_pct"],
              "mc_above": a["mc_above"], "grids": an["grids"]}
    build_workbook(out / "infosys_dcf.xlsx", a["co"], a["cap"], a["scenarios"], a["cfg"]["history"], static)
    res = a["results"]
    lines = ["# Infosys: pitch summary", "",
             f"Price INR {rs(a['price'])} on {a['co'].valuation_date}. DCF value {rs(a['fair'])} ({a['upside']:+.1%}). "
             f"12-month target {rs(a['target'])}; with INR {a['dps_12m']:.0f} of dividends the 12-month return is {pc(a['total_return'])}.", "",
             "| scenario | value per share | against price |", "|---|---|---|"]
    lines += [f"| {k} | {rs(v['per_share'])} | {v['upside']:+.1%} |" for k, v in res.items()]
    lines += ["", f"Growth the price needs: {pc(a['implied_growth'])} a year for five years. Delivered over three years: {pc(a['cagr_3y'])}. "
                  f"FY27 run rate: {pc(a['run_rate_growth'])}.",
              f"Monte Carlo: median {rs(a['mc_pct'][2])}, 5% to 95% range {rs(a['mc_pct'][0])} to {rs(a['mc_pct'][4])}, {pc(a['mc_above'])} of draws above the price.", "",
              "| risk | value per share | against price |", "|---|---|---|"]
    lines += [f"| {k.replace('_', ' ')} | {rs(v)} | {v / a['price'] - 1:+.1%} |" for k, v in a["risks"].items()]
    (out / "summary.md").write_text("\n".join(lines) + "\n")
    print(f"wrote {n} slides to {out}/infosys_pitch.pptx, plus infosys_dcf.xlsx and summary.md")


if __name__ == "__main__":
    main(*sys.argv[1:3])
