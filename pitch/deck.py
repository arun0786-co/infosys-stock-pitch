"""Build the pitch deck from the analysis. Plain slides: white, one font, one accent colour."""

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

FONT = "Arial"
DARK, GREY, LIGHT, ACCENT, WHITE = (RGBColor.from_string(c) for c in ("222222", "6B6B6B", "D9D9D9", "B3261E", "FFFFFF"))
W, H, M = 13.333, 7.5, 0.5

SOURCES = [
    "Company figures: Yahoo Finance annual and quarterly statements for INFY.NS, converted from dollars to rupees at period-average rates",
    "Guidance, deal value and headcount for the September 2026 quarter: Zee Business, 'IT Q2 Results FY27' (zeebiz.com)",
    "AI deflation estimates (Kotak, HCLTech, Motilal Oswal): Forbes India, 'Indian IT braces for AI-deflation' (forbesindia.com)",
    "Government bond yield: Trading Economics, 6 Nov 2026. Default spread and equity risk premium: Damodaran, Jan 2026",
    "Peer figures: it-services-deep-dive project, prices at 11 Nov 2026",
]


def pc(x, d=1):
    return f"{x * 100:.{d}f}%"


def rs(x):
    return f"{x:,.0f}"


class Deck:
    def __init__(self):
        self.prs = Presentation()
        self.prs.slide_width, self.prs.slide_height = Inches(W), Inches(H)
        self.blank = self.prs.slide_layouts[5]   # title only
        self.n = 0

    def slide(self, title, source=None):
        s = self.prs.slides.add_slide(self.blank)
        self.n += 1
        t = s.shapes.title
        t.left, t.top, t.width, t.height = Inches(M), Inches(0.35), Inches(W - 2 * M), Inches(1.05)
        tf = t.text_frame
        tf.word_wrap, tf.vertical_anchor = True, MSO_ANCHOR.TOP
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT
        self._run(p, title, 28, bold=True)
        if source:
            self.text(s, f"Source: {source}", M, H - 0.55, W - 2 * M - 0.6, 0.3, size=10, color=GREY)
        self.text(s, str(self.n), W - M - 0.5, H - 0.55, 0.5, 0.3, size=10, color=GREY, align=PP_ALIGN.RIGHT)
        return s

    @staticmethod
    def _run(p, text, size, bold=False, color=DARK):
        r = p.add_run()
        r.text = text
        f = r.font
        f.name, f.size, f.bold, f.color.rgb = FONT, Pt(size), bold, color
        return r

    def text(self, s, text, x, y, w, h, size=18, bold=False, color=DARK, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP):
        """text is a string or a list of paragraphs; a paragraph is a string or a list of (text, bold) runs."""
        box = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tf = box.text_frame
        tf.word_wrap, tf.vertical_anchor = True, anchor
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        paras = text if isinstance(text, list) else [text]
        for i, para in enumerate(paras):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.alignment = align
            p.space_after = Pt(size * 0.55)
            for run in ([(para, bold)] if isinstance(para, str) else para):
                self._run(p, run[0], size, bold=run[1], color=color)
        return box

    def stat(self, s, value, label, x, y, w, accent=False):
        self.text(s, value, x, y, w, 0.7, size=36, bold=True, color=ACCENT if accent else DARK)
        self.text(s, label, x, y + 0.72, w, 0.6, size=14, color=GREY)

    def table(self, s, rows, x, y, w, col_widths, size=14, row_h=0.42, highlight=None, bold_first_col=False, left_cols=(0,)):
        """rows[0] is the header. highlight is a set of row indices drawn in the accent colour."""
        shape = s.shapes.add_table(len(rows), len(rows[0]), Inches(x), Inches(y), Inches(w), Inches(row_h * len(rows)))
        tbl = shape.table
        # a plain grid style, then every cell is set by hand so nothing depends on the theme
        shape._element.graphic.graphicData.tbl[0][-1].text = "{5940675A-B579-460E-94D1-54222C63F5DA}"
        total = sum(col_widths)
        for j, cw in enumerate(col_widths):
            tbl.columns[j].width = Inches(w * cw / total)
        for i, row in enumerate(rows):
            tbl.rows[i].height = Inches(row_h)
            for j, val in enumerate(row):
                c = tbl.cell(i, j)
                c.fill.solid()
                c.fill.fore_color.rgb = RGBColor.from_string("F2F2F2") if i == 0 else WHITE
                c.vertical_anchor = MSO_ANCHOR.MIDDLE
                c.margin_left = c.margin_right = Inches(0.08)
                c.margin_top = c.margin_bottom = Inches(0.03)
                p = c.text_frame.paragraphs[0]
                p.alignment = PP_ALIGN.LEFT if j in left_cols else PP_ALIGN.RIGHT
                hot = highlight and i in highlight
                self._run(p, str(val), size, bold=(i == 0 or hot or (bold_first_col and j == 0)), color=ACCENT if hot else DARK)
        return tbl

    def chart(self, s, kind, cats, series, x, y, w, h, title=None, fmt="0", colors=None, legend=False, labels=True,
              gap=80, overlap=None, vmin=None, vmax=None, hide=()):
        data = CategoryChartData()
        data.categories = cats
        for name, vals in series:
            data.add_series(name, vals)
        gf = s.shapes.add_chart(kind, Inches(x), Inches(y), Inches(w), Inches(h), data)
        ch = gf.chart
        ch.font.name, ch.font.size = FONT, Pt(12)
        ch.font.color.rgb = DARK
        ch.has_title = title is not None
        if title:
            ch.chart_title.text_frame.text = title
            r = ch.chart_title.text_frame.paragraphs[0].runs[0]
            r.font.size, r.font.bold, r.font.name = Pt(14), True, FONT
            r.font.color.rgb = DARK
        ch.has_legend = legend
        if legend:
            ch.legend.position, ch.legend.include_in_layout = XL_LEGEND_POSITION.BOTTOM, False
            ch.legend.font.size = Pt(12)
        va, ca = ch.value_axis, ch.category_axis
        va.visible = False
        va.has_major_gridlines = False
        if vmin is not None:
            va.minimum_scale = vmin
        if vmax is not None:
            va.maximum_scale = vmax
        ca.format.line.color.rgb = GREY
        ca.tick_labels.font.size = Pt(12)
        ca.has_major_gridlines = False
        plot = ch.plots[0]
        plot.gap_width = gap
        if overlap is not None:
            plot.overlap = overlap
        colors = colors or [ACCENT, LIGHT, GREY]
        for i, ser in enumerate(plot.series):
            if i in hide:
                ser.format.fill.background()
                continue
            ser.format.fill.solid()
            ser.format.fill.fore_color.rgb = colors[i % len(colors)]
            if labels:
                dl = ser.data_labels
                dl.show_value = True
                dl.number_format, dl.number_format_is_linked = fmt, False
                dl.font.size, dl.font.name = Pt(12), FONT
                dl.font.color.rgb = DARK
                if kind in (XL_CHART_TYPE.COLUMN_CLUSTERED, XL_CHART_TYPE.BAR_CLUSTERED):
                    dl.position = XL_LABEL_POSITION.OUTSIDE_END
        return ch

    def point_color(self, ch, series_i, point_i, color):
        pt = ch.plots[0].series[series_i].points[point_i]
        pt.format.fill.solid()
        pt.format.fill.fore_color.rgb = color


def build(a: dict, path):
    d = Deck()
    co, res, sc = a["co"], a["results"], a["scenarios"]
    date = f"{co.valuation_date:%d %B %Y}".lstrip("0")
    src_co = "Yahoo Finance statements converted to rupees; own calculation"

    # 1 recommendation
    s = d.slide(f"Infosys: buy. The price pays for {pc(a['implied_growth'])} growth a year, and the stock yields {pc(a['fcf_yield'], 0)} in free cash flow")
    d.text(s, f"INFY.NS   |   {date}   |   market value INR {a['mcap'] / 1e5:.2f} lakh crore", M, 1.5, 12, 0.4, size=16, color=GREY)
    xs = [M + i * 3.1 for i in range(4)]
    d.stat(s, rs(a["price"]), "share price, INR", xs[0], 2.2, 2.9)
    d.stat(s, rs(a["fair"]), f"DCF value today ({a['upside']:+.0%})", xs[1], 2.2, 2.9)
    d.stat(s, rs(a["target"]), "12-month target", xs[2], 2.2, 2.9, accent=True)
    d.stat(s, pc(a["total_return"], 0), f"12-month return with INR {a['dps_12m']:.0f} of dividends", xs[3], 2.2, 2.9, accent=True)
    d.text(s, [
        [("Low expectations. ", True), (f"The price needs revenue growth of {pc(a['implied_growth'])} a year in rupees for five years. "
                                         f"Infosys did {pc(a['cagr_3y'])} a year over the last three, and this year is tracking {pc(a['run_rate_growth'])}.", False)],
        [("Cash. ", True), (f"Free cash flow is {pc(a['fcf_conversion_4y'], 0)} of net income and {pc(a['payout_4y'], 0)} of net income went back to shareholders "
                            f"over four years. Dividend yield {pc(a['div_yield'])}, free cash flow yield {pc(a['fcf_yield'])}.", False)],
        [("Downside is bounded. ", True), (f"If AI deflation plays out as the bears expect, my value is {rs(res['bear']['per_share'])} "
                                            f"({res['bear']['upside']:+.0%}). The bull case is {rs(res['bull']['per_share'])} ({res['bull']['upside']:+.0%}).", False)],
    ], M, 4.0, W - 2 * M, 2.7, size=18)

    # 2 business
    s = d.slide("A USD 20 billion services business with stable margins and no debt", source=src_co)
    yrs = [f"FY{str(y)[2:]}" for y in a["years"]]
    d.chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, yrs, [("Revenue", [round(v / 1000, 1) for v in a["revenue"]])],
            M, 1.5, 6.0, 2.6, title="Revenue, INR thousand crore", fmt="0", colors=[LIGHT])
    d.chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, yrs, [("Margin", [float(m) for m in a["margins"]])],
            M, 4.2, 6.0, 2.6, title="Operating margin", fmt="0.0%", colors=[ACCENT], vmin=0, vmax=0.3)
    rev, ni = a["revenue"], a["net_income"]
    d.table(s, [["Year to March 2026", "INR crore"],
                ["Revenue", rs(rev[-1])], ["Operating profit", rs(rev[-1] * a["margins"][-1])], ["Net income", rs(ni[-1])],
                ["Free cash flow", rs(a["fcf"][-1])], ["Dividends and buybacks", rs(a["returned"][-1])],
                ["Net cash and investments", rs(a["net_cash"])], ["Market value", rs(a["mcap"])],
                ["Price to earnings (last 4 quarters)", f"{a['pe']:.1f}x"], ["EV to operating profit", f"{a['ev_ebit']:.1f}x"]],
            7.0, 1.6, W - M - 7.0, [3, 1.4], size=15, row_h=0.47)

    # 3 expectations
    s = d.slide(f"The price needs {pc(a['implied_growth'])} growth a year. This year is tracking {pc(a['run_rate_growth'], 0)} before any new business",
                source="reverse DCF on the base-case margin and cost of capital; quarterly revenue from Yahoo Finance")
    cats = ["Needed by the price,\nnext 5 years", "Delivered,\nFY23 to FY26", "FY27 if H2 only\nmatches Q2", "My base case,\n5-year average"]
    vals = [a["implied_growth"], a["cagr_3y"], a["run_rate_growth"], float(sum(sc["base"].growth) / 5)]
    ch = d.chart(s, XL_CHART_TYPE.COLUMN_CLUSTERED, cats, [("Revenue growth a year, rupees", vals)], M, 1.5, 7.2, 5.2,
                 title="Revenue growth a year, in rupees", fmt="0.0%", colors=[LIGHT], gap=60, vmin=0)
    d.point_color(ch, 0, 0, ACCENT)
    d.text(s, [
        f"First-half revenue was INR {rs(a['h1_revenue'])} crore. Two more quarters at the September level make the year {rs(a['run_rate_revenue'])}, up {pc(a['run_rate_growth'])}.",
        f"Most of that is the rupee: it averaged 88.3 to the dollar last year and is at 93.9. In constant currency Infosys grew 1.5% and guides to 1% to 2%.",
        f"The rupee has lost about 3% a year against the dollar over the last decade. A company that only holds its dollar revenue still grows 3% in rupees.",
        [("So the price assumes dollar revenue that barely grows, for five years.", True)],
    ], 8.1, 1.6, W - M - 8.1, 5.0, size=17)

    # 4 cash
    s = d.slide(f"Profit turns into cash, and {pc(a['payout_4y'], 0)} of it has come back to shareholders", source=src_co)
    d.chart(s, XL_CHART_TYPE.COLUMN_STACKED, yrs,
            [("Dividends", [round(v / 1000, 1) for v in a["dividends_paid"]]), ("Buybacks", [round(v / 1000, 1) for v in a["buybacks"]])],
            M, 1.5, 7.2, 5.2, title="Cash returned to shareholders, INR thousand crore", fmt="0.0;;", colors=[LIGHT, ACCENT], legend=True, gap=70, overlap=100)
    d.stat(s, pc(a["fcf_conversion_4y"], 0), "free cash flow as a share of net income, four years", 8.1, 1.6, 4.7)
    d.stat(s, pc(a["fcf_yield"]), "free cash flow yield at today's price", 8.1, 3.2, 4.7, accent=True)
    d.stat(s, pc(a["div_yield"]), "dividend yield, last twelve months", 8.1, 4.8, 4.7)

    # 5 peers
    s = d.slide("Among the large firms, Infosys has the second-best margin and the lowest multiple",
                source="it-services-deep-dive project; prices at 11 Nov 2026")
    rows = [["", "Growth FY26\n(dollars)", "Operating\nmargin", "P/E", "EV / op.\nprofit", "Dividend\nyield", "Growth the\nprice needs", "Growth delivered\n(3 years)"]]
    for name, v in a["peers"].items():
        rows.append([name, pc(v[0]), pc(v[1]), f"{v[2]:.1f}x", f"{v[3]:.1f}x", pc(v[4]), pc(v[5]), pc(v[6])])
    hi = {i for i, r in enumerate(rows) if r[0] == "Infosys"}
    d.table(s, rows, M, 1.6, W - 2 * M, [2.1, 1.4, 1.3, 1, 1.2, 1.2, 1.5, 1.8], size=15, row_h=0.62, highlight=hi)
    d.text(s, [
        "TCS earns a higher margin but did not grow in dollars last year and trades two turns higher.",
        "Wipro is as cheap, with a margin four points lower and no growth in three years.",
        "Growth needed by the price is on one method for all five: each company's three-year average margin, its own beta. "
        "With my Infosys assumptions the figure is " + pc(a["implied_growth"]) + ".",
    ], M, 5.5, W - 2 * M, 1.3, size=15)

    # 6 valuation
    s = d.slide(f"DCF: {rs(res['bear']['per_share'])} to {rs(res['bull']['per_share'])} a share, base case {rs(a['fair'])}",
                source="own model (dcf-valuation engine), workbook in output/infosys_dcf.xlsx")
    rows = [["", "Bear", "Base", "Bull"]]
    rows.append(["Revenue growth, years 1 to 5, %"] + [", ".join(f"{g * 100:g}" for g in sc[k].growth) for k in ("bear", "base", "bull")])
    rows.append(["Operating margin"] + [pc(sc[k].ebit_margin) for k in ("bear", "base", "bull")])
    rows.append(["Terminal growth"] + [pc(sc[k].terminal_growth, 2) for k in ("bear", "base", "bull")])
    rows.append(["Terminal value, share of total"] + [pc(res[k]["tv_share"], 0) for k in ("bear", "base", "bull")])
    rows.append(["Value per share, INR"] + [rs(res[k]["per_share"]) for k in ("bear", "base", "bull")])
    rows.append([f"Against the price of {rs(a['price'])}"] + [f"{res[k]['upside']:+.0%}" for k in ("bear", "base", "bull")])
    d.table(s, rows, M, 1.6, 7.4, [1.9, 1.4, 2.05, 2.05], size=14, row_h=0.56, highlight={5})
    p5, p25, p50, p75, p95 = a["mc_pct"]
    lows = [res["bear"]["per_share"], p25, p5]
    highs = [res["bull"]["per_share"], p75, p95]
    ch = d.chart(s, XL_CHART_TYPE.BAR_STACKED, ["Bear to bull", "Monte Carlo,\nmiddle half", "Monte Carlo,\n5% to 95%"],
                 [("low", [round(v) for v in lows]), ("range", [round(h - l) for l, h in zip(lows, highs)])],
                 8.2, 1.5, W - M - 8.2, 3.5, title="Value per share, INR", labels=False, colors=[WHITE, LIGHT], gap=60, overlap=100, hide=(0,),
                 vmin=600, vmax=1800)
    ch.value_axis.visible = True
    ch.value_axis.tick_labels.font.size = Pt(12)
    ch.value_axis.format.line.color.rgb = GREY
    ch.value_axis.major_unit = 300
    d.text(s, [f"WACC {pc(a['wacc'], 2)}: risk-free rate 5.25%, equity risk premium 7.08%, adjusted beta {a['cap'].beta:.2f}. No debt other than leases.",
               f"Monte Carlo over growth, margin, WACC and terminal growth: median {rs(p50)}, and {pc(a['mc_above'], 0)} of 20,000 draws are above the price."],
           M, 5.75, 7.4, 1.1, size=14)
    d.text(s, f"Price {rs(a['price'])}. Ranges: {rs(lows[0])} to {rs(highs[0])}, {rs(lows[1])} to {rs(highs[1])}, {rs(lows[2])} to {rs(highs[2])}.",
           8.2, 5.75, W - M - 8.2, 1.1, size=14)

    # 7 sensitivity
    s = d.slide("The value is most sensitive to the discount rate. It stays above the price in most of the grid",
                source=f"base case. Share price INR {rs(a['price'])}. Cells below the price are in red")
    for k, (gx, gw) in enumerate(((M, 6.0), (6.83, 6.0))):
        title, (rname, rvals, _), (cname, cvals, _), grid = a["grids"][k]
        fmt = (lambda v: pc(v, 2)) if k == 0 else (lambda v: f"{v * 100:+.1f} pt" if cname.startswith("change") else pc(v, 1))
        rfmt = (lambda v: pc(v, 2)) if k == 0 else (lambda v: pc(v, 1))
        d.text(s, f"{rname} down, {cname} across", gx, 1.55, gw, 0.4, size=14, bold=True)
        rows = [[""] + [fmt(c) for c in cvals]] + [[rfmt(r)] + [rs(v) for v in row] for r, row in zip(rvals, grid)]
        tbl = d.table(s, rows, gx, 2.05, gw, [1.2] + [1] * len(cvals), size=14, row_h=0.55, bold_first_col=True)
        for i, row in enumerate(grid, 1):
            for j, v in enumerate(row, 1):
                if v < a["price"]:
                    tbl.cell(i, j).text_frame.paragraphs[0].runs[0].font.color.rgb = ACCENT
    d.text(s, [f"One point more on WACC takes the value from {rs(a['fair'])} to {rs(a['risks']['wacc_up_1pt'])}. One point less margin takes it to {rs(a['risks']['margin_down_1pt'])}."],
           M, 5.7, W - 2 * M, 0.8, size=16)

    # 8 risks
    s = d.slide("What can go wrong, and what each risk does to the value", source="own model; AI deflation estimates from Forbes India")
    r = a["risks"]
    rows = [["Risk", "What happens", "Value per share", "Against price"],
            ["AI deflation", "Prices fall about 3% a year and volume does not replace it: growth of 1% to 3%, margin 18.5%", rs(r["ai_deflation"]), f"{r['ai_deflation'] / a['price'] - 1:+.0%}"],
            ["The rupee stops falling", "Rupee growth drops by 3 points a year from FY28", rs(r["rupee_flat"]), f"{r['rupee_flat'] / a['price'] - 1:+.0%}"],
            ["Margin pressure", "Wage rises and onsite hiring after the H-1B fee take 1 point of margin for good", rs(r["margin_down_1pt"]), f"{r['margin_down_1pt'] / a['price'] - 1:+.0%}"],
            ["Higher discount rate", "Bond yields or the risk premium add 1 point to WACC", rs(r["wacc_up_1pt"]), f"{r['wacc_up_1pt'] / a['price'] - 1:+.0%}"]]
    d.table(s, rows, M, 1.6, W - 2 * M, [2.2, 6.4, 1.6, 1.4], size=15, row_h=0.72, left_cols=(0, 1))
    d.text(s, [[("The weakest part of the thesis is the rupee. ", True),
                ("Without currency help the stock is worth about what it costs. The case then rests on the 7% cash yield alone.", False)],
               "The guidance was cut to 1% to 2% in October. A second cut would put the first year of my base case at risk."],
           M, 5.45, W - 2 * M, 1.4, size=16)

    # 9 monitoring
    s = d.slide("What I will watch, and what would make me sell")
    rows = [["Signal", "Where to see it", "I am wrong if"],
            ["Constant-currency growth", "Quarterly results: January, April, July, October", "Growth turns negative year on year for two quarters"],
            ["Operating margin", "Quarterly results; guidance band is 20% to 22%", "Margin guidance is cut below 20%"],
            ["Large deal value and share of new work", "Quarterly results (USD 5.2 billion and 62% new in Q2)", "Bookings stay high while revenue falls: renewals at lower prices"],
            ["Revenue per employee, in dollars", "Revenue divided by headcount (332,542 in September)", "It falls for a year with flat headcount"],
            ["Cash returns", "Dividend declarations, buyback announcements", "Payout drops below 70% without a stated use for the cash"]]
    d.table(s, rows, M, 1.6, W - 2 * M, [3.2, 4.6, 4.5], size=15, row_h=0.72, left_cols=(0, 1, 2))
    d.text(s, f"Position: buy at {rs(a['price'])}, 12-month target {rs(a['target'])}. Review at {rs(res['bear']['per_share'])} (the bear value) or on any of the triggers above.",
           M, 6.15, W - 2 * M, 0.6, size=16, bold=True)

    # 10 appendix
    s = d.slide("Appendix: method and sources")
    d.text(s, [
        "Free cash flow to the firm, ten-year forecast: growth set for five years, then a straight-line fade to terminal growth. Mid-year discounting. Gordon terminal value.",
        "The March 2026 value is rolled forward to the valuation date at the cost of equity, less dividends paid since. The 12-month target does the same for one more year.",
        "Operating profit is pre-tax profit before net interest income and one-off items, so margins here are about half a point below the company's reported operating margin.",
        "Statements were not reconciled to the annual report. Scenario assumptions are my judgment.",
    ], M, 1.55, W - 2 * M, 2.6, size=14)
    d.text(s, [f"[{i}] {t}" for i, t in enumerate(SOURCES, 1)], M, 4.3, W - 2 * M, 2.5, size=12, color=GREY)

    d.prs.core_properties.author = "Arun"
    d.prs.core_properties.title = "Infosys stock pitch"
    d.prs.save(str(path))
    return d.n
