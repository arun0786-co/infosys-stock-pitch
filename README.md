# Infosys stock pitch

A ten-slide buy pitch for Infosys with the model behind it. The deck is built by code from
one company file, so every number on a slide is a model output and a test checks that.

- Deck: [output/infosys_pitch.pptx](output/infosys_pitch.pptx) ([PDF](output/infosys_pitch.pdf))
- Model: [output/infosys_dcf.xlsx](output/infosys_dcf.xlsx), live formulas, bear/base/bull switch
- One page: [output/summary.md](output/summary.md)

## The call

Prices at 11 November 2026.

| | INR |
|---|---|
| Share price | 1,155 |
| DCF value today | 1,277 (+10.5%) |
| 12-month target | 1,374 |
| 12-month return with dividends | 23.4% |
| Bear / bull | 918 (-21%) / 1,591 (+38%) |

The case rests on three things. Expectations are low: the price needs revenue growth of 3.9%
a year in rupees for five years, Infosys did 6.8% a year over the last three, and FY27 is
tracking 9.9% if the second half only matches the September quarter. It throws off cash: free
cash flow was 105% of net income over four years, 91% of net income went back as dividends
and buybacks, and the free cash flow yield is 7.1% with a 4.4% dividend yield. And the
downside is bounded. The bear case (AI price deflation of about 3% a year with no volume
offset, margin down two points) is 918.

## The weak point

Most of the growth gap is currency. The rupee has lost about 3% a year against the dollar
for a decade, and Infosys bills in dollars. If the rupee stops falling, the value is 1,132,
just under the price, and the case rests on the cash yield alone. The deck says so on the
risk slide.

| Risk | Value per share | Against price |
|---|---|---|
| AI deflation (bear case) | 918 | -20.6% |
| Rupee flat from FY28 | 1,132 | -2.0% |
| WACC up one point | 1,121 | -3.0% |
| Margin down one point | 1,217 | +5.4% |

## How it is built

```
companies/infosys.toml   reported history, market data, three scenarios, peer table
pitch/analysis.py        runs the DCF and computes every number the deck uses
pitch/deck.py            builds the slides (python-pptx, native charts and tables)
pitch/__main__.py        writes the deck, the Excel model and the summary
```

The valuation engine and the Excel builder come from
[dcf-valuation](https://github.com/arun0786-co/dcf-valuation). The peer table and the idea
come from the it-services-deep-dive project, which found Infosys priced for the least
growth among the large Indian IT firms relative to what it delivered.

The 12-month target is the DCF value grown for a year at the cost of equity (11.6%), less
the dividends expected in that year.

## Run it

```
uv venv && uv pip install -e ".[dev]"
.venv/bin/python -m pitch
.venv/bin/python -m pytest
```

## Limits

- Statements are from Yahoo Finance, converted from dollars at period-average rates, and
  were not reconciled to the annual report. Operating profit here is pre-tax profit before
  net interest income and one-offs, about half a point below the reported operating margin.
- Scenario assumptions are judgment. The first forecast year leans on two reported quarters.
- Guidance, deal values and deflation estimates come from press coverage, cited in the deck.
- It's a student pitch and isn't investment advice.
