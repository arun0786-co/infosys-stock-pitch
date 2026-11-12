import re

import pytest
from pptx import Presentation

from pitch.analysis import run
from pitch.deck import build, rs


@pytest.fixture(scope="module")
def a():
    return run()


@pytest.fixture(scope="module")
def deck_text(a, tmp_path_factory):
    path = tmp_path_factory.mktemp("deck") / "pitch.pptx"
    build(a, path)
    slides = []
    for s in Presentation(str(path)).slides:
        parts = []
        for sh in s.shapes:
            if sh.has_text_frame:
                parts.append(sh.text_frame.text)
            if sh.has_table:
                parts += [c.text for r in sh.table.rows for c in r.cells]
        slides.append("\n".join(parts))
    return slides


def test_scenarios_are_ordered_and_base_matches_fair_value(a):
    r = a["results"]
    assert r["bear"]["per_share"] < r["base"]["per_share"] < r["bull"]["per_share"]
    assert a["fair"] == pytest.approx(r["base"]["per_share"])
    assert a["upside"] == pytest.approx(a["fair"] / a["price"] - 1)


def test_target_is_fair_value_rolled_one_year_less_dividends(a):
    assert a["target"] == pytest.approx(a["fair"] * (1 + a["coe"]) - a["dps_12m"], rel=1e-9)
    assert a["total_return"] == pytest.approx((a["target"] + a["dps_12m"]) / a["price"] - 1)


def test_run_rate_arithmetic(a):
    q = a["cfg"]["quarters"]["revenue"]
    assert a["run_rate_revenue"] == pytest.approx(q[-2] + 3 * q[-1])
    assert a["run_rate_growth"] == pytest.approx(a["run_rate_revenue"] / a["revenue"][-1] - 1)


def test_every_risk_lowers_the_value(a):
    assert all(v < a["fair"] for v in a["risks"].values())
    assert a["risks"]["ai_deflation"] == pytest.approx(a["results"]["bear"]["per_share"])


def test_implied_growth_is_below_the_base_case(a):
    # a buy call needs the price to ask for less than the base case delivers
    assert a["implied_growth"] < sum(a["scenarios"]["base"].growth) / 5


def test_deck_has_ten_titled_slides(deck_text):
    assert len(deck_text) == 10
    assert all(t.strip() for t in deck_text)


def test_headline_numbers_on_the_slides_come_from_the_model(a, deck_text):
    first = deck_text[0]
    for v in (a["price"], a["fair"], a["target"], a["results"]["bear"]["per_share"], a["results"]["bull"]["per_share"]):
        assert rs(v) in first
    valuation = deck_text[5]
    for k in ("bear", "base", "bull"):
        assert rs(a["results"][k]["per_share"]) in valuation
    risks = deck_text[7]
    for v in a["risks"].values():
        assert rs(v) in risks


def test_no_unfilled_text(deck_text):
    assert not re.search(r"\bnan\b|\bNone\b|\{|\}", "\n".join(deck_text))
