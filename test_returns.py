import sys
from dataclasses import replace
from pathlib import Path

import pytest
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from src.returns import CASES, Deal, bridge, entry, returns, simulate, with_preference  # noqa: E402

BASE = Deal()


def test_hand_calculation():
    """£10m for 25%, £100m exit equity in year 5 = 2.5x and 20.1%."""
    flat = Deal(revenue=10, margin=0.3, net_debt=0, entry_multiple=10, primary=10, secondary=0,
                growth_spend=(10, 0, 0, 0, 0), da_pct=0, capex_pct=0, nwc_pct=0, tax_rate=0, option_pool=0)
    case = replace(CASES["Base"], growth=(0,) * 5, final_margin=0.3, exit_multiple=(100 - 15) / 3)
    out = returns(flat, case)
    assert entry(flat)["stake"] == pytest.approx(0.25)
    assert out["equity"] == pytest.approx(100)
    assert out["moic"] == pytest.approx(2.5)
    assert out["irr"] == pytest.approx(0.2011, abs=1e-4)


def test_cases_are_ordered():
    d, b, u = (returns(BASE, CASES[n])["moic"] for n in ("Downside", "Base", "Upside"))
    assert d < b < u


def test_secondary_does_not_change_post_money():
    assert entry(replace(BASE, secondary=5))["post_money"] == entry(BASE)["post_money"]


def test_preference_only_helps_the_downside():
    pref = with_preference(BASE)
    assert returns(pref, CASES["Downside"])["moic"] == pytest.approx(1.0)
    assert returns(BASE, CASES["Downside"])["moic"] < 1
    assert returns(pref, CASES["Upside"])["moic"] == returns(BASE, CASES["Upside"])["moic"]


@pytest.mark.parametrize("name", CASES)
@pytest.mark.parametrize("pref", [True, False])
@pytest.mark.parametrize("year", [3, 4, 5])
def test_bridge_reconciles(name, pref, year):
    deal = replace(BASE, preference=pref, exit_year=year)
    gain = returns(deal, CASES[name])["proceeds"] - deal.investment
    assert sum(bridge(deal, CASES[name]).values()) == pytest.approx(gain)


def test_simulation_is_repeatable():
    assert (simulate(BASE, CASES["Base"], 500) == simulate(BASE, CASES["Base"], 500)).all()


def test_excel_matches_python():
    wb = load_workbook(ROOT / "model" / "growth_equity_returns.xlsx", data_only=True)
    ws = wb["Returns"]
    for col, name in zip("BCD", CASES):
        out = returns(BASE, CASES[name])
        for row, key in ((9, "raw_equity"), (15, "proceeds"), (16, "moic"), (17, "irr")):
            assert ws[f"{col}{row}"].value == pytest.approx(out[key], abs=1e-9)
    assert wb["Checks"]["B14"].value == "OK"
