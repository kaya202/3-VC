"""Returns engine for a minority growth equity investment.

Same logic as the Excel workbook, written independently so that each can be
checked against the other. All money is in GBP millions. Functions accept
plain numbers or numpy arrays, which is what makes the simulation possible.
"""
from dataclasses import dataclass, replace

import numpy as np

YEARS = 5


@dataclass(frozen=True)
class Deal:
    """Terms and operating inputs shared by every case."""
    revenue: float = 20.0            # last twelve months
    margin: float = 0.15             # LTM EBITDA margin
    net_debt: float = 2.0            # before the investment
    entry_multiple: float = 8.0      # EV / LTM EBITDA
    primary: float = 8.0             # new shares: cash goes into the company
    secondary: float = 2.0           # existing shares: cash goes to the sellers
    growth_spend: tuple = (4.0, 3.0, 1.0, 0.0, 0.0)  # what the primary pays for
    da_pct: float = 0.030            # share of revenue
    capex_pct: float = 0.035         # share of revenue
    nwc_pct: float = 0.10            # share of the change in revenue
    tax_rate: float = 0.25
    interest_rate: float = 0.08      # on opening net debt, no income on cash
    option_pool: float = 0.10        # management options at exit
    exit_year: int = 5
    preference: bool = False         # 1x non-participating

    @property
    def investment(self):
        return self.primary + self.secondary


@dataclass(frozen=True)
class Case:
    """Operating outcome: five growth rates, final margin, exit multiple."""
    growth: tuple
    final_margin: float
    exit_multiple: float


CASES = {
    "Downside": Case((0.06, 0.05, 0.04, 0.04, 0.04), 0.13, 6.0),
    "Base": Case((0.18, 0.16, 0.14, 0.12, 0.10), 0.19, 8.0),
    "Upside": Case((0.24, 0.22, 0.18, 0.15, 0.12), 0.22, 9.5),
}


def entry(deal):
    """Price the round. Only primary money adds to post-money equity."""
    ev = deal.revenue * deal.margin * deal.entry_multiple
    pre_money = ev - deal.net_debt
    post_money = pre_money + deal.primary
    return {"ev": ev, "pre_money": pre_money, "post_money": post_money,
            "stake": deal.investment / post_money}


def forecast(deal, case):
    """Roll revenue, EBITDA, cash flow and net debt forward five years."""
    revenue, net_debt = deal.revenue, deal.net_debt - deal.primary
    rows = []
    for t in range(YEARS):
        new_revenue = revenue * (1 + case.growth[t])
        margin = deal.margin + (case.final_margin - deal.margin) * (t + 1) / YEARS
        ebitda = new_revenue * margin
        interest = np.maximum(net_debt, 0) * deal.interest_rate
        tax = np.maximum(ebitda - new_revenue * deal.da_pct - interest, 0) * deal.tax_rate
        fcf = (ebitda - tax - interest - new_revenue * deal.capex_pct
               - (new_revenue - revenue) * deal.nwc_pct - deal.growth_spend[t])
        net_debt = net_debt - fcf
        revenue = new_revenue
        rows.append({"revenue": revenue, "ebitda": ebitda, "fcf": fcf, "net_debt": net_debt})
    return rows


def returns(deal, case):
    """Exit value to investor proceeds, money multiple and IRR."""
    start, final = entry(deal), forecast(deal, case)[deal.exit_year - 1]
    raw_equity = final["ebitda"] * case.exit_multiple - final["net_debt"]
    equity = np.maximum(raw_equity, 0)
    as_converted = equity * start["stake"] * (1 - deal.option_pool)
    floor = np.minimum(deal.investment, equity)
    proceeds = np.maximum(as_converted, floor) if deal.preference else as_converted
    moic = proceeds / deal.investment
    return {"stake": start["stake"], "raw_equity": raw_equity, "equity": equity,
            "as_converted": as_converted, "proceeds": proceeds, "moic": moic,
            "irr": moic ** (1 / deal.exit_year) - 1}


def bridge(deal, case):
    """Split the investor's gain into what caused it."""
    start, final, out = entry(deal), forecast(deal, case)[deal.exit_year - 1], returns(deal, case)
    stake, ebitda0 = start["stake"], deal.revenue * deal.margin
    return {
        "EBITDA growth": stake * (final["ebitda"] - ebitda0) * deal.entry_multiple,
        "Multiple change": stake * (case.exit_multiple - deal.entry_multiple) * final["ebitda"],
        "Net debt change": stake * ((deal.net_debt - deal.primary) - final["net_debt"]),
        "Option pool": -stake * deal.option_pool * out["equity"],
        "Preference and floor": (out["proceeds"] - out["as_converted"]
                                 + stake * (out["equity"] - out["raw_equity"])),
    }


def simulate(deal, case, n=20_000, seed=42):
    """Shake growth, margin and exit multiple around a case.

    Volatilities are illustrative judgements, not estimates from data.
    Exit multiples are correlated with growth because buyers pay more for it.
    """
    rng = np.random.default_rng(seed)
    z_growth, z_other = rng.standard_normal((2, n))
    growth = tuple(g + 0.05 * z_growth + 0.02 * rng.standard_normal(n) for g in case.growth)
    margin = case.final_margin + 0.025 * rng.standard_normal(n)
    multiple = case.exit_multiple + 1.25 * (0.4 * z_growth + np.sqrt(1 - 0.4 ** 2) * z_other)
    draw = Case(growth, np.clip(margin, 0.02, 0.35), np.clip(multiple, 3, 13))
    return returns(deal, draw)["moic"]


def with_preference(deal, on=True):
    return replace(deal, preference=on)
