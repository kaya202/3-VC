# Growth equity returns model

What does a minority investor earn from backing a growing UK business, and what has to go right?

This project prices a £10.0m investment for a 33.3% stake in a **fictional** UK services company, forecasts five years, and calculates the investor's money multiple and IRR. It comes as an Excel model with live formulas, checked against a separate Python version.

| Case | Exit EBITDA | Exit multiple | Proceeds | MOIC | IRR | MOIC with 1x preference |
|---|---|---|---|---|---|---|
| Downside | £3.3m | 6.0x | £7.7m | 0.77x | (5.0%) | 1.00x |
| **Base** | **£7.3m** | **8.0x** | **£21.3m** | **2.13x** | **16.3%** | **2.13x** |
| Upside | £10.1m | 9.5x | £33.8m | 3.38x | 27.6% | 3.38x |

![Value bridge](charts/value_bridge.png)

## What the model shows

1. **Growth does the work.** The base case assumes the exit multiple equals the entry multiple, so the return has to come from EBITDA growing from £3.0m to £7.3m.
2. **The downside is a growth failure, not a debt problem.** The £8.0m of growth money is spent, EBITDA barely moves, and the buyer pays a lower multiple. The company still has net cash, but the investor loses 23% of its money.
3. **Structure matters most when things go wrong.** A 1x non-participating preference lifts the downside from 0.77x to 1.00x and changes nothing in the other cases.
4. **There is some room for error on price.** In the base case, the investor doubles its money at a 7.4x exit and breaks even at 2.9x.

![Simulation](charts/simulation.png)

The simulation varies growth, margin and exit multiple around the base case. It assumes the base case is centred correctly, so it understates the chance of a loss if the plan itself is wrong.

## How the deal works

- Enterprise value = LTM EBITDA x entry multiple = £3.0m x 8.0x = £24.0m
- Pre-money equity = enterprise value less net debt = £22.0m
- Post-money equity = pre-money plus **primary** = £30.0m
- Stake = total investment / post-money = £10.0m / £30.0m = 33.3%

The £10.0m is £8.0m primary (new shares, cash into the company) and £2.0m secondary (existing shares, cash to sellers). Secondary buys a bigger stake but does not make the company worth more.

At exit, net debt is deducted, a 10% management option pool dilutes everyone, and the investor receives its share.

## Files

| Path | What it is |
|---|---|
| `model/growth_equity_returns.xlsx` | The model: assumptions, forecast, deal, returns, sensitivities, value bridge, checks |
| `src/returns.py` | The same logic in Python, plus the simulation |
| `build_model.py`, `make_charts.py` | Generate the workbook and charts |
| `tests/` | Hand-worked example, bridge reconciliation, Excel against Python |

To use the model, open the workbook and change the blue cells on the Assumptions tab.

```bash
pip install -r requirements.txt
python -m pytest
```

After running `build_model.py`, open and save the workbook in Excel before running the tests, so that its formulas are calculated.

## Limitations

- Every input is illustrative and none comes from a real company or transaction.
- No interim dividends, fees, deal costs or follow-on rounds.
- Growth spend is treated as not tax deductible, and cash earns no interest.
- All surplus cash is assumed to be valued pound for pound at exit.

## Note

Built with AI coding agents. For education only: not investment advice, and not affiliated with any investor.
