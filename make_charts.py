"""Draw the README charts from the model's own output."""
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np

from src.returns import CASES, Deal, bridge, returns, simulate

INK, MUTED, BLUE, RED, GREY = "#191919", "#666666", "#257de0", "#dc3c3d", "#8a8f98"
plt.rcParams.update({"font.family": "DejaVu Sans", "font.size": 10, "text.color": INK,
                     "axes.edgecolor": "#cccccc", "xtick.color": MUTED, "ytick.color": MUTED})
deal, base = Deal(), CASES["Base"]


def frame(title, sub):
    fig, ax = plt.subplots(figsize=(8, 4.4), dpi=160)
    ax.spines[["top", "right", "left"]].set_visible(False)
    ax.set_yticks([])
    fig.text(0.04, 0.94, title, size=13, weight="bold")
    fig.text(0.04, 0.885, sub, size=9.5, color=MUTED)
    fig.subplots_adjust(left=0.04, right=0.97, top=0.82, bottom=0.13)
    return fig, ax


parts = {k: v for k, v in bridge(deal, base).items() if abs(v) > 1e-9}
out = returns(deal, base)
fig, ax = frame("Almost all of the base case return comes from growing profit",
                f"Investor value, £m, base case, {deal.exit_year}-year hold")
labels, run = ["Invested"] + list(parts) + ["Proceeds"], deal.investment
ax.bar(0, run, 0.6, color=GREY)
ax.text(0, run + 0.4, f"{run:.1f}", ha="center")
for i, v in enumerate(parts.values(), 1):
    ax.bar(i, abs(v), 0.6, bottom=min(run, run + v), color=BLUE if v > 0 else RED)
    ax.plot([i - 0.7, i + 0.3], [run, run], color="#bbbbbb", lw=0.8)
    ax.text(i, max(run, run + v) + 0.4, f"{v:+.1f}", ha="center")
    run += v
ax.bar(len(labels) - 1, out["proceeds"], 0.6, color=GREY)
ax.text(len(labels) - 1, out["proceeds"] + 0.4, f"{out['proceeds']:.1f}", ha="center")
ax.set_xticks(range(len(labels)), labels)
ax.tick_params(length=0)
ax.set_ylim(0, 27)
fig.savefig("charts/value_bridge.png")

m = simulate(deal, base)
fig, ax = frame(f"{(m >= 2).mean():.0%} of simulated outcomes at least double the money",
                "20,000 simulated money multiples around the base case. Volatilities are illustrative.")
bins = np.arange(0, 5.51, 0.1)
n, edges, bars = ax.hist(m, bins=bins, color=BLUE, edgecolor="white", lw=0.8)
for b, e in zip(bars, edges):
    if e < 1.95:
        b.set_facecolor("#b6d5f8")
top = n.max()
ax.axvline(2, color=INK, lw=1)
ax.text(2.04, top * 1.08, "2.0x", weight="bold")
ax.axvline(1, color=RED, lw=1)
ax.text(0.96, top * 1.08, "1.0x: money back", ha="right")
ax.set_ylim(0, top * 1.18)
ax.set_xlim(0, 5)
ax.set_xticks(range(6), [f"{x}x" for x in range(6)])
ax.set_xlabel("Money multiple (MOIC)", color=MUTED)
fig.savefig("charts/simulation.png")
