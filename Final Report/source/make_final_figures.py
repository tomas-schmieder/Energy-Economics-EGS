"""Figures 4 and 6 of the final report.

Reads the model outputs in ../../model (risk_results.json, mc_draws.csv) and writes
figures/fig_irr_tornado.png and figures/fig_mc_breakeven.png next to this script.
The styling follows model/report_figures.py so that all report figures match.

Run from anywhere:  python "Final Report/source/make_final_figures.py"
"""
import csv
import json
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mt
import numpy as np
from matplotlib.patches import Patch

HERE = Path(__file__).resolve().parent
MODEL = HERE.parent.parent / "model"
OUT = HERE / "figures"
OUT.mkdir(exist_ok=True)

NAVY, RED, GREY, LIGHT = "#1F3864", "#C00000", "#7F7F7F", "#8FAADC"
NOTE = "#595959"
plt.rcParams.update({"font.family": ["Arial", "DejaVu Sans"], "font.size": 9.5,
                     "axes.spines.top": False, "axes.spines.right": False})

R = json.loads((MODEL / "risk_results.json").read_text())
with open(MODEL / "mc_draws.csv", encoding="utf-8-sig") as f:
    DRAWS = list(csv.DictReader(f))
BE = np.array([float(r["breakeven_kW"]) for r in DRAWS])

LAB = {"Capex_kW_range": "Installed cost ($/kW)", "PPA_Price": "PPA price ($/MWh)", "PTC_Rate": "PTC ($/MWh)",
       "Output_Decline": "Output decline (/yr)", "Cap_Factor": "Capacity factor", "OM_kW": "Fixed O&M ($/kW-yr)",
       "Merchant_Price": "Post-PPA price ($/MWh)"}
FMT = {"Capex_kW_range": "${:,.0f}", "PPA_Price": "${:.0f}", "PTC_Rate": "${:.0f}", "Output_Decline": "{:.0%}",
       "Cap_Factor": "{:.0%}", "OM_kW": "${:.0f}", "Merchant_Price": "${:.0f}"}
MILESTONES = ((7000, RED, "Phase I\n$7,000"), (5500, GREY, "Cape Google 400\ntarget $5,500"),
              (3000, GREY, "Long-term\ntarget $3,000"))


def fig_irr_tornado(path, n_rows=7, target=0.08):
    T = R["tornado_irr"]
    base = T["base"]
    top = sorted(T["rows"], key=lambda r: -r["swing"])[:n_rows][::-1]
    fig, ax = plt.subplots(figsize=(8.2, 3.7), dpi=600)
    for i, r in enumerate(top):
        for v, x, col in ((r["v_low"], r["low_in"], LIGHT), (r["v_high"], r["high_in"], NAVY)):
            if abs(v - base) < 1e-9:      # the high installed cost is the base case itself
                continue
            ax.barh(i, v - base, left=base, color=col, height=0.65)
            ha = "left" if v >= base else "right"
            ax.text(v + (0.0015 if ha == "left" else -0.0015), i, FMT[r["name"]].format(x), va="center", ha=ha,
                    fontsize=8, color=GREY, bbox=dict(facecolor="white", edgecolor="none", pad=0.5))
    ax.set_yticks(range(len(top)))
    ax.set_yticklabels([LAB[r["name"]] for r in top])
    ax.axvline(base, color="black", lw=1)
    ax.axvline(target, color=RED, lw=1.2, ls="--")
    ax.text(target, len(top) - 0.38, " 8% hurdle rate", color=RED, fontsize=8, va="bottom")
    ax.text(base, len(top) - 0.38, f"Base {base:.1%} ", color="black", fontsize=8, va="bottom", ha="right")
    ax.set_ylim(-0.6, len(top) + 0.25)
    ax.set_xlim(0.03, 0.215)
    ax.xaxis.set_major_locator(mt.MultipleLocator(0.02))
    ax.xaxis.set_major_formatter(mt.PercentFormatter(1.0, decimals=0))
    ax.set_xlabel("Project IRR at $7,000/kW (unlevered, after-tax)")
    ax.legend(handles=[Patch(color=LIGHT, label="Low input"), Patch(color=NAVY, label="High input")],
              loc="lower right", frameon=False, fontsize=8)
    fig.text(0.005, 0.005, f"One-at-a-time sensitivity, {n_rows} largest of {len(T['rows'])} inputs. "
             "The high installed cost ($7,000/kW) is the base case.", fontsize=7.5, color=NOTE)
    fig.tight_layout(rect=(0, 0.03, 1, 1))
    fig.savefig(path)
    fig.savefig(Path(path).with_suffix(".svg"))  # vector copy, stays sharp in Word and PDF
    plt.close(fig)


def fig_mc_breakeven(path):
    S = R["monte_carlo"]
    q = S["breakeven_kW"]
    lo, hi = 2000, 10500
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(11, 3.9), dpi=600)

    # (a) distribution of the break-even cost
    ax1.hist(BE, bins=np.arange(lo, hi + 1, 200), color="#3A5077", edgecolor="white", linewidth=0.4)
    top = ax1.get_ylim()[1] * 1.22
    ax1.set_ylim(0, top)
    ax1.set_ylabel("Number of draws")
    ax1.set_xlabel("Break-even installed cost at 8% IRR ($/kW)")
    ax1.set_title(f"(a) Break-even cost across {S['n_draws']:,} draws", loc="left", fontweight="bold")
    ax1.text(0.985, 0.60, f"Median ${q['p50']:,.0f}\n90% interval\n${q['p5']:,.0f}–{q['p95']:,.0f}",
             transform=ax1.transAxes, ha="right", va="top", fontsize=8.5, color=NAVY)

    # (b) share of draws in which a GeoBlock built at a given cost meets the hurdle rate
    xs = np.linspace(lo, hi, 426)
    srt = np.sort(BE)
    prob = 1 - np.searchsorted(srt, xs, side="left") / len(srt)      # P(break-even >= cost)
    ax2.plot(xs, prob, color=NAVY, lw=2)
    ax2.axhline(0.5, color=GREY, lw=0.8, ls=":")
    ax2.set_ylim(0, 1.22)
    ax2.set_yticks(np.arange(0, 1.01, 0.2))
    ax2.yaxis.set_major_formatter(mt.PercentFormatter(1.0, decimals=0))
    ax2.set_ylabel("Probability that IRR ≥ 8%")
    ax2.set_xlabel("Installed cost of the GeoBlock ($/kW)")
    ax2.set_title("(b) Probability of meeting the hurdle rate", loc="left", fontweight="bold")
    for c, col, _ in MILESTONES:
        p = float((BE >= c).mean())
        ax2.scatter([c], [p], s=42, color=col, zorder=4)
        ax2.annotate(f"{p:.0%}" if p < 0.995 else "≈100%", (c, p), xytext=(7, 5), textcoords="offset points",
                     fontsize=9, color=col, fontweight="bold")

    for ax, y in ((ax1, top), (ax2, 1.22)):
        for c, col, name in MILESTONES:
            ax.axvline(c, color=col, lw=1.1, ls="--", ymax=0.84, zorder=1)
            ax.text(c, y * 0.995, name, color=col, fontsize=7.5, ha="center", va="top", linespacing=1.05)
        ax.set_xlim(lo, hi)
        ax.xaxis.set_major_locator(mt.MultipleLocator(1000))
        ax.xaxis.set_major_formatter(mt.StrMethodFormatter("${x:,.0f}"))
    fig.text(0.005, 0.005, f"{S['n_draws']:,} Monte Carlo draws (seed {S['seed']}). "
             "(b) is the share of draws whose break-even cost is at or above the installed cost.",
             fontsize=7.5, color=NOTE)
    fig.tight_layout(rect=(0, 0.03, 1, 1))
    fig.savefig(path)
    fig.savefig(Path(path).with_suffix(".svg"))  # vector copy, stays sharp in Word and PDF
    plt.close(fig)

    # the plotted probabilities must agree with the Monte Carlo summary in risk_results.json
    for c in (7000, 5500, 3000):
        assert abs(float((BE >= c).mean()) - S[f"irr_{c}"]["prob_meets_target"]) < 5e-4, c


if __name__ == "__main__":
    fig_irr_tornado(OUT / "fig_irr_tornado.png")
    fig_mc_breakeven(OUT / "fig_mc_breakeven.png")
    print("wrote", OUT / "fig_irr_tornado.png")
    print("wrote", OUT / "fig_mc_breakeven.png")
