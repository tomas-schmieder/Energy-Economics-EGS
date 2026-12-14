"""
Two-panel figures used in the final report (ENMGT 5200). Every number is read from the model outputs, so
each figure can be regenerated and checked:
  figures/report_fig1_learning.png  (a) drilling cost per foot vs well number, (b) drilling days per well
  figures/report_fig2_risk.png      (a) break-even tornado (7 largest inputs), (b) Monte Carlo IRR at 3 costs
Run after risk_analysis.py:  python report_figures.py
"""
import csv
import json
import os

import numpy as np
import openpyxl
import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
import matplotlib.ticker as mt  # noqa: E402
from matplotlib.patches import Patch  # noqa: E402

HERE = os.path.dirname(os.path.abspath(__file__))
FIG_DIR = os.path.join(HERE, "figures")
WORKBOOK = os.environ.get("EGS_WORKBOOK", os.path.join(HERE, "EGS_Fervo_Model.xlsx"))
NAVY, RED, GREY, LIGHT = "#1F3864", "#C00000", "#7F7F7F", "#8FAADC"
plt.rcParams.update({"font.family": ["Arial", "Liberation Sans", "DejaVu Sans"], "font.size": 9.5,
                     "axes.spines.top": False, "axes.spines.right": False})


def well_data():
    """Per-well table on the Learning_Curve sheet: well #, project, days, $/ft (rows 5-12)."""
    ws = openpyxl.load_workbook(WORKBOOK, data_only=True)["Learning_Curve"]
    rows = [[ws.cell(r, c).value for c in range(1, 5)] for r in range(5, 13)]
    n = np.array([r[0] for r in rows], float)
    proj = [str(r[1]) for r in rows]
    return n, proj, np.array([r[2] for r in rows], float), np.array([r[3] for r in rows], float)


def powerfit(n, y):
    b, ln_a = np.polyfit(np.log(n), np.log(y), 1)
    r2 = np.corrcoef(np.log(n), np.log(y))[0, 1] ** 2
    return np.exp(ln_a), b, 1 - 2 ** b, r2


def fig_learning(path):
    n, proj, days, cft = well_data()
    red = np.array([p.startswith("Red") for p in proj])
    fig, axes = plt.subplots(1, 2, figsize=(11, 3.9), dpi=600)
    for ax, y, lab, ticks, fmt, title in (
            (axes[0], cft, "Drilling cost per foot (log)", [300, 400, 600, 800, 1000, 1200], "${:,.0f}",
             "(a) Drilling cost per foot vs well number"),
            (axes[1], days, "Spud-to-total-depth days (log)", [20, 30, 40, 60, 80], "{:,.0f}",
             "(b) Drilling days per well vs well number")):
        a, b, lr, r2 = powerfit(n, y)
        xx = np.linspace(1, 8, 100)
        ax.plot(xx, a * xx ** b, color=NAVY, lw=2, label=f"Fit: LR = {lr:.1%} per doubling, R² = {r2:.2f}")
        ax.scatter(n[red], y[red], s=45, color=LIGHT, edgecolor=NAVY, zorder=3, label="Project Red (NV)")
        ax.scatter(n[~red], y[~red], s=45, color=NAVY, zorder=3, label="Cape Station (UT)")
        ax.set_xscale("log")
        ax.set_yscale("log")
        ax.minorticks_off()
        ax.set_xticks(range(1, 9))
        ax.set_xticklabels(range(1, 9))
        ax.set_yticks(ticks)
        ax.set_yticklabels([fmt.format(t) for t in ticks])
        ax.set_ylim(min(ticks) * 0.9, max(ticks) * 1.1)
        ax.set_xlabel("Cumulative horizontal wells, n (log)")
        ax.set_ylabel(lab)
        ax.set_title(title, loc="left", fontweight="bold")
        ax.legend(frameon=False, fontsize=8.5, loc="lower left")
    fig.text(0.005, 0.005, "Per-well data digitized from El-Sadi et al. (2024), Figs. 1, 2 and 4 (approx. ±5%). "
             "LR = 1 – 2^b from a log-log least-squares fit.", fontsize=7.5, color="#595959")
    fig.tight_layout(rect=(0, 0.03, 1, 1))
    fig.savefig(path)
    fig.savefig(os.path.splitext(path)[0] + ".svg")  # vector copy, stays sharp in Word and PDF
    plt.close(fig)


FMT = {"Target_IRR": "{:.0%}", "PPA_Price": "${:.0f}", "PTC_Rate": "${:.0f}", "Output_Decline": "{:.0%}",
       "Cap_Factor": "{:.0%}", "OM_kW": "${:.0f}", "Merchant_Price": "${:.0f}"}
LAB = {"Target_IRR": "Target IRR", "PPA_Price": "PPA price ($/MWh)", "PTC_Rate": "PTC ($/MWh)",
       "Output_Decline": "Output decline (/yr)", "Cap_Factor": "Capacity factor", "OM_kW": "Fixed O&M ($/kW-yr)",
       "Merchant_Price": "Post-PPA price ($/MWh)"}


def fig_risk(path):
    R = json.load(open(os.path.join(HERE, "risk_results.json")))
    with open(os.path.join(HERE, "mc_draws.csv")) as f:
        rows = list(csv.DictReader(f))
    mc = {k: np.array([float(r[k]) for r in rows]) for k in rows[0]}
    T = R["tornado_breakeven"]
    base = T["base"]
    top = sorted(T["rows"], key=lambda r: -r["swing"])[:7][::-1]
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(11, 3.9), dpi=600, gridspec_kw={"width_ratios": [1, 1.05]})
    for i, r in enumerate(top):
        lo, hi = r["v_low"], r["v_high"]
        ax1.barh(i, lo - base, left=base, color=LIGHT, height=0.65)
        ax1.barh(i, hi - base, left=base, color=NAVY, height=0.65)
        for v, x in ((lo, r["low_in"]), (hi, r["high_in"])):
            ha = "left" if v >= base else "right"
            ax1.text(v + (40 if ha == "left" else -40), i, FMT[r["name"]].format(x), va="center", ha=ha,
                     fontsize=8, color=GREY, bbox=dict(facecolor="white", edgecolor="none", pad=0.5))
    ax1.set_yticks(range(len(top)))
    ax1.set_yticklabels([LAB[r["name"]] for r in top])
    ax1.axvline(base, color="black", lw=1)
    ax1.axvline(7000, color=RED, lw=1.2, ls="--")
    ax1.text(7000, len(top) - 0.35, " Phase I $7,000", color=RED, fontsize=8, va="bottom")
    ax1.set_ylim(-0.6, len(top) + 0.3)
    ax1.set_xlim(4000, 8900)
    ax1.xaxis.set_major_formatter(mt.StrMethodFormatter("${x:,.0f}"))
    ax1.set_xlabel("Break-even installed cost at 8% IRR ($/kW)")
    ax1.set_title(f"(a) Break-even drivers (base ${base:,.0f}/kW)", loc="left", fontweight="bold")
    ax1.legend(handles=[Patch(color=LIGHT, label="Low input"), Patch(color=NAVY, label="High input")],
               loc="lower right", frameon=False, fontsize=8)
    S = R["monte_carlo"]
    bins = np.linspace(0, 0.30, 61)
    for k, col, name in (("7000", RED, "$7,000/kW"), ("5500", GREY, "$5,500/kW"), ("3000", NAVY, "$3,000/kW")):
        x = np.clip(np.nan_to_num(mc[f"irr_{k}"], nan=0), 0, 0.30)
        ax2.hist(x, bins=bins, alpha=0.55, color=col,
                 label=f"{name}: P(≥8%) = {S['irr_' + k]['prob_meets_target']:.0%}")
    ax2.axvline(0.08, color="black", ls="--", lw=1)
    ax2.xaxis.set_major_formatter(mt.PercentFormatter(1.0, decimals=0))
    ax2.set_xlabel("Project IRR (unlevered, after-tax)")
    ax2.set_ylabel("Number of draws")
    ax2.set_title("(b) IRR distribution at Fervo's cost milestones", loc="left", fontweight="bold")
    ax2.legend(frameon=False, fontsize=8.5, loc="upper right")
    fig.text(0.005, 0.005, f"(a) One-at-a-time sensitivity, 7 largest of {len(T['rows'])} inputs. "
             f"(b) {S['n_draws']:,} Monte Carlo draws; IRRs outside 0–30% shown in end bins.",
             fontsize=7.5, color="#595959")
    fig.tight_layout(rect=(0, 0.03, 1, 1))
    fig.savefig(path)
    fig.savefig(os.path.splitext(path)[0] + ".svg")  # vector copy, stays sharp in Word and PDF
    plt.close(fig)


if __name__ == "__main__":
    os.makedirs(FIG_DIR, exist_ok=True)
    fig_learning(os.path.join(FIG_DIR, "report_fig1_learning.png"))
    fig_risk(os.path.join(FIG_DIR, "report_fig2_risk.png"))
    print("saved report_fig1_learning.png, report_fig2_risk.png")
