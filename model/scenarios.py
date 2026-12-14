"""
Scenarios, two-way sensitivity and calendar timing (ENMGT 5200 final report).

Extends risk_analysis.py, using the same DCF, the same learning curve and the same workbook inputs:

  1. Scenario table. Policy (PTC phase-down, no PTC, ITC instead of PTC), investor hurdle (10%, 12%),
     technology (slow learning, negative learning, surface-plant learning, more MW per well with
     Fervo's 3.0 well design), and combined downside and upside cases. Each scenario is run
     deterministically (base inputs) and through the 5,000 Monte Carlo draws in mc_draws.csv.
  2. Two-way grid. Break-even installed cost over PPA price x target IRR.
  3. Required trajectory. Installed $/kW vs cumulative wells drilled, compared with the break-even cost
     at 6-12% hurdles and placed on a calendar using Fervo's disclosed build plan.

Run:  python risk_analysis.py  then  python scenarios.py      (from the model folder)
      Set EGS_WORKBOOK to point at a recalculated copy of the workbook if needed (see README).
Out:  scenario_results.json, scenarios.csv, twoway_breakeven.csv, figures/twoway_breakeven.png,
      figures/cost_trajectory.png
"""
import csv
import json
import os

import numpy as np
import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
import matplotlib.ticker as mt  # noqa: E402

import risk_analysis as ra  # noqa: E402  (reads the workbook inputs on import)

HERE = ra.HERE
FIG_DIR = ra.FIG_DIR
RAW = ra.RAW
NAVY, RED, GREY, LIGHT = ra.NAVY, ra.RED, ra.GREY, ra.LIGHT

# ---------------------------------------------------------------- reference values from the workbook
C_REF = RAW["Capex_PhaseI"]["base"]        # $7,000/kW, Cape Phase I installed cost
C_CG400 = RAW["Capex_CG400"]["base"]       # $5,500/kW, Fervo target for Cape Google 400
C_LT = RAW["Capex_LT"]["base"]             # $3,000/kW, Fervo long-term target
LR_FIT = RAW["_fitted_LR"]                 # 34.8% per doubling, fitted to Fervo's 8 wells
SUB = RAW["Sub_Share"]["base"]             # 35% subsurface share of installed cost (DOE Liftoff)
N_REF = RAW["N_Ref"]["base"]               # ~30 wells behind the Phase I cost
WELLS_BLOCK = RAW["Wells_Block"]["base"]   # 9 wells per 50 MW GeoBlock
MW_BLOCK = RAW["Plant_MW"]["base"]

# ---------------------------------------------------------------- calendar: Fervo's disclosed build plan
# (year, cumulative wells). Sources: 424B4 ("over 25 wells drilled" by May 2026, Phase I ~100 MW);
# Q3 2026 release (Cape Google 400 = 8 GeoBlocks, drilling ~18% complete, full capacity by end-2028);
# Q3 2026 10-Q (1,054 MW contracted; remaining Phase II PPAs delivered in the early 2030s).
PLAN_PATH = [
    (2026.5, N_REF),                                    # Phase I wells drilled
    (2028.5, N_REF + 8 * WELLS_BLOCK),                  # + Cape Google 400 (8 blocks)  -> ~102 wells
    (2031.5, N_REF + 8 * WELLS_BLOCK + 11 * WELLS_BLOCK),  # + rest of 1,054 MW contracted (~11 blocks) -> ~201
]
PLAN_PACE_AFTER = 11 * WELLS_BLOCK / 3.0                # ~33 wells/yr after 2031 (extrapolation)
HIST_PACE = 10.0                                        # ~25 wells in 2.5 years before the IPO (424B4)
N_CG400 = PLAN_PATH[1][1]


def year_at_wells(n, path="plan"):
    """Calendar year at which Fervo's cumulative wells reach n (vectorised). inf stays inf."""
    n = np.asarray(n, float)
    t0, n0 = PLAN_PATH[0]
    if path == "historical":
        return np.where(np.isfinite(n), t0 + np.maximum(n - n0, 0) / HIST_PACE, np.inf)
    ts = np.array([p[0] for p in PLAN_PATH])
    ns = np.array([p[1] for p in PLAN_PATH])
    inside = np.interp(np.minimum(n, ns[-1]), ns, ts)
    beyond = ts[-1] + np.maximum(n - ns[-1], 0) / PLAN_PACE_AFTER
    y = np.where(n <= ns[-1], inside, beyond)
    return np.where(np.isfinite(n), np.where(n <= n0, t0, y), np.inf)


# ---------------------------------------------------------------- learning curve with MW-per-well gain
def effective_curve(sub_share, mw_gain):
    """More MW per well (gain g) cuts subsurface $/kW by 1/(1+g) for new GeoBlocks. Rewrite as an
    equivalent (cost_ref, sub_share) pair so risk_analysis.cost_at_wells / wells_to_breakeven still apply:
        C(N) = C_ref*[ s/(1+g)*(N/N_ref)^b_s + (1-s)*(N/N_ref)^b_p ]."""
    sub_eff = sub_share / (1 + mw_gain)
    cost_ref = C_REF * (sub_eff + 1 - sub_share)
    return cost_ref, sub_eff / (sub_eff + 1 - sub_share)


def cost_at(N, lr_sub=LR_FIT, sub_share=SUB, n_ref=N_REF, lr_surf=0.0, mw_gain=0.0):
    cref, s = effective_curve(sub_share, mw_gain)
    return ra.cost_at_wells(N, lr_sub, s, n_ref, lr_surf, cref)


def wells_needed(target_kw, lr_sub=LR_FIT, sub_share=SUB, n_ref=N_REF, lr_surf=0.0, mw_gain=0.0):
    cref, s = effective_curve(sub_share, mw_gain)
    return ra.wells_to_breakeven(target_kw, lr_sub, s, n_ref, lr_surf, cref)


# ---------------------------------------------------------------- scenarios
# econ = overrides of workbook inputs; learn = overrides of the learning curve; all else at base.
SCENARIOS = [
    ("base", "Base case", "Fitted learning (34.8%), $30/MWh PTC, 8% hurdle", {}, {}),
    ("ptc_half", "PTC at 50%", "Construction starts in 2035 (OBBBA phase-down)", {"PTC_Rate": 15.0}, {}),
    ("no_ptc", "No PTC", "Construction starts 2036 or later, or credit repealed", {"PTC_Rate": 0.0}, {}),
    ("itc", "30% ITC instead of PTC", "Elect 48E investment credit (base rate with prevailing wage)",
     {"ITC_On": 1.0, "ITC_Rate": 0.30}, {}),
    ("hurdle10", "10% hurdle", "First-of-a-kind risk premium", {"Target_IRR": 0.10}, {}),
    ("hurdle12", "12% hurdle", "High first-of-a-kind risk premium", {"Target_IRR": 0.12}, {}),
    ("lr_atb", "Slow learning (18%)", "NREL ATB pre-drill learning rate instead of Fervo fit", {}, {"lr_sub": 0.18}),
    ("lr_neg", "Negative learning (-18%)", "Stress case: costs rise with experience, close to the global hydrothermal rate of -20% (Mueller et al. 2026)",
     {}, {"lr_sub": -0.18}),
    ("surface10", "Surface learning 10%", "Power-plant cost falls 10% per doubling", {}, {"lr_surf": 0.10}),
    ("mw30", "3.0 design: +30% MW/well", "Longer laterals and hotter rock raise output per well", {},
     {"mw_gain": 0.30}),
    ("downside", "Combined downside", "No PTC + 10% hurdle + slow learning (18%)",
     {"PTC_Rate": 0.0, "Target_IRR": 0.10}, {"lr_sub": 0.18}),
    ("upside", "Combined upside", "+30% MW/well + 10% surface learning (PTC kept)", {},
     {"mw_gain": 0.30, "lr_surf": 0.10}),
]

LEARN_KEYS = ("lr_sub", "sub_share", "n_ref", "lr_surf", "mw_gain")


def deterministic(econ, learn):
    p = {**ra.base_params(), **econ}
    be = float(ra.dcf(p)["breakeven_kW"][0])
    lk = {k: v for k, v in learn.items() if k in LEARN_KEYS}
    n_be = float(wells_needed(np.array([be]), **lk)[0])
    n_cg = float(wells_needed(np.array([C_CG400]), **lk)[0])
    n_lt = float(wells_needed(np.array([C_LT]), **lk)[0])
    cost_cg400 = float(cost_at(N_CG400, **lk))
    r_cg = ra.dcf(p, capex_kw=cost_cg400)
    r55 = ra.dcf(p, capex_kw=C_CG400)
    r70 = ra.dcf(p, capex_kw=C_REF)
    floor = float(cost_at(1e9, **lk))
    return {"breakeven_kW": be, "wells_to_breakeven": n_be, "MW_to_breakeven": n_be / WELLS_BLOCK * MW_BLOCK,
            "year_plan": float(year_at_wells(n_be)), "year_hist": float(year_at_wells(n_be, "historical")),
            "model_cost_at_CG400": cost_cg400, "irr_at_model_CG400": float(r_cg["irr"][0]),
            "irr_7000": float(r70["irr"][0]), "irr_5500": float(r55["irr"][0]),
            "wells_to_5500": n_cg, "wells_to_3000": n_lt, "cost_floor_kW": floor}


def load_mc():
    with open(os.path.join(HERE, "mc_draws.csv")) as f:
        rows = list(csv.DictReader(f))
    return {k: np.array([float(r[k]) for r in rows]) for k in rows[0]}


MC_ECON = ("Cap_Factor", "Output_Decline", "PPA_Price", "PPA_Esc", "PPA_Term", "Merchant_Price",
           "Inflation", "OM_kW", "PTC_Rate", "Capex_Share_Ym1")


def monte_carlo(mc, econ, learn):
    """Re-run the stored Monte Carlo draws with scenario overrides. A PTC override scales the drawn credit
    (draws that already lost the credit stay at $0), so policy risk is kept on top of the scenario."""
    p = ra.base_params()
    for k in MC_ECON:
        p[k] = mc[k]
    for k, v in econ.items():
        if k == "PTC_Rate":
            p[k] = mc["PTC_Rate"] * (v / RAW["PTC_Rate"]["base"])
        else:
            p[k] = v
    be = ra.dcf(p)["breakeven_kW"]
    lr_sub = np.full(be.shape, learn["lr_sub"]) if "lr_sub" in learn else mc["LR_sub"]
    lr_surf = np.full(be.shape, learn["lr_surf"]) if "lr_surf" in learn else mc["Surface_LR"]
    g = learn.get("mw_gain", 0.0)
    cref, s = effective_curve(mc["Sub_Share"], g)
    wells = ra.wells_to_breakeven(be, lr_sub, s, mc["N_Ref"], lr_surf, cref)
    r55 = ra.dcf(p, capex_kw=C_CG400)
    yr = year_at_wells(wells)
    return {"breakeven_kW": be, "wells": wells, "year_plan": yr, "year_hist": year_at_wells(wells, "historical"),
            "summary": {"breakeven_p50": float(np.median(be)),
                        "breakeven_p5": float(np.percentile(be, 5)),
                        "breakeven_p95": float(np.percentile(be, 95)),
                        "prob_meets_hurdle_at_5500": float(np.mean(r55["npv"] >= 0)),
                        "prob_breakeven_by_CG400": float(np.mean(wells <= N_CG400 + 1e-9)),
                        "prob_breakeven_by_2028": float(np.mean(yr <= 2028.5)),
                        "prob_breakeven_by_2031": float(np.mean(yr <= 2031.5)),
                        "prob_never": float(np.mean(~np.isfinite(wells)))}}


# ---------------------------------------------------------------- two-way grid
GRID_PPA = np.arange(70, 145, 5.0)
GRID_IRR = np.round(np.arange(0.05, 0.1301, 0.005), 4)


def twoway():
    P, R = np.meshgrid(GRID_PPA, GRID_IRR)
    p = {**ra.base_params(), "PPA_Price": P.ravel(), "Target_IRR": R.ravel()}
    return ra.dcf(p)["breakeven_kW"].reshape(R.shape)


def plot_twoway(Z, path):
    fig, ax = plt.subplots(figsize=(8.5, 4.6))
    ext = [GRID_PPA[0] - 2.5, GRID_PPA[-1] + 2.5, GRID_IRR[0] * 100 - 0.25, GRID_IRR[-1] * 100 + 0.25]
    # drawn as vector cells (not an image) so the grid stays sharp when the figure is enlarged
    xe = np.linspace(ext[0], ext[1], len(GRID_PPA) + 1)
    ye = np.linspace(ext[2], ext[3], len(GRID_IRR) + 1)
    im = ax.pcolormesh(xe, ye, Z, cmap="Blues", vmin=2000, vmax=11000, edgecolors="face", linewidth=0.2)
    cs = ax.contour(GRID_PPA, GRID_IRR * 100, Z, levels=[C_CG400, C_REF], colors=[NAVY, RED], linewidths=1.8)
    ax.clabel(cs, fmt={C_CG400: "$5,500 (Cape Google 400 target)", C_REF: "$7,000 (Phase I)"}, fontsize=8.5)
    ax.plot(RAW["PPA_Price"]["base"], RAW["Target_IRR"]["base"] * 100, "o", color="white", mec="black", ms=8)
    ax.annotate(f"Base case\n${ra.dcf(ra.base_params())['breakeven_kW'][0]:,.0f}/kW",
                (RAW["PPA_Price"]["base"], RAW["Target_IRR"]["base"] * 100), xytext=(10, 12),
                textcoords="offset points", fontsize=8.5)
    cb = fig.colorbar(im, ax=ax, pad=0.02)
    cb.set_label("Break-even installed cost ($/kW)")
    cb.ax.yaxis.set_major_formatter(mt.StrMethodFormatter("${x:,.0f}"))
    ax.set_xlabel("PPA price, year 1 ($/MWh)")
    ax.set_ylabel("Target IRR / hurdle rate (%)")
    ax.set_title("Break-even installed cost by PPA price and hurdle rate", loc="left", fontweight="bold")
    ax.text(0.0, -0.2, "Lines: break-even equals a Fervo cost milestone. Above a line, a GeoBlock built at that cost\n"
            "earns less than the hurdle.", transform=ax.transAxes, fontsize=8, color=GREY, va="top")
    fig.tight_layout()
    fig.savefig(path, dpi=600)
    fig.savefig(os.path.splitext(path)[0] + ".svg", dpi=600)  # vector copy, stays sharp in Word and PDF
    plt.close(fig)


# ---------------------------------------------------------------- trajectory figure
def plot_trajectory(mc_runs, path):
    fig, (ax, bx) = plt.subplots(1, 2, figsize=(11, 4.9), gridspec_kw={"width_ratios": [1.25, 1]})
    N = np.logspace(np.log10(N_REF), 4, 300)
    curves = [("Fitted learning 34.8% (base)", {}, NAVY, "-"),
              ("Slow learning 18% (NREL ATB)", {"lr_sub": 0.18}, GREY, "--"),
              ("+30% MW/well (3.0 design)", {"mw_gain": 0.30}, "#2E75B6", "-."),
              ("+30% MW/well and 10% surface learning", {"mw_gain": 0.30, "lr_surf": 0.10}, "#548235", ":")]
    for lab, kw, c, ls in curves:
        ax.plot(N, cost_at(N, **kw), color=c, ls=ls, lw=2, label=lab)
    for h, c in ((0.06, "#A6A6A6"), (0.08, RED), (0.10, "#C55A11"), (0.12, "#7F6000")):
        be = ra.dcf({**ra.base_params(), "Target_IRR": h})["breakeven_kW"][0]
        ax.axhline(be, color=c, lw=1, ls=(0, (4, 2)))
        ax.text(N[-1], be, f" break-even @ {h:.0%}\n ${be:,.0f}", color=c, fontsize=7.5, va="center", ha="left")
    for n, lab in ((N_REF, "Phase I\nmid-2026"), (N_CG400, "Cape Google 400\n~mid-2028"),
                   (PLAN_PATH[2][1], "All 1,054 MW\ncontracted ~2031")):
        ax.axvline(n, color=GREY, lw=0.8, ls=":")
        ax.text(n * 1.035, 1600, lab.replace("\n", ", "), fontsize=7, color=GREY, va="bottom", rotation=90)
    ax.plot([N_CG400], [C_CG400], marker="*", ms=12, color="black", ls="none", label="Fervo target $5,500 (CG400)")
    ax.set_xscale("log")
    ax.set_ylim(1500, 8200)
    ax.yaxis.set_major_formatter(mt.StrMethodFormatter("${x:,.0f}"))
    ax.xaxis.set_major_formatter(mt.FuncFormatter(lambda v, _: f"{v:,.0f}"))
    ax.set_xlabel("Cumulative EGS wells drilled by Fervo (log scale)")
    ax.set_ylabel("Installed cost of a new GeoBlock ($/kW)")
    ax.set_title("(a) Cost trajectory vs break-even", loc="left", fontweight="bold")
    ax.legend(frameon=False, fontsize=7.5, loc="upper center", bbox_to_anchor=(0.5, -0.17), ncol=2)

    yrs = np.linspace(2026, 2036, 400)
    for key, lab, c, ls in (("base", "Base case", NAVY, "-"), ("no_ptc", "No PTC", RED, "--"),
                            ("hurdle10", "10% hurdle", "#C55A11", "-."), ("downside", "Combined downside", "black", ":"),
                            ("mw30", "+30% MW/well", "#2E75B6", "-")):
        y = mc_runs[key]["year_plan"]
        bx.plot(yrs, [(y <= t).mean() for t in yrs], color=c, ls=ls, lw=2, label=lab)
    yh = mc_runs["base"]["year_hist"]
    bx.plot(yrs, [(yh <= t).mean() for t in yrs], color=NAVY, ls=(0, (1, 1)), lw=1.5,
            label="Base case, historical pace (10 wells/yr)")
    bx.axvline(2028.5, color=GREY, lw=0.8, ls=":")
    bx.text(2028.6, 0.97, "Cape Google 400\ndrilled", fontsize=7, color=GREY, va="top")
    bx.set_ylim(0, 1)
    bx.yaxis.set_major_formatter(mt.PercentFormatter(1.0, decimals=0))
    bx.set_xlabel("Year (Fervo's disclosed build plan)")
    bx.set_ylabel("P(new GeoBlock cost ≤ break-even)")
    bx.set_title("(b) When does a new GeoBlock break even?", loc="left", fontweight="bold")
    bx.legend(frameon=False, fontsize=7.5, loc="upper center", bbox_to_anchor=(0.5, -0.17), ncol=2)
    fig.text(0.005, 0.005, "(a) Base inputs; subsurface share 35%, N_ref = 30 wells. (b) 5,000 Monte Carlo draws "
             "incl. learning-rate, subsurface-share and N_ref uncertainty; wells mapped to years with Fervo's build plan.",
             fontsize=7.5, color="#595959")
    fig.tight_layout(rect=(0, 0.04, 1, 1))
    fig.savefig(path, dpi=600)
    fig.savefig(os.path.splitext(path)[0] + ".svg", dpi=600)  # vector copy, stays sharp in Word and PDF
    plt.close(fig)


# ---------------------------------------------------------------- main
def main():
    os.makedirs(FIG_DIR, exist_ok=True)
    mc = load_mc()
    out, mc_runs, table = {"scenarios": []}, {}, []
    for key, name, desc, econ, learn in SCENARIOS:
        d = deterministic(econ, learn)
        m = monte_carlo(mc, econ, learn)
        mc_runs[key] = m
        out["scenarios"].append({"key": key, "name": name, "description": desc, "econ": econ, "learn": learn,
                                 "deterministic": d, "monte_carlo": m["summary"]})
        table.append([name, round(d["breakeven_kW"]), d["wells_to_breakeven"], d["year_plan"],
                      round(d["model_cost_at_CG400"]), d["irr_at_model_CG400"], d["wells_to_3000"],
                      m["summary"]["prob_breakeven_by_2028"], m["summary"]["prob_meets_hurdle_at_5500"]])

    Z = twoway()
    out["twoway"] = {"ppa_price": GRID_PPA.tolist(), "target_irr": GRID_IRR.tolist(), "breakeven_kW": Z.tolist()}
    out["calendar"] = {"plan_path": PLAN_PATH, "pace_after_2031": PLAN_PACE_AFTER, "historical_pace": HIST_PACE}
    with open(os.path.join(HERE, "scenario_results.json"), "w") as f:
        json.dump(out, f, indent=2, default=float)
    with open(os.path.join(HERE, "scenarios.csv"), "w", newline="") as f:
        w = csv.writer(f)
        w.writerow(["Scenario", "Break-even $/kW", "Wells to break-even", "Year (plan)", "Model $/kW at CG400",
                    "IRR at model CG400 cost", "Wells to $3,000/kW", "P(break-even by mid-2028)",
                    "P(meets hurdle at $5,500)"])
        w.writerows(table)
    with open(os.path.join(HERE, "twoway_breakeven.csv"), "w", newline="") as f:
        w = csv.writer(f)
        w.writerow(["Target IRR \\ PPA $/MWh"] + [f"{v:.0f}" for v in GRID_PPA])
        for r_, row in zip(GRID_IRR, Z):
            w.writerow([f"{r_:.1%}"] + [f"{v:.0f}" for v in row])
    plot_twoway(Z, os.path.join(FIG_DIR, "twoway_breakeven.png"))
    plot_trajectory(mc_runs, os.path.join(FIG_DIR, "cost_trajectory.png"))

    print(f"{'Scenario':28s} {'BE $/kW':>8s} {'wells':>7s} {'year':>7s} {'$/kW@CG400':>10s} {'IRR@CG400':>9s} "
          f"{'wells->3k':>9s} {'P(2028)':>8s} {'P(5.5k)':>8s}")
    for r in table:
        print(f"{r[0]:28s} {r[1]:8,d} {r[2]:7.0f} {r[3]:7.1f} {r[4]:10,d} {r[5]:9.1%} {r[6]:9.0f} {r[7]:8.0%} {r[8]:8.0%}")


if __name__ == "__main__":
    main()
