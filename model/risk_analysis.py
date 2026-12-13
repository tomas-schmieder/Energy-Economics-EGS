"""
Risk analysis for the EGS / Fervo Energy model (CEE/ENMGT 5200 final project).

What it does
  1. Reads every input (Base / Low / High) from EGS_Fervo_Model.xlsx -> Inputs sheet,
     using the workbook's defined names, so the workbook stays the single source of truth.
  2. Re-implements the DCF sheet in numpy (same formulas, row for row) and checks that
     it reproduces the workbook's IRR, NPV and break-even $/kW.
  3. Tornado charts: one-at-a-time swings of each input from Low to High for
       (a) break-even installed cost ($/kW) at the target IRR  -- the project question
       (b) project IRR at the Phase I installed cost ($7,000/kW)
  4. Monte Carlo (10,000 draws): samples the uncertain inputs jointly and reports
       - distribution of break-even $/kW
       - distribution of IRR at $7,000, $5,500 and $3,000/kW
       - probability each cost level meets the target IRR
       - cumulative wells Fervo must drill before break-even is reached
         (learning curve with uncertain learning rate, subsurface share, N_ref)

Since v2 the tornado and Monte Carlo live in the workbook as formulas (Tornado, Monte_Carlo sheets).
This script is now an independent cross-check: it re-computes every Monte Carlo draw from the SAME stored
uniforms and stops if any break-even differs from Excel's. It also draws report-quality PNG versions of the charts.

Run:   python risk_analysis.py            (from the model folder; open/recalculate the workbook in Excel first)
Out:   figures/*.png, risk_results.json, mc_draws.csv
"""
import json
import os
import sys

import numpy as np
import openpyxl
import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402

HERE = os.path.dirname(os.path.abspath(__file__))
# EGS_WORKBOOK lets you point at a recalculated copy (e.g. from LibreOffice) without overwriting the Excel file
WORKBOOK = os.environ.get("EGS_WORKBOOK", os.path.join(HERE, "EGS_Fervo_Model.xlsx"))
FIG_DIR = os.path.join(HERE, "figures")

N_DRAWS = 10_000
SEED = 5200                 # fixed seed -> reproducible results
P_CREDIT = 0.90             # probability the $30/MWh PTC is received (policy risk; see notes)
YEARS = np.arange(-1, 31)   # year -1 and 0 = construction, 1..30 = operations

# Colors used in every figure (navy = base / actual, red = target / threshold)
NAVY, RED, GREY, LIGHT = "#1F3864", "#C00000", "#7F7F7F", "#8EA9DB"
plt.rcParams.update({"font.family": ["Arial", "Liberation Sans", "DejaVu Sans"], "font.size": 10, "axes.spines.top": False,
                     "axes.spines.right": False})


# ============================================================ 1. read inputs
def read_inputs(path):
    """Return {name: {'base','low','high'}} for every defined name on the Inputs sheet,
    plus the MACRS vector and the fitted learning-curve exponent."""
    wb = openpyxl.load_workbook(path, data_only=True)   # cached values (workbook was recalculated in Excel)
    out = {}
    for nm, dn in wb.defined_names.items():
        sheet, ref = dn.attr_text.split("!")
        if sheet != "Inputs":
            continue
        ref = ref.replace("$", "")
        ws = wb[sheet]
        if ":" in ref:                                  # MACRS range
            a, b = ref.split(":")
            col, r0, r1 = a[0], int(a[1:]), int(b[1:])
            out[nm] = np.array([ws[f"{col}{r}"].value for r in range(r0, r1 + 1)], dtype=float)
            continue
        r = int(ref[1:])
        base, low, high = (ws.cell(r, c).value for c in (2, 3, 4))
        out[nm] = {"base": base,
                   "low": base if low is None else low,
                   "high": base if high is None else high}
    lc = wb["Learning_Curve"]
    out["_fitted_LR"] = lc["N7"].value                  # $/ft learning rate, all 8 wells
    out["_check"] = {n: wb[wb.defined_names[n].attr_text.split("!")[0]][
        wb.defined_names[n].attr_text.split("!")[1].replace("$", "")].value
        for n in ("Project_IRR", "Project_NPV", "Breakeven_kW")}
    return out


RAW = read_inputs(WORKBOOK)
MACRS = RAW["MACRS"]


def base_params():
    p = {k: v["base"] for k, v in RAW.items() if isinstance(v, dict) and "base" in v}
    p["Capex_kW"] = p["Capex_PhaseI"]                   # base case = scenario 1 (Phase I)
    return p


# ============================================================ 2. DCF (vectorised)
def dcf(p, capex_kw=None):
    """Vectorised copy of the DCF sheet. Every entry of p may be a scalar or an array of
    shape (n,). Returns dict with A (PV operating), F (capex factor), cash flows, etc."""
    def col(x):                                         # scalar/array -> (n,1) for broadcasting over years
        return np.asarray(x, dtype=float).reshape(-1, 1)

    y = YEARS.reshape(1, -1)
    t = np.maximum(y - 1, 0)
    mw = col(p["Plant_MW"])
    op = ((y >= 1) & (y <= col(p["Plant_Life"]))).astype(float)
    ppa = ((y >= 1) & (y <= col(p["PPA_Term"]))).astype(float) * op
    fac = op * (1 - col(p["Output_Decline"])) ** t
    gen = mw * 8760 * fac * col(p["Cap_Factor"])
    infl = (1 + col(p["Inflation"])) ** t
    price = ppa * (1 + col(p["PPA_Esc"])) ** t * col(p["PPA_Price"]) + (op - ppa) * col(p["Merchant_Price"]) * infl
    rev = gen * price
    roy = op * np.where(y <= 10, col(p["Royalty_1"]), col(p["Royalty_2"]))
    om = op * col(p["OM_kW"]) * mw * 1000 * infl
    ebitda = rev * (1 - roy) - om
    tax_rate = col(p["Tax_Rate"])
    itc_on = col(p.get("ITC_On", 0.0))                  # 1 if ITC elected (base: PTC)
    ptc_rate = (1 - itc_on) * ((y >= 1) & (y <= col(p["PTC_Years"]))) * col(p["PTC_Rate"]) * infl * op
    ptc = gen * ptc_rate
    r = col(p["Target_IRR"])
    df = 1 / (1 + r) ** y

    macrs = np.zeros(len(YEARS))
    macrs[2:2 + len(MACRS)] = MACRS                     # years 1..6
    pv_macrs = (macrs.reshape(1, -1) * df).sum(axis=1, keepdims=True)

    A = ((ebitda * df).sum(axis=1, keepdims=True) * (1 - tax_rate) + (ptc * df).sum(axis=1, keepdims=True))
    s = col(p["Capex_Share_Ym1"])
    itc = itc_on * col(p["ITC_Rate"])
    F = s * (1 + r) + (1 - s) - itc / (1 + r) - tax_rate * (1 - 0.5 * itc) * pv_macrs
    be_kw = A / F / (mw * 1000)                         # break-even installed cost, $/kW

    out = {"A": A.ravel(), "F": F.ravel(), "breakeven_kW": be_kw.ravel()}
    if capex_kw is not None:
        basis = col(capex_kw) * mw * 1000
        capex = -basis * np.where(y == -1, s, np.where(y == 0, 1 - s, 0.0))
        dep = -macrs.reshape(1, -1) * basis * (1 - 0.5 * itc)
        tax = -(ebitda + dep) * tax_rate
        itc_cf = np.where(y == 1, itc * basis, 0.0)
        fcf = ebitda + capex + tax + ptc + itc_cf
        out["fcf"] = fcf
        out["npv"] = (fcf * df).sum(axis=1)
        out["irr"] = irr(fcf)
    return out


def irr(cf, iters=80):
    """Vectorised IRR by bisection. Searches [0%, 100%] first, then [-30%, 0%] for projects that
    never pay back. A narrow bracket matters: draws with negative late-life cash flow (high decline
    + high O&M) can have a second, meaningless root at a very negative rate. NaN if none found."""
    n = cf.shape[0]
    out = np.full(n, np.nan)
    for a, b in ((0.0, 1.0), (-0.3, 0.0)):
        todo = np.isnan(out)
        if todo.any():
            out[todo] = _bisect_irr(cf[todo], a, b, iters)
    return out


def _bisect_irr(cf, lo, hi, iters):
    t = YEARS.reshape(1, -1)

    def npv(rate):
        return (cf / (1 + rate.reshape(-1, 1)) ** t).sum(axis=1)

    lo = np.full(cf.shape[0], lo)
    hi = np.full(cf.shape[0], hi)
    f_lo = npv(lo)
    ok = np.sign(f_lo) != np.sign(npv(hi))
    for _ in range(iters):
        mid = (lo + hi) / 2
        f_mid = npv(mid)
        left = np.sign(f_mid) == np.sign(f_lo)
        lo = np.where(left, mid, lo)
        f_lo = np.where(left, f_mid, f_lo)
        hi = np.where(left, hi, mid)
    # IRR is reported relative to year -1 cash flows; discounting from year -1 vs year 0 gives the same rate
    return np.where(ok, (lo + hi) / 2, np.nan)


# ============================================================ 3. learning curve
def cost_at_wells(N, lr_sub, sub_share, n_ref, lr_surf, cost_ref):
    """Two-factor learning curve (same as the Learning_Curve sheet)."""
    bs, bp = np.log2(1 - lr_sub), np.log2(1 - lr_surf)
    return cost_ref * (sub_share * (N / n_ref) ** bs + (1 - sub_share) * (N / n_ref) ** bp)


def wells_to_breakeven(be, lr_sub, sub_share, n_ref, lr_surf, cost_ref, n_max=1e6):
    """Cumulative wells at which the learning-curve cost first falls to the break-even cost.
    Bisection in log(N). Returns n_ref if already below, inf if never reached by n_max."""
    be = np.asarray(be, float)
    lo = np.log(np.broadcast_to(n_ref, be.shape).astype(float))
    hi = np.full(be.shape, np.log(n_max))
    already = be >= cost_ref
    never = cost_at_wells(np.exp(hi), lr_sub, sub_share, n_ref, lr_surf, cost_ref) > be
    for _ in range(60):
        mid = (lo + hi) / 2
        above = cost_at_wells(np.exp(mid), lr_sub, sub_share, n_ref, lr_surf, cost_ref) > be
        lo = np.where(above, mid, lo)
        hi = np.where(above, hi, mid)
    n = np.exp(hi)
    n = np.where(already, n_ref, n)
    return np.where(never & ~already, np.inf, n)


# ============================================================ 4. checks vs workbook
def check_against_workbook():
    p = base_params()
    res = dcf(p, capex_kw=p["Capex_kW"])
    chk = RAW["_check"]
    rows = [("IRR", res["irr"][0], chk["Project_IRR"]),
            ("NPV ($)", res["npv"][0], chk["Project_NPV"]),
            ("Break-even ($/kW)", res["breakeven_kW"][0], chk["Breakeven_kW"])]
    print("Check vs Excel workbook (Python | Excel):")
    for lab, py, xl in rows:
        print(f"  {lab:18s} {py:16.6f} | {xl:16.6f}")
        if not np.isclose(py, xl, rtol=1e-6, atol=1e-3):
            sys.exit(f"Mismatch in {lab}: Python model does not reproduce the workbook.")
    return rows


# ============================================================ 5. tornado
# (name in workbook, label on chart, unit format). Inputs whose Low = High are skipped automatically.
TORNADO_VARS = [
    ("Cap_Factor", "Capacity factor", "{:.0%}"),
    ("Output_Decline", "Output decline (thermal drawdown)", "{:.1%}/yr"),
    ("PPA_Price", "PPA price, year 1", "${:.0f}/MWh"),
    ("PPA_Esc", "PPA escalator", "{:.1%}/yr"),
    ("PPA_Term", "PPA term", "{:.0f} yr"),
    ("Merchant_Price", "Post-PPA price", "${:.0f}/MWh"),
    ("Inflation", "Inflation", "{:.1%}"),
    ("OM_kW", "Fixed O&M", "${:.0f}/kW-yr"),
    ("PTC_Rate", "Tax credit (PTC)", "${:.0f}/MWh"),
    ("Capex_Share_Ym1", "Capex share in year -1", "{:.0%}"),
    ("Target_IRR", "Target IRR (discount rate)", "{:.0%}"),
]


def tornado(metric):
    """metric = 'breakeven' (break-even $/kW) or 'irr' (IRR at Phase I cost)."""
    p0 = base_params()

    def value(p):
        if metric == "breakeven":
            return dcf(p)["breakeven_kW"][0]
        return dcf(p, capex_kw=p["Capex_kW"])["irr"][0]

    base = value(p0)
    rows = []
    vars_ = list(TORNADO_VARS)
    if metric == "irr":                                  # IRR does not depend on the discount rate
        vars_ = [v for v in vars_ if v[0] != "Target_IRR"]
        vars_.append(("Capex_kW_range", "Installed cost", "${:,.0f}/kW"))
    for nm, lab, fmt in vars_:
        if nm == "Capex_kW_range":
            lo_in, hi_in = RAW["Capex_LT"]["base"], RAW["Capex_PhaseI"]["base"]
            key = "Capex_kW"
        else:
            lo_in, hi_in, key = RAW[nm]["low"], RAW[nm]["high"], nm
        if lo_in == hi_in:
            continue
        v_lo = value({**p0, key: lo_in})
        v_hi = value({**p0, key: hi_in})
        rows.append({"name": nm, "label": lab, "low_in": lo_in, "high_in": hi_in,
                     "fmt": fmt, "v_low": v_lo, "v_high": v_hi, "swing": abs(v_hi - v_lo)})
    rows.sort(key=lambda r: r["swing"])
    return base, rows


def plot_tornado(base, rows, metric, path):
    fig, ax = plt.subplots(figsize=(8.5, 0.45 * len(rows) + 1.6))
    scale = 1 if metric == "breakeven" else 100
    b = base * scale
    vals = [v * scale for r in rows for v in (r["v_low"], r["v_high"])]
    span = max(vals + [b]) - min(vals + [b])
    off = 0.01 * span
    for i, r in enumerate(rows):
        lo, hi = r["v_low"] * scale, r["v_high"] * scale
        # bar from base to the value at the Low input (light) and at the High input (navy)
        ax.barh(i, lo - b, left=b, color=LIGHT, edgecolor="white", height=0.7)
        ax.barh(i, hi - b, left=b, color=NAVY, edgecolor="white", height=0.7)
        labels = [(v, r["fmt"].format(x)) for v, x in ((lo, r["low_in"]), (hi, r["high_in"]))
                  if abs(v - b) > 1e-6 * max(abs(b), 1)]          # no label on a zero-length bar
        if len(labels) == 2 and (labels[0][0] - b) * (labels[1][0] - b) > 0:   # both on the same side
            far = max(labels, key=lambda t: abs(t[0] - b))[0]
            labels = [(far, f"{labels[0][1]} (low) / {labels[1][1]} (high)")]
        for v, txt in labels:
            ha = "left" if v >= b else "right"
            ax.text(v + (off if ha == "left" else -off), i, txt, va="center", ha=ha, fontsize=8, color=GREY)
    ax.set_ylim(-0.6, len(rows) + 0.1)
    ax.set_yticks(range(len(rows)))
    ax.set_yticklabels([r["label"] for r in rows])
    ax.axvline(base * scale, color="black", lw=1)
    if metric == "breakeven":
        ax.axvline(RAW["Capex_PhaseI"]["base"], color=RED, lw=1.2, ls="--")
        ax.text(RAW["Capex_PhaseI"]["base"], len(rows) - 0.45, " Phase I actual $7,000/kW", color=RED,
                fontsize=8, va="bottom")
        ax.set_xlabel("Break-even installed cost at target IRR ($/kW)")
        ax.set_title(f"What drives the break-even installed cost?  Base = ${base:,.0f}/kW", loc="left",
                     fontweight="bold")
        ax.xaxis.set_major_formatter(matplotlib.ticker.StrMethodFormatter("${x:,.0f}"))
    else:
        tgt = RAW["Target_IRR"]["base"] * 100
        ax.axvline(tgt, color=RED, lw=1.2, ls="--")
        ax.text(tgt, len(rows) - 0.45, f" Target IRR {tgt:.0f}%", color=RED, fontsize=8, va="bottom")
        ax.set_xlabel("Project IRR (unlevered, after-tax)")
        ax.xaxis.set_major_formatter(matplotlib.ticker.PercentFormatter(100, decimals=0))
        ax.set_title(f"What drives project IRR at $7,000/kW?  Base = {base:.1%}", loc="left", fontweight="bold")
    ax.margins(x=0.12)
    from matplotlib.patches import Patch
    ax.legend(handles=[Patch(color=LIGHT, label="Input at Low value"), Patch(color=NAVY, label="Input at High value")],
              loc="lower right", frameon=False, fontsize=8)
    fig.tight_layout()
    fig.savefig(path, dpi=200)
    plt.close(fig)


# ============================================================ 6. Monte Carlo
def tri(rng, nm, n):
    """Triangular(Low, Base, High) draw for a workbook input."""
    lo, mode, hi = RAW[nm]["low"], RAW[nm]["base"], RAW[nm]["high"]
    return rng.triangular(lo, mode, hi, n) if hi > lo else np.full(n, mode)


# Distribution choices (documented in the report and in the Risk_Analysis sheet)
MC_DISTRIBUTIONS = [
    ("Capacity factor", "Triangular(Low, Base, High) from Inputs"),
    ("Output decline", "Triangular(0%, 1%, 3%)/yr from Inputs"),
    ("PPA price, year 1", "Triangular($80, $100, $130)/MWh from Inputs"),
    ("PPA escalator", "Triangular(0%, 0%, 2%) from Inputs"),
    ("PPA term", "Discrete uniform 10-20 yr"),
    ("Post-PPA price", "Triangular($40, $70, $100)/MWh from Inputs"),
    ("Inflation", "Triangular(2.0%, 2.5%, 3.5%) from Inputs"),
    ("Fixed O&M", "Triangular($120, $160, $250)/kW-yr from Inputs"),
    ("Tax credit", f"Bernoulli: {P_CREDIT:.0%} chance of $30/MWh PTC, else $0 (policy / start-date risk)"),
    ("Capex share in year -1", "Triangular(30%, 50%, 70%) from Inputs"),
    ("Target IRR", "Held fixed at base (8%); it is the investor hurdle, not an uncertain outcome"),
    ("Subsurface learning rate", "Triangular(18%, fitted 34.8%, 40%): ATB pre-drill to slightly above Fervo fit"),
    ("Subsurface share of cost", "Triangular(30%, 35%, 60%) from Inputs"),
    ("Surface learning rate", "Triangular(0%, 0%, 10%) from Inputs"),
    ("Wells behind Phase I cost (N_ref)", "Uniform(20, 40) from Inputs"),
]


def read_mc_from_workbook(path):
    """Fixed uniforms (MC_Uniforms sheet), P(credit) setting and Excel's own per-draw break-even."""
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    U = np.array([r[1:15] for r in wb["MC_Uniforms"].iter_rows(min_row=2, values_only=True) if r[0] is not None],
                 dtype=float)
    mc_ws = wb["Monte_Carlo"]
    p_credit = mc_ws["C5"].value
    sheet, ref = wb.defined_names["MC_BE"].attr_text.split("!") if hasattr(wb, "defined_names") else (None, None)
    col_rows = ref.replace("$", "").split(":")
    col = "".join(ch for ch in col_rows[0] if ch.isalpha())
    r0, r1 = int(col_rows[0][len(col):]), int(col_rows[1][len(col):])
    be_xl = np.array([row[0] for row in mc_ws[f"{col}{r0}:{col}{r1}"]], dtype=object)
    be_xl = np.array([c.value for c in be_xl], dtype=float)
    return U, p_credit, be_xl


def inv_tri(u, a, c, b):
    """Inverse CDF of Triangular(a, c, b) - same formula as the Monte_Carlo sheet."""
    if b == a:
        return np.full_like(u, c)
    fc = (c - a) / (b - a)
    return np.where(u < fc, a + np.sqrt(u * (b - a) * (c - a)), b - np.sqrt((1 - u) * (b - a) * (b - c)))


def monte_carlo():
    """Python replica of the Monte_Carlo sheet, driven by the SAME stored uniforms, so every draw can be
    compared with Excel. Column order of MC_Uniforms: CF, decline, PPA price, escalator, term, post-PPA price,
    inflation, O&M, PTC, capex share, subsurface LR, subsurface share, surface LR, N_ref."""
    global N_DRAWS, P_CREDIT
    U, P_CREDIT, be_xl = read_mc_from_workbook(WORKBOOK)
    n = N_DRAWS = U.shape[0]
    p = base_params()

    def tri_u(j, nm):
        return inv_tri(U[:, j], RAW[nm]["low"], RAW[nm]["base"], RAW[nm]["high"])

    for j, nm in ((0, "Cap_Factor"), (1, "Output_Decline"), (2, "PPA_Price"), (3, "PPA_Esc"), (5, "Merchant_Price"),
                  (6, "Inflation"), (7, "OM_kW"), (9, "Capex_Share_Ym1")):
        p[nm] = tri_u(j, nm)
    lo, hi = RAW["PPA_Term"]["low"], RAW["PPA_Term"]["high"]
    p["PPA_Term"] = np.minimum(hi, np.floor(lo + U[:, 4] * (hi - lo + 1)))
    p["PTC_Rate"] = np.where(U[:, 8] < P_CREDIT, RAW["PTC_Rate"]["base"], 0.0)

    res = dcf(p)
    out = {k: (v if np.ndim(v) else np.full(n, v)) for k, v in p.items()
           if k in ("Cap_Factor", "Output_Decline", "PPA_Price", "PPA_Esc", "PPA_Term", "Merchant_Price",
                    "Inflation", "OM_kW", "PTC_Rate", "Capex_Share_Ym1")}
    out["breakeven_kW"] = res["breakeven_kW"]
    out["breakeven_kW_excel"] = be_xl
    for lab, ck in (("7000", RAW["Capex_PhaseI"]["base"]), ("5500", RAW["Capex_CG400"]["base"]),
                    ("3000", RAW["Capex_LT"]["base"])):
        r = dcf(p, capex_kw=ck)
        out[f"irr_{lab}"] = r["irr"]
        out[f"npv_{lab}"] = r["npv"]
    out["year30_cf_negative"] = (r["fcf"][:, -1] < 0).astype(float)

    # learning-curve link (sampled exactly as on the sheet)
    lr_sub = inv_tri(U[:, 10], 0.18, RAW["_fitted_LR"], 0.40)
    sub = tri_u(11, "Sub_Share")
    lr_surf = tri_u(12, "Surface_LR")
    n_ref = RAW["N_Ref"]["low"] + U[:, 13] * (RAW["N_Ref"]["high"] - RAW["N_Ref"]["low"])
    wells = wells_to_breakeven(out["breakeven_kW"], lr_sub, sub, n_ref, lr_surf, RAW["Capex_PhaseI"]["base"])
    out.update({"LR_sub": lr_sub, "Sub_Share": sub, "Surface_LR": lr_surf, "N_Ref": n_ref,
                "wells_to_breakeven": wells,
                "MW_to_breakeven": wells * RAW["Plant_MW"]["base"] / RAW["Wells_Block"]["base"]})

    diff = np.max(np.abs(out["breakeven_kW"] - be_xl))
    print(f"\nMonte Carlo check vs Excel: {n:,} draws, max |Python - Excel| break-even = ${diff:.6f}/kW")
    if diff > 0.01:
        sys.exit("Monte Carlo mismatch: Python replica does not reproduce the Monte_Carlo sheet.")
    return out


def pct(x, q):
    return float(np.nanpercentile(x, q))


def summarize(mc):
    tgt = RAW["Target_IRR"]["base"]
    be = mc["breakeven_kW"]
    s = {"n_draws": N_DRAWS, "seed": SEED,
         "breakeven_kW": {"mean": float(be.mean()), "p5": pct(be, 5), "p25": pct(be, 25), "p50": pct(be, 50),
                          "p75": pct(be, 75), "p95": pct(be, 95)}}
    for lab in ("7000", "5500", "3000"):
        irr_ = mc[f"irr_{lab}"]
        s[f"irr_{lab}"] = {"p5": pct(irr_, 5), "p50": pct(irr_, 50), "p95": pct(irr_, 95),
                           # NPV >= 0 at the target rate (same as IRR >= target, but immune to multiple-IRR cases)
                           "prob_meets_target": float(np.mean(mc[f"npv_{lab}"] >= 0)),
                           "npv_p50_M": pct(mc[f"npv_{lab}"], 50) / 1e6}
    s["share_year30_cf_negative"] = float(mc["year30_cf_negative"].mean())
    s["share_irr_unsolved"] = float(np.mean(np.isnan(mc["irr_7000"])))
    w = mc["wells_to_breakeven"]
    finite = np.isfinite(w)
    s["wells_to_breakeven"] = {"p50": pct(np.where(finite, w, np.nan), 50) if finite.mean() > 0.5 else None,
                               "p50_incl_never": float(np.percentile(np.where(finite, w, 1e12), 50)),
                               "p80": float(np.percentile(np.where(finite, w, 1e12), 80)),
                               "share_already_met": float(np.mean(w <= mc["N_Ref"] + 1e-9)),
                               "share_never": float(1 - finite.mean())}
    # cumulative-wells milestones: probability break-even reached by then
    for N in (50, 100, 200, 500):
        s["wells_to_breakeven"][f"prob_by_{N}"] = float(np.mean(w <= N))
    # rank correlation of each input with break-even $/kW (what drives the spread)
    def rank(x):
        return np.argsort(np.argsort(x)).astype(float)
    corr = {}
    for k in ("Cap_Factor", "Output_Decline", "PPA_Price", "PPA_Esc", "PPA_Term", "Merchant_Price",
              "Inflation", "OM_kW", "PTC_Rate", "Capex_Share_Ym1"):
        corr[k] = float(np.corrcoef(rank(mc[k]), rank(be))[0, 1])
    s["spearman_vs_breakeven"] = dict(sorted(corr.items(), key=lambda kv: -abs(kv[1])))
    return s


def plot_mc(mc, s):
    tgt = RAW["Target_IRR"]["base"]
    # (a) break-even distribution vs cost milestones
    be = mc["breakeven_kW"]
    fig, ax = plt.subplots(figsize=(8.5, 4.2))
    ax.hist(be, bins=60, color=NAVY, alpha=0.85, edgecolor="white")
    for v, lab, c in ((RAW["Capex_PhaseI"]["base"], "Phase I actual $7,000", RED),
                      (RAW["Capex_CG400"]["base"], "Cape Google 400 target $5,500", GREY),
                      (RAW["Capex_LT"]["base"], "Long-term target $3,000", GREY)):
        ax.axvline(v, color=c, ls="--", lw=1.2)
        ax.text(v, ax.get_ylim()[1] * 0.97, lab + " ", rotation=90, va="top", ha="right", fontsize=8, color=c,
                bbox=dict(facecolor="white", edgecolor="none", alpha=0.85, pad=1))
    ax.set_xlabel(f"Break-even installed cost at {tgt:.0%} target IRR ($/kW)")
    ax.set_ylabel("Number of draws")
    ax.xaxis.set_major_formatter(matplotlib.ticker.StrMethodFormatter("${x:,.0f}"))
    b = s["breakeven_kW"]
    ax.set_title(f"Monte Carlo break-even cost ({N_DRAWS:,} draws): median ${b['p50']:,.0f}/kW, "
                 f"90% range ${b['p5']:,.0f}-${b['p95']:,.0f}", loc="left", fontweight="bold")
    fig.tight_layout()
    fig.savefig(os.path.join(FIG_DIR, "mc_breakeven_hist.png"), dpi=200)
    plt.close(fig)

    # (b) IRR distributions at three cost levels
    fig, ax = plt.subplots(figsize=(8.5, 4.2))
    lo_clip, hi_clip = 0.0, 0.30                         # draws outside are piled in the end bins
    bins = np.linspace(lo_clip, hi_clip, 76)
    for lab, c, name in (("7000", RED, "$7,000/kW (Phase I)"), ("5500", GREY, "$5,500/kW (CG400 target)"),
                         ("3000", NAVY, "$3,000/kW (long-term)")):
        x = mc[f"irr_{lab}"]
        ax.hist(np.clip(np.nan_to_num(x, nan=lo_clip), lo_clip, hi_clip), bins=bins, alpha=0.55, color=c,
                label=f"{name}: P(IRR ≥ {tgt:.0%}) = {s['irr_' + lab]['prob_meets_target']:.0%}")
    ax.axvline(tgt, color="black", ls="--", lw=1)
    ax.set_xlabel("Project IRR (unlevered, after-tax)")
    ax.set_ylabel("Number of draws")
    ax.xaxis.set_major_formatter(matplotlib.ticker.PercentFormatter(1.0, decimals=0))
    ax.legend(frameon=False, fontsize=8, loc="upper right")
    ax.set_title("IRR distribution by installed cost (draws below 0% / above 30% shown in the end bins)",
                 loc="left", fontweight="bold", fontsize=10)
    fig.tight_layout()
    fig.savefig(os.path.join(FIG_DIR, "mc_irr_hist.png"), dpi=200)
    plt.close(fig)

    # (c) probability of reaching break-even vs cumulative wells drilled
    w = mc["wells_to_breakeven"]
    N = np.logspace(np.log10(10), 4, 200)
    prob = [(w <= n).mean() for n in N]
    fig, ax = plt.subplots(figsize=(8.5, 4.2))
    ax.plot(N, prob, color=NAVY, lw=2)
    ax.axhline(0.5, color=GREY, lw=0.8, ls=":")
    ax.axvline(RAW["N_Ref"]["base"], color=RED, ls="--", lw=1)
    ax.text(RAW["N_Ref"]["base"], 0.98, "  Phase I (~30 wells)", color=RED, fontsize=8, va="top")
    cg400 = RAW["N_Ref"]["base"] + 8 * RAW["Wells_Block"]["base"]
    ax.axvline(cg400, color=GREY, ls="--", lw=1)
    ax.text(cg400, 0.30, "  Phase I + Cape Google 400\n  (8 more GeoBlocks, ~102 wells)", color=GREY, fontsize=8,
            va="top")
    ax.set_xscale("log")
    ax.set_ylim(0, 1)
    ax.yaxis.set_major_formatter(matplotlib.ticker.PercentFormatter(1.0, decimals=0))
    ax.set_xlabel("Cumulative EGS wells drilled by Fervo (log scale)")
    ax.set_ylabel(f"Probability installed cost ≤ break-even")
    ax.set_title(f"How many wells until a new GeoBlock earns {tgt:.0%}? (learning-curve uncertainty included)",
                 loc="left", fontweight="bold")
    fig.tight_layout()
    fig.savefig(os.path.join(FIG_DIR, "mc_wells_cdf.png"), dpi=200)
    plt.close(fig)


# ============================================================ main
def main():
    os.makedirs(FIG_DIR, exist_ok=True)
    checks = check_against_workbook()

    results = {"check_vs_excel": [{"metric": a, "python": float(b), "excel": float(c)} for a, b, c in checks]}
    for metric, fname in (("breakeven", "tornado_breakeven.png"), ("irr", "tornado_irr.png")):
        base, rows = tornado(metric)
        plot_tornado(base, rows, metric, os.path.join(FIG_DIR, fname))
        results[f"tornado_{metric}"] = {"base": float(base), "rows": [
            {k: (float(v) if isinstance(v, (int, float, np.floating)) else v) for k, v in r.items() if k != "fmt"}
            for r in reversed(rows)]}

    mc = monte_carlo()
    s = summarize(mc)
    plot_mc(mc, s)
    results["monte_carlo"] = s
    results["mc_distributions"] = MC_DISTRIBUTIONS
    results["p_credit"] = P_CREDIT

    with open(os.path.join(HERE, "risk_results.json"), "w") as f:
        json.dump(results, f, indent=2)
    keys = list(mc.keys())
    np.savetxt(os.path.join(HERE, "mc_draws.csv"), np.column_stack([mc[k] for k in keys]),
               delimiter=",", header=",".join(keys), comments="", fmt="%.6g")

    b = s["breakeven_kW"]
    print(f"\nBreak-even $/kW: median {b['p50']:,.0f}  (P5 {b['p5']:,.0f} - P95 {b['p95']:,.0f})")
    for lab in ("7000", "5500", "3000"):
        x = s[f"irr_{lab}"]
        print(f"IRR @ ${int(lab):,}/kW: median {x['p50']:.1%}, P(>= target) {x['prob_meets_target']:.0%}, "
              f"median NPV ${x['npv_p50_M']:,.1f}M")
    w = s["wells_to_breakeven"]
    print(f"Wells to break-even: median {w['p50_incl_never']:,.0f}, P80 {w['p80']:,.0f}, "
          f"already met {w['share_already_met']:.0%}, never (drilling learning alone) {w['share_never']:.0%}")
    print("P(break-even reached) by N wells:", {k: f"{v:.0%}" for k, v in w.items() if k.startswith("prob_by")})
    print("Spearman vs break-even:", {k: round(v, 2) for k, v in s["spearman_vs_breakeven"].items()})


if __name__ == "__main__":
    main()
