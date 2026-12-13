"""Build the EGS / Fervo Energy financial model workbook (ENMGT 5200 final project)."""
import sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.utils import get_column_letter as CL
from openpyxl.formatting.rule import ColorScaleRule, CellIsRule
from openpyxl.chart import ScatterChart, Reference, Series
from openpyxl.comments import Comment

OUT = sys.argv[1]

# ---------------------------------------------------------------- styles
F = "Arial"
BLUE = Font(name=F, size=10, color="0000FF")
BLACK = Font(name=F, size=10, color="000000")
GREEN = Font(name=F, size=10, color="008000")
BOLD = Font(name=F, size=10, bold=True)
ITAL = Font(name=F, size=9, italic=True, color="595959")
H1 = Font(name=F, size=14, bold=True)
H2 = Font(name=F, size=11, bold=True, color="FFFFFF")
YELLOW = PatternFill("solid", start_color="FFFF00")
HEAD = PatternFill("solid", start_color="1F3864")
SUB = PatternFill("solid", start_color="D9E1F2")
OUTFILL = PatternFill("solid", start_color="E2EFDA")
WRAP = Alignment(wrap_text=True, vertical="top")
thin = Side(style="thin", color="BFBFBF")
BOX = Border(top=thin, bottom=thin, left=thin, right=thin)

USD = '$#,##0;($#,##0);"-"'
USD2 = '$#,##0.00;($#,##0.00);"-"'
USDK = '$#,##0,;($#,##0,);"-"'          # dollars shown in $000
USDM = '$#,##0.0,,;($#,##0.0,,);"-"'    # dollars shown in $M
PCT = '0.0%;(0.0%);"-"'
PCT2 = '0.00%;(0.00%);"-"'
NUM = '#,##0;(#,##0);"-"'
NUM1 = '#,##0.0;(#,##0.0);"-"'
NUM3 = '0.000'

wb = Workbook()


def name(n, ref):
    wb.defined_names[n] = DefinedName(n, attr_text=ref)


def section(ws, row, text, ncols):
    for c in range(1, ncols + 1):
        ws.cell(row, c).fill = HEAD
    ws.cell(row, 1, text).font = H2


def setw(ws, widths):
    for col, w in widths.items():
        ws.column_dimensions[col].width = w


# =================================================================== Inputs
inp = wb.active
inp.title = "Inputs"
setw(inp, {"A": 46, "B": 12, "C": 12, "D": 12, "E": 14, "F": 95})
inp["A1"] = "Inputs & Assumptions"; inp["A1"].font = H1
inp["A2"] = ("Blue = hardcoded input (edit these). Black = formula. Yellow fill = key assumption / scenario lever. "
             "Low/High columns are the ranges used for sensitivity analysis and the Monte Carlo.")
inp["A2"].font = ITAL
hdr = ["Parameter", "Base", "Low", "High", "Unit", "Source / justification"]
for i, h in enumerate(hdr, 1):
    c = inp.cell(4, i, h); c.font = BOLD; c.fill = SUB; c.border = BOX

P424 = "Fervo 424B4 prospectus (May 12, 2026)"
Q3ER = "Fervo Q3 2026 earnings release, 8-K Ex. 99.1 (Nov 9, 2026)"
r = 5
INPUT_ROW = {}


def add(label, base, low, high, unit, fmt, src, nm=None, key=False, formula=False):
    global r
    inp.cell(r, 1, label).font = BLACK
    for col, v in ((2, base), (3, low), (4, high)):
        if v is None:
            continue
        c = inp.cell(r, col, v)
        c.font = BLACK if (formula and col == 2) else BLUE
        c.number_format = fmt
        c.border = BOX
    if key:
        inp.cell(r, 2).fill = YELLOW
    inp.cell(r, 5, unit).font = BLACK
    s = inp.cell(r, 6, src); s.font = ITAL; s.alignment = Alignment(wrap_text=True, vertical="top")
    if nm:
        name(nm, f"Inputs!$B${r}")
        INPUT_ROW[nm] = r
    r += 1


def sec(text):
    global r
    r += 1
    section(inp, r, text, 6)
    r += 1


sec("1. Installed cost scenario")
add("Installed-cost scenario selector (1-4)", 1, None, None, "choice", "0", "1 = Cape Phase I actual, 2 = Cape Google 400 target, 3 = long-term target, 4 = custom value below.", "Capex_Scenario", key=True)
add("  1. Cape Station Phase I installed cost", 7000, None, None, "$/kW", USD, f"{Q3ER}: expected total cost for GeoBlocks 1-3 'remains approximately $7,000 per kilowatt'. Also {P424} p.20.", "Capex_PhaseI")
add("  2. Cape Google 400 target installed cost", 5500, None, None, "$/kW", USD, f"{Q3ER}: 'continues to target an installed cost of $5,500 per kilowatt for Cape Google 400' (3.0 well design).", "Capex_CG400")
add("  3. Long-term target installed cost", 3000, None, None, "$/kW", USD, f"{P424} p.20 and {Q3ER}: long-term target of $3,000/kW.", "Capex_LT")
add("  4. Custom installed cost", 4500, None, None, "$/kW", USD, "User-defined value for what-if analysis.", "Capex_Custom")
add("Selected installed cost (all-in, overnight)", "=CHOOSE(Capex_Scenario,Capex_PhaseI,Capex_CG400,Capex_LT,Capex_Custom)", 3000, 7000, "$/kW", USD,
    "Formula: picks the scenario above. Low/High span Fervo's long-term target to the Phase I actual. Fervo's 'total installed cost' includes wellfield, shared infrastructure, capitalized interest and financing costs (Q3 release).", "Capex_kW", formula=True)
add("Share of capex spent in year -1 (rest in year 0)", 0.5, 0.3, 0.7, "%", PCT, "Assumption: ~2-year build (Cape Phase I: drilling 2023-24, COD Sept 2026-Jan 2027). Split shifts PV of capex slightly.", "Capex_Share_Ym1")

sec("2. Plant & resource")
add("Net plant capacity", 50, None, None, "MW", NUM, f"{P424} p.10: standardized 50 MW air-cooled ORC 'GeoBlocks' (Cape Google 400 uses 50 MW turbines per {Q3ER}).", "Plant_MW")
add("Wells per GeoBlock", 9, 8, 10, "wells", NUM, f"{P424} p.11: 'approximately 8-10 wells per standardized GeoBlock'. Base = midpoint.", "Wells_Block")
add("Capacity factor", 0.83, 0.75, 0.93, "%", PCT, f"{P424} p.124: Fervo's illustrative EGS economics assume 'a capacity factor of roughly 83%'. High = typical geothermal baseload (>90%, NREL ATB); low = early-operations underperformance.", "Cap_Factor", key=True)
add("Annual output decline (thermal drawdown)", 0.01, 0.0, 0.03, "%/yr", PCT, "NOT DISCLOSED by Fervo (risk factor only, 424B4). Assumption: 1%/yr net of make-up drilling; 0% = perfect reservoir management, 3% = significant drawdown. Key Monte Carlo variable.", "Output_Decline", key=True)
add("Plant economic life (max 30 in DCF)", 30, None, None, "years", NUM, f"{P424} p.124: plants expected to 'have a useful life of at least 30 years'.", "Plant_Life")

sec("3. Revenue")
add("PPA price, year 1", 100, 80, 130, "$/MWh", USD, "Fervo PPA prices are confidential. Base ~= price implied by Fervo's contracted backlog (see Fervo_Data: ~$104/MWh). Range = Rystad clean-firm pricing $100-130/MWh (424B4 p.123); Fervo's own illustration uses $115; low = DOE Liftoff 2024 cites a $95/MWh 15-yr geothermal PPA (Pasadena).", "PPA_Price", key=True)
add("PPA price escalator", 0.0, 0.0, 0.02, "%/yr", PCT, f"Google PPA has 'fixed terms' ({Q3ER}). Base = flat nominal price; high = 2%/yr escalator common in utility PPAs.", "PPA_Esc")
add("PPA term", 15, 10, 20, "years", NUM, "Google PPA: 15-year (8-K, Sept 1, 2026); average remaining PPA term ~15 years (Q3 2026 10-Q).", "PPA_Term")
add("Post-PPA recontract price (in year-1 dollars)", 70, 40, 100, "$/MWh", USD, "Assumption. Base = low end of DOE Liftoff (2024) $70-100/MWh range for clean firm power; escalates with inflation after the PPA ends.", "Merchant_Price")
add("General inflation (O&M, merchant price, PTC)", 0.025, 0.02, 0.035, "%/yr", PCT, "Assumption: long-run ~2.5% (Fed target 2% + margin).", "Inflation")

sec("4. Operating costs")
add("Fixed O&M (year 1)", 160, 120, 250, "$/kW-yr", USD, f"{P424} p.124: 'operations and maintenance costs of $160 dollars per kilowatt-year with no fuel expense'. Range +/- for first-of-a-kind uncertainty (NREL ATB EGS fixed O&M is in a similar range).", "OM_kW")
add("Royalty, operating years 1-10", 0.0175, None, None, "% revenue", PCT2, "Federal (BLM) geothermal lease royalty on electricity sales: 1.75% of gross proceeds for the first 10 years of production (43 CFR 3211.17(b)(1)(i); 30 U.S.C. 1004). Assumes a federal lease: ~64% of Fervo acreage is BLM (Q3 2026 10-Q); Cape lease terms not disclosed.", "Royalty_1")
add("Royalty, operating years 11+", 0.035, None, None, "% revenue", PCT2, "3.5% after the first 10 years of production (43 CFR 3211.17(b)(1)(ii)).", "Royalty_2")

sec("5. Tax & incentives")
add("Federal income tax rate", 0.21, None, None, "%", PCT, "U.S. corporate rate.", "Fed_Tax")
add("State income tax rate (Utah)", 0.0445, None, None, "%", PCT, "Utah corporate rate 4.45% for tax years beginning 2026 (Utah S.B. 60, 2026 General Session; was 4.5% in 2025). Cape Station is in Beaver County, UT.", "State_Tax")
add("Combined tax rate", "=Fed_Tax+State_Tax*(1-Fed_Tax)", None, None, "%", PCT, "Formula: state tax deductible federally.", "Tax_Rate", formula=True)
add('Tax credit type ("PTC" or "ITC")', "PTC", None, None, "choice", "@", f"45Y PTC or 48E ITC (elect one). {P424} p.124 illustrates a '$30 per megawatt hour' geothermal credit (= PTC). Under the One Big Beautiful Bill Act ({P424}): full credit if construction begins by end-2033, 75% in 2034, 50% in 2035, none from 2036.", "Credit_Type", key=True)
add("PTC value, year 1", 30, 0, 33, "$/MWh", USD, f"{P424} p.124 ($30/MWh, 45Y rate with prevailing-wage bonus). Low = no credit (construction start after 2035 or policy change); High = inflation-adjusted rate. Inflation-indexed in the model.", "PTC_Rate")
add("PTC duration", 10, None, None, "years", NUM, "45Y: 10 years from placed-in-service.", "PTC_Years")
add("ITC rate (if ITC elected)", 0.30, 0.30, 0.50, "%", PCT, "48E base 30% with prevailing wage; +10% energy community, +10% domestic content possible. Depreciable basis reduced by 50% of ITC.", "ITC_Rate")
MACRS_START = r
for i, v in enumerate([0.20, 0.32, 0.192, 0.1152, 0.1152, 0.0576], 1):
    add(f"MACRS depreciation, year {i}", v, None, None, "% of basis", PCT2,
        "5-year MACRS, half-year convention. After the One Big Beautiful Bill Act (P.L. 119-21, sec. 70509), 45Y/48E qualified facilities remain 5-year property under IRC 168(e)(3)(B); only sec. 48 energy property (wind, solar, storage) lost the designation." if i == 1 else "")
name("MACRS", f"Inputs!$B${MACRS_START}:$B${r-1}")
inp.cell(r, 1, "Tax losses & credits assumed fully usable when earned (tax equity or credit transfer, as Fervo plans - 424B4).").font = ITAL
r += 1

sec("6. Investor return target")
add("Target IRR / discount rate (unlevered, after-tax, nominal)", 0.08, 0.06, 0.12, "%", PCT, "Assumption. ~6-7% = typical contracted renewable project cost of capital; 10-12% = first-of-a-kind EGS risk premium. Report break-even $/kW across this range (Sensitivity sheet, grid 2).", "Target_IRR", key=True)

sec("7. Learning curve link (cost trajectory)")
add("Subsurface share of installed cost", 0.35, 0.30, 0.60, "%", PCT, "DOE Liftoff (2024): subsurface development ~35% of overall EGS cost. Learning on drilling cost is applied to this share only (assumes completions/stimulation learn at the drilling rate).", "Sub_Share", key=True)
add("Learning-rate choice (1-5)", 1, None, None, "choice", "0", "1 = fitted to Fervo cost/ft (all 8 wells), 2 = fitted, Cape wells only, 3 = El-Sadi et al. 2024 (35%), 4 = NREL ATB / pre-drill (18%), 5 = custom below.", "LR_Choice", key=True)
add("Custom learning rate (per doubling of wells)", 0.10, None, None, "%", PCT, "User-defined. Mueller, Steffen & Schmidt (2026) estimate a negative global experience rate for hydrothermal (-20%: costs ROSE with deployment; the U.S. rate is +18%) - try 0% or negative values.", "LR_Custom")
add("Surface-plant learning rate (per doubling)", 0.0, 0.0, 0.10, "%", PCT, "Assumption: base 0% (standardized ORC turbines are mature). Without surface learning, installed cost can never fall below the surface share (see Learning_Curve).", "Surface_LR")
add("Cumulative wells behind the Phase I $7,000/kW", 30, 20, 40, "wells", NUM, "Assumption: 8 wells in El-Sadi data (to early 2024) + remaining Phase I wells for 3 GeoBlocks at 8-10 wells each.", "N_Ref")

inp.freeze_panes = "A5"

# ================================================================ Fervo_Data
fd = wb.create_sheet("Fervo_Data")
setw(fd, {"A": 58, "B": 16, "C": 12, "D": 95})
fd["A1"] = "Fervo Energy - disclosed facts and derived figures"; fd["A1"].font = H1
fd["A2"] = "Hardcoded values are as disclosed (blue); derived figures are formulas (black). Use these to justify inputs in the report."; fd["A2"].font = ITAL
for i, h in enumerate(["Item", "Value", "Unit", "Source"], 1):
    c = fd.cell(4, i, h); c.font = BOLD; c.fill = SUB; c.border = BOX
FD = {}
fr = 5


def fact(label, val, unit, fmt, src, key=None, formula=False):
    global fr
    fd.cell(fr, 1, label).font = BLACK
    c = fd.cell(fr, 2, val); c.font = BLACK if formula else BLUE; c.number_format = fmt; c.border = BOX
    fd.cell(fr, 3, unit).font = BLACK
    s = fd.cell(fr, 4, src); s.font = ITAL; s.alignment = Alignment(wrap_text=True, vertical="top")
    if key:
        FD[key] = fr
    fr += 1


def fsec(text):
    global fr
    fr += 1
    section(fd, fr, text, 4)
    fr += 1


fsec("Cost trajectory")
fact("Cape Station Phase I expected total installed cost", 7000, "$/kW", USD, Q3ER)
fact("Cape Google 400 target installed cost", 5500, "$/kW", USD, Q3ER)
fact("Long-term target installed cost", 3000, "$/kW", USD, f"{P424} p.20")
fact("Installed cost range, projects under construction", "$5-7 M/MW", "", "@", f"{P424} p.124")
fact("Drilling-time reduction, 2022-2025", 0.75, "%", PCT, f"{P424} p.10")
fact("Per-foot drilling cost reduction, 2022-2025", 0.70, "%", PCT, f"{P424} p.10")
fact("Cape: drilling cost, 1st horizontal well", 9.4, "$M/well", USD2, "ThinkGeoEnergy (Feb 12, 2024) - first four horizontal wells at Cape", "w1")
fact("Cape: drilling cost, 4th horizontal well", 4.8, "$M/well", USD2, "ThinkGeoEnergy (Feb 12, 2024)", "w4")
fact("Implied learning rate, Cape wells 1->4 (two doublings)", f"=1-(B{FD['w4']}/B{FD['w1']})^(1/2)", "%", PCT, "Formula: cost ratio over 2 doublings of well count (well 1 -> 4).", formula=True)
fact("GeoBlock 1 placed in service (transferred to PP&E)", 514.3, "$M", USD2, f"{Q3ER} - not standalone GeoBlock 1 cost (includes shared Phase I wellfield + infrastructure)")

fsec("Well design")
fact("Project Red wells: measured depth / lateral", "11,000 / 3,000", "ft", "@", f"{P424} p.11")
fact("Cape Phase I wells: TVD / measured depth / lateral", "9,000 / 14,000 / 5,000", "ft", "@", f"{P424} p.11 (target ~400 F)")
fact("Next design (3.0): lateral length", 7500, "ft", NUM, f"{P424} (first well finished March 2026, ~425 F rock)")
fact("Wells per GeoBlock", "8-10", "", "@", f"{P424} p.11")

fsec("Contracts & operations")
fact("Binding PPAs, end Q2 2026", 658, "MW", NUM, "Q2 2026 10-Q / earnings release", "mw2")
fact("Contracted revenue backlog, end Q2 2026", 7.2, "$B", USD2, f"{Q3ER} (prior-quarter comparison)", "b2")
fact("Binding PPAs, end Q3 2026", 1054, "MW", NUM, f"{Q3ER}; Q3 2026 10-Q", "mw3")
fact("Contracted revenue backlog, end Q3 2026", 11.9, "$B", USD2, f"{Q3ER}", "b3")
fact("Average remaining PPA term", 15, "years", NUM, "Q3 2026 10-Q (~15 years as of Sept 30, 2026)", "term")
fact("Capacity factor assumed for implied-price calc", "=Cap_Factor", "%", PCT, "Link to Inputs (backlog uses 'expected energy output as defined in each PPA' - not disclosed).", "cf", formula=True)
fd.cell(FD["cf"], 2).font = GREEN
fact("Implied average PPA price, all contracts", f"=B{FD['b3']}*1E9/(B{FD['mw3']}*8760*B{FD['cf']}*B{FD['term']})", "$/MWh", USD2,
     "Formula: backlog / (MW x 8,760 h x CF x term). Supports the $100/MWh base PPA price.", "imp_all", formula=True)
fact("Implied price, Google PPA (incremental backlog)", f"=(B{FD['b3']}-B{FD['b2']})*1E9/((B{FD['mw3']}-B{FD['mw2']})*8760*B{FD['cf']}*15)", "$/MWh", USD2,
     "Formula: ($11.9B - $7.2B) / (396 MW x 8,760 x CF x 15 yrs). Google PPA = 396 MW, 15-yr, take-or-pay.", "imp_g", formula=True)
fact("GeoBlock 1 net output at COD", 33, "MW", NUM, "8-K Ex. 99.1 (Oct 1, 2026); Phase I = 3 x 33 MW ~ 100 MW")
fact("Capital expenditures Q2 2026 / Q3 2026", "$226.5M / $256.7M", "", "@", Q3ER)
fact("Q4 2026 capex guidance", "$450-500M", "", "@", Q3ER)
fact("Unrestricted cash / total debt, Sept 30, 2026", "$1.9B / $301.6M", "", "@", Q3ER)

fsec("Fervo's illustrative unit economics (424B4 p.124) - model cross-check")
fact("Firm power price", 115, "$/MWh", USD, f"{P424} p.124", "ip")
fact("Capacity factor", 0.83, "%", PCT, f"{P424} p.124", "icf")
fact("O&M", 160, "$/kW-yr", USD, f"{P424} p.124", "iom")
fact("Geothermal tax credit", 30, "$/MWh", USD, f"{P424} p.124", "itc")
fact("Model: EBITDA per MW, no credits", f"=B{FD['ip']}*8760*B{FD['icf']}-B{FD['iom']}*1000", "$/MW-yr", USD, "Formula. Fervo discloses ~$650,000-700,000 -> model reproduces it.", "e1", formula=True)
fact("Model: EBITDA per MW incl. tax credit", f"=B{FD['e1']}+B{FD['itc']}*8760*B{FD['icf']}", "$/MW-yr", USD, "Formula. Fervo discloses ~$850,000-950,000.", formula=True)

fsec("Literature benchmarks")
fact("NREL ATB 2024 deep EGS capex range", "$9,000-34,000", "$/kW", "@", "NREL ATB 2024 (from proposal)")
fact("NREL ATB 2025 deep EGS capex range", "$7,400-26,200", "$/kW", "@", "NREL ATB 2025 (from proposal)")
fact("DOE Liftoff 2030 national-average EGS LCOE target", "$60-70", "$/MWh", "@", "DOE Pathways to Commercial Liftoff (2024)")
fact("DOE Enhanced Geothermal Shot (2035)", 45, "$/MWh", USD, "DOE Liftoff (2024)")
fact("Drilling learning rate, Fervo (El-Sadi et al. 2024)", 0.35, "%", PCT, "El-Sadi et al. (2024), Stanford Geothermal Workshop - revised from 18% pre-drill assumption")
fact("Hydrothermal experience rate, global (Mueller et al. 2026)", -0.20, "%", PCT, "Mueller, Steffen & Schmidt (2026), iScience - negative rate: costs ROSE ~20% per doubling of capacity globally (514 plants)")
fact("Hydrothermal experience rate, U.S. (Mueller et al. 2026)", 0.18, "%", PCT, "Mueller, Steffen & Schmidt (2026), iScience - positive rate: costs FELL ~18% per doubling in the U.S.; local rates range down to -53% (New Zealand)")
fd.freeze_panes = "A5"

# ============================================================== Learning_Curve
lc = wb.create_sheet("Learning_Curve")
setw(lc, {"A": 10, "B": 12, "C": 13, "D": 13, "E": 14, "F": 15, "G": 11, "H": 11, "I": 12, "J": 14, "K": 3,
          "L": 44, "M": 14, "N": 14, "O": 14})
lc["A1"] = "Drilling learning curve - Fervo horizontal EGS wells"; lc["A1"].font = H1
lc["A2"] = ("Per-well data digitized from El-Sadi et al. (2024) Figs. 1, 2 & 4 (approx. +/-5%). Model: y = a * n^b, "
            "learning rate LR = 1 - 2^b (cost falls by LR each time cumulative wells double).")
lc["A2"].font = ITAL
heads = ["Well #", "Project", "Spud-to-TD (days)", "Cost per ft ($/ft)", "Measured depth (ft)", "Drilling cost ($M)",
         "ln(n)", "ln(days)", "ln($/ft)", "Fitted $/ft (all)"]
for i, h in enumerate(heads, 1):
    c = lc.cell(4, i, h); c.font = BOLD; c.fill = SUB; c.alignment = Alignment(wrap_text=True); c.border = BOX
lc.row_dimensions[4].height = 30
wells = [(1, "Red", 70, 990, 11200), (2, "Red", 59, 1105, 11200), (3, "Cape", 35, 655, 13300),
         (4, "Cape", 26, 455, 13200), (5, "Cape", 24.5, 390, 13600), (6, "Cape*", 20, 325, 13100),
         (7, "Cape**", 23.5, 410, 13900), (8, "Cape", 22, 350, 13800)]
W0, W1 = 5, 12
for i, (n, p, d, cft, md) in enumerate(wells):
    rr = W0 + i
    for col, v, fmt in ((1, n, "0"), (2, p, "@"), (3, d, NUM1), (4, cft, USD), (5, md, NUM)):
        c = lc.cell(rr, col, v); c.font = BLUE; c.number_format = fmt; c.border = BOX
    for col, f, fmt in ((6, f"=D{rr}*E{rr}/1E6", USD2), (7, f"=LN(A{rr})", NUM3), (8, f"=LN(C{rr})", NUM3),
                        (9, f"=LN(D{rr})", NUM3), (10, f"=$M$8*A{rr}^$M$7", USD)):
        c = lc.cell(rr, col, f); c.font = BLACK; c.number_format = fmt; c.border = BOX
lc.cell(W1 + 1, 1, "* Well 6: barefoot completion (no production liner). ** Well 7: +1,500 ft granite, larger casing. "
        "Measured depths read from Fig. 1 end-points; drilling cost = $/ft x MD (cross-check: ThinkGeoEnergy reports Cape wells $9.4M -> $4.8M).").font = ITAL

# fit block
lc["L4"] = "Power-law fits (log-log regression)"; lc["L4"].font = BOLD; lc["L4"].fill = SUB
for i, h in enumerate(["", "Days (all 8)", "$/ft (all 8)", "$/ft (Cape 3-8)"], 0):
    if h:
        c = lc.cell(5, 12 + i, h); c.font = BOLD; c.fill = SUB; c.border = BOX
fits = [("Exponent b = SLOPE(ln y, ln n)", ["=SLOPE(H5:H12,G5:G12)", "=SLOPE(I5:I12,G5:G12)", "=SLOPE(I7:I12,G7:G12)"], NUM3),
        ("Learning rate = 1 - 2^b", ["=1-2^M6", "=1-2^N6", "=1-2^O6"], PCT),
        ("Coefficient a = EXP(INTERCEPT)", ["=EXP(INTERCEPT(H5:H12,G5:G12))", "=EXP(INTERCEPT(I5:I12,G5:G12))", "=EXP(INTERCEPT(I7:I12,G7:G12))"], NUM1),
        ("R-squared", ["=RSQ(H5:H12,G5:G12)", "=RSQ(I5:I12,G5:G12)", "=RSQ(I7:I12,G7:G12)"], NUM3)]
# rows: 6 = b, 7 = LR, 8 = a, 9 = R2  -> fix references (b in row 6, LR row 7, a row 8)
for k, (lab, fs, fmt) in enumerate(fits):
    rr = 6 + k
    lc.cell(rr, 12, lab).font = BLACK
    for j, f in enumerate(fs):
        c = lc.cell(rr, 13 + j, f); c.font = BLACK; c.number_format = fmt; c.border = BOX
# correct the LR / fitted refs to use rows 6 (b) and 8 (a)
lc["M7"], lc["N7"], lc["O7"] = "=1-2^M6", "=1-2^N6", "=1-2^O6"
for rr in range(W0, W1 + 1):
    lc.cell(rr, 10).value = f"=$N$8*A{rr}^$N$6"
lc["L10"] = "Literature: El-Sadi (2024) realized 35% (days); pre-drill 18%."; lc["L10"].font = ITAL

lc["L12"] = "Selected learning rate for projections"; lc["L12"].font = BOLD; lc["L12"].fill = SUB
sel = [("Learning-rate choice (Inputs)", "=LR_Choice", "0", GREEN),
       ("Selected subsurface learning rate", "=CHOOSE(LR_Choice,N7,O7,0.35,0.18,LR_Custom)", PCT, BLACK),
       ("Subsurface exponent b_s = LOG2(1-LR)", "=LOG(1-M14,2)", NUM3, BLACK),
       ("Surface exponent b_p = LOG2(1-Surface LR)", "=LOG(1-Surface_LR,2)", NUM3, BLACK),
       ("Phase I installed cost (reference)", "=Capex_PhaseI", USD, GREEN),
       ("  Subsurface portion at reference", "=M17*Sub_Share", USD, BLACK),
       ("  Surface portion at reference", "=M17*(1-Sub_Share)", USD, BLACK),
       ("Cumulative wells at reference (N_ref)", "=N_Ref", NUM, GREEN),
       ("Break-even installed cost for target IRR (DCF)", "=Breakeven_kW", USD, GREEN)]
for k, (lab, f, fmt, font) in enumerate(sel):
    rr = 13 + k
    lc.cell(rr, 12, lab).font = BLACK
    c = lc.cell(rr, 13, f); c.font = font; c.number_format = fmt; c.border = BOX
# M13 choice, M14 LR, M15 b_s, M16 b_p, M17 ref, M18 sub, M19 surf, M20 N_ref, M21 BE

# projection table
PR0 = 24
lc.cell(PR0 - 1, 1, "Cost trajectory: installed $/kW vs cumulative wells drilled").font = BOLD
ph = ["Cumulative wells N", "Cumulative MW (approx.)", "Subsurface $/kW", "Surface $/kW", "Installed $/kW",
      "Break-even $/kW", "Meets target IRR? (1=yes)"]
for i, h in enumerate(ph, 1):
    c = lc.cell(PR0, i, h); c.font = BOLD; c.fill = SUB; c.alignment = Alignment(wrap_text=True); c.border = BOX
lc.row_dimensions[PR0].height = 30
Ns = [30, 40, 50, 75, 100, 150, 200, 300, 500, 750, 1000, 2000, 5000, 10000]
for i, N in enumerate(Ns):
    rr = PR0 + 1 + i
    vals = [(N, NUM, BLUE), (f"=A{rr}/Wells_Block*Plant_MW", NUM, BLACK),
            (f"=$M$18*(A{rr}/$M$20)^$M$15", USD, BLACK), (f"=$M$19*(A{rr}/$M$20)^$M$16", USD, BLACK),
            (f"=C{rr}+D{rr}", USD, BLACK), ("=$M$21", USD, BLACK), (f"=IF(E{rr}<=F{rr},1,0)", "0", BLACK)]
    for col, (v, fmt, font) in enumerate(vals, 1):
        c = lc.cell(rr, col, v); c.font = font; c.number_format = fmt; c.border = BOX
PR1 = PR0 + len(Ns)
lc.conditional_formatting.add(f"G{PR0+1}:G{PR1}", CellIsRule(operator="equal", formula=["1"], fill=OUTFILL))

lc["L24"] = "Key results"; lc["L24"].font = BOLD; lc["L24"].fill = SUB
# Exact crossover: solve M18*(N/M20)^M15 + M19 = M21 for N (closed form when surface learning = 0).
# With surface learning on there is no closed form, so fall back to the first table row that meets the target.
res = [("Cumulative wells needed to hit target IRR (exact)",
        f'=IF(M21>=M17,M20,IF(M16=0,IF(AND(M15<0,M21>M19),M20*((M21-M19)/M18)^(1/M15),"not reached"),'
        f'IFERROR(INDEX(A{PR0+1}:A{PR1},MATCH(1,G{PR0+1}:G{PR1},0)),"> "&TEXT(A{PR1},"#,##0"))))', NUM1),
       ("  = approx. cumulative MW",
        '=IF(ISNUMBER(M25),M25/Wells_Block*Plant_MW,"not reached")', NUM),
       ("Model $/kW at Cape Google 400 (N_ref + 8 GeoBlocks)", "=$M$18*((N_Ref+8*Wells_Block)/N_Ref)^$M$15+$M$19*((N_Ref+8*Wells_Block)/N_Ref)^$M$16", USD),
       ("  vs Fervo's Cape Google 400 target", "=Capex_CG400", USD),
       ("Floor if only subsurface learns (surface cost)", "=$M$19", USD),
       ("  vs Fervo long-term target", "=Capex_LT", USD),
       ("Subsurface share needed for $3,000/kW w/o surface learning", "=1-Capex_LT/Capex_PhaseI", PCT)]
for k, (lab, f, fmt) in enumerate(res):
    rr = 25 + k
    lc.cell(rr, 12, lab).font = BLACK
    c = lc.cell(rr, 13, f); c.font = GREEN if f in ("=Capex_CG400", "=Capex_LT") else BLACK
    c.number_format = fmt; c.border = BOX; c.fill = OUTFILL
lc["L33"] = ("Reading: with surface learning = 0, installed cost cannot fall below the surface portion. "
             "Fervo's $3,000/kW target therefore requires surface-plant cost cuts and/or more MW per well, not drilling learning alone.")
lc["L33"].font = ITAL; lc["L33"].alignment = WRAP
lc.merge_cells("L33:O36")


def tidy_chart(ch, title, xt, yt):
    ch.title = title; ch.x_axis.title = xt; ch.y_axis.title = yt
    ch.roundedCorners = False
    ch.legend.position = "b"; ch.legend.overlay = False
    for t in (ch.title, ch.x_axis.title, ch.y_axis.title):
        if t is not None:
            t.overlay = False
    ch.x_axis.delete = False; ch.y_axis.delete = False
    ch.height, ch.width = 7.5, 15


ch = ScatterChart(); ch.style = 13
xs = Reference(lc, min_col=1, min_row=W0, max_row=W1)
s1 = Series(Reference(lc, min_col=4, min_row=W0, max_row=W1), xs, title="Actual $/ft (El-Sadi Fig. 4)")
s1.marker.symbol = "circle"; s1.marker.size = 7; s1.graphicalProperties.line.noFill = True
s1.marker.graphicalProperties.solidFill = "1F3864"; s1.marker.graphicalProperties.line.solidFill = "1F3864"
s2 = Series(Reference(lc, min_col=10, min_row=W0, max_row=W1), xs, title="Power-law fit (all wells)")
s2.marker.symbol = "none"; s2.smooth = True; s2.graphicalProperties.line.solidFill = "C00000"; s2.graphicalProperties.line.width = 22000
ch.series += [s1, s2]
tidy_chart(ch, "Fervo drilling cost per foot vs well number", "Cumulative horizontal wells (n)", "$/ft")

ch2 = ScatterChart(); ch2.style = 13
xs2 = Reference(lc, min_col=1, min_row=PR0 + 1, max_row=PR1)
t1 = Series(Reference(lc, min_col=5, min_row=PR0 + 1, max_row=PR1), xs2, title="Installed $/kW (learning curve)")
t1.marker.symbol = "circle"; t1.marker.size = 5; t1.graphicalProperties.line.solidFill = "1F3864"
t1.marker.graphicalProperties.solidFill = "1F3864"; t1.marker.graphicalProperties.line.solidFill = "1F3864"
t2 = Series(Reference(lc, min_col=6, min_row=PR0 + 1, max_row=PR1), xs2, title="Break-even $/kW for target IRR")
t2.marker.symbol = "none"; t2.graphicalProperties.line.solidFill = "C00000"; t2.graphicalProperties.line.dashStyle = "dash"; t2.graphicalProperties.line.width = 22000
ch2.series += [t1, t2]
ch2.x_axis.scaling.logBase = 10; ch2.x_axis.scaling.min = 10
tidy_chart(ch2, "Cost trajectory vs break-even (log x-axis)", "Cumulative wells drilled (log scale)", "$/kW")
lc.freeze_panes = "A5"

# ======================================================================== DCF
d = wb.create_sheet("DCF")
FC, LC_ = 3, 3 + 31            # columns C (year -1) .. AH (year 30)
FCOL, LCOL = CL(FC), CL(LC_)
OP0 = CL(FC + 2)               # column E = year 1
setw(d, {"A": 40, "B": 12})
for c in range(FC, LC_ + 1):
    d.column_dimensions[CL(c)].width = 11
d["A1"] = "Discounted cash flow - one 50 MW EGS GeoBlock (unlevered, after-tax, nominal $)"; d["A1"].font = H1
d["A2"] = ("All rows are formulas driven by the Inputs sheet. $ rows display in $000. Year -1/0 = construction; "
           "years 1-30 = operations. Taxes assume losses/credits are usable when earned.")
d["A2"].font = ITAL

rows = {}
labels = [
    ("year", "Year", "", "0"),
    ("op", "Operating flag", "1/0", "0"),
    ("ppa", "PPA flag", "1/0", "0"),
    ("fac", "Output factor (thermal decline)", "x", "0.000"),
    ("gen1", "Generation at 100% capacity factor", "MWh", NUM),
    ("gen", "Net generation", "MWh", NUM),
    ("ppaidx", "PPA price index (escalator x PPA flag)", "x", "0.000"),
    ("merch", "Post-PPA price", "$/MWh", USD2),
    ("price", "Realized price", "$/MWh", USD2),
    ("rev", "Revenue", "$000", USDK),
    ("roy", "Royalty rate", "%", PCT2),
    ("royd", "Royalty", "$000", USDK),
    ("om", "Fixed O&M", "$000", USDK),
    ("ebitda", "EBITDA", "$000", USDK),
    ("capex", "Capital expenditure", "$000", USDK),
    ("macrs", "MACRS rate", "%", PCT2),
    ("dep", "Tax depreciation", "$000", USDK),
    ("ti", "Taxable income", "$000", USDK),
    ("tax", "Income tax (-) / benefit (+)", "$000", USDK),
    ("ptcr", "PTC rate", "$/MWh", USD2),
    ("ptc", "Production tax credit", "$000", USDK),
    ("itc", "Investment tax credit", "$000", USDK),
    ("fcf", "Unlevered after-tax free cash flow", "$000", USDK),
    ("cum", "Cumulative free cash flow", "$000", USDK),
    ("df", "Discount factor @ target IRR", "x", "0.0000"),
    ("pv", "PV of free cash flow", "$000", USDK),
]
R0 = 4
for i, (k, lab, unit, fmt) in enumerate(labels):
    rows[k] = R0 + i
for k, lab, unit, fmt in labels:
    rr = rows[k]
    d.cell(rr, 1, lab).font = BOLD if k in ("ebitda", "fcf", "rev") else BLACK
    d.cell(rr, 2, unit).font = ITAL
R = rows
basis = "Capex_kW*Plant_MW*1000"
for c in range(FC, LC_ + 1):
    L = CL(c)
    y = f"{L}${R['year']}"
    f = {
        "year": "=-1" if c == FC else f"={CL(c-1)}{R['year']}+1",
        "op": f"=IF(AND({y}>=1,{y}<=Plant_Life),1,0)",
        "ppa": f"=IF(AND({y}>=1,{y}<=PPA_Term),1,0)*{L}{R['op']}",
        "fac": f"={L}{R['op']}*(1-Output_Decline)^MAX({y}-1,0)",
        "gen1": f"=Plant_MW*8760*{L}{R['fac']}",
        "gen": f"={L}{R['gen1']}*Cap_Factor",
        "ppaidx": f"={L}{R['ppa']}*(1+PPA_Esc)^MAX({y}-1,0)",
        "merch": f"=({L}{R['op']}-{L}{R['ppa']})*Merchant_Price*(1+Inflation)^MAX({y}-1,0)",
        "price": f"={L}{R['ppaidx']}*PPA_Price+{L}{R['merch']}",
        "rev": f"={L}{R['gen']}*{L}{R['price']}",
        "roy": f"={L}{R['op']}*IF({y}<=10,Royalty_1,Royalty_2)",
        "royd": f"=-{L}{R['rev']}*{L}{R['roy']}",
        "om": f"=-{L}{R['op']}*OM_kW*Plant_MW*1000*(1+Inflation)^MAX({y}-1,0)",
        "ebitda": f"={L}{R['rev']}+{L}{R['royd']}+{L}{R['om']}",
        "capex": f"=-{basis}*IF({y}=-1,Capex_Share_Ym1,IF({y}=0,1-Capex_Share_Ym1,0))",
        "macrs": f"=IF(AND({y}>=1,{y}<=ROWS(MACRS)),INDEX(MACRS,MAX({y},1)),0)",
        "dep": f'=-{L}{R["macrs"]}*{basis}*(1-IF(Credit_Type="ITC",0.5*ITC_Rate,0))',
        "ti": f"={L}{R['ebitda']}+{L}{R['dep']}",
        "tax": f"=-{L}{R['ti']}*Tax_Rate",
        "ptcr": f'=IF(AND(Credit_Type="PTC",{y}>=1,{y}<=PTC_Years),PTC_Rate*(1+Inflation)^MAX({y}-1,0),0)*{L}{R["op"]}',
        "ptc": f"={L}{R['gen']}*{L}{R['ptcr']}",
        "itc": f'=IF(AND(Credit_Type="ITC",{y}=1),ITC_Rate*{basis},0)',
        "fcf": f"={L}{R['ebitda']}+{L}{R['capex']}+{L}{R['tax']}+{L}{R['ptc']}+{L}{R['itc']}",
        "cum": f"={L}{R['fcf']}" if c == FC else f"={CL(c-1)}{R['cum']}+{L}{R['fcf']}",
        "df": f"=1/(1+Target_IRR)^{y}",
        "pv": f"={L}{R['fcf']}*{L}{R['df']}",
    }
    for k, lab, unit, fmt in labels:
        cell = d.cell(R[k], c, f[k]); cell.font = BLACK; cell.number_format = fmt
        if k == "year":
            cell.font = BOLD; cell.fill = SUB
        if k in ("ebitda", "fcf"):
            cell.font = BOLD
for k in ("ebitda", "fcf"):
    for c in range(1, LC_ + 1):
        d.cell(R[k], c).border = Border(top=thin)
d.freeze_panes = d.cell(R0 + 1, FC)

rng = lambda k, a=OP0: f"${a}${R[k]}:${LCOL}${R[k]}"   # operating-year range (years 1-30)
S0 = R["pv"] + 3
d.cell(S0, 1, "Summary - selected scenario").font = BOLD
d.cell(S0, 1).fill = SUB; d.cell(S0, 2).fill = SUB
summ = [
    ("Selected installed cost", "=Capex_kW", "$/kW", USD, None),
    ("Total installed cost", f"=Capex_kW*Plant_MW*1000", "$M", USDM, None),
    ("Project IRR (unlevered, after-tax)", f"=IFERROR(IRR({FCOL}{R['fcf']}:{LCOL}{R['fcf']}),\"n/a\")", "%", PCT, "Project_IRR"),
    ("NPV @ target IRR", f"=SUM({FCOL}{R['pv']}:{LCOL}{R['pv']})", "$M", USDM, "Project_NPV"),
    ("Payback (operating years to cumulative FCF >= 0)", f"=IF(MAX({FCOL}{R['cum']}:{LCOL}{R['cum']})<0,\"> life\",COUNTIF({rng('cum')},\"<0\")+1)", "years", "0", None),
    ("LCOE, pre-tax, no credits (PV costs / PV MWh @ target rate)",
     f"=-(SUMPRODUCT({FCOL}{R['capex']}:{LCOL}{R['capex']},{FCOL}{R['df']}:{LCOL}{R['df']})+SUMPRODUCT({rng('om')},{rng('df')})+SUMPRODUCT({rng('royd')},{rng('df')}))/SUMPRODUCT({rng('gen')},{rng('df')})",
     "$/MWh", USD2, "LCOE"),
]
B0 = S0 + 1 + len(summ) + 1
be = [
    ("Break-even installed cost (closed form)", None, None, None, None),
    ("A = PV of after-tax operating cash flow + PTC, yrs 1-30",
     f"=SUMPRODUCT({rng('ebitda')},{rng('df')})*(1-Tax_Rate)+SUMPRODUCT({rng('ptc')},{rng('df')})", "$M", USDM, "PV_Operating"),
    ("PV of MACRS schedule per $1 of basis", f"=SUMPRODUCT({rng('macrs')},{rng('df')})", "x", "0.0000", "PV_MACRS"),
    ("F = PV cost of $1 capex net of tax shield & ITC",
     f'=Capex_Share_Ym1*(1+Target_IRR)+(1-Capex_Share_Ym1)-IF(Credit_Type="ITC",ITC_Rate,0)/(1+Target_IRR)-Tax_Rate*(1-IF(Credit_Type="ITC",0.5*ITC_Rate,0))*PV_MACRS',
     "x", "0.0000", "Capex_Factor"),
    ("Break-even installed cost = A / F / kW", "=PV_Operating/Capex_Factor/(Plant_MW*1000)", "$/kW", USD, "Breakeven_kW"),
    ("Check: A - F x capex  minus  NPV (should be 0)", f"=PV_Operating-Capex_Factor*Capex_kW*Plant_MW*1000-Project_NPV", "$", USD, None),
    ("NPV @ target if built at Phase I cost ($7,000/kW)", "=PV_Operating-Capex_Factor*Capex_PhaseI*Plant_MW*1000", "$M", USDM, None),
    ("NPV @ target if built at Cape Google 400 target ($5,500/kW)", "=PV_Operating-Capex_Factor*Capex_CG400*Plant_MW*1000", "$M", USDM, None),
    ("NPV @ target if built at long-term target ($3,000/kW)", "=PV_Operating-Capex_Factor*Capex_LT*Plant_MW*1000", "$M", USDM, None),
    ("Required cost decline from Phase I to break even", "=1-Breakeven_kW/Capex_PhaseI", "%", PCT, None),
]
for k, (lab, f, unit, fmt, nm) in enumerate(summ):
    rr = S0 + 1 + k
    d.cell(rr, 1, lab).font = BLACK
    c = d.cell(rr, 2, f); c.font = GREEN if f == "=Capex_kW" else BLACK; c.number_format = fmt; c.border = BOX; c.fill = OUTFILL
    d.cell(rr, 3, unit).font = ITAL
    if nm:
        name(nm, f"DCF!$B${rr}")
for k, (lab, f, unit, fmt, nm) in enumerate(be):
    rr = B0 + k
    if f is None:
        d.cell(rr, 1, lab).font = BOLD; d.cell(rr, 1).fill = SUB; d.cell(rr, 2).fill = SUB
        continue
    d.cell(rr, 1, lab).font = BLACK
    c = d.cell(rr, 2, f); c.font = BLACK; c.number_format = fmt; c.border = BOX; c.fill = OUTFILL
    d.cell(rr, 3, unit).font = ITAL
    if nm:
        name(nm, f"DCF!$B${rr}")
note_r = B0 + len(be) + 1
d.cell(note_r, 1, ("Why closed form: NPV is linear in capex, so NPV = A - F x Capex. Setting NPV = 0 at the target IRR gives the "
                   "break-even cost directly (no Goal Seek needed) and lets the Sensitivity sheet recompute it in one formula per cell.")).font = ITAL
d.column_dimensions["A"].width = 52

# ================================================================ Sensitivity
s = wb.create_sheet("Sensitivity")
setw(s, {"A": 24})
for c in range(2, 12):
    s.column_dimensions[CL(c)].width = 12
s["A1"] = "Sensitivity analysis - break-even installed cost and NPV"; s["A1"].font = H1
s["A2"] = ("Each cell recomputes the DCF's closed-form break-even (A / F) with the row and column inputs overridden; "
           "all other inputs stay at their Inputs-sheet values. Green = more room for cost; compare with Phase I $7,000/kW.")
s["A2"].font = ITAL

D = lambda k: f"DCF!${OP0}${R[k]}:${LCOL}${R[k]}"


def A_expr(P="PPA_Price", CFv="Cap_Factor", df=None, gen1=None):
    df = df or D("df")
    gen1 = gen1 or D("gen1")
    return (f"(SUMPRODUCT({gen1}*{CFv},({D('ppaidx')}*{P}+{D('merch')})*(1-{D('roy')})*(1-Tax_Rate)+{D('ptcr')},{df})"
            f"+(1-Tax_Rate)*SUMPRODUCT({D('om')},{df}))")


def grid(top, title, row_lab, col_lab, rvals, cvals, rfmt, cfmt, cell_fn, out_fmt, scale="diverge"):
    s.cell(top, 1, title).font = BOLD
    s.cell(top + 1, 1, f"{row_lab} (rows) \\ {col_lab} (columns)").font = ITAL
    for j, v in enumerate(cvals):
        c = s.cell(top + 2, 2 + j, v); c.font = BLUE; c.number_format = cfmt; c.fill = SUB; c.border = BOX
    for i, v in enumerate(rvals):
        rr = top + 3 + i
        c = s.cell(rr, 1, v); c.font = BLUE; c.number_format = rfmt; c.fill = SUB; c.border = BOX
        for j in range(len(cvals)):
            colL = CL(2 + j)
            cc = s.cell(rr, 2 + j, cell_fn(f"$A{rr}", f"{colL}${top+2}"))
            cc.font = BLACK; cc.number_format = out_fmt; cc.border = BOX
    area = f"B{top+3}:{CL(1+len(cvals))}{top+2+len(rvals)}"
    if scale == "diverge":
        s.conditional_formatting.add(area, ColorScaleRule(start_type="min", start_color="F8696B", mid_type="percentile",
                                                          mid_value=50, mid_color="FFEB84", end_type="max", end_color="63BE7B"))
    else:
        s.conditional_formatting.add(area, ColorScaleRule(start_type="min", start_color="F8696B", mid_type="num",
                                                          mid_value=0, mid_color="FFFFFF", end_type="max", end_color="63BE7B"))
    return top + 3 + len(rvals)


# Grid 1: break-even $/kW vs PPA price x capacity factor
g1 = grid(4, "Grid 1 - Break-even installed cost ($/kW) vs PPA price and capacity factor", "PPA price ($/MWh)", "Capacity factor",
          [70, 80, 90, 100, 110, 115, 120, 130], [0.75, 0.80, 0.83, 0.88, 0.93], USD, PCT,
          lambda rc, cc: f"={A_expr(P=rc, CFv=cc)}/Capex_Factor/(Plant_MW*1000)", USD)

# Grid 2: break-even $/kW vs target IRR x thermal decline
def g2cell(rc, cc):
    df = f"(1+{rc})^(-{D('year')})"
    gen1 = f"(Plant_MW*8760*{D('op')}*(1-{cc})^({D('year')}-1))"
    Fexp = (f"({'Capex_Share_Ym1'}*(1+{rc})+(1-Capex_Share_Ym1)-IF(Credit_Type=\"ITC\",ITC_Rate,0)/(1+{rc})"
            f"-Tax_Rate*(1-IF(Credit_Type=\"ITC\",0.5*ITC_Rate,0))*SUMPRODUCT({D('macrs')},{df}))")
    return f"={A_expr(df=df, gen1=gen1)}/{Fexp}/(Plant_MW*1000)"


g2 = grid(g1 + 2, "Grid 2 - Break-even installed cost ($/kW) vs target IRR and annual output decline", "Target IRR", "Output decline (%/yr)",
          [0.06, 0.07, 0.08, 0.09, 0.10, 0.11, 0.12], [0.0, 0.005, 0.01, 0.02, 0.03], PCT, "0.0%", g2cell, USD)

# Grid 3: NPV vs installed cost x PPA price
g3 = grid(g2 + 2, "Grid 3 - NPV at target IRR ($M) vs installed cost and PPA price", "Installed cost ($/kW)", "PPA price ($/MWh)",
          [7000, 6500, 6000, 5500, 5000, 4500, 4000, 3500, 3000], [80, 90, 100, 115, 130], USD, USD,
          lambda rc, cc: f"=({A_expr(P=cc)}-Capex_Factor*{rc}*Plant_MW*1000)/1E6", '$#,##0.0;($#,##0.0);"-"', scale="zero")

ck = g3 + 2
s.cell(ck, 1, "Check: Grid 1 at base inputs minus DCF break-even (should be 0)").font = ITAL
s.cell(ck, 5, f"={A_expr()}/Capex_Factor/(Plant_MW*1000)-Breakeven_kW").number_format = USD2
s.cell(ck + 1, 1, "One-at-a-time tornado analysis is on the Tornado sheet; the Monte Carlo simulation is on the Monte_Carlo sheet. All charts are on the Charts sheet.").font = ITAL

# ================================================================== Tornado
# One-at-a-time sensitivity. Every case re-runs the project economics with formulas:
#   A  = PV of after-tax operating cash flow + PTC   (SUMPRODUCT over operating years 1-30)
#   F  = PV cost of $1 of capex net of depreciation tax shield and ITC
#   Break-even $/kW = A / F / kW        (identical to the DCF sheet's closed form)
# IRR cases use a full 32-year cash-flow block (section 5) and Excel's IRR().
import os
import numpy as np
from openpyxl.chart import BarChart

tor = wb.create_sheet("Tornado")
setw(tor, {"A": 7, "B": 34, "C": 11})
for c in range(4, 40):
    tor.column_dimensions[CL(c)].width = 11
tor["A1"] = "Tornado analysis - one input at a time from Low to High (all other inputs at Base)"; tor["A1"].font = H1
tor["A2"] = ("All values are live formulas driven by the Inputs sheet (Base / Low / High columns). Change a range on Inputs and "
             "the tornado tables and charts update. Charts are on the Charts sheet.")
tor["A2"].font = ITAL

# ---- helper rows shared with Monte_Carlo
section(tor, 4, "Helper rows (used by the Tornado and Monte_Carlo formulas)", 33)
tor.cell(5, 2, "Operating year").font = BOLD
tor.cell(6, 2, "MACRS depreciation rate").font = BOLD
for k in range(30):
    c = tor.cell(5, 3 + k, k + 1); c.font = BLACK; c.number_format = "0"; c.fill = SUB
    c = tor.cell(6, 3 + k, f"=IF({CL(3+k)}5<=ROWS(MACRS),INDEX(MACRS,{CL(3+k)}5),0)"); c.font = BLACK; c.number_format = PCT2
name("Yr_Op", "Tornado!$C$5:$AF$5")
name("MACRS_Row", "Tornado!$C$6:$AF$6")


def engine_A(CF, d, P, e, T, M, i, OM, PTC, r):
    """PV of after-tax operating cash flow + PTC, as one SUMPRODUCT over Yr_Op (years 1-30)."""
    g = f"Plant_MW*8760*{CF}*(Yr_Op<=Plant_Life)*(1-{d})^(Yr_Op-1)"
    price = f"((Yr_Op<={T})*{P}*(1+{e})^(Yr_Op-1)+(Yr_Op>{T})*{M}*(1+{i})^(Yr_Op-1))"
    roy = "((Yr_Op<=10)*Royalty_1+(Yr_Op>10)*Royalty_2)"
    ptcr = f'(Credit_Type="PTC")*(Yr_Op<=PTC_Years)*{PTC}*(1+{i})^(Yr_Op-1)'
    df = f"(1+{r})^(-Yr_Op)"
    return (f"=SUMPRODUCT({g}*({price}*(1-{roy})*(1-Tax_Rate)+{ptcr})*{df})"
            f"-(1-Tax_Rate)*SUMPRODUCT({OM}*Plant_MW*1000*(Yr_Op<=Plant_Life)*(1+{i})^(Yr_Op-1)*{df})")


def engine_F(s_, r):
    """PV cost of $1 capex: spend timing, less ITC, less PV of MACRS tax shield."""
    return (f'={s_}*(1+{r})+(1-{s_})-(Credit_Type="ITC")*ITC_Rate/(1+{r})'
            f'-Tax_Rate*(1-0.5*(Credit_Type="ITC")*ITC_Rate)*SUMPRODUCT(MACRS_Row*(1+{r})^(-Yr_Op))')


# ---- 1. inputs for the tornado
TV = [  # key, label, Inputs name, TEXT() format for chart labels, cell number format
    ("CF", "Capacity factor", "Cap_Factor", "0%", PCT),
    ("d", "Output decline (thermal drawdown)", "Output_Decline", "0.0%", PCT),
    ("P", "PPA price, year 1 ($/MWh)", "PPA_Price", "$0", USD),
    ("e", "PPA escalator", "PPA_Esc", "0.0%", PCT),
    ("T", "PPA term (years)", "PPA_Term", "0", "0"),
    ("M", "Post-PPA price ($/MWh)", "Merchant_Price", "$0", USD),
    ("i", "Inflation", "Inflation", "0.0%", PCT),
    ("OM", "Fixed O&M ($/kW-yr)", "OM_kW", "$0", USD),
    ("PTC", "Tax credit, PTC ($/MWh)", "PTC_Rate", "$0", USD),
    ("s", "Capex share in year -1", "Capex_Share_Ym1", "0%", PCT),
    ("r", "Target IRR (discount rate)", "Target_IRR", "0%", PCT),
    ("K", "Installed cost ($/kW)", None, "$#,##0", USD),
]
TR = 8
section(tor, TR, "1. Tornado inputs (linked to Inputs: Base, Low, High)", 33)
for j, h in enumerate(["#", "Input", "Base", "Low", "High", "Range label (for chart)"]):
    c = tor.cell(TR + 1, 1 + j, h); c.font = BOLD; c.fill = SUB; c.border = BOX
TIN = {}
for k, (key, lab, nm, tfmt, fmt) in enumerate(TV):
    rr = TR + 2 + k
    TIN[key] = rr
    tor.cell(rr, 1, k + 1).font = BLACK
    tor.cell(rr, 2, lab).font = BLACK
    if nm:
        ir = INPUT_ROW[nm]
        vals = (f"={nm}", f"=Inputs!C{ir}", f"=Inputs!D{ir}")
    else:   # installed cost: base = Phase I actual, range = long-term target to Phase I
        vals = ("=Capex_PhaseI", "=Capex_LT", "=Capex_PhaseI")
    for j, v in enumerate(vals):
        c = tor.cell(rr, 3 + j, v); c.font = GREEN; c.number_format = fmt; c.border = BOX
    c = tor.cell(rr, 6, f'=B{rr}&" ("&TEXT(D{rr},"{tfmt}")&" / "&TEXT(E{rr},"{tfmt}")&")"'); c.font = BLACK
tor.column_dimensions["F"].width = 11
tor.cell(TR + 2 + len(TV), 2, "Installed cost only matters for the IRR tornado (break-even does not depend on cost).").font = ITAL

# ---- 2. scenario cases
CR = TR + len(TV) + 4
section(tor, CR, "2. Scenario cases - each row = Base with one input moved to its Low or High value", 33)
PCOLS = [k for k, *_ in TV]                       # parameter columns D..O
case_hdr = ["Case", "Input moved", "Setting"] + [t[1].split(" (")[0] for t in TV] + ["A: PV operating ($M)", "F: capex factor",
                                                                                   "Break-even ($/kW)", "IRR at case cost"]
for j, h in enumerate(case_hdr):
    c = tor.cell(CR + 1, 1 + j, h); c.font = BOLD; c.fill = SUB; c.border = BOX; c.alignment = Alignment(wrap_text=True)
tor.row_dimensions[CR + 1].height = 42
PC = {key: CL(4 + j) for j, key in enumerate(PCOLS)}   # parameter column letters
cA, cF, cBE, cIRR = CL(4 + len(PCOLS)), CL(5 + len(PCOLS)), CL(6 + len(PCOLS)), CL(7 + len(PCOLS))
cases = [("Base", None, None)] + [(f"{TV[k][1].split(' (')[0]}", TV[k][0], side) for k in range(len(TV)) for side in ("Low", "High")]
CASE_ROW = {}
for n, (lab, key, side) in enumerate(cases):
    rr = CR + 2 + n
    CASE_ROW[(key, side)] = rr
    tor.cell(rr, 1, n).font = BLACK
    tor.cell(rr, 2, lab).font = BLACK
    tor.cell(rr, 3, side or "Base").font = BLACK
    for j, pk in enumerate(PCOLS):
        src_col = {"Low": "D", "High": "E"}[side] if pk == key else "C"
        c = tor.cell(rr, 4 + j, f"=${src_col}${TIN[pk]}"); c.font = BLACK; c.number_format = TV[j][4]
        if pk == key:
            c.fill = YELLOW
    p = {k: f"${PC[k]}{rr}" for k in PCOLS}
    c = tor.cell(rr, 4 + len(PCOLS), engine_A(p["CF"], p["d"], p["P"], p["e"], p["T"], p["M"], p["i"], p["OM"], p["PTC"], p["r"]))
    c.number_format = USDM
    c = tor.cell(rr, 5 + len(PCOLS), engine_F(p["s"], p["r"])); c.number_format = "0.0000"
    c = tor.cell(rr, 6 + len(PCOLS), f"={cA}{rr}/{cF}{rr}/(Plant_MW*1000)"); c.number_format = USD; c.fill = OUTFILL
    for col in range(4 + len(PCOLS), 8 + len(PCOLS)):
        tor.cell(rr, col).border = BOX; tor.cell(rr, col).font = BLACK
CASE_LAST = CR + 1 + len(cases)
BASE_ROW = CASE_ROW[(None, None)]

# ---- 5 (built first so section 3/4 can reference it). Cash flows for IRR
FR = CASE_LAST + 40
section(tor, FR, "5. Cash flows by case (installed cost from column O) - used only for the IRR tornado", 36)
tor.cell(FR + 1, 2, "Case \\ Year").font = BOLD
YC0 = 3                                            # column C = year -1
for k, yv in enumerate(range(-1, 31)):
    c = tor.cell(FR + 1, YC0 + k, yv); c.font = BOLD; c.fill = SUB; c.number_format = "0"
YL0, YL1 = CL(YC0), CL(YC0 + 31)
for n, (lab, key, side) in enumerate(cases):
    rr = FR + 2 + n
    cr = CR + 2 + n
    tor.cell(rr, 1, n).font = BLACK
    tor.cell(rr, 2, f"=B{cr}&\" - \"&C{cr}").font = BLACK
    p = {k: f"${PC[k]}${cr}" for k in PCOLS}
    for k in range(32):
        L = CL(YC0 + k)
        t = f"{L}${FR+1}"
        basis = f"{p['K']}*Plant_MW*1000"
        itc = '(Credit_Type="ITC")*ITC_Rate'
        gen = f"Plant_MW*8760*{p['CF']}*({t}<=Plant_Life)*(1-{p['d']})^({t}-1)"
        price = f"(({t}<={p['T']})*{p['P']}*(1+{p['e']})^({t}-1)+({t}>{p['T']})*{p['M']}*(1+{p['i']})^({t}-1))"
        roy = f"IF({t}<=10,Royalty_1,Royalty_2)"
        om = f"{p['OM']}*Plant_MW*1000*({t}<=Plant_Life)*(1+{p['i']})^({t}-1)"
        ptc = f'(Credit_Type="PTC")*({t}<=PTC_Years)*{p["PTC"]}*(1+{p["i"]})^({t}-1)*{gen}'
        f_ = (f"=IF({t}<1,-{basis}*IF({t}=-1,{p['s']},1-{p['s']}),"
              f"({gen}*{price}*(1-{roy})-{om})*(1-Tax_Rate)+Tax_Rate*INDEX(MACRS_Row,{t})*{basis}*(1-0.5*{itc})"
              f"+{ptc}+IF({t}=1,{itc}*{basis},0))")
        c = tor.cell(rr, YC0 + k, f_); c.font = BLACK; c.number_format = USDK
    # IRR back in the case table
    c = tor.cell(cr, 7 + len(PCOLS), f'=IFERROR(IRR({YL0}{rr}:{YL1}{rr}),"n/a")'); c.number_format = PCT2; c.fill = OUTFILL
tor.cell(FR + 3 + len(cases), 2, "Cash flows in $000. Same formulas as the DCF sheet (unlevered, after-tax, nominal).").font = ITAL


def tornado_tables(top, title, keys, val_col, fmt, delta_fmt, tag):
    """Unsorted swing table + table sorted by swing (largest first) that feeds the chart."""
    section(tor, top, title, 33)
    hdr = ["#", "Input", "Value at Low", "Value at High", "Swing", "Sort key"]
    for j, h in enumerate(hdr):
        c = tor.cell(top + 1, 1 + j, h); c.font = BOLD; c.fill = SUB; c.border = BOX
    r0 = top + 2
    for n, key in enumerate(keys):
        rr = r0 + n
        tor.cell(rr, 1, n + 1).font = BLACK
        c = tor.cell(rr, 2, f"=F{TIN[key]}"); c.font = BLACK
        c = tor.cell(rr, 3, f"={val_col}{CASE_ROW[(key, 'Low')]}"); c.number_format = fmt
        c = tor.cell(rr, 4, f"={val_col}{CASE_ROW[(key, 'High')]}"); c.number_format = fmt
        c = tor.cell(rr, 5, f"=ABS(D{rr}-C{rr})"); c.number_format = fmt
        c = tor.cell(rr, 6, f"=E{rr}+ROW()*1E-9"); c.number_format = "0.000"   # tie-break so ranks are unique
        for col in range(1, 7):
            tor.cell(rr, col).border = BOX
    r1 = r0 + len(keys) - 1
    # sorted table (columns H..L)
    tor.cell(top + 1, 8, "Rank").font = BOLD
    for j, h in enumerate(["Input (range Low / High)", "Change at Low", "Change at High", "Value at Low", "Value at High"]):
        c = tor.cell(top + 1, 9 + j, h); c.font = BOLD; c.fill = SUB; c.border = BOX
    tor.cell(top + 1, 8).fill = SUB
    base_ref = f"${val_col}${BASE_ROW}"
    for n in range(len(keys)):
        rr = r0 + n
        m = f"MATCH(LARGE($F${r0}:$F${r1},H{rr}),$F${r0}:$F${r1},0)"
        tor.cell(rr, 8, n + 1).font = BLACK
        tor.cell(rr, 9, f"=INDEX($B${r0}:$B${r1},{m})").font = BLACK
        c = tor.cell(rr, 12, f"=INDEX($C${r0}:$C${r1},{m})"); c.number_format = fmt
        c = tor.cell(rr, 13, f"=INDEX($D${r0}:$D${r1},{m})"); c.number_format = fmt
        c = tor.cell(rr, 10, f"=L{rr}-{base_ref}"); c.number_format = delta_fmt
        c = tor.cell(rr, 11, f"=M{rr}-{base_ref}"); c.number_format = delta_fmt
        for col in range(8, 14):
            tor.cell(rr, col).border = BOX
    tor.column_dimensions["I"].width = 44
    tor.cell(r1 + 1, 2, f"Base value: ").font = BOLD
    c = tor.cell(r1 + 1, 3, f"={base_ref}"); c.number_format = fmt; c.fill = OUTFILL; c.border = BOX
    return r0, r1, r1 + 1


BEK = ["CF", "d", "P", "e", "T", "M", "i", "OM", "PTC", "s", "r"]
IRK = ["CF", "d", "P", "e", "T", "M", "i", "OM", "PTC", "s", "K"]
T3 = CASE_LAST + 2
TB0, TB1, TBB = tornado_tables(T3, "3. Tornado A - break-even installed cost ($/kW) at the target IRR", BEK, cBE, USD,
                               '+$#,##0;-$#,##0;$0', "be")
T4 = TBB + 3
TI0, TI1, TIB = tornado_tables(T4, "4. Tornado B - project IRR at Phase I installed cost ($7,000/kW)", IRK, cIRR, PCT2,
                               '+0.0%;-0.0%;0.0%', "irr")
ck_r = TIB + 2
tor.cell(ck_r, 2, "Check: base break-even minus DCF break-even (should be 0)").font = ITAL
c = tor.cell(ck_r, 3, f"={cBE}{BASE_ROW}-Breakeven_kW"); c.number_format = USD2
tor.cell(ck_r + 1, 2, "Check: base IRR minus DCF IRR (0 when Inputs scenario = 1)").font = ITAL
c = tor.cell(ck_r + 1, 3, f'=IF(Capex_Scenario=1,{cIRR}{BASE_ROW}-Project_IRR,"scenario not 1")'); c.number_format = "0.0000%"
assert ck_r + 3 < FR, "cash-flow block overlaps tornado tables"
tor.freeze_panes = "C4"

# ============================================================== Monte_Carlo
# The random numbers are fixed (generated once with numpy, seed 5200) so results are reproducible; all
# sampling (inverse-CDF transforms) and all economics are Excel formulas on this sheet.
N_MC = int(os.environ.get("N_MC", 5000))
MC_SEED = 5200
MCV = [  # key, label, distribution, a(min), c(mode), b(max), kind
    ("CF", "Capacity factor", "Triangular", "Cap_Factor", "tri"),
    ("d", "Output decline (%/yr)", "Triangular", "Output_Decline", "tri"),
    ("P", "PPA price, year 1 ($/MWh)", "Triangular", "PPA_Price", "tri"),
    ("e", "PPA escalator", "Triangular", "PPA_Esc", "tri"),
    ("T", "PPA term (years)", "Discrete uniform", "PPA_Term", "int"),
    ("M", "Post-PPA price ($/MWh)", "Triangular", "Merchant_Price", "tri"),
    ("i", "Inflation", "Triangular", "Inflation", "tri"),
    ("OM", "Fixed O&M ($/kW-yr)", "Triangular", "OM_kW", "tri"),
    ("PTC", "Tax credit, PTC ($/MWh)", "Bernoulli", "PTC_Rate", "bern"),
    ("s", "Capex share in year -1", "Triangular", "Capex_Share_Ym1", "tri"),
    ("LR", "Subsurface learning rate", "Triangular", None, "tri"),
    ("SUB", "Subsurface share of cost", "Triangular", "Sub_Share", "tri"),
    ("SLR", "Surface-plant learning rate", "Triangular", "Surface_LR", "tri"),
    ("NREF", "Wells behind Phase I cost (N_ref)", "Uniform", "N_Ref", "uni"),
]
FMT = {"CF": PCT, "d": PCT2, "P": USD2, "e": PCT2, "T": "0", "M": USD2, "i": PCT2, "OM": USD2, "PTC": USD,
       "s": PCT, "LR": PCT, "SUB": PCT, "SLR": PCT, "NREF": NUM1}

# fixed uniforms on their own sheet
mu = wb.create_sheet("MC_Uniforms")
setw(mu, {"A": 8})
mu["A1"] = "Draw"; mu["A1"].font = BOLD
U = np.random.default_rng(MC_SEED).random((N_MC, len(MCV)))
for j, (key, lab, *_r) in enumerate(MCV):
    c = mu.cell(1, 2 + j, f"U({lab})"); c.font = BOLD; c.fill = SUB
    mu.column_dimensions[CL(2 + j)].width = 14
for i_ in range(N_MC):
    mu.cell(2 + i_, 1, i_ + 1)
    for j in range(len(MCV)):
        mu.cell(2 + i_, 2 + j, float(U[i_, j])).font = BLUE
mu.cell(1, 2 + len(MCV) + 1, (f"Uniform(0,1) random numbers, generated once with numpy default_rng(seed={MC_SEED}) and stored as values "
                              "so the Monte Carlo is reproducible. To re-sample, replace them with =RAND() (results then change on every recalculation).")).font = ITAL
mu.freeze_panes = "B2"

mc = wb.create_sheet("Monte_Carlo")
setw(mc, {"A": 8, "B": 36, "C": 16, "D": 13, "E": 13, "F": 13, "G": 13})
for c in range(8, 30):
    mc.column_dimensions[CL(c)].width = 13
mc["A1"] = f"Monte Carlo simulation - {N_MC:,} draws, all sampling and economics as Excel formulas"; mc["A1"].font = H1
mc["A2"] = ("Each draw samples the uncertain inputs (inverse-CDF of the fixed uniforms on MC_Uniforms), then computes the closed-form "
            "break-even cost and NPV at three installed costs. Ranges come from the Inputs sheet; charts are on the Charts sheet.")
mc["A2"].font = ITAL

section(mc, 4, "Settings", 12)
settings = [("Probability the $30/MWh PTC is received", 0.90, PCT, BLUE, "MC_PCredit",
             "Policy / start-date risk: full credit only if construction starts by end-2033 (OBBBA)."),
            ("Target IRR used as discount rate (held fixed)", "=Target_IRR", PCT, GREEN, None,
             "The investor hurdle, not an uncertain outcome."),
            ("Number of draws", f"=COUNT($A${0}:$A${0})", "#,##0", BLACK, "MC_N", "")]
MC_S0 = 5
for k, (lab, v, fmt, font, nm, note) in enumerate(settings):
    rr = MC_S0 + k
    mc.cell(rr, 2, lab).font = BLACK
    c = mc.cell(rr, 3, v); c.font = font; c.number_format = fmt; c.border = BOX
    if font is BLUE:
        c.fill = YELLOW
    mc.cell(rr, 4, note).font = ITAL
    if nm:
        name(nm, f"Monte_Carlo!$C${rr}")
MC_N_ROW = MC_S0 + 2

DR = 9
section(mc, DR, "Input distributions (Min / Mode / Max link to Inputs Low / Base / High)", 12)
for j, h in enumerate(["#", "Input", "Distribution", "Min", "Mode", "Max", "Sampling formula"]):
    c = mc.cell(DR + 1, 1 + j, h); c.font = BOLD; c.fill = SUB; c.border = BOX
DROW = {}
for k, (key, lab, dist, nm, kind) in enumerate(MCV):
    rr = DR + 2 + k
    DROW[key] = rr
    mc.cell(rr, 1, k + 1).font = BLACK
    mc.cell(rr, 2, lab).font = BLACK
    mc.cell(rr, 3, dist).font = BLACK
    if key == "LR":
        vals = [(0.18, BLUE), ("=Learning_Curve!N7", GREEN), (0.40, BLUE)]
        how = "a: NREL ATB / pre-drill 18%; c: fitted to Fervo's 8 wells; b: 40%"
    elif kind == "bern":
        vals = [(0, BLUE), (None, None), (f"={nm}", GREEN)]
        how = "Max if U < P(credit), else 0"
    elif kind in ("int", "uni"):
        ir = INPUT_ROW[nm]
        vals = [(f"=Inputs!C{ir}", GREEN), (None, None), (f"=Inputs!D{ir}", GREEN)]
        how = "INT(a + U*(b-a+1)), capped at b" if kind == "int" else "a + U*(b-a)"
    else:
        ir = INPUT_ROW[nm]
        vals = [(f"=Inputs!C{ir}", GREEN), (f"={nm}", GREEN), (f"=Inputs!D{ir}", GREEN)]
        how = "Inverse CDF: a+SQRT(U(b-a)(c-a)) if U<(c-a)/(b-a), else b-SQRT((1-U)(b-a)(b-c))"
    for j, (v, font) in enumerate(vals):
        c = mc.cell(rr, 4 + j, v); c.number_format = FMT[key]; c.border = BOX
        if font:
            c.font = font
    mc.cell(rr, 7, how).font = ITAL
mc.cell(DR + 2 + len(MCV), 2, "Inputs are sampled independently (no correlations assumed).").font = ITAL

# ---- draw table (bottom of sheet)
XR = 130                                           # header row of the draw table
X0 = XR + 1
X1 = XR + N_MC
xcols = ["Draw"] + [m[1] for m in MCV] + ["b_s = LOG2(1-LR)", "b_p = LOG2(1-surface LR)", "A: PV operating ($)",
                                         "F: capex factor", "Break-even ($/kW)", "NPV @ $7,000/kW ($M)",
                                         "NPV @ $5,500/kW ($M)", "NPV @ $3,000/kW ($M)"]
section(mc, XR - 1, f"Draw table - {N_MC:,} rows (one row per simulated project)", len(xcols))
for j, h in enumerate(xcols):
    c = mc.cell(XR, 1 + j, h); c.font = BOLD; c.fill = SUB; c.border = BOX; c.alignment = Alignment(wrap_text=True)
mc.row_dimensions[XR].height = 42
XC = {m[0]: CL(2 + j) for j, m in enumerate(MCV)}
nv = len(MCV)
cBS, cBP, cXA, cXF, cXBE = (CL(2 + nv + k) for k in range(5))
cN7, cN55, cN3 = (CL(7 + nv + k) for k in range(3))
for i_ in range(N_MC):
    rr = X0 + i_
    mc.cell(rr, 1, i_ + 1)
    for j, (key, lab, dist, nm, kind) in enumerate(MCV):
        u = f"MC_Uniforms!{CL(2+j)}{2+i_}"
        a_, c_, b_ = f"$D${DROW[key]}", f"$E${DROW[key]}", f"$F${DROW[key]}"
        if kind == "tri":
            f_ = (f"=IF({b_}={a_},{c_},IF({u}<({c_}-{a_})/({b_}-{a_}),{a_}+SQRT({u}*({b_}-{a_})*({c_}-{a_})),"
                  f"{b_}-SQRT((1-{u})*({b_}-{a_})*({b_}-{c_}))))")
        elif kind == "int":
            f_ = f"=MIN({b_},INT({a_}+{u}*({b_}-{a_}+1)))"
        elif kind == "uni":
            f_ = f"={a_}+{u}*({b_}-{a_})"
        else:
            f_ = f"=IF({u}<MC_PCredit,{b_},0)"
        mc.cell(rr, 2 + j, f_).number_format = FMT[key]
    p = {k: f"{XC[k]}{rr}" for k in XC}
    mc.cell(rr, 2 + nv, f"=LOG(1-{p['LR']},2)").number_format = NUM3
    mc.cell(rr, 3 + nv, f"=LOG(1-{p['SLR']},2)").number_format = NUM3
    mc.cell(rr, 4 + nv, engine_A(p["CF"], p["d"], p["P"], p["e"], p["T"], p["M"], p["i"], p["OM"], p["PTC"],
                                 "Target_IRR")).number_format = USDM
    mc.cell(rr, 5 + nv, engine_F(p["s"], "Target_IRR")).number_format = "0.0000"
    mc.cell(rr, 6 + nv, f"={cXA}{rr}/{cXF}{rr}/(Plant_MW*1000)").number_format = USD
    for k, cost in enumerate(("Capex_PhaseI", "Capex_CG400", "Capex_LT")):
        mc.cell(rr, 7 + nv + k, f"=({cXA}{rr}-{cXF}{rr}*{cost}*Plant_MW*1000)/1E6").number_format = '$#,##0.0;($#,##0.0);"-"'
mc.cell(MC_N_ROW, 3).value = f"=COUNT($A${X0}:$A${X1})"
for key in XC:
    name(f"MC_{key}", f"Monte_Carlo!${XC[key]}${X0}:${XC[key]}${X1}")
for nm_, col in (("MC_bs", cBS), ("MC_bp", cBP), ("MC_BE", cXBE), ("MC_NPV7000", cN7), ("MC_NPV5500", cN55),
                 ("MC_NPV3000", cN3)):
    name(nm_, f"Monte_Carlo!${col}${X0}:${col}${X1}")

# ---- results summary
RS = DR + len(MCV) + 4
section(mc, RS, "Results - break-even installed cost at the target IRR ($/kW)", 12)
stats = [("Mean", "=AVERAGE(MC_BE)"), ("Standard deviation", "=STDEV(MC_BE)"), ("5th percentile", "=PERCENTILE(MC_BE,0.05)"),
         ("25th percentile", "=PERCENTILE(MC_BE,0.25)"), ("Median", "=MEDIAN(MC_BE)"),
         ("75th percentile", "=PERCENTILE(MC_BE,0.75)"), ("95th percentile", "=PERCENTILE(MC_BE,0.95)"),
         ("Deterministic base case (DCF sheet)", "=Breakeven_kW")]
MCR = {}
for k, (lab, f_) in enumerate(stats):
    rr = RS + 1 + k
    mc.cell(rr, 2, lab).font = BLACK
    c = mc.cell(rr, 3, f_); c.number_format = USD; c.border = BOX; c.fill = OUTFILL
    c.font = GREEN if f_ == "=Breakeven_kW" else BLACK
    MCR[lab] = f"Monte_Carlo!C{rr}"

PR = RS + 1 + len(stats) + 1
section(mc, PR, "Results - probability a new 50 MW GeoBlock earns at least the target IRR", 12)
for j, h in enumerate(["Installed cost", "$/kW", "P(NPV >= 0)", "Median NPV ($M)", "P5 NPV ($M)", "P95 NPV ($M)"]):
    c = mc.cell(PR + 1, 2 + j, h); c.font = BOLD; c.fill = SUB; c.border = BOX
for k, (lab, cost, rng_) in enumerate((("Cape Station Phase I actual", "Capex_PhaseI", "MC_NPV7000"),
                                       ("Cape Google 400 target", "Capex_CG400", "MC_NPV5500"),
                                       ("Fervo long-term target", "Capex_LT", "MC_NPV3000"))):
    rr = PR + 2 + k
    mc.cell(rr, 2, lab).font = BLACK
    vals = [(f"={cost}", USD, GREEN), (f'=COUNTIF({rng_},">=0")/MC_N', "0.0%", BLACK),
            (f"=MEDIAN({rng_})", '$#,##0.0;($#,##0.0);"-"', BLACK), (f"=PERCENTILE({rng_},0.05)", '$#,##0.0;($#,##0.0);"-"', BLACK),
            (f"=PERCENTILE({rng_},0.95)", '$#,##0.0;($#,##0.0);"-"', BLACK)]
    for j, (v, fmt, font) in enumerate(vals):
        c = mc.cell(rr, 3 + j, v); c.number_format = fmt; c.font = font; c.border = BOX
        if j == 1:
            c.fill = OUTFILL
    MCR[f"prob_{cost}"] = f"Monte_Carlo!D{rr}"
MILESTONE_R0 = PR + 2
mc.cell(PR + 5, 2, "NPV >= 0 at the target rate is the same test as IRR >= target, and avoids multiple-IRR problems.").font = ITAL

# ---- chart-data tables (side by side below the results)
CT = PR + 7
section(mc, CT, "Chart data (feeds the Charts sheet)", 26)
# (a) histogram of break-even
lo_edges = list(range(1500, 11000, 250))
mc.cell(CT + 1, 2, "(a) Histogram of break-even $/kW").font = BOLD
for j, h in enumerate(["Bin from ($/kW)", "Bin label", "Draws"]):
    c = mc.cell(CT + 2, 2 + j, h); c.font = BOLD; c.fill = SUB; c.border = BOX
for k, lo in enumerate(lo_edges):
    rr = CT + 3 + k
    c = mc.cell(rr, 2, lo); c.font = BLUE; c.number_format = USD
    c = mc.cell(rr, 3, f'=TEXT(B{rr},"$#,##0")'); c.font = BLACK
    c = mc.cell(rr, 4, f'=COUNTIFS(MC_BE,">="&B{rr},MC_BE,"<"&(B{rr}+250))'); c.font = BLACK; c.number_format = NUM
H0, H1 = CT + 3, CT + 2 + len(lo_edges)
c = mc.cell(H1 + 1, 2, "Draws outside the bins (check = 0)"); c.font = ITAL
c = mc.cell(H1 + 1, 4, f"=MC_N-SUM(D{H0}:D{H1})"); c.number_format = NUM

# (b) exceedance: P(meets target) vs installed cost
mc.cell(CT + 1, 6, "(b) P(meets target IRR) vs installed cost").font = BOLD
for j, h in enumerate(["Installed cost ($/kW)", "P(break-even >= cost)"]):
    c = mc.cell(CT + 2, 6 + j, h); c.font = BOLD; c.fill = SUB; c.border = BOX
costs = list(range(2000, 10001, 250))
for k, cost in enumerate(costs):
    rr = CT + 3 + k
    c = mc.cell(rr, 6, cost); c.font = BLUE; c.number_format = USD
    c = mc.cell(rr, 7, f'=COUNTIF(MC_BE,">="&F{rr})/MC_N'); c.number_format = "0.0%"
E0, E1 = CT + 3, CT + 2 + len(costs)

# (c) wells to break-even CDF
mc.cell(CT + 1, 9, "(c) P(installed cost <= break-even) vs cumulative wells").font = BOLD
for j, h in enumerate(["Cumulative wells N", "Probability"]):
    c = mc.cell(CT + 2, 9 + j, h); c.font = BOLD; c.fill = SUB; c.border = BOX
Ngrid = [20, 25, 30, 35, 40, 45, 50, 60, 70, 80, 100, 125, 150, 200, 250, 300, 400, 500, 750, 1000, 1500, 2000,
         3000, 5000, 10000]
for k, N in enumerate(Ngrid):
    rr = CT + 3 + k
    c = mc.cell(rr, 9, N); c.font = BLUE; c.number_format = NUM
    c = mc.cell(rr, 10, (f"=SUMPRODUCT(--(Capex_PhaseI*(MC_SUB*(I{rr}/MC_NREF)^MC_bs+(1-MC_SUB)*(I{rr}/MC_NREF)^MC_bp)"
                         f"<=MC_BE))/MC_N"))
    c.number_format = "0.0%"
W0g, W1g = CT + 3, CT + 2 + len(Ngrid)
mc.cell(W1g + 1, 9, "Installed cost(N) = $7,000 x [sub x (N/N_ref)^b_s + (1-sub) x (N/N_ref)^b_p], per draw.").font = ITAL


def wells_at(prob, rr):
    """Log-interpolated N at which the probability column first reaches `prob`."""
    Pr, Nr = f"$J${W0g}:$J${W1g}", f"$I${W0g}:$I${W1g}"
    k = f"(COUNTIF({Pr},\"<\"&{prob})+1)"
    return (f'=IF({k}>{len(Ngrid)},"> "&TEXT(MAX({Nr}),"#,##0"),IF({k}=1,INDEX({Nr},1),'
            f"EXP(LN(INDEX({Nr},{k}-1))+({prob}-INDEX({Pr},{k}-1))/(INDEX({Pr},{k})-INDEX({Pr},{k}-1))"
            f"*(LN(INDEX({Nr},{k}))-LN(INDEX({Nr},{k}-1))))))")


# put the wells results in columns E..G next to the break-even stats (same rows)
wres = [("Median cumulative wells (50% probability)", wells_at("0.5", 0), NUM),
        ("Cumulative wells for 80% probability", wells_at("0.8", 0), NUM),
        ("P(reached) by 50 wells", f"=INDEX($J${W0g}:$J${W1g},MATCH(50,$I${W0g}:$I${W1g},0))", "0.0%"),
        ("P(reached) by 100 wells (~Phase I + Cape Google 400)", f"=INDEX($J${W0g}:$J${W1g},MATCH(100,$I${W0g}:$I${W1g},0))", "0.0%"),
        ("P(reached) by 200 wells", f"=INDEX($J${W0g}:$J${W1g},MATCH(200,$I${W0g}:$I${W1g},0))", "0.0%"),
        ("P(reached) by 500 wells", f"=INDEX($J${W0g}:$J${W1g},MATCH(500,$I${W0g}:$I${W1g},0))", "0.0%"),
        ("P(reached) by 10,000 wells", f"=INDEX($J${W0g}:$J${W1g},MATCH(10000,$I${W0g}:$I${W1g},0))", "0.0%")]
for k, (lab, f_, fmt) in enumerate(wres):
    rr = RS + 1 + k
    mc.cell(rr, 5, lab).font = BLACK
    c = mc.cell(rr, 8, f_); c.number_format = fmt; c.border = BOX; c.fill = OUTFILL
    MCR[f"w{k}"] = f"Monte_Carlo!H{rr}"
mc.cell(RS, 5, "Cost trajectory - cumulative wells until a new GeoBlock's cost <= break-even").font = H2

# (d) correlation of each input with break-even
mc.cell(CT + 1, 12, "(d) Correlation of each input with break-even $/kW").font = BOLD
for j, h in enumerate(["Input", "Correlation", "|corr| + tie-break", "Rank", "Input (sorted)", "Correlation (sorted)"]):
    c = mc.cell(CT + 2, 12 + j, h); c.font = BOLD; c.fill = SUB; c.border = BOX
ECON = ["CF", "d", "P", "e", "T", "M", "i", "OM", "PTC", "s"]
K0 = CT + 3
K1 = K0 + len(ECON) - 1
for k, key in enumerate(ECON):
    rr = K0 + k
    mc.cell(rr, 12, dict((m[0], m[1]) for m in MCV)[key]).font = BLACK
    c = mc.cell(rr, 13, f"=CORREL(MC_{key},MC_BE)"); c.number_format = "0.00"
    c = mc.cell(rr, 14, f"=ABS(M{rr})+ROW()*1E-9"); c.number_format = "0.000"
    mc.cell(rr, 15, k + 1)
    m = f"MATCH(LARGE($N${K0}:$N${K1},O{rr}),$N${K0}:$N${K1},0)"
    mc.cell(rr, 16, f"=INDEX($L${K0}:$L${K1},{m})")
    c = mc.cell(rr, 17, f"=INDEX($M${K0}:$M${K1},{m})"); c.number_format = "0.00"
mc.cell(K1 + 1, 12, "Pearson correlation across draws: + means a higher input raises the break-even cost.").font = ITAL
mc.column_dimensions["L"].width = 30
mc.column_dimensions["P"].width = 30
mc.freeze_panes = "A4"

# ================================================================== Charts
chs = wb.create_sheet("Charts")
chs.sheet_view.showGridLines = False
chs["A1"] = "Charts - every graph in the model (data and formulas live on the sheet named under each chart)"; chs["A1"].font = H1


_PLACED = [0]


def place(ch, anchor_row, col_letter, caption):
    _PLACED[0] += 1
    only = os.environ.get("CHART_ONLY")            # debugging aid: build only some charts
    if only and str(_PLACED[0]) not in only.split(","):
        return
    chs[f"{col_letter}{anchor_row - 1}"] = caption
    chs[f"{col_letter}{anchor_row - 1}"].font = ITAL
    chs.add_chart(ch, f"{col_letter}{anchor_row}")


def bar_tornado(r0, r1, title, xt, fmt):
    b = BarChart(); b.type = "bar"; b.grouping = "clustered"; b.overlap = 100; b.gapWidth = 40
    cats = Reference(tor, min_col=9, min_row=r0, max_row=r1)
    for col, nm_, color in ((10, "Input at Low value", "8EA9DB"), (11, "Input at High value", "1F3864")):
        ser = Series(Reference(tor, min_col=col, min_row=r0, max_row=r1), title=nm_)
        ser.graphicalProperties.solidFill = color; ser.graphicalProperties.line.solidFill = color
        ser.invertIfNegative = False               # keep negative bars filled
        b.series.append(ser)
    b.set_categories(cats)
    b.x_axis.scaling.orientation = "maxMin"        # largest swing at the top
    b.x_axis.tickLblPos = "low"                    # labels at the left edge, not on the zero line
    b.y_axis.number_format = fmt
    b.y_axis.crosses = "max"                       # value axis along the bottom (categories are reversed)
    b.y_axis.majorGridlines = None
    tidy_chart(b, title, None, xt)
    b.x_axis.title = None
    b.height, b.width = 9.5, 22
    return b


def scatter(title, xt, yt, series_specs, logx=False, yfmt=None, xfmt=None):
    sc = ScatterChart(); sc.style = 13; sc.varyColors = False
    for (ws_, xc, yc, r0, r1, nm_, color, marker, dash) in series_specs:
        ser = Series(Reference(ws_, min_col=yc, min_row=r0, max_row=r1), Reference(ws_, min_col=xc, min_row=r0, max_row=r1),
                     title=nm_)
        if dash == "none":                          # markers only: no connecting line (never set a fill too)
            ser.graphicalProperties.line.noFill = True
        else:
            ser.graphicalProperties.line.solidFill = color; ser.graphicalProperties.line.width = 22000
            if dash:
                ser.graphicalProperties.line.dashStyle = dash
        if marker:
            ser.marker.symbol = "circle"; ser.marker.size = 8 if dash == "none" else 6
            ser.marker.graphicalProperties.solidFill = color; ser.marker.graphicalProperties.line.solidFill = color
        else:
            ser.marker.symbol = "none"
        sc.series.append(ser)
    if logx:
        sc.x_axis.scaling.logBase = 10
    if yfmt:
        sc.y_axis.number_format = yfmt
    if xfmt:
        sc.x_axis.number_format = xfmt
    tidy_chart(sc, title, xt, yt)
    sc.height, sc.width = 9.5, 22
    return sc


row = 4
# 1-2 learning curve (data: Learning_Curve)
for c_ in (ch, ch2):
    c_.height, c_.width = 9.5, 22
place(ch, row, "A", "Source: Learning_Curve sheet (well data A5:E12, power-law fit column J)")
place(ch2, row, "N", "Source: Learning_Curve sheet (cost-trajectory table)")
row += 22
# 3-4 sensitivity lines (data: Sensitivity grids 1 and 2)
g1_top, g2_top = 4, g1 + 2
cf_colors = ["C00000", "ED7D31", "1F3864", "70AD47", "7F7F7F"]
s1_specs = [(s, 1, 2 + j, g1_top + 3, g1 - 1, None, cf_colors[j], True, None) for j in range(5)]
sc1 = scatter("Break-even $/kW vs PPA price, by capacity factor", "PPA price, year 1 ($/MWh)", "Break-even installed cost ($/kW)",
              s1_specs, yfmt="$#,##0")
for j, ser in enumerate(sc1.series):
    ser.tx = None
    from openpyxl.chart.series import SeriesLabel
    from openpyxl.chart.data_source import StrRef
    ser.tx = SeriesLabel(strRef=StrRef(f"'Sensitivity'!${CL(2+j)}${g1_top+2}"))
sc1.x_axis.scaling.min = 60; sc1.x_axis.scaling.max = 140; sc1.y_axis.scaling.min = 3000
place(sc1, row, "A", "Source: Sensitivity sheet, Grid 1 (series = capacity factor)")
s2_specs = [(s, 1, 2 + j, g2_top + 3, g2 - 1, None, cf_colors[j], True, None) for j in range(5)]
sc2 = scatter("Break-even $/kW vs target IRR, by annual output decline", "Target IRR", "Break-even installed cost ($/kW)",
              s2_specs, yfmt="$#,##0", xfmt="0%")
for j, ser in enumerate(sc2.series):
    ser.tx = SeriesLabel(strRef=StrRef(f"'Sensitivity'!${CL(2+j)}${g2_top+2}"))
sc2.x_axis.scaling.min = 0.05; sc2.x_axis.scaling.max = 0.13; sc2.y_axis.scaling.min = 3000
place(sc2, row, "N", "Source: Sensitivity sheet, Grid 2 (series = output decline %/yr)")
row += 22
# 5-6 tornados
place(bar_tornado(TB0, TB1, "Tornado A - change in break-even $/kW vs base (input Low / High)", "Change in break-even installed cost ($/kW)",
                  '+$#,##0;-$#,##0;$0'), row, "A", "Source: Tornado sheet, section 3 (sorted table, columns I:K)")
place(bar_tornado(TI0, TI1, "Tornado B - change in IRR at $7,000/kW vs base (input Low / High)", "Change in project IRR (percentage points)",
                  '+0.0%;-0.0%;0%'), row, "N", "Source: Tornado sheet, section 4 (sorted table, columns I:K)")
row += 22
# 7 histogram
hb = BarChart(); hb.type = "col"; hb.gapWidth = 15
hs = Series(Reference(mc, min_col=4, min_row=H0, max_row=H1), title="Number of draws")
hs.graphicalProperties.solidFill = "1F3864"; hs.graphicalProperties.line.solidFill = "1F3864"
hb.series.append(hs)
hb.set_categories(Reference(mc, min_col=3, min_row=H0, max_row=H1))
hb.y_axis.majorGridlines = None
tidy_chart(hb, f"Monte Carlo: distribution of break-even installed cost ({N_MC:,} draws)", "Break-even installed cost at target IRR ($/kW, bin start)",
           "Number of draws")
hb.legend = None
hb.height, hb.width = 9.5, 22
place(hb, row, "A", "Source: Monte_Carlo sheet, chart data (a)")
# 8 exceedance
ex = scatter("Probability a new GeoBlock meets the target IRR vs installed cost", "Installed cost ($/kW)", "Probability (NPV >= 0)",
             [(mc, 6, 7, E0, E1, "P(meets target)", "1F3864", False, None),
              (mc, 3, 4, MILESTONE_R0, MILESTONE_R0 + 2, "Phase I $7,000 / CG400 $5,500 / long-term $3,000", "C00000", True, "none")],
             yfmt="0%", xfmt="$#,##0")
ex.y_axis.scaling.min = 0; ex.y_axis.scaling.max = 1
ex.x_axis.scaling.min = 2000; ex.x_axis.scaling.max = 10000
place(ex, row, "N", "Source: Monte_Carlo sheet, chart data (b) and the probability table")
row += 22
# 9 wells CDF
wc = scatter("Probability installed cost <= break-even vs cumulative wells drilled", "Cumulative EGS wells drilled (log scale)",
             "Probability", [(mc, 9, 10, W0g, W1g, "P(cost <= break-even)", "1F3864", True, None)], logx=True, yfmt="0%", xfmt="#,##0")
wc.y_axis.scaling.min = 0; wc.y_axis.scaling.max = 1; wc.x_axis.scaling.min = 10; wc.legend = None
place(wc, row, "A", "Source: Monte_Carlo sheet, chart data (c) - learning rate, subsurface share and N_ref are sampled")
# 10 correlation bars
cb = BarChart(); cb.type = "bar"; cb.gapWidth = 40
cs = Series(Reference(mc, min_col=17, min_row=K0, max_row=K1), title="Correlation with break-even")
cs.graphicalProperties.solidFill = "1F3864"; cs.graphicalProperties.line.solidFill = "1F3864"
cs.invertIfNegative = False
cb.series.append(cs)
cb.set_categories(Reference(mc, min_col=16, min_row=K0, max_row=K1))
cb.x_axis.scaling.orientation = "maxMin"; cb.x_axis.tickLblPos = "low"
cb.y_axis.number_format = "0.00"; cb.y_axis.majorGridlines = None; cb.y_axis.crosses = "max"
tidy_chart(cb, "Monte Carlo: which inputs drive break-even? (correlation)", None, "Correlation with break-even $/kW")
cb.x_axis.title = None; cb.legend = None
cb.height, cb.width = 9.5, 22
place(cb, row, "N", "Source: Monte_Carlo sheet, chart data (d)")


# ================================================================== Summary
sm = wb.create_sheet("Summary", 0)
setw(sm, {"A": 62, "B": 16, "C": 12, "D": 70})
sm["A1"] = "EGS project economics vs drilling-cost learning - Fervo Energy case"; sm["A1"].font = H1
sm["A2"] = "ENMGT 5200 Final Project - T. Schmieder, D. Tamen"; sm["A2"].font = ITAL
sm["A3"] = ("Question: how much does an EGS project's return depend on continued drilling-cost declines, "
            "and what cost trajectory reaches a target investor return?")
sm["A3"].font = BLACK; sm["A3"].alignment = WRAP; sm.merge_cells("A3:D3"); sm.row_dimensions[3].height = 28

section(sm, 5, "Key results (live - change the yellow cells on Inputs)", 4)
kr = [("Selected installed-cost scenario", "=Capex_kW", "$/kW", USD, "1 = Phase I, 2 = Cape Google 400, 3 = long-term target, 4 = custom"),
      ("Project IRR at selected cost", "=Project_IRR", "%", PCT, "Unlevered, after-tax, nominal"),
      ("NPV at target IRR, selected cost", "=Project_NPV", "$M", USDM, ""),
      ("Target IRR", "=Target_IRR", "%", PCT, ""),
      ("Break-even installed cost for target IRR", "=Breakeven_kW", "$/kW", USD, "Highest $/kW at which the project still earns the target IRR"),
      ("Required decline from Phase I $7,000/kW", "=DCF!B" + str(B0 + 9), "%", PCT, ""),
      ("LCOE (pre-tax, no credits)", "=LCOE", "$/MWh", USD2, "Compare: DOE Liftoff 2030 target $60-70/MWh"),
      ("Learning rate used for projection", "=Learning_Curve!M14", "%", PCT, "Choice 1 = fitted to Fervo's 8 wells"),
      ("Cumulative wells needed to reach break-even cost", "=Learning_Curve!M25", "wells", NUM1, "Solved exactly from the cost curve: N_ref x ((break-even - surface $/kW) / subsurface $/kW)^(1/b_s); table rows on Learning_Curve bracket it"),
      ("  approx. cumulative MW", "=Learning_Curve!M26", "MW", NUM, ""),
      ("Model $/kW at Cape Google 400 vs Fervo's $5,500 target", "=Learning_Curve!M27", "$/kW", USD, "Validation of the learning-curve link"),
      ("Floor $/kW if only drilling learns", "=Learning_Curve!M29", "$/kW", USD, "Above $3,000 -> long-term target needs surface/productivity gains too"),
      ("Implied average PPA price from Fervo's backlog", f"=Fervo_Data!B{FD['imp_all']}", "$/MWh", USD2, "$11.9B backlog / 1,054 MW / 15 yrs")]
kr += [("Monte Carlo: median break-even installed cost", "=" + MCR["Median"], "$/kW", USD, f"{N_MC:,} draws, live formulas (Monte_Carlo sheet)"),
       ("Monte Carlo: 5th percentile break-even", "=" + MCR["5th percentile"], "$/kW", USD, ""),
       ("Monte Carlo: 95th percentile break-even", "=" + MCR["95th percentile"], "$/kW", USD, ""),
       ("P(meets target IRR) at $7,000/kW (Phase I)", "=" + MCR["prob_Capex_PhaseI"], "%", "0%", ""),
       ("P(meets target IRR) at $5,500/kW (Cape Google 400)", "=" + MCR["prob_Capex_CG400"], "%", "0%", ""),
       ("P(meets target IRR) at $3,000/kW (long-term)", "=" + MCR["prob_Capex_LT"], "%", "0%", ""),
       ("Median cumulative wells to break-even (uncertain learning)", "=" + MCR["w0"], "wells", NUM, "Learning rate, subsurface share, N_ref sampled"),
       ("P(break-even reached) by ~100 wells (Phase I + CG400)", "=" + MCR["w3"], "%", "0%", "")]
for k, (lab, f, unit, fmt, note) in enumerate(kr):
    rr = 6 + k
    sm.cell(rr, 1, lab).font = BLACK
    c = sm.cell(rr, 2, f); c.font = GREEN; c.number_format = fmt; c.border = BOX; c.fill = OUTFILL
    sm.cell(rr, 3, unit).font = ITAL
    sm.cell(rr, 4, note).font = ITAL

g0 = 6 + len(kr) + 1
section(sm, g0, "Sheet guide", 4)
guide = [("Summary", "This page - headline results linked from the model."),
         ("Inputs", "Every assumption with base / low / high values, units and source. Edit blue cells only."),
         ("Fervo_Data", "Facts from Fervo's SEC filings and press releases, plus derived figures (implied PPA price, EBITDA cross-check)."),
         ("Learning_Curve", "Per-well drilling data (El-Sadi 2024), power-law fits, and the projected $/kW trajectory vs break-even."),
         ("DCF", "Annual 32-year cash flow for one 50 MW GeoBlock, IRR/NPV/LCOE, and closed-form break-even $/kW."),
         ("Sensitivity", "Two-way grids: break-even $/kW vs price x CF and vs IRR x decline; NPV vs cost x price."),
         ("Tornado", "One-at-a-time Low/High swings: break-even $/kW and IRR at $7,000/kW, sorted for the tornado charts."),
         ("Monte_Carlo", "5,000-draw simulation: sampled inputs, break-even and NPV per draw, probabilities, chart data."),
         ("MC_Uniforms", "Fixed Uniform(0,1) random numbers (seed 5200) that drive the Monte Carlo sampling."),
         ("Charts", "Every graph in the model; each caption names the sheet holding its data and formulas.")]
for k, (a, b) in enumerate(guide):
    sm.cell(g0 + 1 + k, 1, a).font = BOLD
    sm.cell(g0 + 1 + k, 2, b).font = BLACK
lg = g0 + len(guide) + 2
section(sm, lg, "Color legend", 4)
leg = [("Blue text", "Hardcoded input or disclosed data", BLUE, None),
       ("Black text", "Formula", BLACK, None),
       ("Green text", "Link to another sheet", GREEN, None),
       ("Yellow fill", "Key assumption / scenario lever", BLACK, YELLOW),
       ("Light-green fill", "Model output", BLACK, OUTFILL)]
for k, (a, b, font, fill) in enumerate(leg):
    c = sm.cell(lg + 1 + k, 1, a); c.font = font
    if fill:
        c.fill = fill
    sm.cell(lg + 1 + k, 2, b).font = BLACK

for ws in wb.worksheets:
    ws.sheet_view.showGridLines = False if ws.title in ("Summary",) else True

# sheet order: analysis sheets, then raw random numbers, then all charts last
wb._sheets.sort(key=lambda ws: ["Summary", "Inputs", "Fervo_Data", "Learning_Curve", "DCF", "Sensitivity", "Tornado",
                                "Monte_Carlo", "MC_Uniforms", "Charts"].index(ws.title))
wb.save(OUT)
print("saved", OUT)
