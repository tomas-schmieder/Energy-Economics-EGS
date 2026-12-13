# Energy Economics: EGS Drilling-Cost Learning and Project Returns

CEE/ENMGT 5200 final project (Tomás Schmieder and David Tamen).

How does an enhanced geothermal system (EGS) project's return, modeled on Fervo Energy's Cape Station, depend on drilling-cost declines, and what cost trajectory reaches a target IRR?

## Contents

| Path | What it is |
|---|---|
| `Proposal/` | Project proposal (docx and PDF) |
| `Interim Report/` | Interim report (docx and PDF) |
| `Final Report/ENMGT 5200 - Final Report.docx` | Final report (`... - Draft.docx` is the earlier draft) |
| `Final Report/source/` | Builds the final report: `build_final_report.js` (docx, needs Node with the `docx` package), `make_final_figures.py` (Figures 4 and 6), `equations/` (LaTeX equations) |
| `model/EGS_Fervo_Model.xlsx` | Main financial model. All math is live Excel formulas: Inputs, Fervo_Data, Learning_Curve, DCF, Sensitivity, Tornado, Monte_Carlo (5,000 draws), MC_Uniforms, and a Charts sheet with all 10 graphs |
| `model/build_workbook.py` | Generates the workbook from the inputs and sources written in the script |
| `model/risk_analysis.py` | Independent Python replica of the DCF, tornado and Monte Carlo; stops if it disagrees with the workbook |
| `model/scenarios.py` | Final-report extensions: 12 policy/hurdle/technology scenarios, two-way grid (PPA price x hurdle), cost trajectory and wells-to-calendar-year conversion |
| `model/report_figures.py` | Two-panel figures used in the final report |
| `model/figures/` | PNG figures (`report_fig1_learning`, `report_fig2_risk`, `twoway_breakeven`, `cost_trajectory` are the report figures) |
| `model/risk_results.json`, `model/mc_draws.csv` | Tornado and Monte Carlo outputs (one row per draw) |
| `model/scenario_results.json`, `model/scenarios.csv`, `model/twoway_breakeven.csv` | Scenario, grid and calendar outputs |
| `sources/` | SEC filings, papers and web sources (see `sources/README.md`) |

## How to reproduce

From the `model` folder:

```
python build_workbook.py EGS_Fervo_Model.xlsx     # 1. build the workbook
#    open it in Excel and save once (Excel recalculates on open), or recalculate with LibreOffice:
#    soffice --headless --calc --convert-to xlsx --outdir recalc EGS_Fervo_Model.xlsx
#    and then set EGS_WORKBOOK=recalc/EGS_Fervo_Model.xlsx for steps 2-4
python risk_analysis.py                           # 2. cross-check + tornado + Monte Carlo
python scenarios.py                               # 3. scenarios, two-way grid, cost trajectory
python report_figures.py                          # 4. report figures
```

Needs Python 3 with numpy, matplotlib and openpyxl. `risk_analysis.py` checks the Python model against the
workbook (IRR, NPV, break-even and all 5,000 Monte Carlo draws) and stops on any mismatch.

## Headline results

- Base case: IRR 7.27% at $7,000/kW; break-even installed cost $6,561/kW at an 8% target IRR
- Monte Carlo median break-even $6,437/kW (P5 $4,506, P95 $8,069)
- Probability of meeting 8%: 28% at $7,000/kW, 81% at $5,500/kW, ~100% at $3,000/kW
- Learning: drilling cost per foot falls 34.8% per doubling of wells (8 wells, R² 0.84); a new GeoBlock reaches
  break-even after ~41 cumulative wells (82% probability by the end of Cape Google 400 drilling, mid-2028)
- Without the PTC, break-even drops to $4,718/kW, barely above the $4,550/kW floor that drilling learning alone can
  reach; the same holds at a 12% hurdle ($4,804/kW). Fervo's $3,000/kW target needs surface-plant savings too.

## Input notes (verified December 2026)

- Royalty 1.75% of gross proceeds for 10 years, then 3.5%: 43 CFR 3211.17 (federal BLM lease assumed)
- Utah corporate tax 4.45% for 2026 (Utah S.B. 60, 2026 General Session)
- 45Y/48E facilities keep 5-year MACRS after the One Big Beautiful Bill Act (P.L. 119-21)
- 45Y/48E credit: full if construction begins by end-2033, 75% in 2034, 50% in 2035, none after (424B4)
