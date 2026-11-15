# Energy Economics: EGS Drilling-Cost Learning and Project Returns

CEE/ENMGT 5200 final project (Tomas Schmieder and David Tamen).

How does an enhanced geothermal system (EGS) project's return, modeled on Fervo Energy's Cape Station, depend on drilling-cost declines, and what cost trajectory reaches a target IRR?

## Contents

| Path | What it is |
|---|---|
| `ENMGT 5200 - Final Project Proposal.pdf` | Project proposal |
| `model/EGS_Fervo_Model.xlsx` | Main financial model. All math is live Excel formulas: Inputs, Fervo_Data, Learning_Curve, DCF, Sensitivity, Tornado, Monte_Carlo (5,000 draws), MC_Uniforms, and a Charts sheet with all 10 graphs |
| `model/build_workbook.py` | Generates the workbook (`python build_workbook.py EGS_Fervo_Model.xlsx`), then open and save it in Excel to recalculate |
| `model/risk_analysis.py` | Independent Python cross-check of the tornado and Monte Carlo, plus PNG figures for the report |
| `model/figures/` | PNG figures |
| `model/risk_results.json`, `model/mc_draws.csv` | Python cross-check outputs |
| `sources/` | SEC filings, papers and web sources (see `sources/README.md`) |

## Headline results (base case)

- IRR 7.27% at $7,000/kW installed cost; break-even installed cost $6,561/kW at an 8% target
- Monte Carlo median break-even $6,437/kW (P5 $4,505, P95 $8,069)
- Probability of meeting 8%: 28% at $7,000/kW, 81% at $5,500/kW, ~100% at $3,000/kW
