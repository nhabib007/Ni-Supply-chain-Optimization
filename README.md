# Ni(OH)2 supply network optimization

A multi period, multi objective mixed integer linear program (MILP) for designing the United States supply network for battery grade nickel hydroxide. It asks three questions:

1. How far can buyers cut geopolitical risk by changing where they buy from?
2. When does cutting it further need new processing capacity, allied or domestic?
3. What does each step cost in money and emissions, and how much shortage does it prevent if Chinese supply is cut?

The model chooses the sourcing network year by year, and every change has a cost. Its starting point is a material flow reconstruction of observed bilateral trade. The augmented epsilon constraint method (AUGMECON) traces the trade offs among four objectives:

| Objective | Meaning |
|---|---|
| f1 | Cost, minimized; discounted to 2025 on the prospective horizon |
| f2 | Emissions, t CO2e |
| f3 | Unmet demand, t Ni |
| f4 | Flow weighted geopolitical risk exposure, "risk tonnes" |

This repository holds the code and data behind a manuscript on optimizing the United States battery grade nickel hydroxide supply network, which is in preparation.

**Code author:** Nasib Al Habib (NAH), Mining Sustainability Group, Missouri University of Science and Technology.

---

## Scenarios

| Horizon | Scenario | What it represents |
|---|---|---|
| Retrospective, 2022 to 2024 | **S0** | Observed flows, evaluated without optimization |
| | **S1** | Reallocation within the existing network: Pareto frontier and risk floor |
| Prospective, 2025 to 2030 (low, base and high demand) | **S0F** | Business as usual: 2024 shares scaled with demand |
| | **S1F** | Reallocation only |
| | **S2** | S1F plus announced allied conversion: the Kwinana restart in Australia and Westwin at Natchez, Mississippi |
| | **S2D** | S2 plus Missouri production (US Strategic Metals, Madison mine) |

The scenarios are also run under these variants:
- transition cost regimes, from free annual redesign to a fixed network
- the share of allied capacity available to US buyers (the investment curve)
- ramping limits
- a two year delay of the allied plants
- alternative risk scoring of the North American node
- cuts of 25, 50 and 100% in Chinese supply, in 2027 only or over the whole horizon

---

## Repository layout

The scripts find their inputs by relative path, so keep this layout:

```
<repo>/
├── README.md                                   this file
├── requirements.txt
├── filled_Case_Study_Data_Collection_v9.xlsx   the single data workbook: every model input lives here
├── nickel_trade_classification_2021_2024.xlsx  companion trade based MFA (bilateral flows in t Ni)
├── WGI 2026 Governance Estimates and Scores (1996-2025).xlsx   optional: raw World Bank file used by one check
└── Code/
    ├── model_parameters.xlsx                   v8 pilot inputs, used only by the regression check
    └── v9_model_codes/
        ├── run_all_v9.py                       ONE COMMAND: runs the whole pipeline
        ├── model_v9.py                         the model (library)
        ├── build_inputs_v9.py                  workbook -> v9_model_inputs.xlsx (2022 to 2024)
        ├── build_prospective_v9.py             workbook -> v9_model_inputs_prospective.xlsx (2025 to 2030)
        ├── validate_v9.py                      retrospective checks
        ├── validate_prospective_v9.py          prospective checks
        ├── run_v9.py                           S0, S1 frontier, value of flexibility
        ├── analysis_v9_manuscript.py           Sections 5 to 6.4: numbers, tables, figures
        ├── sensitivity_v9.py                   Section 6.4: one at a time sensitivity (Table 9)
        ├── run_prospective_v9.py               Sections 6.5 and 6.6: prospective scenarios and disruption
        ├── cost_ramp_tests_v9.py              Section 6.5: plant cost test; Section 6.4: first year ramp test
        ├── risk_score_test_v9.py              Section 7.5: risk score test
        ├── build_supplementary_v9.py           Supplementary_Data_S1.xlsx (inputs, sources, assumptions)
        ├── regression_v8_check.py              reproduces the v8 pilot results
        ├── greet_extract_v9.py                 GREET 2025 emission factors -> workbook (run only if GREET changes)
        ├── build_fig_method.js                 Figure 1 flowchart (editable PowerPoint)
        ├── fill_data_22Dec2026.py              tonnage correction of the workbook, kept as a record; do not rerun
        ├── v9_model_inputs*.xlsx               generated model inputs (base case and exporter weights case)
        ├── manuscript_outputs/                 generated numbers (JSON), tables (CSV), figures (PNG and SVG)
        └── README.md                           development notes and change log
```

---

## Installation

Python 3.10 or newer (tested with 3.13).

```bash
pip install -r requirements.txt
```

`requirements.txt`:
```
openpyxl>=3.1
pulp>=3.3,<4
highspy>=1.7
matplotlib>=3.8
```

The solver is HiGHS, through `highspy`. If `highspy` is missing, PuLP falls back to its bundled CBC solver, which is slower but gives the same results.

The Figure 1 flowchart needs Node.js and `pptxgenjs` (`npm install pptxgenjs`). The model does not need them.

---

## Quick start

```bash
cd Code/v9_model_codes
python run_all_v9.py               # full run, about 2.5 minutes
python run_all_v9.py --no-build    # reuse the committed input files; use when the workbook has not changed
```

You can also open `run_all_v9.py` in IDLE and press **Run Module (F5)**.

The script runs eleven steps in order and stops at the first failure. The two validation steps must print `ALL CHECKS PASSED`. A successful run ends with `ALL STEPS COMPLETED`. Every output goes to `manuscript_outputs/`.

| Step | Script | Produces |
|---|---|---|
| 1 | `build_inputs_v9.py` | `v9_model_inputs.xlsx` (retrospective) |
| 2 | `build_prospective_v9.py` | `v9_model_inputs_prospective.xlsx` (prospective) |
| 3 | `validate_v9.py` | Regression against v8, S0 reconciliation with recorded trade, constraint checks |
| 4 | `validate_prospective_v9.py` | S0F feasible in S1F, S2 and S2D with identical objectives; scenario nesting; constraint checks |
| 5 | `run_v9.py all` | `v9_s0_results.csv`, `v9_frontier_s1.csv`, `v9_flexibility_s1.csv` |
| 6 | `analysis_v9_manuscript.py` | `manuscript_numbers.json`, Tables 6 to 8, Figures 2 to 6 and 11 |
| 7 | `sensitivity_v9.py` | `table_sensitivity_v9.csv` (Table 9) |
| 8 | `run_prospective_v9.py` | `prospective_numbers.json`, Tables 10 and 11, Figures 7 to 10 |
| 9 | `cost_ramp_tests_v9.py` | `table_plant_cost_test.csv` (Section 6.5: plant cost x0.5 to x2) and `table_first_year_ramp_test.csv` (Section 6.4: first year ramp from observed 2022 volumes) |
| 10 | `risk_score_test_v9.py` | `risk_score_test.csv` and `.json` (Section 7.5: other risk scores) |
| 11 | `build_supplementary_v9.py` | `Supplementary_Data_S1.xlsx` (model inputs as read, Table 5 provenance, assumptions with ranges tested, sources) |

### Figures: file to manuscript number

| File in `manuscript_outputs/` | Manuscript |
|---|---|
| `build_fig_method.js` → `Fig_solution_methodology.pptx` | Figure 1, solution approach |
| `fig1_network_v9` | Figure 2, case study network |
| `fig2_annual_portfolios` | Figure 3, delivery portfolios by year, observed and at the risk floor |
| `fig3_frontier_s1` | Figure 4, retrospective Pareto frontier |
| `fig4_flexibility` | Figure 5, cost under five transition cost regimes |
| `fig5_japan_capture` | Figure 6, risk floor against the Japan capture share |
| `fig7_prospective_frontiers` | Figure 7, prospective frontiers |
| `fig8_prospective_portfolios` | Figure 8, prospective portfolios |
| `fig9_investment_curve` | Figure 9, investment policy curve |
| `fig10_disruption` | Figure 10, unmet demand under Chinese supply cuts |
| `fig6_risk_vs_hhi` | Figure 11, risk exposure against import HHI |

Each figure is written as a 600 dpi PNG and as a vector SVG. Use the SVG in Word or LaTeX so the figures stay sharp when zoomed.

---

## Data

All model inputs live in **one workbook**, `filled_Case_Study_Data_Collection_v9.xlsx`. The build scripts contain no data values. To change an assumption, edit the workbook, then rerun `run_all_v9.py`. Never edit the generated `v9_model_inputs*.xlsx` by hand.

| What | Where in the workbook |
|---|---|
| LME prices, product price, payabilities, nickel content, freight, ship emission factor, coverage floor | sheet 01 |
| Demand (HS 282540 imports, value and net weight), distances, capacities | sheets 04, 05, 07 |
| WGI Political Stability scores (risk), 2022 to 2025 | sheet 08 |
| Conversion emission factors (GREET 2025, by grid) | sheet 09 |
| Fixed costs | sheet 11 |
| Allied and domestic projects, demand paths, price forecasts | sheets 12, 13 |
| Starting network, inventory, holding cost | sheet 14 |
| Trade data corrections | sheet 16 |
| Model settings: yields, capture shares, discount rate, deflator, sweeps | sheet 19 |
| Source log | sheet 22 |
| **Values that still need verification, a stronger source, or a decision** | **sheet 24_Verification_Flags** |

**Main sources:**
- UN Comtrade bilateral trade, reconciled in the companion MFA
- USGS and World Bank nickel prices
- World Bank Worldwide Governance Indicators
- Argonne GREET 2025
- Company disclosures for the prospective projects

The GREET workbook is not included. `greet_extract_v9.py` is needed only to refresh the emission factors.

**Conventions:**
- **Units:** flows in tonnes of contained nickel (t Ni). HS 282540 trade is converted as net weight x 0.633.
- **Money:** the prospective horizon is in constant 2025 USD. Nominal forecasts are deflated at 2% per year and discounted at 7% real.
- **Risk:** each flow's risk score is γ = 1 − WGI Political Stability score / 100. Domestic supply is scored 0, meaning no cross border exposure.
- **Exposure:** risk exposure = Σ γ × flow, in "risk tonnes", counted on both feedstock and delivery arcs.

---

## Main results (Manuscript v14, base demand path)

| | Exposure reduction | Cost vs. reference |
|---|---|---|
| Reallocation, 2022 to 2024 (vs. observed) | 37 to 43% | within about 1% |
| Reallocation, delivery country only (feed mix fixed) | 28% | |
| S1F, 2025 to 2030 (vs. business as usual) | 35% | -1% |
| S2, allied capacity on schedule | 46% | +9% |
| S2 with the North American refinery only | 46% | +3% |
| S2, allied capacity delayed two years | 36% | +2% |
| S2D, allied plus Missouri | 54% | +11% |

**Tests of these results.** With plant costs multiplied by 0.5 to 2, the premium runs from 4.3 to 19.3% (S2), 4.8 to 22.7% (S2D, Missouri cost scaled too) and 1.1 to 6.6% (North American refinery only); the exposure reductions do not change. When 2022 supplier volumes are limited by the ramp from the observed 2022 volumes, the retrospective reduction is 37.0% (reallocation) and 27.3% (delivery country only).

Under a complete loss of Chinese supply over 2025 to 2030, unmet demand is:
- 67% under business as usual
- 28% with reallocation
- 10% with allied capacity
- 8% with allied capacity and Missouri production

**Data correction, 22 December 2026.** Demand and export capability are now computed from the net weights in UN Comtrade (net weight x 0.633 t Ni per t) instead of trade value divided by the LME price, which overstated tonnage. All inputs, tables and figures were regenerated; results published here before that date are superseded.

**Weights reported by the exporters.** US and exporter records do not always agree on weight: China reports 1,373 t of product in 2022 and 1,157 t in 2023, against 2,197 t and 2,549 t in US records, although the values match within 1.2% in both years. In 2024 China reports more (1,345 t against 1,073 t), and the 2025 weights agree within 0.2% (workbook sheet 04, rows 60 to 80). The base case keeps the US records. With the exporters' weights the reductions become 45 to 58% (2022 to 2024), 30% (S1F), 44% (S2) and 52% (S2D). In that case the 2025 business as usual flows lie outside the ramping limits, so they serve as a reference point only.

The number and order of Pareto points, and which of several tied solutions is returned, can differ slightly between machines; the main results do not.

Costs depend on assumed fixed and transition costs (see sheet 24). Relative results and binding constraints are robust across the sensitivity cases.

---

## Citation

If you use this code, please cite the manuscript (in preparation) and the companion data paper:

> Al Habib, N., Awuah-Offei, K. Reconstructing Battery-Relevant Nickel Intermediate Flows Feeding Ni(OH)₂ Precursor Production: A Trade-Based Material Flow Analysis of Major Refining Hubs. SSRN. https://ssrn.com/abstract=7351688, doi:10.2139/ssrn.7351688

## License

To be added.

## Contact

Nasib Al Habib, Missouri University of Science and Technology.
