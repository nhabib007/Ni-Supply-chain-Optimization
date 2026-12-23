"""
Coded by Nasib Al Habib (NAH), 9 December 2026; updated 22 December 2026
sensitivity_v9.py: one at a time sensitivity of the retrospective results (manuscript Section 6.4)
to the parameters that are still assumptions or conventions: freight rate, payabilities, inventory
holding cost, recurring fixed costs, conversion emission factors, and (added 9 Dec 2026 afternoon)
the supplier ramping limits, which bind at the risk floor.

For each case it reports Scenario 0 (observed) and the Scenario 1 zero slack risk floor (switching
cost x1): cost, emissions, risk, the relative risk reduction, the cost premium of the floor and its
emission change. Ranges follow 20_Sensitivity_Ranges and 24_Verification_Flags of the data workbook.

Output: manuscript_outputs/table_sensitivity_v9.csv and sensitivity_numbers.json
Run from this folder:   python sensitivity_v9.py        (about 20 s)
"""
import os, json, csv, shutil
import openpyxl
import model_v9 as M

HERE = os.path.dirname(os.path.abspath(__file__))
INPUTS = os.path.join(HERE, "v9_model_inputs.xlsx")
OUT = os.path.join(HERE, "manuscript_outputs")
BASE = {"switch_mult": 1.0}
EXPORTER = os.path.join(HERE, "v9_model_inputs_exporter_weights.xlsx")


def variant(years=None, conv_scale=None, sup_scale=None, sup_node=None, conv_year=None):
    """Copy of the inputs with Years columns changed (dict col -> function) or Converters/Suppliers columns scaled."""
    tmp = os.path.join(OUT, "_tmp_sens.xlsx")
    shutil.copy(INPUTS, tmp)
    wb = openpyxl.load_workbook(tmp)
    for name, spec in (("Years", years), ("Converters", conv_scale), ("Suppliers", sup_scale), ("Converters_byYear", conv_year)):
        if not spec:
            continue
        ws = wb[name]
        head = [c.value for c in ws[1]]
        for col, fn in spec.items():
            k = head.index(col) + 1
            for r in range(2, ws.max_row + 1):
                if ws.cell(r, k).value is not None:
                    ws.cell(r, k).value = fn(float(ws.cell(r, k).value))
    if sup_node:                       # {(node, column): function} for one supplier only
        ws = wb["Suppliers"]
        head = [c.value for c in ws[1]]
        for (node, col), fn in sup_node.items():
            k = head.index(col) + 1
            for r in range(2, ws.max_row + 1):
                if ws.cell(r, 1).value == node:
                    ws.cell(r, k).value = fn(float(ws.cell(r, k).value))
    wb.save(tmp)
    d = M.load_inputs(tmp)
    os.remove(tmp)
    return d


# all tonnages of HS 282540 rest on one nickel grade (Ni(OH)2, 0.633); NiO (0.786) is the upper bound (NAH, 22 Dec 2026)
GRADE_HIGH = 0.786
KG = GRADE_HIGH / 0.633

CASES = [
    ("Base case", {}),
    ("Freight 0.01 USD/t-km", dict(years={"freight_USD_per_tkm": lambda v: 0.01})),
    ("Freight 0.04 USD/t-km", dict(years={"freight_USD_per_tkm": lambda v: 0.04})),
    ("Feed payabilities -0.05", dict(years={k: (lambda v: v - 0.05) for k in ("pay_MHP", "pay_matte", "pay_sulfate")})),
    ("Feed payabilities +0.05", dict(years={k: (lambda v: v + 0.05) for k in ("pay_MHP", "pay_matte", "pay_sulfate")})),
    ("Holding cost 10%/yr", dict(years={"h_share_per_yr": lambda v: 0.10})),
    ("Holding cost 30%/yr", dict(years={"h_share_per_yr": lambda v: 0.30})),
    ("Fixed costs x0", dict(conv_scale={"F_fixed_USD_yr": lambda v: 0.0}, sup_scale={"F_fixed_USD_yr": lambda v: 0.0})),
    ("Fixed costs x2", dict(conv_scale={"F_fixed_USD_yr": lambda v: 2 * v}, sup_scale={"F_fixed_USD_yr": lambda v: 2 * v})),
    ("Product priced at LME", dict(years={"pay_NiOH": lambda v: 1.0})),
    ("Product grade 0.786 (NiO)", dict(years={"Demand_tNi": lambda v: v * KG, "pay_NiOH": lambda v: v / KG, "grade_NiOH": lambda v: GRADE_HIGH},
                                       conv_year={k: (lambda v: v * KG) for k in ("cap_tNi", "y_obs_tNi")},
                                       sup_scale={"ramp_abs_tNi": lambda v: v * KG})),
    ("Conversion EF -25%", dict(conv_scale={"conv_EF_kg_per_tNi": lambda v: 0.75 * v})),
    ("Conversion EF +25%", dict(conv_scale={"conv_EF_kg_per_tNi": lambda v: 1.25 * v})),
    # ramping limits bind at the risk floor, so they are the one assumption that can move it (NAH, 9 Dec 2026)
    ("Ramp limits x0.5 (all)", dict(sup_scale={"ramp_abs_tNi": lambda v: 0.5 * v})),
    ("Ramp limits x1.5 (all)", dict(sup_scale={"ramp_abs_tNi": lambda v: 1.5 * v})),
    ("Australian ramp x0.5", dict(sup_node={("AUSsup", "ramp_abs_tNi"): lambda v: 0.5 * v})),
    ("Australian ramp x1.5", dict(sup_node={("AUSsup", "ramp_abs_tNi"): lambda v: 1.5 * v})),
    # contracting only: deliveries reallocated, feed mix of China and Japan fixed at observed supplier shares (NAH, 10 Dec 2026)
    ("Contracting only (feed mix fixed)", dict(regime={"switch_mult": 1.0, "fixed_feed": True})),
    # 2021 supplier volumes are not reconstructed, so the first year ramp is measured from the observed 2022 volumes (conservative bound)
    ("First year ramp from observed 2022", dict(anchor_first=True)),
    # China, Japan and the Philippines report other weights than US customs for the same trade (NAH, 22 Dec 2026)
    ("Exporter reported weights", dict(inputs=EXPORTER)),
    ("Exporter reported weights, contracting only", dict(inputs=EXPORTER, regime={"switch_mult": 1.0, "fixed_feed": True})),
    ("Exporter reported weights, first year ramp", dict(inputs=EXPORTER, anchor_first=True)),
]


def main():
    res = {}
    for name, spec in CASES:
        spec = dict(spec); reg = spec.pop("regime", BASE); anch = spec.pop("anchor_first", False)
        src = spec.pop("inputs", None)
        d = M.load_inputs(src) if src else variant(**spec)
        s0 = M.evaluate_s0(d)
        if anch:
            d["x_pre"] = {}
            for (j, i), q in s0["years"][d["years"][0]]["x"].items():
                d["x_pre"][j] = d["x_pre"].get(j, 0.0) + q
        fl, st = M.risk_floor(d, reg)
        lc, _ = M.min_cost_at(d, reg)
        res[name] = dict(S0_f1=s0["f1"], S0_f2=s0["f2"], S0_f4=s0["f4"], floor_f1=fl["f1"], floor_f2=fl["f2"], floor_f4=fl["f4"],
                         lc_f1=lc["f1"], lc_f4=lc["f4"], risk_red=fl["f4"] / s0["f4"] - 1, cost_prem=fl["f1"] / s0["f1"] - 1,
                         f2_change=fl["f2"] / s0["f2"] - 1, lc_saving=lc["f1"] / s0["f1"] - 1)
        r = res[name]
        print(f"{name:<26} S0 f1 {r['S0_f1']/1e6:7.2f}  floor f4 {r['floor_f4']:6.0f} ({100*r['risk_red']:5.1f}%)  "
              f"cost premium {100*r['cost_prem']:5.2f}%  f2 change {100*r['f2_change']:5.1f}%")
    with open(os.path.join(OUT, "sensitivity_numbers.json"), "w") as fh:
        json.dump(res, fh, indent=1)
    with open(os.path.join(OUT, "table_sensitivity_v9.csv"), "w", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(["Case", "S0 f1 (M USD)", "S0 f2 (kt CO2e)", "Floor f4 (risk t)", "Risk reduction (%)", "Floor cost premium (%)",
                    "Floor emissions change (%)", "Least cost saving (%)"])
        for name, r in res.items():
            w.writerow([name, round(r["S0_f1"] / 1e6, 2), round(r["S0_f2"] / 1e6, 2), round(r["floor_f4"]), round(100 * r["risk_red"], 1),
                        round(100 * r["cost_prem"], 2), round(100 * r["f2_change"], 1), round(100 * r["lc_saving"], 1)])


if __name__ == "__main__":
    main()
