"""
Coded by Nasib Al Habib (NAH), 27 December 2026
cost_ramp_tests_v9.py: two tests cited in the manuscript.

  1. Plant cost test (Section 6.5): the annualized cost of the allied plants is multiplied by 0.5, 1.0, 1.5 and 2.0
     and the risk floor of the base demand path is solved again, for S2 (both allied plants), for S2D (the cost of
     the Missouri route is scaled too) and for the Natchez refinery on its own. The transition cost of a node is a
     multiple of its recurring cost, so it scales with it.
  2. First year ramp test (Section 6.4): the retrospective risk floor when only delivery countries can change (feed mix fixed)
     and the 2022 supplier volumes are limited by the ramp from the observed 2022 volumes.

Outputs: manuscript_outputs/table_plant_cost_test.csv, table_first_year_ramp_test.csv
Run from this folder, after the input files are built:   python cost_ramp_tests_v9.py     (a few seconds)
"""
import csv
import os
import model_v9 as M
import run_prospective_v9 as P

MULTIPLIERS = (0.5, 1.0, 1.5, 2.0)
CASES = (("S2, both allied plants", "S2", P.NEW, None),
         ("S2D, allied plants and Missouri", "S2D", P.NEW + (P.DOM,), None),
         ("S2, Natchez refinery only", "S2", P.NEW, "AUSconv"))


def plant_cost_test():
    rows = []
    for name, scn, scaled, off in CASES:
        for k in MULTIPLIERS:
            d = P.load("base")
            s0 = P.s0f(d)
            for i in scaled:
                d["conv"][i]["F_fixed_USD_yr"] = float(d["conv"][i]["F_fixed_USD_yr"]) * k
            if off:
                for t in d["years"]:
                    d["cap"][(off, t)] = 0.0
            f = P.floor_point(d, P.BASE, scn)
            assert f, (name, k)
            rows.append([name, k, round(100 * (1 - f["f4"] / s0["f4"]), 1), round(100 * (f["f1"] / s0["f1"] - 1), 1)])
            print(f"{name}, cost x{k}: cut {rows[-1][2]}%, premium {rows[-1][3]}%")
    return rows


def first_year_ramp_test():
    rows = []
    for name, reg in (("Reallocation", {"switch_mult": 1.0}), ("Deliveries only (feed mix fixed)", {"switch_mult": 1.0, "fixed_feed": True})):
        for anchored in (False, True):
            d = M.load_inputs(os.path.join(P.HERE, "v9_model_inputs.xlsx"))
            s0 = M.evaluate_s0(d)
            if anchored:
                pre = {}
                for (j, i), q in s0["years"][d["years"][0]]["x"].items():
                    pre[j] = pre.get(j, 0.0) + q
                d["x_pre"] = pre
            f, st = M.risk_floor(d, reg)
            assert f, (name, st)
            rows.append([name, "limited from observed 2022 volumes" if anchored else "not limited", round(100 * (1 - f["f4"] / s0["f4"]), 1)])
            print(f"{name}, first year {rows[-1][1]}: cut {rows[-1][2]}%")
    return rows


def write(name, header, rows):
    with open(os.path.join(P.OUT, name), "w", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(header)
        w.writerows(rows)


if __name__ == "__main__":
    write("table_plant_cost_test.csv", ["Case", "Plant cost multiplier", "Exposure cut vs S0F, %", "Cost premium vs S0F, %"], plant_cost_test())
    write("table_first_year_ramp_test.csv", ["Case", "First year ramp", "Exposure cut vs S0, %"], first_year_ramp_test())
