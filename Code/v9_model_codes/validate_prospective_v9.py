"""
Coded by Nasib Al Habib (NAH), 9 December 2026; updated 10 December 2026
validate_prospective_v9.py: checks of the prospective horizon model (manuscript Section 4.5).

  1. S0F (business as usual) flows are feasible in the S1F and S2 models and return there the same
     cost, emissions and risk as the direct evaluation (the comparator lies inside the feasible region).
  2. Nesting: S2 contains S1F, so the S2 risk floor is no higher than the S1F floor, and the least cost of
     reaching the S1F floor is no higher in S2.
  3. Solution checks of the S2 risk floor: mass balance, capacity, coverage, prospective timing.
Also prints the problem sizes quoted in Section 4.5 and writes manuscript_outputs/prospective_checks.json.

Run from this folder (after build_prospective_v9.py):   python validate_prospective_v9.py
"""
import os, json
import pulp
import model_v9 as M

HERE = os.path.dirname(os.path.abspath(__file__))
INPUTS = os.path.join(HERE, "v9_model_inputs_prospective.xlsx")
OUT = os.path.join(HERE, "manuscript_outputs")
BASE = {"switch_mult": 1.0}
TOL = 1e-5


def fix_to_s0f(d, scn):
    s0 = M.evaluate_s0(d)
    m, V, F = M.build(d, BASE, scn)
    for t in d["years"]:
        m += V["s"][t] == 0
        m += V["v"][t] == 0
        for i in V["I"]:
            m += V["y"][(i, t)] == s0["years"][t]["y"].get(i, 0.0)
        for a in V["A"]:
            m += V["x"][(a, t)] == s0["years"][t]["x"].get(a, 0.0)
    m.setObjective(F["f1"])
    st = M._solve(m)
    return st, s0, {q: pulp.value(F[q]) for q in ("f1", "f2", "f4")}


def main():
    ok, res = True, {}
    for path in ("low", "base", "high"):
        d = M.load_inputs(INPUTS, demand_path=path)
        for scn in ("S1F", "S2", "S2D"):
            st, s0, val = fix_to_s0f(d, scn)
            good = st == "Optimal" and all(abs(val[q] - s0[q]) <= 1e-6 * max(1, abs(s0[q])) for q in ("f1", "f2", "f4"))
            ok &= good
            print(f"  {'PASS' if good else 'FAIL'}  {path:<4} S0F flows in {scn}: {st}; f1 {val['f1']/1e6:.2f} vs {s0['f1']/1e6:.2f} M")
        f_s1, _ = M.risk_floor(d, BASE, "S1F")
        f_s2, _ = M.risk_floor(d, BASE, "S2")
        good = f_s2["f4"] <= f_s1["f4"] + 1e-6
        c_s2, _ = M.min_cost_at(d, BASE, f4_max=f_s1["f4"] * 1.0001, scn="S2")
        good &= c_s2["f1"] <= f_s1["f1"] * (1 + 1e-9)
        ok &= good
        print(f"  {'PASS' if good else 'FAIL'}  {path:<4} nesting: floors S1F {f_s1['f4']:,.0f} >= S2 {f_s2['f4']:,.0f}; cost at S1F floor S2 {c_s2['f1']/1e6:.2f} <= S1F {f_s1['f1']/1e6:.2f}")
        f_s2d, _ = M.risk_floor(d, BASE, "S2D")          # domestic variant nests S2 (NAH, 10 Dec 2026)
        good = f_s2d["f4"] <= f_s2["f4"] + 1e-6
        ok &= good
        print(f"  {'PASS' if good else 'FAIL'}  {path:<4} nesting: floor S2D {f_s2d['f4']:,.0f} <= S2 {f_s2['f4']:,.0f}")
        res[path] = dict(S1F_floor=f_s1["f4"], S2_floor=f_s2["f4"])

    # solution checks on the base S2 floor, and per year exposure of the floors
    d = M.load_inputs(INPUTS, demand_path="base")
    T = d["years"]
    for scn in ("S1F", "S2"):
        m, V, F = M.build(d, BASE, scn)
        for t in T:
            m += V["s"][t] == 0
        m.setObjective(F["f4"]); M._solve(m)
        f4min = pulp.value(F["f4"])
        m, V, F = M.build(d, BASE, scn)
        for t in T:
            m += V["s"][t] == 0
        m += F["f4"] <= f4min * 1.0001
        m.setObjective(F["f1"]); M._solve(m)
        bad = []
        for t in T:
            for i in V["I"]:
                c = d["conv"][i]
                thr = V["y"][(i, t)].value() if int(c["pass_through"]) else sum(V["x"][(a, t)].value() for a in V["A"] if a[1] == i)
                if thr > d["cap"][(i, t)] * V["w"][(i, t)].value() + TOL:
                    bad.append(f"cap {i} {t}")
                if not int(c["pass_through"]) and abs(V["y"][(i, t)].value() - float(c["eta"]) * thr) > TOL:
                    bad.append(f"balance {i} {t}")
                if int(c.get("prospective") or 0) and t < int(c["t_on"]) and V["w"][(i, t)].value() > 0.5:
                    bad.append(f"t_on {i} {t}")
        good = not bad
        ok &= good
        by_year = {}
        for t in T:
            by_year[str(t)] = (sum(d["gam_s"][(a[0], t)] * V["x"][(a, t)].value() for a in V["A"])
                               + sum(d["gam_c"][(i, t)] * V["y"][(i, t)].value() for i in V["I"]))
        res[f"{scn}_floor_f4_by_year"] = by_year
        nb = sum(1 for v in m.variables() if v.cat == "Integer")
        res[f"{scn}_size"] = dict(variables=len(m.variables()), binary=nb, constraints=len(m.constraints))
        print(f"  {'PASS' if good else 'FAIL'}  {scn} floor solution checks {bad[:4]}; size {res[f'{scn}_size']}")
        print("        f4 by year:", {t: round(v) for t, v in by_year.items()})
    s0 = M.evaluate_s0(d)
    res["S0F_f4_by_year"] = {str(t): s0["years"][t]["f4"] for t in T}
    with open(os.path.join(OUT, "prospective_checks.json"), "w") as fh:
        json.dump(res, fh, indent=1)
    print("ALL CHECKS PASSED" if ok else "SOME CHECKS FAILED")


if __name__ == "__main__":
    main()
