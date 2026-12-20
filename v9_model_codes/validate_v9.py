"""
Coded by Nasib Al Habib (NAH); updated 9 December 2026
validate_v9.py: checks the v9 model before results are used.

  1. Regression: v9 code reproduces the v8 pilot on v8 inputs (regression_v8_check.py).
  2. S0 consistency: the observed 2022 to 2024 flows are feasible in the S1 model and give
     the same f1, f2, f4 as the direct S0 evaluation (so S1 can only improve on S0).
  3. Solution checks on the S1 zero slack risk floor and least cost points: demand balance,
     mass balance, capacities, ramping, slack limits, binaries, transition accounting.
  4. Data copies: the WGI values in the data workbook (sheet 08) equal the raw World Bank file
     named in sheet 19 table A (skipped, with a note, if that file is not in the folder).

Run from this folder:   python validate_v9.py
"""
import os
import pulp
import model_v9 as M
import regression_v8_check as R

HERE = os.path.dirname(os.path.abspath(__file__))
CSRT = os.path.abspath(os.path.join(HERE, "..", ".."))
DATA_WB = os.path.join(CSRT, "filled_Case_Study_Data_Collection_v9.xlsx")
TOL = 1e-4


def check_wgi_copy():
    import openpyxl
    wb = openpyxl.load_workbook(DATA_WB, data_only=True)
    s19 = wb["19_Model_Settings"]
    raw_name = next((s19.cell(r, 1).value for r in range(1, s19.max_row + 1)
                     if str(s19.cell(r, 1).value or "").startswith("WGI ")), None)
    path = os.path.join(CSRT, raw_name) if raw_name else None
    if not path or not os.path.exists(path):
        print(f"  SKIP  raw WGI file not found ({raw_name})")
        return True
    raw = {}
    for r in openpyxl.load_workbook(path, read_only=True)["pv"].iter_rows(min_row=2, values_only=True):
        raw[(r[2], r[5])] = (r[8], r[12])
    ws, bad, n = wb["08_Risk_Inputs"], [], 0
    for r in range(7, ws.max_row + 1):
        iso, yr, est, sc = ws.cell(r, 16).value, ws.cell(r, 3).value, ws.cell(r, 4).value, ws.cell(r, 5).value
        if not iso or yr is None or not str(yr).isdigit():
            continue
        n += 1
        e0, s0 = raw.get((iso, int(yr)), (None, None))
        if e0 is None or abs(est - e0) > 1e-9 or abs(sc - s0) > 1e-9:
            bad.append(f"{iso} {yr}")
    print(f"  {'PASS' if not bad else 'FAIL'}  08_Risk_Inputs: {n} WGI rows checked against {raw_name}" + (f"; differ: {bad[:6]}" if bad else ""))
    return not bad


def check_s0(d):
    s0 = M.evaluate_s0(d)
    m, V, F = M.build(d, {"switch_mult": 1.0})
    for t in d["years"]:
        m += V["s"][t] == 0
        m += V["v"][t] == 0
        for i in V["I"]:
            m += V["y"][(i, t)] == s0["years"][t]["y"][i]
            m += V["w"][(i, t)] == 1
        for j in V["J"]:
            m += V["z"][(j, t)] == 1
        for a in V["A"]:
            m += V["x"][(a, t)] == s0["years"][t]["x"][a]
    m.setObjective(F["f1"])
    st = M._solve(m)
    ok = st == "Optimal"
    print(f"  S0 flows feasible in S1 model: {st}")
    if ok:
        for q in ("f1", "f2", "f4"):
            a, b = pulp.value(F[q]), s0[q]
            good = abs(a - b) <= 1e-6 * max(1, abs(b))
            ok &= good
            print(f"  {'PASS' if good else 'FAIL'}  {q}: model {a:,.2f} vs S0 evaluation {b:,.2f}")
    return ok


def check_solution(d, regime, f4_max=None, label=""):
    m, V, F = M.build(d, regime)
    for t in d["years"]:
        m += V["s"][t] == 0
    if f4_max is not None:
        m += F["f4"] <= f4_max
    m.setObjective(F["f1"])
    st = M._solve(m)
    if st != "Optimal":
        print(f"  {label}: {st}"); return False
    val = lambda e: pulp.value(e) or 0.0
    T, I, J, A = d["years"], V["I"], V["J"], V["A"]
    errs = []
    v_prev = 0.0
    for n, t in enumerate(T):
        Y = sum(val(V["y"][(i, t)]) for i in I)
        bal = v_prev + Y - (d["D"][t] - val(V["s"][t])) - val(V["v"][t])
        if abs(bal) > TOL: errs.append(f"demand balance {t}: {bal:.4f}")
        if val(V["s"][t]) > (1 - d["beta"][t]) * d["D"][t] + TOL: errs.append(f"slack {t}")
        v_prev = val(V["v"][t])
        for i in I:
            c = d["conv"][i]
            thr = val(V["y"][(i, t)]) if int(c["pass_through"]) else sum(val(V["x"][(a, t)]) for a in A if a[1] == i)
            if thr > d["kappa"][(i, t)] * d["cap"][(i, t)] * round(val(V["w"][(i, t)])) + TOL: errs.append(f"cap {i} {t}")
            if not int(c["pass_through"]):
                if abs(val(V["y"][(i, t)]) - float(c["eta"]) * thr) > TOL: errs.append(f"mass balance {i} {t}")
        for j in J:
            out = sum(val(V["x"][(a, t)]) for a in A if a[0] == j)
            if out > d["Q"][(j, t)] * round(val(V["z"][(j, t)])) + TOL: errs.append(f"supplier cap {j} {t}")
            if n > 0 and d["ramp"].get(j) is not None:
                pre = sum(val(V["x"][(a, T[n - 1])]) for a in A if a[0] == j)
                if abs(out - pre) > d["ramp"][j] + TOL: errs.append(f"ramping {j} {t}")
        for var in list(V["w"].values()) + list(V["z"].values()):
            if abs(val(var) - round(val(var))) > TOL: errs.append(f"binary {var.name}")
    print(f"  {'PASS' if not errs else 'FAIL'}  {label}: f1 {val(F['f1'])/1e6:.2f} M, f4 {val(F['f4']):.0f}" + ("" if not errs else "  " + "; ".join(errs[:5])))
    return not errs


def main():
    print("1. Regression against v8")
    ok1 = R.main()
    d = M.load_inputs(os.path.join(HERE, "v9_model_inputs.xlsx"))
    print("2. Scenario 0 consistency")
    ok2 = check_s0(d)
    print("3. Solution checks")
    fl, _ = M.risk_floor(d, {"switch_mult": 1.0})
    ok3 = True
    for reg, name in (({"switch_mult": 1.0}, "switch x1"), ({"switch_mult": 0.0}, "free"), ({"switch_mult": 0.0, "fixed_network": True}, "fixed network")):
        ok3 &= check_solution(d, reg, None, f"{name}, least cost")
        ok3 &= check_solution(d, reg, fl["f4"] * 1.0001 + 1e-6, f"{name}, at risk floor")
    print("4. Data copies")
    ok4 = check_wgi_copy()
    print("ALL CHECKS", "PASSED" if (ok1 and ok2 and ok3 and ok4) else "FAILED")


if __name__ == "__main__":
    main()
