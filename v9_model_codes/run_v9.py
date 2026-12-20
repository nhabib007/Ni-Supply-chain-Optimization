"""
Coded by Nasib Al Habib
run_v9.py: runs the v9 model on v9_model_inputs.xlsx (retrospective horizon 2022 to 2024).

    python run_v9.py s0      Scenario 0: observed flows evaluated year by year
    python run_v9.py s1      Scenario 1: AUGMECON frontier, existing network, base switching costs
    python run_v9.py flex    Value of flexibility: S1 under free, switching cost sweep and fixed network regimes
    python run_v9.py all     everything above
(From IDLE, press Run and type the option when asked.)

Outputs (this folder): v9_s0_results.csv, v9_frontier_s1.csv, v9_flexibility_s1.csv
"""
import os, sys, csv
import model_v9 as M

HERE = os.path.dirname(os.path.abspath(__file__))
INPUTS = os.path.join(HERE, "v9_model_inputs.xlsx")


def run_s0(d):
    r = M.evaluate_s0(d)
    path = os.path.join(HERE, "v9_s0_results.csv")
    with open(path, "w", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(["year", "f1_USD", "f2_kgCO2e", "f3_t", "f4_riskt", "hhi_import"] + [f"y_{i}" for i in d["conv"]])
        for t, v in r["years"].items():
            w.writerow([t, round(v["f1"]), round(v["f2"]), 0, round(v["f4"], 1), round(v["hhi_import"])] + [round(v["y"][i], 1) for i in d["conv"]])
        w.writerow(["total", round(r["f1"]), round(r["f2"]), 0, round(r["f4"], 1), ""])
    print("SCENARIO 0 (observed, evaluated)")
    for t, v in r["years"].items():
        print(f"  {t}: f1 {v['f1']/1e6:6.2f} M USD | f2 {v['f2']/1e6:6.2f} kt CO2e | f4 {v['f4']:7.1f} risk-t | HHI {v['hhi_import']:,.0f}")
    print(f"  horizon: f1 {r['f1']/1e6:.2f} M USD | f2 {r['f2']/1e6:.2f} kt | f4 {r['f4']:.1f} risk-t  -> {path}")
    return r


def _write_points(path, d, pts):
    cols = ["f1", "f2", "f3", "f4", "changes"] + [f"hhi_{t}" for t in d["years"]]
    extra = sorted({k for p in pts for k in p if k.startswith(("y_", "w_", "z_", "s_", "v_"))})
    with open(path, "w", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(["tag"] + cols + extra)
        for p in pts:
            w.writerow([p.get("tag", "")] + [round(p.get(c, 0), 3) for c in cols] + [round(p.get(c, 0), 3) for c in extra])


def run_s1(d):
    k = float(d["settings"].get("switch_mult_base") or 0)
    regime = {"switch_mult": k}
    pt, pts = M.augmecon(d, regime)
    path = os.path.join(HERE, "v9_frontier_s1.csv")
    _write_points(path, d, pts)
    print(f"SCENARIO 1 (switching cost = {k} x fixed cost): {len(pts)} Pareto points -> {path}")
    for lead, row in pt.items():
        print(f"  payoff min {lead}: " + "  ".join(f"{q}={v:,.0f}" for q, v in row.items()))
    fl = [p for p in pts if p.get("tag") == "zero_slack_risk_floor"]
    if fl:
        p = fl[0]
        print(f"  zero slack risk floor: f1 {p['f1']/1e6:.2f} M  f2 {p['f2']/1e6:.2f} kt  f4 {p['f4']:.0f}  changes {p['changes']}")
        for t in d["years"]:
            print(f"    {t}: " + ", ".join(f"{i} {p[f'y_{i}_{t}']:,.0f}" for i in d["conv"] if p.get(f"y_{i}_{t}", 0) > 0.5))
    return pts


def run_flex(d, s0):
    sweep = [float(v) for v in str(d["settings"].get("switch_mult_sweep") or "0,1,3,10").split(",")]
    regimes = [("free (C=0)", {"switch_mult": 0.0})]
    regimes += [(f"switch x{k:g}", {"switch_mult": k}) for k in sweep if k > 0]
    regimes += [("fixed network", {"switch_mult": 0.0, "fixed_network": True})]
    caps = [None, 1.00, 0.95, 0.90, 0.85, 0.80, 0.75, 0.70, 0.65, 0.60]
    rows = []
    print("VALUE OF FLEXIBILITY (S1, full coverage): least cost f1 at risk caps relative to S0 risk")
    for name, reg in regimes:
        fl, _ = M.risk_floor(d, reg)
        floor = fl["f4"] if fl else None
        for c in caps:
            cap = None if c is None else c * s0["f4"]
            if cap is not None and floor is not None and cap < floor:
                continue
            p, st = M.min_cost_at(d, reg, f4_max=cap)
            rows.append([name, "none" if c is None else c, round(cap, 1) if cap else "", st,
                         round(p["f1"]) if p else "", round(p["f4"], 1) if p else "", p["changes"] if p else ""])
        mc = next(r for r in rows if r[0] == name and r[1] == "none")
        if fl:
            rows.append([name, "risk floor", "", "Optimal", round(fl["f1"]), round(fl["f4"], 1), fl["changes"]])
            print(f"  {name:15s}: least cost {mc[4]/1e6:6.2f} M USD (f4 {mc[5]:.0f}) | risk floor {fl['f4']:.0f} risk-t at {fl['f1']/1e6:.2f} M USD, {fl['changes']} changes")
    path = os.path.join(HERE, "v9_flexibility_s1.csv")
    with open(path, "w", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(["regime", "risk_cap_rel_S0", "risk_cap_riskt", "status", "f1_USD", "f4_riskt", "changes"])
        w.writerows(rows)
    print(f"  -> {path}")
    return rows


def main(choice=None):
    if choice is None:
        choice = sys.argv[1] if len(sys.argv) > 1 else input("Which run? s0, s1, flex, all: ").strip().lower()
    d = M.load_inputs(INPUTS)
    s0 = M.evaluate_s0(d)
    if choice in ("s0", "all"):
        run_s0(d)
    if choice in ("s1", "all"):
        run_s1(d)
    if choice in ("flex", "all"):
        run_flex(d, s0)


if __name__ == "__main__":
    main()
    if len(sys.argv) <= 1:
        input("\nDone. Press Enter to close.")
