"""
Coded by Nasib Al Habib
regression_v8_check.py: checks that the v9 model code reproduces the v8 pilot
results (Manuscript v8, Section 6.2, Scenario 1) when it is given the v8 inputs:
one average period, no switching costs, no inventory or ramping, at least two
active converters, v8 placeholder parameters from ../model_parameters.xlsx.

Expected (v8, CBC; reproduced with HiGHS on 11 Nov 2026):
  payoff min f1: f1 = 55,460,222   f4 = 3,051
  payoff min f4: f4 = 1,933
  zero slack risk floor: f1 = 59.75 M USD, f4 = 2,077, HHI = 3,040

Run from this folder:   python regression_v8_check.py
"""
import os
import openpyxl
import model_v9 as M

HERE = os.path.dirname(os.path.abspath(__file__))
V8 = os.path.join(HERE, "..", "model_parameters.xlsx")


def rows(ws, n):
    out = []
    for r in ws.iter_rows(min_row=2, values_only=True):
        if r[0] is None:
            break
        out.append(r[:n])
    return out


def v8_data():
    wb = openpyxl.load_workbook(V8, data_only=True)
    G = {r[0]: r[1] for r in rows(wb["Global"], 2)}
    t = 0
    L = G["LME_price"]; fin = L * G["payability_NiOH_finished"]
    pay = {m: G[f"payability_{m}"] for m in ("MHP", "matte", "sulfate")}
    mix = {r[0]: dict(MHP=r[1], matte=r[2], sulfate=r[3]) for r in rows(wb["FeedMix"], 4)}
    conv, cap, gam_c, kappa = {}, {}, {}, {}
    fp, mg, fry, emy, frx, emx = {}, {}, {}, {}, {}, {}
    for (name, s0, s1, s2, eta, pt, fpo, prem, gfeed, dy, ef, gam, cp, F) in rows(wb["Converters"], 14):
        if not s1:
            continue
        conv[name] = {"pass_through": pt, "eta": eta, "grade_feed": gfeed or 1, "conv_EF_kg_per_tNi": ef,
                      "F_fixed_USD_yr": F, "mu": 0, "init_active": 1, "admissible_S1": 1, "prospective": 0, "t_on": None,
                      "dist_to_USA_km": dy}
        cap[(name, t)] = cp if pt else cp / eta   # v8 capped OUTPUT; v9 eq. (8) caps INPUT
        gam_c[(name, t)] = gam; kappa[(name, t)] = 1.0
        f = float(fpo) if fpo else sum(w * L * pay[m] for m, w in mix[name].items()) if name in mix else 0.0
        fp[(name, t)] = f
        mg[(name, t)] = fin * prem if pt else fin * prem - f / eta
        fry[(name, t)] = G["sea_freight_rate"] * dy / G["grade_NiOH"]
        emy[(name, t)] = G["ship_emission_factor"] * dy / G["grade_NiOH"]
    sup, Q, gam_s, delta = {}, {}, {}, {}
    for (name, s0, s1, s2, q, F, gam) in rows(wb["Suppliers"], 7):
        if not s1:
            continue
        sup[name] = {"F_fixed_USD_yr": F, "init_active": 1, "ramp_abs_tNi": None}
        Q[(name, t)] = q; gam_s[(name, t)] = gam; delta[(name, t)] = 1.0
    arcs = {}
    for (f, to, dist, s0, s1, s2) in rows(wb["Arcs_X"], 6):
        if s1 and f in sup and to in conv:
            arcs[(f, to)] = dist
            frx[(f, to, t)] = G["sea_freight_rate"] * dist / conv[to]["grade_feed"]
            emx[(f, to, t)] = G["ship_emission_factor"] * dist / conv[to]["grade_feed"]
    D = G["US_import_value"] / fin
    settings = {"grid_f2": G["grid_f2"], "grid_f3": G["grid_f3"], "grid_f4": G["grid_f4"], "augmecon_tau": 1e-3,
                "min_active_converters": G["min_active_converters"], "theta_share_cap": 1.0, "phi_low_risk_floor": 0.0}
    return dict(years=[t], settings=settings, conv=conv, sup=sup, arcs=arcs, share={}, D={t: D},
                beta={t: G["beta_min_coverage"]}, LME={t: L}, cap=cap, kappa=kappa, gam_c=gam_c, yobs={},
                Q=Q, delta=delta, gam_s=gam_s, ramp={j: None for j in sup}, fp=fp, mg=mg, frx=frx, fry=fry,
                emx=emx, emy=emy, h={t: 0.0})


def main():
    d = v8_data()
    regime = {"switch_mult": 0.0}
    pt = M.payoff_table(d, regime)
    fl, st = M.risk_floor(d, regime)
    print("v9 code on v8 inputs")
    for lead, row in pt.items():
        print(f"  payoff min {lead}: " + "  ".join(f"{q}={v:,.0f}" for q, v in row.items()))
    print(f"  zero slack risk floor: f1={fl['f1']/1e6:.2f} M  f4={fl['f4']:.0f}  HHI={fl['hhi_0']:.0f}")
    checks = [("payoff min f1, f1", pt["f1"]["f1"], 55460222, 1.0),
              ("payoff min f1, f4", pt["f1"]["f4"], 3051, 1.0),
              ("payoff min f4, f4", pt["f4"]["f4"], 1933, 1.0),
              ("risk floor f1", fl["f1"], 59747089, 59747089 * 1e-5),
              ("risk floor f4", fl["f4"], 2077.5, 0.5),
              ("risk floor HHI", fl["hhi_0"], 3040, 1.0)]
    ok = True
    for name, got, exp, tol in checks:
        good = abs(got - exp) <= tol
        ok &= good
        print(f"  {'PASS' if good else 'FAIL'}  {name}: {got:,.1f} (v8 {exp:,.1f})")
    print("REGRESSION", "PASSED" if ok else "FAILED")
    return ok


if __name__ == "__main__":
    main()
