"""
Coded by Nasib Al Habib (NAH), 9 December 2026; updated 22 December 2026
run_prospective_v9.py: runs the prospective horizon 2025 to 2030 (manuscript Sections 4.4 and 6.5)
and writes every number, table and figure the manuscript cites for it.

Scenarios (inputs: v9_model_inputs_prospective.xlsx, built by build_prospective_v9.py)
  S0F  business as usual: 2024 import and supplier shares scaled to each demand path (evaluated)
  S1F  reallocation within the existing network (AUSconv, NAconv, CANsup inadmissible)
  S2   friend shoring: allied conversion in Australia (AUSconv) and North America (NAconv)
Analyses
  1. S0F, S1F and S2 under the low, base and high demand paths (least cost and zero slack risk floor)
  2. AUGMECON frontiers of S1F and S2 (base path)
  3. Investment curve: S2 risk floor and its cost against the allied capture share
  4. Value of flexibility in S2 (transition cost regimes); 4b. ramp limit sensitivity (9 Dec 2026, afternoon)
  5. China disruption: US bound Chinese supply cut by 25, 50, 100% in 2027 or over the whole
     horizon, under each demand path; minimum unmet demand for S0F, S1F, S2 and S2D
  6. Review cases (10 Dec 2026): unanchored first year ramp (upper bound), contracting only (feed mix fixed),
     allied delay of two years, NAconv risk at Canada's score, zero stock before the 2027 cut,
     domestic Missouri variant S2D and its capture share sweep
The first period ramp is anchored to 2024 attributed supplier volumes (pre_tNi) in every run unless stated.
Outputs: manuscript_outputs/prospective_numbers.json, table_prospective_*.csv, fig7 to fig10 (600 dpi)

Run from this folder:   python run_prospective_v9.py        (about 1 to 2 minutes)
"""
import os, json, csv, copy
import pulp
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import model_v9 as M
from analysis_v9_manuscript import solve_detail, COL, INK, INK2, GRID

HERE = os.path.dirname(os.path.abspath(__file__))
INPUTS = os.path.join(HERE, "v9_model_inputs_prospective.xlsx")
OUT = os.path.join(HERE, "manuscript_outputs")
os.makedirs(OUT, exist_ok=True)
BASE = {"switch_mult": 1.0}
DIS = {"switch_mult": 1.0, "ramp_down": False}      # disruption runs: the contraction itself is not rate limited
UNANCH = {"switch_mult": 1.0, "anchor": False}       # first year ramp not anchored to 2024 (upper bound)
CONTRACT = {"switch_mult": 1.0, "fixed_feed": True}  # contracting only: feed mix of China and Japan fixed at 2024 shares
DOM = "USconv"
NEW = ("AUSconv", "NAconv")
PATHS = ("low", "base", "high")
COL = dict(COL, AUSconv="#7a5195", NAconv="#e87ba4", S1F="#2a78d6", S2="#1baf7a", S0F="#52514e")
LABEL = {"China": "China", "Japan": "Japan", "Philippines": "Philippines (direct)", "ROW": "Rest of world",
         "AUSconv": "Australia (allied)", "NAconv": "North America (allied)", "USconv": "Missouri (domestic)"}


def delay(d, k=2):
    """Allied capacity available k years later than the base schedule (capacity and start shifted)."""
    T = d["years"]
    for i in NEW:
        old = {t: d["cap"][(i, t)] for t in T}
        for t in T:
            d["cap"][(i, t)] = old.get(t - k, 0.0)
        d["conv"][i]["t_on"] = int(d["conv"][i]["t_on"]) + k
    return d


def set_dom_capture(d, c):
    """Missouri capture share c: USconv capacity, MOsup start-up ramp and USconv fixed cost scale with c."""
    T = d["years"]; eta = float(d["conv"][DOM]["eta"])
    for t in T:
        d["cap"][(DOM, t)] = c * d["gross"][(DOM, t)] / eta
    d["conv"][DOM]["F_fixed_USD_yr"] = float(d["conv"][DOM]["F_per_tcap"]) * c * d["gross"][(DOM, T[-1])]
    d["ramp"]["MOsup"] = c * d["gross"][(DOM, T[-1])] / eta / 2.0
    return d


def load(path="base", inputs=INPUTS):
    d = M.load_inputs(inputs, demand_path=path)
    import openpyxl
    wb = openpyxl.load_workbook(inputs, data_only=True)
    rows = list(wb["Converters_byYear"].iter_rows(values_only=True))
    h = rows[0]
    d["gross"] = {(r[h.index("Node")], int(r[h.index("Year")])): float(r[h.index("gross_cap_tNi")]) for r in rows[1:] if r[0]}
    ys = list(wb["Years"].iter_rows(values_only=True))
    d["settings_h"] = float(ys[1][ys[0].index("h_share_per_yr")])
    d["capture"] = {r[h.index("Node")]: float(r[h.index("capture_share")]) for r in rows[1:] if r[0]}
    return d


def set_capture(d, c):
    """Allied capture share c: capacity and annualised fixed cost scale with the US attributable capacity."""
    T = d["years"]
    for i in NEW:
        eta = float(d["conv"][i]["eta"])
        for t in T:
            d["cap"][(i, t)] = c * d["gross"][(i, t)] / eta
        d["conv"][i]["F_fixed_USD_yr"] = float(d["conv"][i]["F_per_tcap"]) * c * d["gross"][(i, T[-1])]
    return d


def s0f(d):
    s = M.evaluate_s0(d)
    T = d["years"]
    out = dict(f1=s["f1"], f2=s["f2"], f4=s["f4"], f3=0.0)
    out["hhi"] = {str(t): s["years"][t]["hhi_import"] for t in T}
    out["y"] = {f"{i}|{t}": q for t in T for i, q in s["years"][t]["y"].items()}
    out["over_capacity"] = {str(t): s["years"][t]["over_capacity"] for t in T if s["years"][t]["over_capacity"]}
    out["f4_by_year"] = {str(t): s["years"][t]["f4"] for t in T}
    return out


def floor_point(d, regime, scn):
    m, V, F = M.build(d, regime, scn)
    for t in d["years"]:
        m += V["s"][t] == 0
    m.setObjective(F["f4"])
    if M._solve(m) != "Optimal":
        return None
    f4 = pulp.value(F["f4"])
    return solve_detail_scn(d, regime, scn, f4_max=f4 * 1.0001 + 1e-6)


def solve_detail_scn(d, regime, scn, f4_max=None, full=True):
    """solve_detail of the retrospective analysis, for a named scenario (admissible set)."""
    orig = M.build
    M.build = lambda dd, rr, s="S1": orig(dd, rr, scn)
    try:
        r = solve_detail(d, regime, f4_max=f4_max, full=full)
    finally:
        M.build = orig
    if r:
        T = d["years"]
        r["mean_hhi"] = sum(r["hhi"][str(t)] for t in T) / len(T)
        r["allied_t"] = {str(t): sum(r["y"].get(f"{i}|{t}", 0.0) for i in NEW) for t in T}
        r["domestic_t"] = {str(t): r["y"].get(f"{DOM}|{t}", 0.0) for t in T}
        r["china_share"] = {str(t): r["y"].get(f"China|{t}", 0.0) / sum(v for k, v in r["y"].items() if k.endswith(f"|{t}")) for t in T}
    return r


def brief(r):
    if not r:
        return None
    keys = ("f1", "f2", "f3", "f4", "mean_hhi", "changes", "hhi", "y", "allied_t", "domestic_t", "china_share", "binding", "w", "z", "f4_up", "f4_del")
    return {k: r[k] for k in keys if k in r}


def min_unmet(d, regime, scn, china_cap, zero_stock_before=None):
    """Disruption run: demand coverage floor relaxed; minimise unmet demand, then cost at that level.
    zero_stock_before: a year t; stock at the end of t - 1 is forced to zero (no pre positioned stock)."""
    dd = copy.deepcopy(d)
    for t, cap in china_cap.items():
        dd["cap"][("China", t)] = cap
    for t in dd["years"]:
        dd["beta"][t] = 0.0
    def mk():
        m, V, F = M.build(dd, regime, scn)
        if zero_stock_before:
            m += V["v"][zero_stock_before - 1] == 0
        return m, V, F
    m, V, F = mk()
    m.setObjective(F["f3"])
    if M._solve(m) != "Optimal":
        return None
    f3 = pulp.value(F["f3"])
    m, V, F = mk()
    m += F["f3"] <= f3 + 1e-4
    m.setObjective(F["f1"])
    M._solve(m)
    return dict(f3=f3, f1=pulp.value(F["f1"]), f4=pulp.value(F["f4"]),
                s={str(t): V["s"][t].value() or 0.0 for t in dd["years"]}, v={str(t): V["v"][t].value() or 0.0 for t in dd["years"]})


def main():
    N = {}
    d = load("base")
    T = d["years"]
    N["years"] = T
    N["inputs"] = {"D": {p: load(p)["D"] for p in PATHS}, "LME": d["LME"], "disc": d["disc"],
                   "gamma_conv": {i: d["gam_c"][(i, T[0])] for i in d["conv"]}, "gamma_sup": {j: d["gam_s"][(j, T[0])] for j in d["sup"]},
                   "cap_output": {f"{i}|{t}": d["cap"][(i, t)] * float(d["conv"][i]["eta"]) for i in d["conv"] for t in T},
                   "F_allied": {i: float(d["conv"][i]["F_fixed_USD_yr"]) for i in NEW},
                   "conv_EF": {i: float(d["conv"][i]["conv_EF_kg_per_tNi"]) for i in d["conv"]}}

    # ---------------------------------------------------------------- 1. scenarios by demand path
    sc = {}
    for p in PATHS:
        dp = load(p)
        r = {"S0F": s0f(dp)}
        r["S1F_least_cost"] = brief(solve_detail_scn(dp, BASE, "S1F"))
        r["S1F_floor"] = brief(floor_point(dp, BASE, "S1F"))
        r["S2_least_cost"] = brief(solve_detail_scn(dp, BASE, "S2"))
        r["S2_floor"] = brief(floor_point(dp, BASE, "S2"))
        r["S2D_least_cost"] = brief(solve_detail_scn(dp, BASE, "S2D"))
        r["S2D_floor"] = brief(floor_point(dp, BASE, "S2D"))
        r["S1F_floor_unanchored"] = brief(floor_point(dp, UNANCH, "S1F"))
        r["S2_floor_unanchored"] = brief(floor_point(dp, UNANCH, "S2"))
        r["S1F_floor_contracting"] = brief(floor_point(dp, CONTRACT, "S1F"))
        r["S2_floor_delay2"] = brief(floor_point(delay(load(p)), BASE, "S2"))
        # cost of reaching the S1F floor with allied capacity available
        r["S2_at_S1F_floor"] = brief(solve_detail_scn(dp, BASE, "S2", f4_max=r["S1F_floor"]["f4"] * 1.0001))
        # BAU risk targets
        for c in (0.8, 0.6):
            r[f"S1F_at_{c}"] = brief(solve_detail_scn(dp, BASE, "S1F", f4_max=c * r["S0F"]["f4"]))
            r[f"S2_at_{c}"] = brief(solve_detail_scn(dp, BASE, "S2", f4_max=c * r["S0F"]["f4"]))
        sc[p] = r
        print(p, "S0F f4 %.0f  S1F floor %.0f (%.1f%%)  S2 floor %.0f (%.1f%%)" % (
            r["S0F"]["f4"], r["S1F_floor"]["f4"], 100 * (r["S1F_floor"]["f4"] / r["S0F"]["f4"] - 1),
            r["S2_floor"]["f4"], 100 * (r["S2_floor"]["f4"] / r["S0F"]["f4"] - 1)))
        print("   review cases:", {k: round(100 * (r[k]["f4"] / r["S0F"]["f4"] - 1), 1) for k in
                                   ("S2D_floor", "S1F_floor_unanchored", "S2_floor_unanchored", "S1F_floor_contracting", "S2_floor_delay2") if r[k]})
    N["scenarios"] = sc

    # ---------------------------------------------------------------- 2. frontiers (base path)
    fr = {}
    for scn in ("S1F", "S2"):
        pt, pts = M.augmecon(d, BASE, scn)
        fr[scn] = [dict(f1=q["f1"], f2=q["f2"], f3=q["f3"], f4=q["f4"], hhi=sum(q[f"hhi_{t}"] for t in T) / len(T)) for q in pts]
        print(scn, "frontier points", len(pts))
    N["frontiers"] = fr
    # least cost curves on a common grid of risk caps (full coverage)
    s0 = sc["base"]["S0F"]
    lo = sc["base"]["S2_floor"]["f4"]
    hi = 1.02 * max(s0["f4"], sc["base"]["S1F_least_cost"]["f4"])
    caps = sorted([lo * 1.0001, sc["base"]["S1F_floor"]["f4"] * 1.0001] + [lo + k * (hi - lo) / 60 for k in range(1, 61)])
    curves = {}
    for scn in ("S1F", "S2"):
        cv = []
        for c in caps:
            r = solve_detail_scn(d, BASE, scn, f4_max=c)
            if r:
                cv.append((c, r["f1"]))
        curves[scn] = cv
    N["curves"] = curves

    # ---------------------------------------------------------------- 3. investment curve (allied capture share)
    inv = {}
    base_c = d["capture"]["AUSconv"]
    for c in [float(x) for x in str(d["settings"]["allied_capture_sweep"]).split(",")]:
        dc = set_capture(load("base"), c)
        f = floor_point(dc, BASE, "S2")
        l = solve_detail_scn(dc, BASE, "S2")
        inv[str(c)] = dict(floor_f4=f["f4"], floor_f1=f["f1"], floor_f2=f["f2"], floor_allied=f["allied_t"], floor_w=f["w"],
                           lc_f1=l["f1"], lc_f4=l["f4"], allied_cap_2030=c * (d["gross"][("AUSconv", T[-1])] + d["gross"][("NAconv", T[-1])]))
        print("capture", c, "floor %.0f  cost %.2f M" % (f["f4"], f["f1"] / 1e6))
    N["investment_curve"] = inv
    N["allied_capture_base"] = base_c

    # ---------------------------------------------------------------- 4. flexibility in S2
    regs = [("Free annual redesign", {"switch_mult": 0.0}), ("Switching cost x1", {"switch_mult": 1.0}),
            ("Switching cost x3", {"switch_mult": 3.0}), ("Switching cost x10", {"switch_mult": 10.0}),
            ("Fixed network", {"switch_mult": 0.0, "fixed_network": True})]
    flex = {}
    for name, reg in regs:
        f = floor_point(d, reg, "S2")
        l = solve_detail_scn(d, reg, "S2")
        flex[name] = dict(floor_f1=f and f["f1"], floor_f4=f and f["f4"], lc_f1=l["f1"], lc_f4=l["f4"], floor_changes=f and f["changes"])
    N["flexibility_S2"] = flex

    # ---------------------------------------------------------------- 4b. ramp sensitivity (NAH, 9 Dec 2026 afternoon)
    rs = {}
    for name, fn in (("Base", None), ("Ramp limits x0.5 (all)", ("all", 0.5)), ("Ramp limits x1.5 (all)", ("all", 1.5)),
                     ("Australian ramp x0.5", ("AUSsup", 0.5)), ("Australian ramp x1.5", ("AUSsup", 1.5)),
                     ("Canadian start-up in 1 year", ("CANsup", 2.0)), ("Canadian start-up in 3 years", ("CANsup", 2.0 / 3.0))):
        dr = load("base")
        if fn:
            node, k = fn
            for j in dr["ramp"]:
                if dr["ramp"][j] is not None and (node == "all" or j == node):
                    dr["ramp"][j] *= k
        s0r = s0f(dr)
        a, b = floor_point(dr, BASE, "S1F"), floor_point(dr, BASE, "S2")
        rs[name] = dict(S1F_f4=a["f4"], S1F_f1=a["f1"], S2_f4=b["f4"], S2_f1=b["f1"], S0F_f4=s0r["f4"], S0F_f1=s0r["f1"],
                        S1F_red=a["f4"] / s0r["f4"] - 1, S2_red=b["f4"] / s0r["f4"] - 1)
        print("ramp", name, "S1F %.1f%%  S2 %.1f%%" % (100 * rs[name]["S1F_red"], 100 * rs[name]["S2_red"]))
    N["ramp_sensitivity"] = rs

    # ---------------------------------------------------------------- 6. review cases (10 Dec 2026)
    rv = {}
    dg = load("base")
    for t in T:
        dg["gam_c"][("NAconv", t)] = dg["gam_s"][("CANsup", t)]
    f = floor_point(dg, BASE, "S2")
    rv["S2_floor_NAconv_gamma_Canada"] = dict(f4=f["f4"], f1=f["f1"], gamma=dg["gam_s"][("CANsup", T[0])])
    # NAH, 19 Dec 2026: Westwin's disclosed feed is MHP supplied by Traxys, origin not disclosed; score the
    # North American feed at Indonesia's risk (the dominant MHP origin) instead of Canada's.
    di = load("base")
    for t in T:
        di["gam_s"][("CANsup", t)] = di["gam_s"][("Indonesia", t)]
    f = floor_point(di, BASE, "S2")
    s0i = s0f(di)
    rv["S2_floor_NAfeed_gamma_Indonesia"] = dict(f4=f["f4"], f1=f["f1"], S0F_f4=s0i["f4"], S0F_f1=s0i["f1"],
                                               red=f["f4"] / s0i["f4"] - 1, gamma=di["gam_s"][("CANsup", T[0])])
    f = floor_point(di, BASE, "S2D")
    rv["S2D_floor_NAfeed_gamma_Indonesia"] = dict(f4=f["f4"], f1=f["f1"], red=f["f4"] / s0i["f4"] - 1)
    print("NA feed at Indonesian risk: S2 floor %.1f%%, S2D floor %.1f%%" % (100 * rv["S2_floor_NAfeed_gamma_Indonesia"]["red"], 100 * rv["S2D_floor_NAfeed_gamma_Indonesia"]["red"]))
    # NAH, 22 Dec 2026: each allied plant on its own (risk floor on every path; complete loss of Chinese supply)
    for key, off in (("S2_without_AUSconv", "AUSconv"), ("S2_without_NAconv", "NAconv")):
        rv[key] = {}
        for p in PATHS:
            e = load(p)
            for t in T:
                e["cap"][(off, t)] = 0.0
            f, s_ = floor_point(e, BASE, "S2"), s0f(e)
            rv[key][p] = dict(f1=f["f1"], f4=f["f4"], red=f["f4"] / s_["f4"] - 1, prem=f["f1"] / s_["f1"] - 1, allied_t=f["allied_t"],
                              loss_unmet=min_unmet(e, DIS, "S2", {t: 0.0 for t in T})["f3"] / sum(e["D"].values()))
            print(key, p, "cut %.1f%%, cost %+.1f%%, unmet under full loss %.1f%%" % (100 * rv[key][p]["red"], 100 * rv[key][p]["prem"], 100 * rv[key][p]["loss_unmet"]))
    # NAH, 22 Dec 2026: shares, ramps and 2024 volumes from the weights that the exporters report (2025 demand unchanged)
    rv["exporter_weights"] = {}
    for p in PATHS:
        e = load(p, INPUTS.replace(".xlsx", "_exporter_weights.xlsx")); s_ = s0f(e); r = {"S0F_f4": s_["f4"], "S0F_f1": s_["f1"]}
        for scn in ("S1F", "S2", "S2D"):
            f, l = floor_point(e, BASE, scn), solve_detail_scn(e, BASE, scn)
            r[scn] = dict(red=f["f4"] / s_["f4"] - 1, prem=f["f1"] / s_["f1"] - 1, lc_risk=l["f4"] / s_["f4"] - 1, lc_cost=l["f1"] / s_["f1"] - 1, lc_china=l["china_share"],
                          loss_unmet=min_unmet(e, DIS, scn, {t: 0.0 for t in T})["f3"] / sum(e["D"].values()))
        rv["exporter_weights"][p] = r
        print("exporter weights", p, {s: tuple(round(100 * r[s][k], 1) for k in ("red", "prem", "loss_unmet", "lc_risk")) for s in ("S1F", "S2", "S2D")})
    # NAH, 22 Dec 2026: product priced at the LME value of its nickel instead of the recorded unit value; and product grade of
    # NiO (0.786) instead of Ni(OH)2 (0.633): demand, existing capacity and ramps scale with it, new plants do not
    def at_lme(p="base"):
        e = load(p)
        for t in T:
            fin0, fin1 = e["h"][t] / e["settings_h"], e["LME"][t]
            e["h"][t] = e["settings_h"] * fin1
            for i in e["conv"]:
                e["mg"][(i, t)] += (fin1 - fin0) * float(e["conv"][i]["premium_x_LME"])
        return e

    def at_grade(g, p="base"):
        e = load(p); k = g / 0.633
        for t in T:
            fin0 = e["h"][t] / e["settings_h"]; fin1 = fin0 / k
            e["h"][t] = e["settings_h"] * fin1
            e["D"][t] *= k
            for i in e["conv"]:
                e["mg"][(i, t)] += (fin1 - fin0) * float(e["conv"][i]["premium_x_LME"])
                e["fry"][(i, t)] /= k; e["emy"][(i, t)] /= k
                if not int(e["conv"][i].get("prospective") or 0):
                    e["cap"][(i, t)] *= k
                if e["yobs"].get((i, t)):
                    e["yobs"][(i, t)] *= k
        for j in e["ramp"]:
            if j not in ("CANsup", "MOsup") and e["ramp"][j] is not None:
                e["ramp"][j] *= k; e["x_pre"][j] *= k
        return e
    for key, e in (("product_at_LME", at_lme()), ("grade_0.786", at_grade(0.786))):
        s_ = s0f(e); rv[key] = dict(S0F_f1=s_["f1"], S0F_f4=s_["f4"])
        for scn in ("S1F", "S2", "S2D"):
            f = floor_point(e, BASE, scn)
            rv[key][scn] = dict(f1=f["f1"], f4=f["f4"], red=f["f4"] / s_["f4"] - 1, prem=f["f1"] / s_["f1"] - 1)
        cc = {t: 0.0 for t in T}
        rv[key]["loss_unmet"] = {scn: min_unmet(e, DIS, scn, cc)["f3"] / sum(e["D"].values()) for scn in ("S1F", "S2", "S2D")}
        print(key, {s: (round(100 * rv[key][s]["red"], 1), round(100 * rv[key][s]["prem"], 1)) for s in ("S1F", "S2", "S2D")}, rv[key]["loss_unmet"])
    dom = {}
    for c in (0.1, 0.25, 0.5, 1.0):
        dc = set_dom_capture(load("base"), c)
        f = floor_point(dc, BASE, "S2D")
        dom[str(c)] = dict(f4=f["f4"], f1=f["f1"], domestic_t=f["domestic_t"], cap_2030=c * dc["gross"][(DOM, T[-1])])
        print("Missouri capture", c, "S2D floor %.0f  cost %.2f M" % (f["f4"], f["f1"] / 1e6))
    rv["S2D_capture_sweep"] = dom
    rv["missouri_gross_tNi"] = d["gross"][(DOM, T[-1])]
    rv["missouri_capture_base"] = d["capture"][DOM]
    rv["missouri_start"] = int(d["conv"][DOM]["t_on"])
    N["review_cases"] = rv

    # ---------------------------------------------------------------- 5. China disruption
    cuts = [round(1 - float(k), 2) for k in str(d["settings"]["china_kappa_cases"]).split(",")]
    dis = {}
    for p in PATHS:
        dp = load(p)
        bau = {t: dp["yobs"][("China", t)] for t in T}
        for cut in cuts:
            for mode, yrs in (("2027", [2027]), ("full", T)):
                china_cap = {t: (1 - cut) * bau[t] / float(dp["conv"]["China"]["eta"]) for t in yrs}
                key = f"{p}|{int(cut * 100)}|{mode}"
                row = {"S0F_unmet": sum(cut * bau[t] for t in yrs)}
                for scn in ("S1F", "S2", "S2D"):
                    r = min_unmet(dp, DIS, scn, china_cap)
                    r["unmet_in_shock_years"] = sum(r["s"][str(t)] for t in yrs)
                    row[scn] = r
                row["demand_affected"] = sum(dp["D"][t] for t in yrs)
                dis[key] = row
        print("disruption", p, "done")
    N["disruption"] = dis
    # no pre positioned stock: end of 2026 stock forced to zero, one year 2027 full cut (base path)
    dp = load("base")
    china_cap = {2027: 0.0}
    zs = {scn: min_unmet(dp, DIS, scn, china_cap, zero_stock_before=2027) for scn in ("S1F", "S2", "S2D")}
    N["disruption_zero_stock_2027"] = {scn: dict(f3=r["f3"], s=r["s"]) for scn, r in zs.items()}
    print("zero stock 2027 cut:", {scn: round(r["s"]["2027"]) for scn, r in zs.items()})

    with open(os.path.join(OUT, "prospective_numbers.json"), "w") as fh:
        json.dump(N, fh, indent=1, default=float)

    # ---------------------------------------------------------------- tables
    with open(os.path.join(OUT, "table_prospective_scenarios.csv"), "w", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(["Demand path", "Point", "f1_MUSD_PV", "f2_ktCO2e", "f4_riskt", "f4_vs_S0F_pct", "f1_vs_S0F_pct", "mean_HHI", "changes", "allied_t_2030", "China_share_2030"])
        for p in PATHS:
            r = sc[p]; s0_ = r["S0F"]
            w.writerow([p, "S0F business as usual", round(s0_["f1"] / 1e6, 2), round(s0_["f2"] / 1e6, 2), round(s0_["f4"]), 0, 0,
                        round(sum(s0_["hhi"].values()) / len(T)), "", 0, round(s0_["y"][f"China|{T[-1]}"] / sum(v for k, v in s0_["y"].items() if k.endswith(str(T[-1]))), 3)])
            for name, k in (("S1F least cost", "S1F_least_cost"), ("S1F risk floor", "S1F_floor"), ("S2 least cost", "S2_least_cost"),
                            ("S2 at S1F floor", "S2_at_S1F_floor"), ("S2 risk floor", "S2_floor"),
                            ("S2D least cost", "S2D_least_cost"), ("S2D risk floor (Missouri)", "S2D_floor"),
                            ("S1F floor, unanchored first year", "S1F_floor_unanchored"), ("S2 floor, unanchored first year", "S2_floor_unanchored"),
                            ("S1F floor, contracting only", "S1F_floor_contracting"), ("S2 floor, allied delay 2 yr", "S2_floor_delay2")):
                q = r[k]
                if not q:
                    continue
                w.writerow([p, name, round(q["f1"] / 1e6, 2), round(q["f2"] / 1e6, 2), round(q["f4"]), round(100 * (q["f4"] / s0_["f4"] - 1), 1),
                            round(100 * (q["f1"] / s0_["f1"] - 1), 2), round(q["mean_hhi"]), q["changes"], round(q["allied_t"][str(T[-1])]),
                            round(q["china_share"][str(T[-1])], 3)])
    with open(os.path.join(OUT, "table_prospective_disruption.csv"), "w", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(["Demand path", "China cut", "Duration", "Demand affected_tNi", "S0F unmet_tNi", "S1F unmet_tNi", "S2 unmet_tNi",
                    "S1F unmet in shock years", "S2 unmet in shock years", "S1F f1_MUSD", "S2 f1_MUSD", "S1F f4", "S2 f4", "S2D unmet_tNi"])
        for k, r in dis.items():
            p, cut, mode = k.split("|")
            w.writerow([p, cut + "%", "2027 only" if mode == "2027" else "2025 to 2030", round(r["demand_affected"]), round(r["S0F_unmet"]),
                        round(r["S1F"]["f3"]), round(r["S2"]["f3"]), round(r["S1F"]["unmet_in_shock_years"]), round(r["S2"]["unmet_in_shock_years"]),
                        round(r["S1F"]["f1"] / 1e6, 2), round(r["S2"]["f1"] / 1e6, 2), round(r["S1F"]["f4"]), round(r["S2"]["f4"]), round(r["S2D"]["f3"])])
    with open(os.path.join(OUT, "table_prospective_investment.csv"), "w", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(["Allied capture share", "US attributable allied capacity 2030_tNi", "S2 floor f4", "floor vs S0F pct", "floor f1_MUSD_PV", "least cost f1_MUSD_PV"])
        for c, r in inv.items():
            w.writerow([c, round(r["allied_cap_2030"]), round(r["floor_f4"]), round(100 * (r["floor_f4"] / s0["f4"] - 1), 1),
                        round(r["floor_f1"] / 1e6, 2), round(r["lc_f1"] / 1e6, 2)])

    with open(os.path.join(OUT, "table_prospective_ramp.csv"), "w", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(["Case", "S1F floor f4", "S1F vs S0F pct", "S2 floor f4", "S2 vs S0F pct", "S1F floor f1_MUSD", "S2 floor f1_MUSD"])
        for k, q in rs.items():
            w.writerow([k, round(q["S1F_f4"]), round(100 * q["S1F_red"], 1), round(q["S2_f4"]), round(100 * q["S2_red"], 1),
                        round(q["S1F_f1"] / 1e6, 2), round(q["S2_f1"] / 1e6, 2)])

    figs(d, sc, fr, curves, inv, dis, flex)
    print("outputs in", OUT)


def figs(d, sc, fr, curves, inv, dis, flex):
    T = d["years"]
    s0 = sc["base"]["S0F"]
    # ---- Fig 7: cost and risk, S1F vs S2 (base path)
    fig, ax = plt.subplots(figsize=(6.3, 3.9))
    for scn, lab, ls, lw in (("S2", "S2: allied conversion admissible", "-", 2.6), ("S1F", "S1F: reallocation, existing network", "--", 1.6)):
        cv = curves[scn]
        ax.plot([a for a, b in cv], [b / 1e6 for a, b in cv], ls, color=COL[scn], lw=lw, label=lab + " (least cost, full coverage)", zorder=2 if scn == "S2" else 3)
        pts = [p for p in fr[scn] if p["f3"] < 1e-3]
        ax.scatter([p["f4"] for p in pts], [p["f1"] / 1e6 for p in pts], s=12, color=COL[scn], alpha=0.8, zorder=3)
    ax.scatter([s0["f4"]], [s0["f1"] / 1e6], marker="*", s=180, color=COL["S0F"], zorder=4, label="S0F: business as usual")
    for scn, txt in (("S1F", "S1F floor"), ("S2", "S2 floor")):
        q = sc["base"][f"{scn}_floor"]
        ax.annotate(txt, (q["f4"], q["f1"] / 1e6), xytext=(q["f4"] + 0.05 * s0["f4"], q["f1"] / 1e6 + 6), fontsize=7.5, color=INK2,
                    arrowprops=dict(arrowstyle="-", color=INK2, lw=0.6))
    ax.set_xlabel("Risk exposure, 2025 to 2030 (risk tonnes)"); ax.set_ylabel("Total cost, present value 2025 (M USD)")
    ax.grid(True, color=GRID, linewidth=0.6); ax.set_axisbelow(True); ax.legend(fontsize=7, frameon=False, loc="upper right")
    fig.tight_layout(); fig.savefig(os.path.join(OUT, "fig7_prospective_frontiers.png"), dpi=600, facecolor="white"); fig.savefig(os.path.join(OUT, "fig7_prospective_frontiers.svg"), facecolor="white"); plt.close(fig)

    # ---- Fig 8: delivery portfolios by year (base path): S0F, S1F floor, S2 floor
    order = ["China", "Japan", "Philippines", "ROW", "AUSconv", "NAconv"]
    fig, axs = plt.subplots(1, 3, figsize=(7.2, 3.3), sharey=True)
    for ax, (k, title) in zip(axs, (("S0F", "S0F business as usual"), ("S1F_floor", "S1F risk floor"), ("S2_floor", "S2 risk floor"))):
        r = sc["base"][k]
        for n, t in enumerate(T):
            b = 0.0
            for i in order:
                v = r["y"].get(f"{i}|{t}", 0.0)
                if v > 1e-6:
                    ax.bar(n, v, bottom=b, width=0.75, color=COL[i], edgecolor="white", linewidth=0.8)
                    b += v
        ax.set_xticks(range(len(T))); ax.set_xticklabels([str(t)[2:] for t in T]); ax.set_title(title, fontsize=8.5)
        ax.yaxis.grid(True, color=GRID, linewidth=0.6); ax.set_axisbelow(True)
    axs[0].set_ylabel("Deliveries (t Ni)")
    from matplotlib.patches import Patch
    h = [Patch(facecolor=COL[i], label=LABEL[i]) for i in order]
    fig.legend(handles=h, loc="lower center", ncol=6, fontsize=6.6, frameon=False)
    fig.tight_layout(rect=(0, 0.08, 1, 1)); fig.savefig(os.path.join(OUT, "fig8_prospective_portfolios.png"), dpi=600, facecolor="white"); fig.savefig(os.path.join(OUT, "fig8_prospective_portfolios.svg"), facecolor="white"); plt.close(fig)

    # ---- Fig 9: investment curve
    cs = sorted(inv, key=float)
    fig, ax = plt.subplots(figsize=(6.0, 3.6))
    xs = [inv[c]["allied_cap_2030"] for c in cs]
    ax.plot(xs, [inv[c]["floor_f4"] for c in cs], "-o", color=COL["S2"], lw=1.8, ms=4, label="S2 risk floor")
    ax.axhline(s0["f4"], color=COL["S0F"], lw=0.9, ls=":"); ax.text(xs[-1], s0["f4"] * 1.01, "S0F", fontsize=7.5, color=INK2, ha="right", va="bottom")
    ax.axhline(sc["base"]["S1F_floor"]["f4"], color=COL["S1F"], lw=0.9, ls="--")
    ax.text(xs[-1], sc["base"]["S1F_floor"]["f4"] * 1.01, "S1F floor", fontsize=7.5, color=INK2, ha="right", va="bottom")
    ax.set_xlabel("US attributable allied conversion capacity in 2030 (t Ni / yr)"); ax.set_ylabel("Risk exposure, 2025 to 2030 (risk t)")
    ax2 = ax.twinx(); ax2.spines["right"].set_visible(True)
    ax2.plot(xs, [inv[c]["floor_f1"] / 1e6 for c in cs], "-s", color=COL["Japan"], lw=1.2, ms=3.5, label="Cost at the floor (right)")
    ax2.set_ylabel("Cost at the floor, PV (M USD)")
    ax.grid(True, color=GRID, linewidth=0.6); ax.set_axisbelow(True)
    h1, l1 = ax.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, fontsize=7, frameon=False, loc="center right")
    fig.tight_layout(); fig.savefig(os.path.join(OUT, "fig9_investment_curve.png"), dpi=600, facecolor="white"); fig.savefig(os.path.join(OUT, "fig9_investment_curve.svg"), facecolor="white"); plt.close(fig)

    # ---- Fig 10: disruption (full horizon), unmet demand share by cut, base path, plus 2027 only
    fig, axs = plt.subplots(1, 2, figsize=(7.0, 3.2), sharey=True)
    for ax, mode, title in zip(axs, ("2027", "full"), ("Cut in 2027 only", "Cut over 2025 to 2030")):
        cuts = sorted({int(k.split("|")[1]) for k in dis})
        wdt = 0.25
        for n, (key, lab, col) in enumerate((("S0F_unmet", "S0F (no rerouting)", COL["S0F"]), ("S1F", "S1F", COL["S1F"]), ("S2", "S2", COL["S2"]))):
            vals = []
            for c in cuts:
                r = dis[f"base|{c}|{mode}"]
                u = r[key] if key == "S0F_unmet" else r[key]["f3"]
                vals.append(100 * u / r["demand_affected"])
            ax.bar([k + (n - 1) * wdt for k in range(len(cuts))], vals, width=wdt, color=col, label=lab)
        ax.set_xticks(range(len(cuts))); ax.set_xticklabels([f"{c}%" for c in cuts]); ax.set_title(title, fontsize=8.5)
        ax.set_xlabel("Cut in US bound Chinese supply"); ax.yaxis.grid(True, color=GRID, linewidth=0.6); ax.set_axisbelow(True)
    axs[0].set_ylabel("Unmet demand (% of affected demand)")
    axs[0].legend(fontsize=7, frameon=False)
    fig.tight_layout(); fig.savefig(os.path.join(OUT, "fig10_disruption.png"), dpi=600, facecolor="white"); fig.savefig(os.path.join(OUT, "fig10_disruption.svg"), facecolor="white"); plt.close(fig)


if __name__ == "__main__":
    main()
