"""
Coded by Nasib Al Habib (NAH); updated 22 December 2026; vector .svg copies of figures added 10 December 2026
analysis_v9_manuscript.py: produces every number, table and figure that Manuscript v9
cites for the retrospective case study (Sections 5 and 6), so the text can always be
regenerated from the model.

Outputs (folder manuscript_outputs/):
  manuscript_numbers.json        all cited values
  table_s0.csv, table_s1_points.csv, table_flexibility.csv, table_sensitivity.csv
  fig1_network_v9.png ... fig6_risk_vs_hhi.png  (600 dpi)

Run from this folder:   python analysis_v9_manuscript.py
"""
import os, json, csv, shutil, math
import openpyxl
import pulp
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch, FancyArrowPatch
import model_v9 as M

HERE = os.path.dirname(os.path.abspath(__file__))
INPUTS = os.path.join(HERE, "v9_model_inputs.xlsx")
OUT = os.path.join(HERE, "manuscript_outputs")
os.makedirs(OUT, exist_ok=True)

# fixed entity colours (categorical slots in fixed order; never cycled)
COL = {"China": "#2a78d6", "Japan": "#eb6834", "Philippines": "#1baf7a", "ROW": "#eda100",
       "S0": "#52514e", "S1": "#2a78d6"}
REG_COL = ["#2a78d6", "#eb6834", "#1baf7a", "#eda100", "#e87ba4"]
INK, INK2, GRID = "#0b0b0b", "#52514e", "#e4e3df"
plt.rcParams.update({"font.family": "DejaVu Sans", "font.size": 9, "axes.edgecolor": INK2,
                     "axes.labelcolor": INK, "xtick.color": INK2, "ytick.color": INK2,
                     "axes.spines.top": False, "axes.spines.right": False, "axes.linewidth": 0.8})
LABEL = {"China": "China", "Japan": "Japan", "Philippines": "Philippines (direct)", "ROW": "Rest of world"}
BASE = {"switch_mult": 1.0}


def solve_detail(d, regime, f4_max=None, full=True, objective="f1"):
    m, V, F = M.build(d, regime)
    if full:
        for t in d["years"]:
            m += V["s"][t] == 0
    if f4_max is not None:
        m += F["f4"] <= f4_max
    m.setObjective(F[objective])
    st = M._solve(m)
    if st != "Optimal":
        return None
    val = lambda e: pulp.value(e) or 0.0
    T, I, J, A = d["years"], V["I"], V["J"], V["A"]
    r = {q: val(F[q]) for q in ("f1", "f2", "f3", "f4")}
    r["y"] = {f"{i}|{t}": val(V["y"][(i, t)]) for i in I for t in T}
    r["xs"] = {f"{j}|{t}": sum(val(V["x"][(a, t)]) for a in A if a[0] == j) for j in J for t in T}
    r["w"] = {f"{i}|{t}": round(val(V["w"][(i, t)])) for i in I for t in T}
    r["z"] = {f"{j}|{t}": round(val(V["z"][(j, t)])) for j in J for t in T}
    r["v"] = {str(t): val(V["v"][t]) for t in T}
    r["s"] = {str(t): val(V["s"][t]) for t in T}
    r["changes"] = sum(round(val(v)) for v in list(V["wp"].values()) + list(V["wm"].values()) + list(V["zp"].values()) + list(V["zm"].values()))
    # binding constraints
    bind = []
    for t in T:
        for i in I:
            c = d["conv"][i]
            thr = val(V["y"][(i, t)]) if int(c["pass_through"]) else sum(val(V["x"][(a, t)]) for a in A if a[1] == i)
            cap = d["kappa"][(i, t)] * d["cap"][(i, t)]
            if r["w"][f"{i}|{t}"] and thr >= cap - 1e-4:
                bind.append(f"cap {i} {t}")
        for n, tt in enumerate(T):
            pass
    for n in range(1, len(T)):
        for j in J:
            if d["ramp"].get(j) is not None:
                dlt = r["xs"][f"{j}|{T[n]}"] - r["xs"][f"{j}|{T[n-1]}"]
                if abs(abs(dlt) - d["ramp"][j]) < 1e-3:
                    bind.append(f"ramp {j} {T[n-1]}-{T[n]}")
    r["binding"] = bind
    # decomposition of f1 and f4 (used in the manuscript text)
    xv = {(a, t): val(V["x"][(a, t)]) for a in A for t in T}
    yv = {(i, t): val(V["y"][(i, t)]) for i in I for t in T}
    k = float(regime.get("switch_mult", 0.0))
    r["f1_var_up"] = sum(q * (d["fp"][(a[1], t)] + d["frx"][(a[0], a[1], t)]) for (a, t), q in xv.items())
    r["f1_var_del"] = sum(q * (d["mg"][(i, t)] + d["fry"][(i, t)]) for (i, t), q in yv.items())
    r["f1_fixed"] = (sum(float(d["sup"][j]["F_fixed_USD_yr"]) * r["z"][f"{j}|{t}"] for j in J for t in T)
                     + sum(float(d["conv"][i]["F_fixed_USD_yr"]) * r["w"][f"{i}|{t}"] for i in I for t in T))
    r["f1_transition"] = (sum(k * float(d["sup"][j]["F_fixed_USD_yr"]) * (val(V["zp"][(j, t)]) + val(V["zm"][(j, t)])) for j in J for t in T)
                          + sum(k * float(d["conv"][i]["F_fixed_USD_yr"]) * (val(V["wp"][(i, t)]) + val(V["wm"][(i, t)])) for i in I for t in T))
    r["f1_holding"] = sum(d["h"][t] * val(V["v"][t]) for t in T)
    r["f4_up"] = sum(d["gam_s"][(a[0], t)] * q for (a, t), q in xv.items())
    r["f4_del"] = sum(d["gam_c"][(i, t)] * q for (i, t), q in yv.items())
    r["hhi"] = {}
    for t in T:
        tot = sum(r["y"][f"{i}|{t}"] for i in I)
        r["hhi"][str(t)] = sum((r["y"][f"{i}|{t}"] / tot * 100) ** 2 for i in I)
    return r


def s0_detail(d):
    s0 = M.evaluate_s0(d)
    out = {"years": {}}
    for t, v in s0["years"].items():
        up = sum(q * (d["fp"][(i, t)] + d["frx"][(j, i, t)]) for (j, i), q in v["x"].items())
        dl = sum(q * (d["mg"][(i, t)] + d["fry"][(i, t)]) for i, q in v["y"].items())
        fx = v["f1"] - up - dl
        f4u = sum(d["gam_s"][(j, t)] * q for (j, i), q in v["x"].items())
        f4d = sum(d["gam_c"][(i, t)] * q for i, q in v["y"].items())
        xs = {}
        for (j, i), q in v["x"].items():
            xs[j] = xs.get(j, 0) + q
        tx = sum(xs.values())
        hu = sum((q / tx * 100) ** 2 for q in xs.values())
        D = d["D"][t]
        out["years"][str(t)] = dict(D=D, f1=v["f1"], f1_up=up, f1_del=dl, f1_fixed=fx, f2=v["f2"], f4=v["f4"], f4_up=f4u, f4_del=f4d,
                                    hhi_import=v["hhi_import"], hhi_upstream=hu, y={i: q for i, q in v["y"].items()},
                                    share={i: q / D for i, q in v["y"].items()}, xs=xs, cost_per_t=v["f1"] / D, ef_per_t=v["f2"] / D)
    for k in ("f1", "f2", "f4"):
        out[k] = s0[k]
    out["D_total"] = sum(d["D"].values())
    return out


def with_settings(**kv):
    tmp = os.path.join(OUT, "_tmp_inputs.xlsx")
    shutil.copy(INPUTS, tmp)
    wb = openpyxl.load_workbook(tmp)
    ws = wb["Settings"]
    for r in range(2, ws.max_row + 1):
        if ws.cell(r, 1).value in kv:
            ws.cell(r, 2).value = kv[ws.cell(r, 1).value]
    wb.save(tmp)
    d = M.load_inputs(tmp)
    os.remove(tmp)
    return d


def main():
    d = M.load_inputs(INPUTS)
    T = d["years"]; I = list(d["conv"])
    N = {"years": T}
    # ---------------- S0
    S0 = s0_detail(d)
    N["S0"] = S0
    # pooled (horizon) delivery shares and concentration of the observed pattern
    tot_y = {i: sum(S0["years"][str(t)]["y"][i] for t in T) for i in I}
    ty = sum(tot_y.values())
    tot_x = {}
    for t in T:
        for j, q in S0["years"][str(t)]["xs"].items():
            tot_x[j] = tot_x.get(j, 0.0) + q
    tx = sum(tot_x.values())
    S0["pooled"] = dict(share={i: q / ty for i, q in tot_y.items()}, hhi_import=sum((q / ty * 100) ** 2 for q in tot_y.values()),
                        share_up={j: q / tx for j, q in tot_x.items()}, hhi_upstream=sum((q / tx * 100) ** 2 for q in tot_x.values()),
                        mean_hhi_import=sum(S0["years"][str(t)]["hhi_import"] for t in T) / len(T),
                        f1_up=sum(S0["years"][str(t)]["f1_up"] for t in T), f1_del=sum(S0["years"][str(t)]["f1_del"] for t in T),
                        f1_fixed=sum(S0["years"][str(t)]["f1_fixed"] for t in T),
                        f4_up=sum(S0["years"][str(t)]["f4_up"] for t in T), f4_del=sum(S0["years"][str(t)]["f4_del"] for t in T))
    # ---------------- S1 base: payoff, frontier, characteristic points
    pt, pts = M.augmecon(d, BASE)
    N["S1_payoff"] = pt
    N["S1_n_points"] = len(pts)
    full = [p for p in pts if p["f3"] < 1e-3]
    N["S1_n_full_coverage"] = len(full)
    lc_any = solve_detail(d, BASE, full=False)
    lc = solve_detail(d, BASE)
    fl0 = M.risk_floor(d, BASE)[0]
    floor = solve_detail(d, BASE, f4_max=fl0["f4"] * 1.00001)
    N["S1_least_cost_with_slack"] = lc_any
    N["S1_least_cost_full"] = lc
    N["S1_risk_floor"] = floor
    N["S1_risk_floor_rel"] = dict(f4_change=floor["f4"] / S0["f4"] - 1, f1_change=floor["f1"] / S0["f1"] - 1, f2_change=floor["f2"] / S0["f2"] - 1)
    N["S1_least_cost_full_rel"] = dict(f4_change=lc["f4"] / S0["f4"] - 1, f1_change=lc["f1"] / S0["f1"] - 1)
    N["slack_full_allowance"] = sum((1 - d["beta"][t]) * d["D"][t] for t in T)
    # marginal price of risk reduction from least cost (full coverage) to floor
    N["S1_avg_cost_per_risk_t_lc_to_floor"] = (floor["f1"] - lc["f1"]) / (lc["f4"] - floor["f4"])
    # risk targets relative to S0
    tgt = {}
    for c in (0.9, 0.8, 0.7):
        p = solve_detail(d, BASE, f4_max=c * S0["f4"])
        tgt[str(c)] = p and dict(f1=p["f1"], f2=p["f2"], f4=p["f4"], f1_change=p["f1"] / S0["f1"] - 1, changes=p["changes"],
                                 hhi=p["hhi"], binding=p["binding"], y=p["y"], xs=p["xs"], f4_up=p["f4_up"], f4_del=p["f4_del"],
                                 f1_var_up=p["f1_var_up"], f1_var_del=p["f1_var_del"], f1_fixed=p["f1_fixed"],
                                 f1_transition=p["f1_transition"], f1_holding=p["f1_holding"])
    N["S1_targets"] = tgt
    # ---------------- flexibility regimes
    regimes = [("Free annual redesign", {"switch_mult": 0.0}), ("Switching cost x1", {"switch_mult": 1.0}),
               ("Switching cost x3", {"switch_mult": 3.0}), ("Switching cost x10", {"switch_mult": 10.0}),
               ("Fixed network", {"switch_mult": 0.0, "fixed_network": True})]
    flex, curves = {}, {}
    # common grid of absolute exposure caps, so that every regime is evaluated at the same caps
    fl_base = floor["f4"]
    caps = [fl_base * 1.0001] + [fl_base + k * (1.17 * S0["f4"] - fl_base) / 30 for k in range(1, 31)]
    for name, reg in regimes:
        f0 = M.risk_floor(d, reg)[0]
        fd = solve_detail(d, reg, f4_max=f0["f4"] * 1.00001)
        l = solve_detail(d, reg)
        row = {"least_cost_full": dict(f1=l["f1"], f4=l["f4"], changes=l["changes"]),
               "floor": dict(f1=fd["f1"], f4=fd["f4"], changes=fd["changes"],
                             dropped=[k for k, v in {**fd["w"], **fd["z"]}.items() if v == 0])}
        for c in (0.9, 0.8, 0.7):
            p = solve_detail(d, reg, f4_max=c * S0["f4"])
            row[f"at_{c}"] = p and dict(f1=p["f1"], changes=p["changes"])
        flex[name] = row
        cv = []
        for c in caps:
            p = solve_detail(d, reg, f4_max=c)
            if p:
                cv.append((c, p["f1"]))
        curves[name] = sorted(set((round(a, 3), round(b, 1)) for a, b in cv))
    N["flexibility"] = flex
    vf = flex["Fixed network"]["floor"]["f1"] - flex["Free annual redesign"]["floor"]["f1"]
    N["value_of_flexibility_at_floor"] = vf
    # ---------------- sensitivity: Japan capture share, gamma method
    sens = {"japan_capture": {}, "gamma_estimate": {}}
    base_cap = {t: d["cap"][("Japan", t)] for t in T}
    for share in (0.25, 0.5, 0.75, 1.0):
        for t in T:
            d["cap"][("Japan", t)] = base_cap[t] * share / 0.5
        f0 = M.risk_floor(d, BASE)[0]
        sens["japan_capture"][str(share)] = dict(f4=f0["f4"], f1=f0["f1"], rel=f0["f4"] / S0["f4"] - 1)
    for t in T:
        d["cap"][("Japan", t)] = base_cap[t]
    de = with_settings(gamma_method="estimate")
    s0e = M.evaluate_s0(de)
    f0e = M.risk_floor(de, BASE)[0]
    sens["gamma_estimate"] = dict(S0_f4=s0e["f4"], floor_f4=f0e["f4"], rel=f0e["f4"] / s0e["f4"] - 1, floor_f1=f0e["f1"])
    N["sensitivity"] = sens
    N["gammas"] = {"converters": {f"{i}|{t}": d["gam_c"][(i, t)] for i in I for t in T},
                   "suppliers": {f"{j}|{t}": d["gam_s"][(j, t)] for j in d["sup"] for t in T}}
    N["caps"] = {f"{i}|{t}": d["cap"][(i, t)] * float(d["conv"][i]["eta"]) for i in I for t in T}   # output basis
    # risk versus HHI across Pareto points
    hh = [(p["f4"], sum(p[f"hhi_{t}"] for t in T) / len(T), p["f3"] < 1e-3) for p in pts]
    N["risk_hhi_points"] = hh

    with open(os.path.join(OUT, "manuscript_numbers.json"), "w") as fh:
        json.dump(N, fh, indent=1, default=float)

    # ---------------- tables (CSV)
    with open(os.path.join(OUT, "table_s0.csv"), "w", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(["Year", "Demand_tNi", "f1_MUSD", "f1_upstream", "f1_delivery", "f1_fixed", "f2_ktCO2e", "f4_riskt", "f4_upstream", "f4_delivery", "HHI_import", "HHI_upstream"] + [f"share_{i}" for i in I])
        for t in T:
            v = S0["years"][str(t)]
            w.writerow([t, round(v["D"], 1), round(v["f1"] / 1e6, 2), round(v["f1_up"] / 1e6, 2), round(v["f1_del"] / 1e6, 2), round(v["f1_fixed"] / 1e6, 2),
                        round(v["f2"] / 1e6, 2), round(v["f4"], 1), round(v["f4_up"], 1), round(v["f4_del"], 1), round(v["hhi_import"]), round(v["hhi_upstream"])]
                       + [round(v["share"][i], 4) for i in I])
    with open(os.path.join(OUT, "table_flexibility.csv"), "w", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(["Regime", "least_cost_f1_MUSD", "least_cost_f4", "least_cost_changes", "f1_at_90pct", "f1_at_80pct", "f1_at_70pct", "floor_f1_MUSD", "floor_f4", "floor_changes"])
        for name, r in flex.items():
            g = lambda k: round(r[k]["f1"] / 1e6, 2) if r[k] else "infeasible"
            w.writerow([name, round(r["least_cost_full"]["f1"] / 1e6, 2), round(r["least_cost_full"]["f4"]), r["least_cost_full"]["changes"],
                        g("at_0.9"), g("at_0.8"), g("at_0.7"), round(r["floor"]["f1"] / 1e6, 2), round(r["floor"]["f4"]), r["floor"]["changes"]])

    with open(os.path.join(OUT, "table_s1_points.csv"), "w", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(["Point", "f1_MUSD", "f2_ktCO2e", "f3_tNi", "f4_riskt", "f4_upstream", "f4_delivery", "mean_HHI_import", "changes"])
        mh = lambda r: round(sum(r["hhi"][str(t)] for t in T) / len(T))
        w.writerow(["Observed (S0)", round(S0["f1"] / 1e6, 2), round(S0["f2"] / 1e6, 2), 0, round(S0["f4"], 1),
                    round(S0["pooled"]["f4_up"], 1), round(S0["pooled"]["f4_del"], 1), round(S0["pooled"]["mean_hhi_import"]), ""])
        for name, r in (("Least cost, with slack", lc_any), ("Least cost, full coverage", lc),
                        ("Risk at most 90% of S0", tgt["0.9"]), ("Risk at most 70% of S0", tgt["0.7"]), ("Zero slack risk floor", floor)):
            f3 = r.get("f3", 0.0)
            w.writerow([name, round(r["f1"] / 1e6, 2), round(r["f2"] / 1e6, 2), round(f3, 1), round(r["f4"], 1),
                        round(r["f4_up"], 1), round(r["f4_del"], 1), mh(r), r["changes"]])

    # ---------------- figures
    figs(d, S0, pts, floor, lc, curves, sens, hh)
    print(json.dumps({k: N[k] for k in ("S1_n_points", "S1_n_full_coverage", "S1_risk_floor_rel", "value_of_flexibility_at_floor")}, indent=1))
    print("outputs in", OUT)


def figs(d, S0, pts, floor, lc, curves, sens, hh):
    T = d["years"]; I = list(d["conv"])
    W = 6.9
    # Fig 1 network
    network(d, S0)
    # Fig 2 annual delivery portfolios: S0 vs S1 risk floor
    fig, ax = plt.subplots(figsize=(W, 3.4))
    xs, lab = [], []
    for k, t in enumerate(T):
        for m, (name, src) in enumerate((("S0", "S0"), ("S1 floor", "S1"))):
            x = k * 3 + m
            xs.append(x); lab.append(f"{name}\n{t}")
            b = 0
            for i in I:
                v = S0["years"][str(t)]["y"][i] if src == "S0" else floor["y"][f"{i}|{t}"]
                if v > 0.5:
                    ax.bar(x, v, bottom=b, width=0.78, color=COL[i], edgecolor="white", linewidth=1.0,
                           label=LABEL[i] if (k == 0 and m == 0) else None)
                    if v > 0.058 * max(d["D"].values()):
                        ax.text(x, b + v / 2, f"{v:,.0f}", ha="center", va="center", fontsize=7, color="white" if i in ("China", "Japan") else INK)
                    b += v
            if src == "S1" and floor["v"][str(t)] > 0.5:
                ax.text(x, b + 0.01 * max(d["D"].values()), f"incl. {floor['v'][str(t)]:,.0f} t\nto inventory", ha="center", va="bottom", fontsize=6.5, color=INK2)
    ax.set_xticks(xs); ax.set_xticklabels(lab, fontsize=7.5)
    ax.set_ylabel("Deliveries to the USA (t Ni)")
    ax.yaxis.grid(True, color=GRID, linewidth=0.6); ax.set_axisbelow(True)
    ax.legend(ncol=4, fontsize=7.5, frameon=False, loc="upper center", bbox_to_anchor=(0.5, 1.13))
    ax.set_ylim(0, 1.27 * max(d["D"].values()))
    fig.tight_layout(); fig.savefig(os.path.join(OUT, "fig2_annual_portfolios.png"), dpi=600, facecolor="white"); fig.savefig(os.path.join(OUT, "fig2_annual_portfolios.svg"), facecolor="white"); plt.close(fig)

    # Fig 3 S1 frontier in the cost risk plane
    fig, ax = plt.subplots(figsize=(W, 3.6))
    sl = [p for p in pts if p["f3"] >= 1e-3]; fc = sorted([p for p in pts if p["f3"] < 1e-3], key=lambda p: p["f4"])
    ax.scatter([p["f4"] for p in sl], [p["f1"] / 1e6 for p in sl], s=12, color="#9a9994", alpha=0.6, label="Pareto points using the 5% demand slack", zorder=2)
    env, best = [], float("inf")
    for p in fc:
        if p["f1"] < best - 1:
            env.append(p); best = p["f1"]
    ax.plot([p["f4"] for p in fc], [p["f1"] / 1e6 for p in fc], "o", color=COL["S1"], ms=4, zorder=3, label="Full coverage Pareto points")
    ax.scatter([S0["f4"]], [S0["f1"] / 1e6], marker="*", s=180, color=COL["S0"], zorder=4, label="Scenario 0 (observed)")
    ax.annotate("risk floor", (floor["f4"], floor["f1"] / 1e6), xytext=(floor["f4"] + 0.022 * S0["f4"], floor["f1"] / 1e6 - 2.6), fontsize=7.5, color=INK2,
                arrowprops=dict(arrowstyle="-", color=INK2, lw=0.6))
    ax.set_xlabel("Geopolitical risk exposure f4, 2022 to 2024 (risk tonnes)")
    ax.set_ylabel("Total cost f1, 2022 to 2024 (M USD)")
    ax.grid(True, color=GRID, linewidth=0.6); ax.set_axisbelow(True)
    ax.legend(fontsize=7.5, frameon=False, ncol=3, loc="lower center", bbox_to_anchor=(0.5, 1.0))
    fig.tight_layout(); fig.savefig(os.path.join(OUT, "fig3_frontier_s1.png"), dpi=600, facecolor="white"); fig.savefig(os.path.join(OUT, "fig3_frontier_s1.svg"), facecolor="white"); plt.close(fig)

    # Fig 4 value of flexibility
    fig, ax = plt.subplots(figsize=(W, 3.6))
    merged = {}
    for name, cv in curves.items():
        twin = next((n for n in merged if merged[n] == cv), None)
        if twin:
            merged[f"{twin} and {name.split()[-1]} (identical)"] = merged.pop(twin)
        else:
            merged[name] = cv
    for k, (name, cv) in enumerate(merged.items()):
        ax.plot([a for a, b in cv], [b / 1e6 for a, b in cv], "-", color=REG_COL[k], lw=1.8, label=name)
    ax.scatter([S0["f4"]], [S0["f1"] / 1e6], marker="*", s=180, color=COL["S0"], zorder=4, label="Scenario 0 (observed)")
    ax.set_xlabel("Risk exposure cap, 2022 to 2024 (risk tonnes)")
    ax.set_ylabel("Least cost at full coverage (M USD)")
    ax.grid(True, color=GRID, linewidth=0.6); ax.set_axisbelow(True)
    ax.legend(fontsize=7.5, frameon=False, ncol=2, loc="upper right")
    fig.tight_layout(); fig.savefig(os.path.join(OUT, "fig4_flexibility.png"), dpi=600, facecolor="white"); fig.savefig(os.path.join(OUT, "fig4_flexibility.svg"), facecolor="white"); plt.close(fig)

    # Fig 5 Japan capture share sensitivity
    fig, ax = plt.subplots(figsize=(W * 0.72, 3.0))
    js = sens["japan_capture"]; xs = sorted(float(k) for k in js)
    ys = [js[str(x) if str(x) in js else f"{x}"]["f4"] for x in xs]
    ax.plot([x * 100 for x in xs], ys, "-o", color=COL["Japan"], lw=1.8, ms=4)
    ax.axhline(S0["f4"], color=COL["S0"], lw=0.9, ls=":")
    ax.text(26, S0["f4"] * 1.011, "Scenario 0", fontsize=7.5, color=INK2)
    for x, y in zip(xs, ys):
        ax.text(x * 100, y + 0.034 * S0["f4"], f"{y:,.0f}", ha="center", fontsize=7, color=INK2)
    ax.set_xticks([25, 50, 75, 100]); ax.set_xlim(18, 107)
    ax.set_xlabel("Japan capture share of\ndemonstrated export capability (%)")
    ax.set_ylabel("Full coverage risk floor\n(risk tonnes, 2022 to 2024)")
    ax.set_ylim(0, S0["f4"] * 1.12)
    ax.grid(True, color=GRID, linewidth=0.6); ax.set_axisbelow(True)
    fig.tight_layout(); fig.savefig(os.path.join(OUT, "fig5_japan_capture.png"), dpi=600, facecolor="white"); fig.savefig(os.path.join(OUT, "fig5_japan_capture.svg"), facecolor="white"); plt.close(fig)

    # Fig 6 risk versus concentration
    fig, ax = plt.subplots(figsize=(W * 0.85, 3.4))
    ax.scatter([a for a, b, f in hh if f], [b for a, b, f in hh if f], s=16, color=COL["S1"], label="S1 Pareto points, full coverage")
    ax.scatter([a for a, b, f in hh if not f], [b for a, b, f in hh if not f], s=12, color="#9a9994", alpha=0.6, label="S1 Pareto points, with slack")
    s0h = sum(S0["years"][str(t)]["hhi_import"] for t in T) / len(T)
    ax.scatter([S0["f4"]], [s0h], marker="*", s=180, color=COL["S0"], label="Scenario 0 (observed)")
    ax.axhline(2500, color="#e34948", lw=0.8, ls="--")
    ax.text(ax.get_xlim()[0] if False else min(a for a, b, f in hh), 2560, "HHI 2,500", fontsize=7, color=INK2)
    ax.set_xlabel("Risk exposure f4, 2022 to 2024 (risk tonnes)")
    ax.set_ylabel("Mean annual import HHI")
    ax.grid(True, color=GRID, linewidth=0.6); ax.set_axisbelow(True)
    ax.legend(fontsize=7, frameon=False, ncol=3, loc="lower center", bbox_to_anchor=(0.5, 1.0))
    fig.tight_layout(); fig.savefig(os.path.join(OUT, "fig6_risk_vs_hhi.png"), dpi=600, facecolor="white"); fig.savefig(os.path.join(OUT, "fig6_risk_vs_hhi.svg"), facecolor="white"); plt.close(fig)


def network(d, S0):
    T = d["years"]
    yb = {i: sum(S0["years"][str(t)]["y"][i] for t in T) / len(T) for i in d["conv"]}
    xa = {}
    for t in T:
        s0 = M.evaluate_s0(d)["years"][t]["x"]
        for a, q in s0.items():
            xa[a] = xa.get(a, 0) + q / len(T)
    D = sum(d["D"].values()) / len(T)
    SX, CX, DX, BW, BH = 0.04, 0.47, 0.88, 0.15, 0.072
    sup = {"Indonesia": ("Indonesia", "MHP, matte, sulfate", 0.86), "Philippines_up": ("Philippines", "HPAL mixed sulfide", 0.62),
           "AUSsup": ("Australia", "matte, MHP, sulfate", 0.40), "OtherSup": ("Other suppliers", "PNG, New Caledonia, Finland,\nKorea, South Africa", 0.18),
           "CANsup": ("Canada", "Scenario 2", -0.03)}
    conv = {"China": ("China", "yield 0.98", 0.84), "Japan": ("Japan", "yield 0.98", 0.56), "Philippines": ("Philippines direct", "pass through", 0.36),
            "ROW": ("Rest of world", "pass through", 0.18), "NEW": ("New allied\nconversion", "Australia, North America\n(Scenario 2, prospective)", -0.03)}
    dem = {"USA": ("USA", f"demand {D:,.0f} t Ni/yr\n(2022 to 2024 mean)", 0.45)}

    def xy(n):
        if n in sup: return SX, sup[n][2]
        if n in conv: return CX, conv[n][2]
        return DX, dem[n][2]
    fig, ax = plt.subplots(figsize=(7.2, 4.6))
    ax.set_xlim(0, 1.06); ax.set_ylim(-0.17, 1.02); ax.axis("off")
    for x, t in ((SX + BW / 2, "Suppliers  J"), (CX + BW / 2, "Converters  I"), (DX + BW / 2, "Demand  K")):
        ax.text(x, 0.99, t, ha="center", fontsize=9.5, fontweight="bold", color=INK)
    arcs = [((j, i), q, "x") for (j, i), q in xa.items()] + [((i, "USA"), q, "y") for i, q in yb.items()]
    arcs += [(("AUSsup", "NEW"), None, "p"), (("CANsup", "NEW"), None, "p"), (("NEW", "USA"), None, "p")]
    for (f, t), q, tag in arcs:
        x1, y1 = xy(f); x2, y2 = xy(t)
        pro = q is None
        col = "#9a9994" if pro else ("#2a78d6" if tag == "x" else "#eb6834")
        lw = 1.0 if pro else 0.6 + 0.09 * math.sqrt(q)
        rad = 0.06 if y1 > y2 else -0.06
        ax.add_patch(FancyArrowPatch((x1 + BW, y1 + BH / 2), (x2, y2 + BH / 2), connectionstyle=f"arc3,rad={rad}", arrowstyle="-|>",
                                     mutation_scale=9, lw=lw, color=col, alpha=0.6 if pro else 0.75, ls=(0, (4, 3)) if pro else "solid", zorder=1))
        if not pro and q >= 10:
            fr = 0.30 if tag == "x" else 0.45
            mx = x1 + BW + fr * (x2 - x1 - BW); my = y1 + BH / 2 + fr * (y2 - y1)
            ax.text(mx, my + 0.012, f"{q:,.0f}", fontsize=6.5, ha="center", va="center", color=INK, zorder=3,
                    bbox=dict(boxstyle="round,pad=0.12", fc="white", ec=GRID, lw=0.4))

    def node(x, y, lab, sub, col, pro=False):
        ax.add_patch(FancyBboxPatch((x, y), BW, BH, boxstyle="round,pad=0.006", fc="white" if pro else col, ec=col, lw=1.2,
                                    ls=(0, (4, 3)) if pro else "solid", zorder=4))
        ax.text(x + BW / 2, y + BH / 2, lab, ha="center", va="center", fontsize=7.3, fontweight="bold", color=col if pro else "white", zorder=5)
        ax.text(x + BW / 2, y - 0.012, sub, ha="center", va="top", fontsize=6, color=INK2, style="italic", zorder=5)
    for k, (a, b, yy) in sup.items():
        node(SX, yy, a, b, "#2a78d6", pro=(k == "CANsup"))
    for k, (a, b, yy) in conv.items():
        node(CX, yy, a, b, "#c46a1f", pro=(k == "NEW"))
    node(DX, 0.45, "USA", dem["USA"][1], "#3e7c4f")
    ax.plot([0.02, 0.06], [-0.155, -0.155], color="#2a78d6", lw=2.5); ax.text(0.065, -0.155, "feedstock attributed to US bound output (t Ni/yr)", fontsize=6.8, va="center")
    ax.plot([0.52, 0.56], [-0.155, -0.155], color="#eb6834", lw=2.5); ax.text(0.565, -0.155, "Ni(OH)2 deliveries (t Ni/yr)", fontsize=6.8, va="center")
    ax.plot([0.80, 0.84], [-0.155, -0.155], color="#9a9994", lw=1.2, ls=(0, (4, 3))); ax.text(0.845, -0.155, "Scenario 2", fontsize=6.8, va="center")
    fig.tight_layout(); fig.savefig(os.path.join(OUT, "fig1_network_v9.png"), dpi=600, facecolor="white"); fig.savefig(os.path.join(OUT, "fig1_network_v9.svg"), facecolor="white"); plt.close(fig)


if __name__ == "__main__":
    main()
