"""
Coded by Nasib Al Habib (NAH); first build 12 November 2026, updated 22 December 2026
model_v9.py: multi period, multi objective MILP of the US battery grade Ni(OH)2
supply network, as formulated in Manuscript v9 (Section 3, eqs. 1 to 24) with the
AUGMECON solution method (Section 4, eqs. 25 and 26).

Library module: import it from run_v9.py (or regression_v8_check.py). Functions:
    load_inputs(path)                 -> data dict from v9_model_inputs.xlsx
    evaluate_s0(data)                 -> Scenario 0 objective values (no optimisation)
    build(data, regime, scn="S1")     -> PuLP model, variables, objective expressions
    payoff_table(data, regime)        -> lexicographic payoff table
    augmecon(data, regime)            -> Pareto points
    min_cost_at(data, regime, ...)    -> single point helpers

9 Dec 2026 (NAH): discounting of f1 (Years column disc), demand path selection, S0F business as usual
flows (share_S0F), scheduled prospective entries under the fixed network regime, optional ramp_down.
10 Dec 2026 (NAH, internal review): first period ramping anchored to observed pre horizon supplier volumes (x_pre;
regime anchor=False gives the unanchored upper bound); regime fixed_feed=True fixes each converter's feed mix
(contracting only case).

Units: flows t contained Ni / yr, cost USD, emissions kg CO2e, risk = risk tonnes.
"""
import itertools
import openpyxl
import pulp

try:
    SOLVER = pulp.HiGHS(msg=False)
    if not SOLVER.available():
        raise RuntimeError
except Exception:                       # fall back to CBC (needs Rosetta on Apple silicon)
    SOLVER = pulp.PULP_CBC_CMD(msg=0)

TOL = 1e-6


# =============================================================================
# Input loading
# =============================================================================
def _records(ws):
    rows = list(ws.iter_rows(values_only=True))
    head = [h for h in rows[0]]
    return [dict(zip(head, r)) for r in rows[1:] if r[0] is not None]


def _num(v, default=None):
    if v is None or v == "":
        return default
    return float(v)


def load_inputs(path, demand_path=None):
    """demand_path: None (column Demand_tNi) or 'low' / 'base' / 'high' (prospective inputs: column Demand_<path>)."""
    wb = openpyxl.load_workbook(path, data_only=True)
    S = {r["Key"]: r["Value"] for r in _records(wb["Settings"])}
    years = [int(y) for y in str(S["years"]).split(",")]
    Y = {int(r["Year"]): r for r in _records(wb["Years"])}
    conv = {r["Node"]: r for r in _records(wb["Converters"])}
    conv_t = {(r["Node"], int(r["Year"])): r for r in _records(wb["Converters_byYear"])}
    sup = {r["Node"]: r for r in _records(wb["Suppliers"])}
    sup_t = {(r["Node"], int(r["Year"])): r for r in _records(wb["Suppliers_byYear"])}
    arcs = {(r["From"], r["To"]): float(r["dist_km"]) for r in _records(wb["Arcs"])}
    mix = {(r["Converter"], int(r["Year"])): r for r in _records(wb["FeedMix_byYear"])}
    share = {(r["Converter"], r["Supplier"], int(r["Year"])): float(r["share"]) for r in _records(wb["S0_SupplierShares"])}

    d = dict(years=years, settings=S, conv=conv, sup=sup, arcs=arcs, share=share)
    dcol = f"Demand_{demand_path}" if demand_path else "Demand_tNi"
    d["D"] = {t: float(Y[t][dcol]) for t in years}
    d["demand_path"] = demand_path or "observed"
    # discount factor on cost (prospective horizon: 1 / (1 + r)^(t - first year); retrospective: 1)
    d["disc"] = {t: float(Y[t].get("disc") or 1.0) for t in years}
    d["beta"] = {t: float(Y[t]["beta"]) for t in years}
    d["LME"] = {t: float(Y[t]["LME_USD_per_tNi"]) for t in years}
    d["cap"] = {k: float(v["cap_tNi"]) for k, v in conv_t.items()}
    d["kappa"] = {k: float(v["kappa"]) for k, v in conv_t.items()}
    gcol = "gamma_est" if str(S.get("gamma_method") or "score").lower().startswith("est") else "gamma"
    d["gam_c"] = {k: float(v[gcol]) for k, v in conv_t.items()}
    # observed (S0) or business as usual (S0F: fixed 2024 shares x demand of the chosen path) deliveries
    d["yobs"] = {k: (float(v["share_S0F"]) * d["D"][k[1]] if v.get("share_S0F") not in (None, "") else float(v["y_obs_tNi"]))
                 for k, v in conv_t.items()}
    # an existing node can always deliver its business as usual volume (S0F stays inside S1F, S2 and S2D on every demand
    # path); this raises only the Philippine cap on the high path, 2029 and 2030 (NAH, 22 Dec 2026)
    for (i, t), v in conv_t.items():
        if v.get("share_S0F") not in (None, "") and float(v["share_S0F"]) > 0:
            d["cap"][(i, t)] = max(d["cap"][(i, t)], d["yobs"][(i, t)] / float(conv[i]["eta"]))
    d["Q"] = {k: float(v["Q_tNi"]) for k, v in sup_t.items()}
    d["delta"] = {k: float(v["delta"]) for k, v in sup_t.items()}
    d["gam_s"] = {k: float(v[gcol]) for k, v in sup_t.items()}
    d["ramp"] = {j: _num(sup[j]["ramp_abs_tNi"]) for j in sup}
    d["x_pre"] = {j: float(sup[j]["pre_tNi"]) for j in sup if _num(sup[j].get("pre_tNi")) is not None}

    # cost and emission coefficients per year (eq. 1 and 2)
    fp, mg, frx, fry, emx, emy, h = {}, {}, {}, {}, {}, {}, {}
    for t in years:
        yr = Y[t]; L = d["LME"][t]
        pay = {"MHP": float(yr["pay_MHP"]), "matte": float(yr["pay_matte"]), "sulfate": float(yr["pay_sulfate"])}
        fin = L * float(yr["pay_NiOH"])
        rate, sef, gn = float(yr["freight_USD_per_tkm"]), float(yr["ship_EF_kg_per_tkm"]), float(yr["grade_NiOH"])
        h[t] = float(yr["h_share_per_yr"]) * fin
        for i, c in conv.items():
            prem = float(c["premium_x_LME"])
            if int(c["pass_through"]):
                fp[(i, t)] = 0.0
                mg[(i, t)] = fin * prem
            else:
                m = mix[(i, t)]
                fp[(i, t)] = L * (float(m["w_MHP"]) * pay["MHP"] + float(m["w_matte"]) * pay["matte"] + float(m["w_sulfate"]) * pay["sulfate"])
                mg[(i, t)] = fin * prem - fp[(i, t)] / float(c["eta"])
            fry[(i, t)] = rate * float(c["dist_to_USA_km"]) / gn
            emy[(i, t)] = sef * float(c["dist_to_USA_km"]) / gn
        for (j, i), dist in arcs.items():
            g = float(conv[i]["grade_feed"])
            frx[(j, i, t)] = rate * dist / g
            emx[(j, i, t)] = sef * dist / g
    d.update(fp=fp, mg=mg, frx=frx, fry=fry, emx=emx, emy=emy, h=h)
    return d


# =============================================================================
# Scenario 0: evaluate observed flows (no optimisation)
# =============================================================================
def evaluate_s0(d):
    out = {"f1": 0.0, "f2": 0.0, "f3": 0.0, "f4": 0.0, "years": {}}
    for t in d["years"]:
        y = {i: d["yobs"][(i, t)] for i in d["conv"] if d["yobs"].get((i, t), 0.0) > 0}
        x = {}
        for (j, i) in d["arcs"]:
            if i in y and not int(d["conv"][i]["pass_through"]):
                x[(j, i)] = y[i] / float(d["conv"][i]["eta"]) * d["share"].get((i, j, t), 0.0)
        act_s = {j for (j, i), q in x.items() if q > TOL}
        act_c = {i for i, q in y.items() if q > TOL}
        f1 = d.get("disc", {}).get(t, 1.0) * (sum(q * (d["fp"][(i, t)] + d["frx"][(j, i, t)]) for (j, i), q in x.items())
              + sum(q * (d["mg"][(i, t)] + d["fry"][(i, t)]) for i, q in y.items())
              + sum(float(d["sup"][j]["F_fixed_USD_yr"]) for j in act_s)
              + sum(float(d["conv"][i]["F_fixed_USD_yr"]) for i in act_c))
        over = {i: y[i] - d["kappa"][(i, t)] * d["cap"][(i, t)] * (float(d["conv"][i]["eta"]) if not int(d["conv"][i]["pass_through"]) else 1.0)
                for i in y if (i, t) in d["cap"]}
        f2 = (sum(q * d["emx"][(j, i, t)] for (j, i), q in x.items())
              + sum(q * (d["emy"][(i, t)] + float(d["conv"][i]["conv_EF_kg_per_tNi"])) for i, q in y.items()))
        f4 = (sum(d["gam_s"][(j, t)] * q for (j, i), q in x.items()) + sum(d["gam_c"][(i, t)] * q for i, q in y.items()))
        tot = sum(y.values())
        hhi = sum((q / tot * 100) ** 2 for q in y.values())
        out["years"][t] = dict(f1=f1, f2=f2, f3=0.0, f4=f4, hhi_import=hhi, y=y, x=x,
                               over_capacity={i: v for i, v in over.items() if v > 1e-6})
        for k, v in (("f1", f1), ("f2", f2), ("f4", f4)):
            out[k] += v
    return out


# =============================================================================
# Model (eqs. 1 to 24)
# =============================================================================
def build(d, regime, scn="S1"):
    """regime: dict(switch_mult=float, fixed_network=bool, m_t=None or int)."""
    T = d["years"]; S = d["settings"]
    I = [i for i, c in d["conv"].items() if int(c.get(f"admissible_{scn}", 1) or 0)]
    J = list(d["sup"])
    A = [(j, i) for (j, i) in d["arcs"] if i in I and j in J and not int(d["conv"][i]["pass_through"])]
    m = pulp.LpProblem("v9", pulp.LpMinimize)
    V = pulp.LpVariable
    x = {(a, t): V(f"x_{a[0]}_{a[1]}_{t}", 0) for a in A for t in T}
    y = {(i, t): V(f"y_{i}_{t}", 0) for i in I for t in T}
    s = {t: V(f"s_{t}", 0) for t in T}
    v = {t: V(f"v_{t}", 0) for t in T}
    z = {(j, t): V(f"z_{j}_{t}", cat="Binary") for j in J for t in T}
    w = {(i, t): V(f"w_{i}_{t}", cat="Binary") for i in I for t in T}
    zp = {(j, t): V(f"zp_{j}_{t}", 0, 1) for j in J for t in T}
    zm = {(j, t): V(f"zm_{j}_{t}", 0, 1) for j in J for t in T}
    wp = {(i, t): V(f"wp_{i}_{t}", 0, 1) for i in I for t in T}
    wm = {(i, t): V(f"wm_{i}_{t}", 0, 1) for i in I for t in T}

    k = float(regime.get("switch_mult", 0.0))
    Cs = {j: k * float(d["sup"][j]["F_fixed_USD_yr"]) for j in J}
    Cc = {i: k * float(d["conv"][i]["F_fixed_USD_yr"]) for i in I}

    # ---------------- objectives (1) to (4)
    r_ = d.get("disc") or {t: 1.0 for t in T}          # discount factors (1 on the retrospective horizon)
    f1 = (pulp.lpSum(r_[t] * x[(a, t)] * (d["fp"][(a[1], t)] + d["frx"][(a[0], a[1], t)]) for a in A for t in T)
          + pulp.lpSum(r_[t] * y[(i, t)] * (d["mg"][(i, t)] + d["fry"][(i, t)]) for i in I for t in T)
          + pulp.lpSum(r_[t] * float(d["sup"][j]["F_fixed_USD_yr"]) * z[(j, t)] for j in J for t in T)
          + pulp.lpSum(r_[t] * float(d["conv"][i]["F_fixed_USD_yr"]) * w[(i, t)] for i in I for t in T)
          + pulp.lpSum(r_[t] * Cs[j] * (zp[(j, t)] + zm[(j, t)]) for j in J for t in T)
          + pulp.lpSum(r_[t] * Cc[i] * (wp[(i, t)] + wm[(i, t)]) for i in I for t in T)
          + pulp.lpSum(r_[t] * d["h"][t] * v[t] for t in T))
    f2 = (pulp.lpSum(x[(a, t)] * d["emx"][(a[0], a[1], t)] for a in A for t in T)
          + pulp.lpSum(y[(i, t)] * (d["emy"][(i, t)] + float(d["conv"][i]["conv_EF_kg_per_tNi"])) for i in I for t in T))
    f3 = pulp.lpSum(s[t] for t in T)
    f4 = (pulp.lpSum(d["gam_s"][(a[0], t)] * x[(a, t)] for a in A for t in T)
          + pulp.lpSum(d["gam_c"][(i, t)] * y[(i, t)] for i in I for t in T))

    v0 = float(S.get("v0_initial_inventory") or 0.0)      # eq. (5) initial inventory (data wb 14, B25)
    for n, t in enumerate(T):
        prev_v = v0 if n == 0 else v[T[n - 1]]
        # (5) inventory balance, (6) minimum coverage
        m += v[t] == prev_v + pulp.lpSum(y[(i, t)] for i in I) - (d["D"][t] - s[t])
        m += s[t] <= (1 - d["beta"][t]) * d["D"][t]
        # (7) supplier capacity
        for j in J:
            m += pulp.lpSum(x[(a, t)] for a in A if a[0] == j) <= d["delta"][(j, t)] * d["Q"][(j, t)] * z[(j, t)]
        for i in I:
            c = d["conv"][i]; cap = d["kappa"][(i, t)] * d["cap"][(i, t)]
            through = y[(i, t)] if int(c["pass_through"]) else pulp.lpSum(x[(a, t)] for a in A if a[1] == i)
            # (8) capacity, (9) minimum utilisation
            m += through <= cap * w[(i, t)]
            m += through >= float(c.get("mu") or 0) * cap * w[(i, t)]
            # (10) per converter mass balance
            if not int(c["pass_through"]):
                m += y[(i, t)] == float(c["eta"]) * pulp.lpSum(x[(a, t)] for a in A if a[1] == i)
            # (11) converter transitions
            prev = float(c["init_active"]) if n == 0 else w[(i, T[n - 1])]
            m += w[(i, t)] - prev == wp[(i, t)] - wm[(i, t)]
            # (14) prospective capacity
            if int(c.get("prospective") or 0):
                if c.get("t_on") and t < int(c["t_on"]):
                    m += w[(i, t)] == 0
                if n > 0:
                    m += w[(i, t)] >= w[(i, T[n - 1])]
        # (12) supplier transitions
        for j in J:
            prev = float(d["sup"][j]["init_active"]) if n == 0 else z[(j, T[n - 1])]
            m += z[(j, t)] - prev == zp[(j, t)] - zm[(j, t)]
        # (13) change limit; fixed network regime = changes only in the first period
        mt = regime.get("m_t")
        if regime.get("fixed_network") and n > 0:
            mt = 0
        # a prospective converter opening at its earliest operating period t_on is part of a plan fixed in the
        # first period, so under the fixed network regime that entry is not counted as a change (NAH, 9 Dec 2026)
        sched = [i for i in I if regime.get("fixed_network") and int(d["conv"][i].get("prospective") or 0)
                 and d["conv"][i].get("t_on") and int(d["conv"][i]["t_on"]) == t]
        if mt is not None:
            m += (pulp.lpSum(wp[(i, t)] for i in I if i not in sched) + pulp.lpSum(wm[(i, t)] for i in I)
                  + pulp.lpSum(zp[(j, t)] + zm[(j, t)] for j in J)) <= mt
        # (15) emissions cap, (17) risk exposure cap (optional)
        if S.get("E_max_per_year") not in (None, ""):
            m += (pulp.lpSum(x[(a, t)] * d["emx"][(a[0], a[1], t)] for a in A)
                  + pulp.lpSum(y[(i, t)] * (d["emy"][(i, t)] + float(d["conv"][i]["conv_EF_kg_per_tNi"])) for i in I)) <= float(S["E_max_per_year"])
        if S.get("Gamma_max") not in (None, ""):
            m += (pulp.lpSum(d["gam_s"][(a[0], t)] * x[(a, t)] for a in A)
                  + pulp.lpSum(d["gam_c"][(i, t)] * y[(i, t)] for i in I)) <= float(S["Gamma_max"])
        # (18, 19) share cap triggered by the opportunity set
        theta = float(S.get("theta_share_cap") or 1.0)
        avail = sum(1 for i in I if d["kappa"][(i, t)] * d["cap"][(i, t)] > 0)
        if theta < 1.0 and avail >= 2:
            for i in I:
                m += y[(i, t)] <= theta * pulp.lpSum(y[(ii, t)] for ii in I)
        # (20) low risk floor (suppliers with gamma below 0.25 counted as low risk)
        phi = float(S.get("phi_low_risk_floor") or 0.0)
        if phi > 0:
            LR = [j for j in J if d["gam_s"][(j, t)] < 0.25]
            m += pulp.lpSum(x[(a, t)] for a in A if a[0] in LR) >= phi * pulp.lpSum(x[(a, t)] for a in A)
        # optional v8 style minimum number of active converters
        if int(S.get("min_active_converters") or 0) > 0:
            m += pulp.lpSum(w[(i, t)] for i in I) >= int(S["min_active_converters"])
        # contracting only: buyers choose deliveries but not feedstock origin (regime fixed_feed=True; internal review, 10 Dec 2026)
        if regime.get("fixed_feed"):
            for i in I:
                if int(d["conv"][i]["pass_through"]) or not any((i, j, t) in d["share"] for j in J):
                    continue
                inflow = pulp.lpSum(x[(a, t)] for a in A if a[1] == i)
                for a in A:
                    if a[1] == i:
                        m += x[(a, t)] == d["share"].get((i, a[0], t), 0.0) * inflow
        # (22) ramping on supplier output. In the first period the previous volume is the observed pre horizon volume
        # (x_pre, 2024 attributed flows on the prospective horizon) when given; regime anchor=False drops it (NAH, 10 Dec 2026)
        anchored = n == 0 and d.get("x_pre") and regime.get("anchor", True)
        if n > 0 or anchored:
            for j in J:
                if d["ramp"].get(j) is not None and (n > 0 or j in d["x_pre"]):
                    cur = pulp.lpSum(x[(a, t)] for a in A if a[0] == j)
                    pre = pulp.lpSum(x[(a, T[n - 1])] for a in A if a[0] == j) if n > 0 else d["x_pre"][j]
                    m += cur - pre <= d["ramp"][j]
                    if regime.get("ramp_down", True):      # disruption runs: contractions are exogenous, not rate limited
                        m += pre - cur <= d["ramp"][j]
    # (16) cumulative emissions, (23) budget (optional); (21) take or pay: no contracts in force (14_MultiPeriod_Params NOT FOUND)
    if S.get("E_total") not in (None, ""):
        m += f2 <= float(S["E_total"])
    if S.get("B_max") not in (None, ""):
        m += f1 <= float(S["B_max"])
    V_ = dict(x=x, y=y, s=s, v=v, z=z, w=w, zp=zp, zm=zm, wp=wp, wm=wm, I=I, J=J, A=A)
    return m, V_, dict(f1=f1, f2=f2, f3=f3, f4=f4)


# =============================================================================
# Solution helpers
# =============================================================================
def _solve(m):
    m.solve(SOLVER)
    return pulp.LpStatus[m.status]


def _point(d, V, F):
    T = d["years"]
    p = {q: pulp.value(F[q]) for q in ("f1", "f2", "f3", "f4")}
    for (i, t), var in V["y"].items():
        p[f"y_{i}_{t}"] = var.value() or 0.0
    for (i, t), var in V["w"].items():
        p[f"w_{i}_{t}"] = round(var.value() or 0.0)
    for (j, t), var in V["z"].items():
        p[f"z_{j}_{t}"] = round(var.value() or 0.0)
    p["changes"] = sum(round(var.value() or 0.0) for var in list(V["wp"].values()) + list(V["wm"].values())
                       + list(V["zp"].values()) + list(V["zm"].values()))
    for t in T:
        tot = sum(V["y"][(i, t)].value() or 0.0 for i in V["I"])
        p[f"hhi_{t}"] = sum(((V["y"][(i, t)].value() or 0.0) / tot * 100) ** 2 for i in V["I"]) if tot else 0.0
        p[f"s_{t}"] = V["s"][t].value() or 0.0
        p[f"v_{t}"] = V["v"][t].value() or 0.0
    return p


def payoff_table(d, regime, scn="S1"):
    order = ["f1", "f2", "f3", "f4"]
    table = {}
    for lead in order:
        fixed = {}
        for q in [lead] + [o for o in order if o != lead]:
            m, V, F = build(d, regime, scn)
            for qq, val in fixed.items():
                m += F[qq] <= val + 1e-6 * max(1.0, abs(val))
            m.setObjective(F[q])
            st = _solve(m)
            if st != "Optimal":
                raise RuntimeError(f"payoff {lead}/{q}: {st}")
            fixed[q] = pulp.value(F[q])
        table[lead] = fixed
    return table


def min_cost_at(d, regime, f4_max=None, full_coverage=True, scn="S1"):
    """Least cost point with optional risk cap and zero slack."""
    m, V, F = build(d, regime, scn)
    if full_coverage:
        for t in d["years"]:
            m += V["s"][t] == 0
    if f4_max is not None:
        m += F["f4"] <= f4_max
    m.setObjective(F["f1"])
    st = _solve(m)
    return (_point(d, V, F) if st == "Optimal" else None), st


def risk_floor(d, regime, scn="S1"):
    """Zero slack risk floor, then least cost at that floor."""
    m, V, F = build(d, regime, scn)
    for t in d["years"]:
        m += V["s"][t] == 0
    m.setObjective(F["f4"])
    st = _solve(m)
    if st != "Optimal":
        return None, st
    f4min = pulp.value(F["f4"])
    return min_cost_at(d, regime, f4_max=f4min * 1.0001 + 1e-6, scn=scn)


def augmecon(d, regime, scn="S1"):
    S = d["settings"]
    pt = payoff_table(d, regime, scn)
    rng = {q: (min(pt[l][q] for l in pt), max(pt[l][q] for l in pt)) for q in ("f2", "f3", "f4")}
    f1min = min(pt[l]["f1"] for l in pt)
    r1 = max(max(pt[l]["f1"] for l in pt) - f1min, 1.0)
    tau = float(S.get("augmecon_tau") or 1e-3)
    grids = {}
    for q in ("f2", "f3", "f4"):
        g = int(S[f"grid_{q}"]); lo, hi = rng[q]
        grids[q] = [hi - k * (hi - lo) / g for k in range(g + 1)] if hi - lo > 1e-6 else [hi]
    pts, seen = [], set()
    for e2, e3, e4 in itertools.product(grids["f2"], grids["f3"], grids["f4"]):
        m, V, F = build(d, regime, scn)
        sig = {q: pulp.LpVariable(f"sig_{q}", 0) for q in ("f2", "f3", "f4")}
        # (26) epsilon constraints with surplus
        m += F["f2"] + sig["f2"] == e2
        m += F["f3"] + sig["f3"] == e3
        m += F["f4"] + sig["f4"] == e4
        rr = {q: max(rng[q][1] - rng[q][0], 1.0) for q in sig}
        # (25) augmented objective
        m.setObjective((F["f1"] - f1min) * (1.0 / r1) - tau * pulp.lpSum(sig[q] * (1.0 / rr[q]) for q in sig))
        if _solve(m) != "Optimal":
            continue
        p = _point(d, V, F)
        key = tuple(round(p[q], 1) for q in ("f1", "f2", "f3", "f4"))
        if key not in seen:
            seen.add(key); pts.append(p)
    fl, st = risk_floor(d, regime, scn)
    if fl:
        fl["tag"] = "zero_slack_risk_floor"
        pts.append(fl)
    pts.sort(key=lambda p: p["f4"])
    return pt, pts
