"""
Coded by Nasib Al Habib (NAH), 26 December 2026; added to the repository 27 December 2026
risk_score_test_v9.py: risk score test of Section 7.5. model_v9.py is used unchanged. The test adds (a) a feedstock
risk to the pass through routes and (b) a concentration term to China (and Indonesia), in the baseline and in every
optimized scenario alike, and solves the risk floors again.

Outputs: manuscript_outputs/risk_score_test.csv, risk_score_test.json
Run from this folder, after the input files are built:   python risk_score_test_v9.py     (about 1 minute)
"""
import sys, os, json, copy, csv
from multiprocessing import Pool
import model_v9 as M
CODE = os.path.dirname(os.path.abspath(__file__)); OUT = os.path.join(CODE, "manuscript_outputs")
X1 = {"switch_mult": 1.0}; CON = {"switch_mult": 1.0, "fixed_feed": True}
R = os.path.join(CODE, "v9_model_inputs.xlsx"); PR = os.path.join(CODE, "v9_model_inputs_prospective.xlsx")

_p0 = M._point
def _px(d, V, F):                       # keep the feedstock flows too
    p = _p0(d, V, F); p["X"] = {k: v.value() or 0.0 for k, v in V["x"].items()}; p["Y"] = {k: v.value() or 0.0 for k, v in V["y"].items()}
    return p
M._point = _px
def ev(d, p):                           # exposure of a given plan under the scores in d: feedstock arcs, delivery arcs
    return sum(d["gam_s"][(a[0], t)] * q for (a, t), q in p["X"].items()), sum(d["gam_c"][k] * q for k, q in p["Y"].items())

def score(d, c):
    """c: row = supplier whose risk the rest of world route carries ('' none); phl = Philippine route carries Philippine
    feedstock risk; chn, idn = concentration added to China conversion and Indonesian feedstock; chnmax = China score 1."""
    base_c, base_s = dict(d["gam_c"]), dict(d["gam_s"])
    for t in d["years"]:
        if c.get("row"): d["gam_c"][("ROW", t)] = base_c[("ROW", t)] + base_s[(c["row"], t)]
        if c.get("reexport"): d["gam_c"][("ROW", t)] = base_c[("China", t)] + base_s[("Indonesia", t)]
        if c.get("phl"): d["gam_c"][("Philippines", t)] = base_c[("Philippines", t)] + base_s[("Philippines_up", t)]
        d["gam_c"][("China", t)] = base_c[("China", t)] + c.get("chn", 0.0)
        d["gam_s"][("Indonesia", t)] = base_s[("Indonesia", t)] + c.get("idn", 0.0)
        if c.get("feedIDN"): d["gam_s"][("CANsup", t)] = d["gam_s"][("Indonesia", t)]
    return d

def pt(d, scn, reg):
    f, st = M.risk_floor(d, reg, scn); assert f, st
    T = d["years"]; f["CHN"] = f[f"y_China_{T[-1]}"] / sum(v for k, v in f.items() if k.startswith("y_") and k.endswith(str(T[-1])))
    return f

def case(a):
    name, c = a; o = {"case": name}
    d = score(M.load_inputs(R), c); s = M.evaluate_s0(d); f = pt(d, "S1", X1); g = pt(d, "S1", CON)
    red = lambda p, z: round(100 * (1 - p["f4"] / z["f4"]), 1); pre = lambda p, z: round(100 * (p["f1"] / z["f1"] - 1), 1)
    o.update(R_S1=red(f, s), R_S1_cost=pre(f, s), R_contract=red(g, s), R_y={k: round(v) for k, v in f.items() if k.startswith("y_")})
    pub = pt(M.load_inputs(R), "S1", X1); o["R_paper_plan"] = round(100 * (1 - sum(ev(d, pub)) / s["f4"]), 1)
    up0 = sum(d["gam_s"][(j, t)] * q for t in d["years"] for (j, i), q in s["years"][t]["x"].items()); o["R_feed_arc_share"] = round(100 * (up0 - ev(d, f)[0]) / (s["f4"] - f["f4"]))
    e = copy.deepcopy(d); e["x_pre"] = {}
    for (j, i), q in s["years"][d["years"][0]]["x"].items(): e["x_pre"][j] = e["x_pre"].get(j, 0) + q
    o.update(R_S1_first=red(pt(e, "S1", X1), s), R_contract_first=red(pt(e, "S1", CON), s))
    for p in ("low", "base", "high"):
        d = score(M.load_inputs(PR, p), c); s = M.evaluate_s0(d)
        for k in ("S1F", "S2", "S2D"):
            f = pt(d, k, X1); o[f"{p}_{k}"] = red(f, s); o[f"{p}_{k}_cost"] = pre(f, s); o[f"{p}_{k}_CHN"] = round(100 * f["CHN"])
            if p == "base": o[f"base_{k}_paper_plan"] = round(100 * (1 - sum(ev(d, pt(M.load_inputs(PR, p), k, X1))) / s["f4"]), 1)
            if p == "base": o[f"y_{k}"] = {q: round(v) for q, v in f.items() if q.startswith("y_")}
        if p == "base":
            f = pt(d, "S1F", CON); o["base_contract"] = red(f, s)
            n = copy.deepcopy(d); n["conv"]["AUSconv"]["admissible_S2"] = 0; f = pt(n, "S2", X1); o["base_Natchez"] = red(f, s); o["base_Natchez_cost"] = pre(f, s)
            o["base_S2_IDNfeed"] = red(pt(score(M.load_inputs(PR, p), dict(c, feedIDN=1)), "S2", X1), s)
            n = copy.deepcopy(d)
            for i in ("AUSconv", "NAconv"):
                old = {t: n["cap"][(i, t)] for t in n["years"]}
                for t in n["years"]: n["cap"][(i, t)] = old.get(t - 2, 0.0)
                n["conv"][i]["t_on"] = int(n["conv"][i]["t_on"]) + 2
            o["base_S2_delay"] = red(pt(n, "S2", X1), s)
    return o

CASES = [("Paper (as published)", {}),
 ("Direct routes: Australian feed risk", dict(row="AUSsup", phl=1)),
 ("Direct routes: other origins feed risk", dict(row="OtherSup", phl=1)),
 ("Direct routes: Indonesian feed risk", dict(row="Indonesia", phl=1)),
 ("China +0.15", dict(chn=.15)), ("China +0.31", dict(chn=.31)), ("China +0.50", dict(chn=.5)), ("China score near 1 (+0.61)", dict(chn=.61)),
 ("OECD shares: China +0.31, Indonesia +0.43", dict(chn=.31, idn=.43)),
 ("Both: OECD shares, other origins feed", dict(chn=.31, idn=.43, row="OtherSup", phl=1)),
 ("Both: OECD shares, Indonesian feed", dict(chn=.31, idn=.43, row="Indonesia", phl=1)),
 ("Both: China +0.31, Indonesian feed", dict(chn=.31, row="Indonesia", phl=1)),
 ("Rest of world is re-exported Chinese product", dict(reexport=1, phl=1))]
if __name__ == "__main__":
    todo = CASES[:1] if sys.argv[1:] == ["base"] else CASES
    with Pool(4) as p: res = p.map(case, todo, chunksize=1)
    json.dump(res, open(os.path.join(OUT, "risk_score_test.json"), "w"), indent=1)
    for r in res: print(json.dumps({k: v for k, v in r.items() if not isinstance(v, dict)}))
    cols = [("Case", "case"), ("2022-24 reallocation, cut %", "R_S1"), ("2022-24 deliveries only, cut %", "R_contract"), ("2022-24 reallocation, first year limited, cut %", "R_S1_first"),
            ("2025-30 reallocation (S1F), cut %", "base_S1F"), ("S1F deliveries only, cut %", "base_contract"), ("Allied plants (S2), cut %", "base_S2"), ("Allied plus Missouri (S2D), cut %", "base_S2D"),
            ("Natchez only, cut %", "base_Natchez"), ("S2 with Indonesian feed, cut %", "base_S2_IDNfeed"), ("S2 two year delay, cut %", "base_S2_delay"),
            ("S1F cost vs business as usual, %", "base_S1F_cost"), ("S2 cost, %", "base_S2_cost"), ("S2D cost, %", "base_S2D_cost")] + [(f"{p} path {k}, cut %", f"{p}_{k}") for p in ("low", "high") for k in ("S1F", "S2", "S2D")]
    with open(os.path.join(OUT, "risk_score_test.csv"), "w", newline="") as fh:
        w = csv.writer(fh); w.writerow([c[0] for c in cols]); [w.writerow([r[c[1]] for c in cols]) for r in res]
