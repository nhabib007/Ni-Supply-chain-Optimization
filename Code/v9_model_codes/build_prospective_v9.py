"""
Coded by Nasib Al Habib (NAH), 9 December 2026; updated 22 December 2026
build_prospective_v9.py: builds v9_model_inputs_prospective.xlsx, the input file for the
prospective horizon 2025 to 2030 (Scenarios S0F, S1F and S2; manuscript Section 4.4).

Sources, in order:
  1. filled_Case_Study_Data_Collection_v9.xlsx (all prospective data and settings):
       13 demand paths, LME path, discount rate | 07 table B capacities 2025 to 2030 |
       12 table B allied projects | 08 table C WGI 2025 | 09 table A conversion EFs |
       05 domestic routes | 10 CANsup capacity | 11 fixed costs | 14 starting network (column D) |
       19 converter parameters, allied cost settings, run settings
  2. v9_model_inputs.xlsx (built by build_inputs_v9.py from the same workbook) for the 2024
     quantities that are held over the horizon: supplier shares, feed mix, payabilities,
     supplier capacities, ramp limits, and the member weights of the OtherSup and ROW aggregates.
No data values are typed in this script. Run build_inputs_v9.py first, then this script.

Prices are in constant 2025 USD (nominal World Bank forecasts deflated at 19 table C inflation_deflator),
consistent with the real discount rate. The new Canadian supply relationship has a start-up ramp limit
(19 table C allied_startup_years). Updated 9 Dec 2026 (afternoon), NAH.

Holding rules (stated assumptions, see 24_Verification_Flags): 2024 shares, feed mix,
payabilities and capacities of existing nodes are held; WGI 2025 is held to 2030; LME 2029 and
2030 are held at the 2028 forecast.

Run from this folder:   python build_prospective_v9.py
"""
import os
import openpyxl
from openpyxl.styles import Font, PatternFill

HERE = os.path.dirname(os.path.abspath(__file__))
CSRT = os.path.abspath(os.path.join(HERE, "..", ".."))
DATA_WB = os.path.join(CSRT, "filled_Case_Study_Data_Collection_v9.xlsx")
RETRO = os.path.join(HERE, "v9_model_inputs.xlsx")
OUT = os.path.join(HERE, "v9_model_inputs_prospective.xlsx")
RETRO_EXP = os.path.join(HERE, "v9_model_inputs_exporter_weights.xlsx")               # sensitivity case (NAH, 22 Dec 2026)
OUT_EXP = os.path.join(HERE, "v9_model_inputs_prospective_exporter_weights.xlsx")
AUTHOR = "Nasib Al Habib"
NEW_CONV = ["AUSconv", "NAconv"]
NEW_ARCS = [("AUSsup", "AUSconv"), ("CANsup", "NAconv")]
DOM_CONV, DOM_SUP = "USconv", "MOsup"      # domestic Missouri variant S2D (12 table C; NAH, 10 Dec 2026)


def _records(ws):
    rows = list(ws.iter_rows(values_only=True))
    return [dict(zip(rows[0], r)) for r in rows[1:] if r[0] is not None]


def _find(ws, text, col=1):
    for r in range(1, ws.max_row + 1):
        v = ws.cell(r, col).value
        if isinstance(v, str) and v.strip().startswith(text):
            return r
    raise KeyError(f"{ws.title}: {text}")


def _table(ws, title):
    h = _find(ws, title) + 1
    rows, r = [], h + 1
    while r <= ws.max_row and ws.cell(r, 1).value not in (None, ""):
        rows.append([ws.cell(r, c).value for c in range(1, ws.max_column + 1)])
        r += 1
    return rows


def read():
    wb = openpyxl.load_workbook(DATA_WB, data_only=True)
    P = {}
    s19 = wb["19_Model_Settings"]
    run = {r[0]: r[1] for r in _table(s19, "E. Run settings")}
    P["years"] = [int(y) for y in str(run["years_prospective"]).split(",")]
    P["run"] = run
    conv = {r[0]: r for r in _table(s19, "B. Converter parameters")}
    P["conv19"] = conv
    other = {r[0]: r[1] for r in _table(s19, "C. Other parameters")}
    P["unit_capex"], P["om"], P["crf"] = float(other["allied_unit_capex"]), float(other["allied_fixed_om_share"]), float(other["allied_crf"])
    P["r"] = float(other["discount_rate"])
    P["infl"] = float(other["inflation_deflator"])            # nominal forecasts -> constant 2025 USD
    P["startup_years"] = float(other["allied_startup_years"])  # start-up ramp of new allied supply
    P["switch_mult_base"] = float(other["switch_mult_base"])

    h = wb["13_Prospective_Horizon"]
    P["dem"] = {}
    for r in range(9, 15):
        y = int(h.cell(r, 1).value)
        P["dem"][y] = {"low": float(h.cell(r, 7).value), "base": float(h.cell(r, 8).value), "high": float(h.cell(r, 9).value)}
    P["lme_nominal"] = {int(h.cell(r, 1).value): float(h.cell(r, 2).value) for r in range(22, 28)}
    P["price"] = {int(h.cell(r, 1).value): float(h.cell(r, 6).value) for r in range(22, 28)}   # product, constant 2025 USD / t Ni (NAH, 22 Dec 2026)
    assert abs(float(h["B31"].value) - P["r"]) < 1e-12, "discount rate: 13 B31 and 19 table C differ"

    c7 = wb["07_Converter_Capacity"]
    P["cap_gross"] = {}
    for r in range(18, 72):
        if c7.cell(r, 3).value == "Prospective":
            P["cap_gross"][(c7.cell(r, 1).value, int(c7.cell(r, 2).value))] = float(c7.cell(r, 6).value)
    p12 = wb["12_Prospective_Projects"]
    P["t_on"] = {}
    for row in _table(p12, "B. Allied conversion capacity"):
        if row[7] == "Yes":
            P["t_on"][row[1]] = min(P["t_on"].get(row[1], 9999), int(row[6]))

    rM = _find(p12, "C. Domestic scenario")
    P["mo"] = {}
    for r in range(rM + 2, rM + 20):
        k = p12.cell(r, 1).value
        if k:
            P["mo"][k] = p12.cell(r, 2).value
    w = wb["08_Risk_Inputs"]
    rC = _find(w, "C. WGI 2026 edition, year 2025")
    P["wgi25"], P["iso_of"] = {}, {}
    for r in range(rC + 2, w.max_row + 1):
        name, est, sc, iso, alias = w.cell(r, 1).value, w.cell(r, 4).value, w.cell(r, 5).value, w.cell(r, 16).value, w.cell(r, 17).value
        if not iso:
            continue
        P["wgi25"][iso] = (float(est), float(sc))
        for a in [name] + [x.strip() for x in str(alias or "").split(";") if x.strip()]:
            P["iso_of"][a] = iso

    e = wb["09_Emission_Factors"]
    P["conv_ef"] = {e.cell(r, 1).value: float(e.cell(r, 3).value) for r in range(7, 13)}
    f5 = wb["05_Flows_and_Distances"]
    P["dist_new"] = {("AUSsup", "AUSconv"): float(f5["K28"].value), ("CANsup", "NAconv"): float(f5["K29"].value)}
    P["dist_y_new"] = {"AUSconv": float(f5["K38"].value), "NAconv": float(f5["K39"].value)}
    s10 = wb["10_Supplier_Capacity"]
    P["Q_can"] = max(float(s10.cell(r, 6).value) for r in range(43, 52) if isinstance(s10.cell(r, 6).value, (int, float)) and int(s10.cell(r, 2).value) == 2025)
    c11 = wb["11_Costs"]
    P["F11"] = {}
    for r in range(7, 18):
        node, val, ph = c11.cell(r, 1).value, c11.cell(r, 4).value, c11.cell(r, 6).value
        P["F11"][node] = float(val) if isinstance(val, (int, float)) else float(ph)
    m14 = wb["14_MultiPeriod_Params"]
    P["init"] = {m14.cell(r, 1).value: int(m14.cell(r, 4).value) for r in range(7, 18) if m14.cell(r, 1).value}
    return P


def pre_horizon_volumes(retro=RETRO):
    """2024 supplier volumes attributed to US bound deliveries (S0 evaluation of the retrospective inputs); they anchor
    the first period ramp of the prospective horizon (internal review, 10 Dec 2026)."""
    import model_v9 as M
    s = M.evaluate_s0(M.load_inputs(retro))
    pre = {}
    for (j, i), q in s["years"][2024]["x"].items():
        pre[j] = pre.get(j, 0.0) + q
    return pre


def main(retro=RETRO, out=OUT):
    P = read()
    PRE = pre_horizon_volumes(retro)
    T = P["years"]
    # constant 2025 USD: deflate nominal prices so that prices and the real discount rate share a real basis (NAH, 9 Dec 2026)
    P["lme"] = {t: v / (1.0 + P["infl"]) ** (t - T[0]) for t, v in P["lme_nominal"].items()}
    R = openpyxl.load_workbook(retro, data_only=True)
    Sret = {r["Key"]: (r["Value"], r["Note"]) for r in _records(R["Settings"])}
    Yret = {int(r["Year"]): r for r in _records(R["Years"])}
    Cret = {r["Node"]: r for r in _records(R["Converters"])}
    Ctret = {(r["Node"], int(r["Year"])): r for r in _records(R["Converters_byYear"])}
    Sup = {r["Node"]: r for r in _records(R["Suppliers"])}
    Stret = {(r["Node"], int(r["Year"])): r for r in _records(R["Suppliers_byYear"])}
    Arcs = [(r["From"], r["To"], r["dist_km"]) for r in _records(R["Arcs"])]
    Mix = {(r["Converter"], int(r["Year"])): r for r in _records(R["FeedMix_byYear"])}
    Shr = [(r["Converter"], r["Supplier"], int(r["Year"]), r["share"]) for r in _records(R["S0_SupplierShares"])]
    Gw = [r for r in _records(R["Gamma_weights"]) if int(r["Year"]) == 2024]
    y24 = Yret[2024]
    D24 = float(y24["Demand_tNi"])

    def gam(iso, method):
        est, sc = P["wgi25"][iso]
        return 1.0 - sc / 100.0 if method == "score" else (2.5 - est) / 5.0

    def gam_c(country, method):
        return gam(P["iso_of"][country], method)

    def gam_agg(agg, method):
        ws_ = [(r["Member"], float(r["Weight (OtherSup: kt Ni; ROW: kg)"])) for r in Gw if r["Aggregate"] == agg]
        miss = [m for m, _ in ws_ if m not in P["iso_of"]]
        assert not miss, f"08 table C has no 2025 WGI for {miss}"
        return sum(wt * gam_c(m, method) for m, wt in ws_) / sum(wt for _, wt in ws_)

    country = {"Indonesia": "Indonesia", "Philippines_up": "Philippines", "AUSsup": "Australia", "CANsup": "Canada",
               "China": "China", "Japan": "Japan", "Philippines": "Philippines", "AUSconv": "Australia"}
    gd = str(P["run"].get("gamma_domestic"))

    def gamma(node, method):
        if node in ("OtherSup", "ROW"):
            return gam_agg(node, method)
        if node == "NAconv":
            return 0.0 if gd in ("0", "0.0") else gam_c("Canada", method)
        return gam_c(country[node], method)

    # ------------------------------------------------------------------ write
    wb = openpyxl.Workbook(); wb.remove(wb.active)
    HDR = Font(name="Arial", bold=True, color="FFFFFF"); HF = PatternFill("solid", fgColor="2C6E8F")

    def sheet(name, headers, rows):
        ws = wb.create_sheet(name)
        for c, h_ in enumerate(headers, 1):
            x = ws.cell(1, c, h_); x.font = HDR; x.fill = HF
        for r, row in enumerate(rows, 2):
            for c, v in enumerate(row, 1):
                ws.cell(r, c, v).font = Font(name="Arial", size=10)
        for c in range(1, len(headers) + 1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(c)].width = 16
        ws.freeze_panes = "A2"

    ws = wb.create_sheet("README")
    for r, l in enumerate([
        "v9 MODEL INPUTS: prospective horizon 2025 to 2030 (Scenarios S0F, S1F, S2). Built by build_prospective_v9.py (NAH, 9 Dec 2026).",
        "Data: filled_Case_Study_Data_Collection_v9.xlsx (sheets named in each Source column) and the 2024 values of v9_model_inputs.xlsx.",
        "Demand: three paths in Years (Demand_low, Demand_base, Demand_high); Demand_tNi = base. Costs in constant 2025 USD (nominal LME forecasts deflated, 19 table C), discounted to 2025 at the real rate (column disc).",
        "S0F: deliveries = share_S0F (2024 import shares) x demand of the path; feed = 2024 supplier shares. Evaluated, not optimised.",
        "Existing converters: cap_tNi = capture share x 2024 demonstrated capability; model_v9.load_inputs raises it to the business as usual delivery of the path where that is larger.",
        "S1F: admissible_S1F = existing nodes only. S2: AUSconv and NAconv admissible from t_on; CANsup supplies NAconv.",
        "Allied converter capacity (input side) = capture share x gross capacity (07 table B, from 12 table B) / yield.",
        "Allied recurring fixed cost = F_per_tcap x capture share x gross 2030 capacity (annualised capex + fixed O&M, 19 table C).",
        "NAconv gamma = 0 (US site, GeoPolRisk domestic convention; 19 table E gamma_domestic).",
        "Suppliers pre_tNi: 2024 attributed supplier volumes; the 2025 ramp limit is measured from them (internal review, 10 Dec 2026).",
        "S2D (domestic variant): S2 plus USconv fed by MOsup (Missouri cobalt nickel mine, US Strategic Metals; 12 table C), gamma 0.",
    ], 1):
        ws.cell(r, 1, l).font = Font(name="Arial", size=10, bold=(r == 1))
    ws.column_dimensions["A"].width = 140

    srows = []
    for k, (v, note) in Sret.items():
        if k == "years":
            v, note = ",".join(map(str, T)), "Prospective horizon"
        srows.append([k, v, "SETTING", note])
    srows.append(["demand_path", P["run"]["demand_path"], "SETTING", "default path"])
    srows.append(["allied_capture_sweep", P["run"]["allied_capture_sweep"], "SETTING", "investment curve"])
    srows.append(["china_kappa_cases", P["run"]["china_kappa_cases"], "SETTING", "disruption cases"])
    sheet("Settings", ["Key", "Value", "Status", "Note"], srows)

    rows = []
    for t in T:
        rows.append([t, P["lme"][t], P["price"][t] / P["lme"][t], y24["pay_MHP"], y24["pay_matte"], y24["pay_sulfate"],
                     P["dem"][t]["base"], P["dem"][t]["low"], P["dem"][t]["base"], P["dem"][t]["high"], y24["beta"],
                     y24["freight_USD_per_tkm"], y24["ship_EF_kg_per_tkm"], y24["grade_NiOH"], y24["h_share_per_yr"],
                     1.0 / (1.0 + P["r"]) ** (t - T[0]), "13 (demand; product price = recorded 2025 unit value, held; LME nominal deflated to 2025 USD at 19 C inflation_deflator, r); 2024 values held for the rest"])
    sheet("Years", ["Year", "LME_USD_per_tNi", "pay_NiOH", "pay_MHP", "pay_matte", "pay_sulfate", "Demand_tNi",
                    "Demand_low", "Demand_base", "Demand_high", "beta", "freight_USD_per_tkm", "ship_EF_kg_per_tkm",
                    "grade_NiOH", "h_share_per_yr", "disc", "Source"], rows)

    rows = []
    for i, c in Cret.items():
        rows.append([i, c["pass_through"], c["eta"], c["premium_x_LME"], c["grade_feed"], c["dist_to_USA_km"], c["conv_EF_kg_per_tNi"],
                     c["F_fixed_USD_yr"], c["mu"], P["init"][i], 1, 1, 1, 1, 0, "", "", "retro inputs (2024 network)"])
    for i in NEW_CONV:
        c = P["conv19"][i]
        cap_fin = P["cap_gross"][(i, T[-1])]
        f_per = P["unit_capex"] * (P["crf"] + P["om"])
        F = f_per * float(c[5]) * cap_fin
        rows.append([i, int(c[1]), float(c[2]), float(c[3]), float(c[4]), P["dist_y_new"][i], P["conv_ef"][i], F, 0.0,
                     P["init"][i], 0, 0, 1, 1, 1, P["t_on"][i], f_per, "19 B, 12 B, 07 B, 09 A, 05, 11 A"])
    mo = P["mo"]; f_per = P["unit_capex"] * (P["crf"] + P["om"])
    nac = P["conv19"]["NAconv"]
    rows.append([DOM_CONV, 0, float(nac[2]), float(nac[3]), float(nac[4]), float(mo["dist_to_USA"]), float(mo["conv_EF"]),
                 f_per * float(mo["capture_share"]) * float(mo["gross_capacity"]), 0.0, 0, 0, 0, 0, 1, 1, int(mo["start_year"]), f_per,
                 "12 table C (Missouri, US Strategic Metals); yield, premium, grade as NAconv"])
    sheet("Converters", ["Node", "pass_through", "eta", "premium_x_LME", "grade_feed", "dist_to_USA_km", "conv_EF_kg_per_tNi",
                         "F_fixed_USD_yr", "mu", "init_active", "admissible_S1", "admissible_S1F", "admissible_S2", "admissible_S2D", "prospective", "t_on",
                         "F_per_tcap", "Source"], rows)

    # S0F shares = 2024 observed delivery shares
    share24 = {i: float(Ctret[(i, 2024)]["y_obs_tNi"]) / D24 for i in Cret}
    rows = []
    for i in list(Cret) + NEW_CONV:
        cs = float(P["conv19"][i][5])
        eta = float(P["conv19"][i][2])
        for t in T:
            gross = P["cap_gross"][(i, t)]
            cap = cs * gross / eta
            rows.append([i, t, cap, 1.0, gamma(i, "score"), gamma(i, "estimate"), 0.0, share24.get(i, 0.0), gross, cs,
                         "07 table B x capture share (19 B) / eta; gamma WGI 2025 (08 C)"])
    mo = P["mo"]; eta_mo = float(P["conv19"]["NAconv"][2])
    for t in T:
        gross = float(mo["gross_capacity"]) if t >= int(mo["start_year"]) else 0.0
        rows.append([DOM_CONV, t, float(mo["capture_share"]) * gross / eta_mo, 1.0, float(mo["gamma"]), float(mo["gamma"]), 0.0, 0.0,
                     gross, float(mo["capture_share"]), "12 table C; domestic gamma = 0"])
    sheet("Converters_byYear", ["Node", "Year", "cap_tNi", "kappa", "gamma", "gamma_est", "y_obs_tNi", "share_S0F", "gross_cap_tNi",
                                "capture_share", "Source"], rows)

    rows = [[j, s["F_fixed_USD_yr"], P["init"][j], s["ramp_rate"], s["ramp_abs_tNi"], PRE.get(j, 0.0),
             "retro inputs; pre_tNi = 2024 attributed volume (S0), anchors the 2025 ramp"] for j, s in Sup.items()]
    # start-up ramp of the new Canadian relationship: final US attributable feed of NAconv / start-up years
    na_final = float(P["conv19"]["NAconv"][5]) * P["cap_gross"][("NAconv", T[-1])] / float(P["conv19"]["NAconv"][2])
    rows.append(["CANsup", P["F11"]["CANsup"], P["init"]["CANsup"], "", na_final / P["startup_years"],
                 0.0, f"11 A placeholder; start-up ramp = NAconv final feed / {P['startup_years']:g} years (19 table C)"])
    mo_feed = float(mo["capture_share"]) * float(mo["gross_capacity"]) / eta_mo
    rows.append([DOM_SUP, 0.0, 0, "", mo_feed / P["startup_years"], 0.0,
                 "Missouri mine (12 table C); fixed cost carried by USconv; start-up ramp as CANsup"])
    sheet("Suppliers", ["Node", "F_fixed_USD_yr", "init_active", "ramp_rate", "ramp_abs_tNi", "pre_tNi", "Source"], rows)
    rows = []
    for j in list(Sup) + ["CANsup"]:
        for t in T:
            Q = P["Q_can"] if j == "CANsup" else float(Stret[(j, 2024)]["Q_tNi"])
            rows.append([j, t, Q, 1.0, gamma(j, "score"), gamma(j, "estimate"), "2024 held (CANsup: 10, 2025 USGS)"])
    for t in T:
        rows.append([DOM_SUP, t, float(mo["gross_capacity"]), 1.0, float(mo["gamma"]), float(mo["gamma"]), "12 table C (mine plan Ni)"])
    sheet("Suppliers_byYear", ["Node", "Year", "Q_tNi", "delta", "gamma", "gamma_est", "Source"], rows)

    rows = [[a, b, dkm, "retro"] for a, b, dkm in Arcs] + [[a, b, P["dist_new"][(a, b)], "05 rows 28 to 29"] for a, b in NEW_ARCS] + [[DOM_SUP, DOM_CONV, float(P["mo"]["dist_mine_to_conv"]), "12 table C"]]
    sheet("Arcs", ["From", "To", "dist_km", "Source"], rows)
    rows = []
    for i in ("China", "Japan"):
        m = Mix[(i, 2024)]
        for t in T:
            rows.append([i, t, m["w_MHP"], m["w_matte"], m["w_sulfate"], "2024 held"])
    for i in NEW_CONV + [DOM_CONV]:
        for t in T:
            rows.append([i, t, 0.0, 1.0, 0.0, "matte feed (assumption)"])
    sheet("FeedMix_byYear", ["Converter", "Year", "w_MHP", "w_matte", "w_sulfate", "Source"], rows)
    rows = []
    for (i, j, y, s) in Shr:
        if y == 2024:
            for t in T:
                rows.append([i, j, t, s, "2024 held"])
    sheet("S0_SupplierShares", ["Converter", "Supplier", "Year", "share", "Source"], rows)

    wb.properties.creator = AUTHOR; wb.properties.lastModifiedBy = AUTHOR
    wb.save(out)
    print("saved", out)
    for t in T:
        print(f"  {t}: D low/base/high {P['dem'][t]['low']:,.0f} / {P['dem'][t]['base']:,.0f} / {P['dem'][t]['high']:,.0f}; "
              f"LME {P['lme'][t]:,.0f} (2025 USD; nominal {P['lme_nominal'][t]:,.0f}); AUSconv gross {P['cap_gross'][('AUSconv', t)]:,.0f}; NAconv gross {P['cap_gross'][('NAconv', t)]:,.0f}")
    print("  gamma 2025:", {n: round(gamma(n, 'score'), 3) for n in ["Indonesia", "Philippines_up", "AUSsup", "OtherSup", "CANsup", "China", "Japan", "Philippines", "ROW", "AUSconv", "NAconv"]})
    print("  S0F shares:", {i: round(s, 4) for i, s in share24.items()})


if __name__ == "__main__":
    main(RETRO_EXP, OUT_EXP)
    main()
