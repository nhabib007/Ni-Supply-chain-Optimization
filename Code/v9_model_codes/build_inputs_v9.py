"""
Coded by Nasib Al Habib (NAH); updated 22 December 2026
build_inputs_v9.py: builds v9_model_inputs.xlsx, the single input file for the
v9 multi period model (manuscript v9, Sections 3 and 4.4), retrospective horizon
2022 to 2024 (Scenarios S0 and S1).

Everything it needs comes from the data workbook
  filled_Case_Study_Data_Collection_v9.xlsx   (Case_study_relevant_things)
plus the companion MFA trade file named in that workbook (19_Model_Settings, table A),
nickel_trade_classification_2021_2024.xlsx, to which the corrections listed in
16_Data_RePull table C are applied on reading. No data values are typed in this script:
to change an input, edit the workbook and rerun.

Rule for unfinished cells: a filled value cell is used; while it is empty (NEED), the
placeholder column of the same table is used or, where the table has none,
19_Model_Settings table D.

Run from this folder:   python build_inputs_v9.py
"""
import os, json
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

HERE = os.path.dirname(os.path.abspath(__file__))
CSRT = os.path.abspath(os.path.join(HERE, "..", ".."))       # Case_study_relevant_things
DATA_WB = os.path.join(CSRT, "filled_Case_Study_Data_Collection_v9.xlsx")
OUT = os.path.join(HERE, "v9_model_inputs.xlsx")
OUT_EXP = os.path.join(HERE, "v9_model_inputs_exporter_weights.xlsx")      # sensitivity case
AUTHOR = "Nasib Al Habib"

YEARS = [2022, 2023, 2024]
# model structure (not data): node sets, arcs, and how trade partners and HS codes map onto them
SUP_MAP = {"Indonesia": "Indonesia", "Philippines": "Philippines_up", "Australia": "AUSsup"}  # else OtherSup
FORM = {"750110": "matte", "750120": "MHP", "283324": "sulfate"}
CONVERTERS = ["China", "Japan", "Philippines", "ROW"]
SUPPLIERS = ["Indonesia", "Philippines_up", "AUSsup", "OtherSup"]
ARCS = [("Indonesia", "China"), ("AUSsup", "China"), ("OtherSup", "China"),
        ("Indonesia", "Japan"), ("Philippines_up", "Japan"), ("AUSsup", "Japan"), ("OtherSup", "Japan")]


def _num(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def _find(ws, text, col=1, start=1):
    """Row whose cell in column col starts with text."""
    for r in range(start, ws.max_row + 1):
        v = ws.cell(r, col).value
        if isinstance(v, str) and v.strip().startswith(text):
            return r
    raise KeyError(f"{ws.title}: '{text}' not found in column {col}")


def _table(ws, title):
    """Rows of a titled table: list of lists, from the row after its header to the first empty row."""
    h = _find(ws, title) + 1
    rows, r = [], h + 1
    while r <= ws.max_row and ws.cell(r, 1).value not in (None, ""):
        rows.append([ws.cell(r, c).value for c in range(1, ws.max_column + 1)])
        r += 1
    return rows


def read_data_workbook():
    wb = openpyxl.load_workbook(DATA_WB, data_only=True)
    P = {}
    # ---- 19_Model_Settings: files, converter parameters, other parameters, fallbacks, run settings
    s19 = wb["19_Model_Settings"]
    files = {r[0]: r for r in _table(s19, "A. Files the model reads")}
    trade = [f for f in files if f.startswith("nickel_trade_classification")]
    assert len(trade) == 1, "19_Model_Settings table A must name exactly one trade file"
    P["trade_file"], P["trade_src"] = os.path.join(CSRT, trade[0]), files[trade[0]][2]
    conv = {r[0]: r for r in _table(s19, "B. Converter parameters")}
    assert set(conv) >= set(CONVERTERS), conv.keys()   # prospective nodes AUSconv / NAconv may also be listed
    P["pass_through"] = {i: int(conv[i][1]) for i in CONVERTERS}
    P["eta"] = {i: float(conv[i][2]) for i in CONVERTERS}
    P["premium"] = {i: float(conv[i][3]) for i in CONVERTERS}
    P["grade_feed"] = {i: float(conv[i][4]) for i in CONVERTERS if _num(conv[i][4])}
    P["capture_share"] = {i: float(conv[i][5]) for i in CONVERTERS}
    other = {r[0]: r[1] for r in _table(s19, "C. Other parameters")}
    P["lme_trade"], P["switch_mult_base"] = float(other["LME_trade_file"]), float(other["switch_mult_base"])
    fallback = {r[1]: r[2] for r in _table(s19, "D. Values the model uses")}
    P["settings"] = [(r[0], r[1] if r[1] is not None else "", r[8]) for r in _table(s19, "E. Run settings")]

    # ---- 01_Global_Retro: prices, payabilities, grade, freight, ship EF, beta (per year)
    g = wb["01_Global_Retro"]
    row = {g.cell(r, 1).value: r for r in range(7, g.max_row + 1)}
    yv = lambda key: {y: g.cell(row[key], c).value for y, c in zip(YEARS, (3, 4, 5))}
    P["lme"] = yv("G-01")
    P["pay"] = {y: {"NiOH": yv("G-02")[y], "MHP": yv("G-03")[y], "matte": yv("G-04")[y], "sulfate": yv("G-05")[y]} for y in YEARS}
    P["grade_NiOH"], P["beta"], P["ship_ef"] = yv("G-06"), yv("G-09"), yv("G-08")
    fr = yv("G-07")
    P["freight"] = {y: (fr[y] if _num(fr[y]) else float(fallback["01_Global_Retro G-07"])) for y in YEARS}
    P["freight_src"] = "01 G-07" if all(_num(fr[y]) for y in YEARS) else "19 table D (01 G-07 NEED)"
    P["ship_src"] = f'{g.cell(row["G-08"], 7).value}, {g.cell(row["G-08"], 8).value}'
    for k in ("lme", "grade_NiOH", "beta", "ship_ef"):
        assert all(_num(P[k][y]) for y in YEARS), f"01_Global_Retro: {k} missing"
    assert all(_num(v) for y in YEARS for v in P["pay"][y].values()), "01_Global_Retro: payability missing"

    # ---- 04 demand by partner, 05 distances, 07 demonstrated capability
    d = wb["04_Demand_Retro"]
    P["dem"] = []
    for r in range(7, 27):
        p, node = d.cell(r, 1).value, d.cell(r, 2).value
        if p:
            P["dem"].append((p, node, [float(d.cell(r, c).value or 0.0) for c in (9, 10, 11)]))   # net weight, kg (NAH, 22 Dec 2026)
    P["imp_value"] = {y: sum(float(d.cell(r, c).value or 0.0) for r in range(7, 27)) for y, c in zip(YEARS, (3, 4, 5))}   # k USD
    # exporter reported net weights to the USA (04, rows 63 to 65): sensitivity case, main(weights="exporter")
    P["exp_kg"] = {d.cell(r, 1).value: [float(d.cell(r, c).value) for c in (3, 4, 5)] for r in range(63, 66) if d.cell(r, 1).value}
    f = wb["05_Flows_and_Distances"]
    P["dist_x"], P["dist_y"] = {}, {}
    for r in range(7, 30):
        fr_, to, y, k = f.cell(r, 1).value, f.cell(r, 2).value, f.cell(r, 3).value, f.cell(r, 11).value
        if y == "2022" and k:
            P["dist_x"][(fr_, to)] = float(k)
    for r in range(34, 40):
        c, k = f.cell(r, 1).value, f.cell(r, 11).value
        if k:
            P["dist_y"][c] = float(k)
    cap = wb["07_Converter_Capacity"]
    P["demo"] = {}
    for r in range(7, 15):
        ex, node = cap.cell(r, 1).value, cap.cell(r, 2).value
        P["demo"][(ex, node)] = [float(cap.cell(r, c).value or 0.0) for c in (12, 13, 14)]    # net weight, kg

    # ---- 08 WGI estimate and score by ISO3 and year; names used in trade data
    w = wb["08_Risk_Inputs"]
    P["wgi"], P["iso_of"] = {}, {}
    for r in range(7, _find(w, "Reference only")):
        name, yr, est, sc, iso, alias = (w.cell(r, c).value for c in (1, 3, 4, 5, 16, 17))
        if not name or not iso:
            continue
        P["wgi"][(iso, int(yr))] = (float(est), float(sc))
        for a in [name] + [x.strip() for x in str(alias or "").split(";") if x.strip()]:
            P["iso_of"][a] = iso

    # ---- 09 conversion emission factors (table A; placeholder column while NEED) and GREET routes (table E1)
    e = wb["09_Emission_Factors"]
    P["conv_ef"] = {}
    for r in range(7, 13):
        node, ef, status, ph, src = (e.cell(r, c).value for c in (1, 3, 4, 5, 6))
        if node in CONVERTERS:
            P["conv_ef"][node] = (float(ef), status, src) if _num(ef) else (float(ph), "PLACEHOLDER", "sheet 09 placeholder")
    assert set(P["conv_ef"]) == set(CONVERTERS), P["conv_ef"]
    P["greet"] = {}
    for r in range(44, e.max_row + 1):
        if e.cell(r, 1).value in ("China", "Japan") and _num(e.cell(r, 2).value):
            P["greet"][e.cell(r, 1).value] = (float(e.cell(r, 2).value), float(e.cell(r, 3).value))

    # ---- 11 recurring fixed costs (value, else placeholder)
    c11 = wb["11_Costs"]
    P["F"], P["F_status"] = {}, {}
    for r in range(7, _find(c11, "B. ")):
        node, val, status, ph = (c11.cell(r, c).value for c in (1, 4, 5, 6))
        if node in CONVERTERS + SUPPLIERS:
            P["F"][node] = float(val) if _num(val) else float(ph)
            P["F_status"][node] = status if _num(val) else "PLACEHOLDER"
    assert set(P["F"]) == set(CONVERTERS + SUPPLIERS), P["F"]

    # ---- 14 starting network, holding cost, initial inventory, minimum utilization, change limit
    m = wb["14_MultiPeriod_Params"]
    P["init_active"] = {}
    for r in range(7, _find(m, "B. ")):
        node, v = m.cell(r, 1).value, m.cell(r, 3).value
        if node in CONVERTERS + SUPPLIERS:
            P["init_active"][node] = int(v)
    assert set(P["init_active"]) == set(CONVERTERS + SUPPLIERS), P["init_active"]
    val14 = lambda label: m.cell(_find(m, label), 2).value
    h, mu = val14("Inventory holding cost"), val14("Minimum utilization")
    P["h_share"] = float(h) if _num(h) else float(fallback["14_MultiPeriod_Params B24"])
    P["mu"] = float(mu) if _num(mu) else float(fallback["14_MultiPeriod_Params B26"])
    v0 = val14("Initial inventory")
    P["v0"] = float(v0) if _num(v0) else 0.0
    mt = val14("Maximum changes per year")
    P["m_t"] = int(mt) if _num(mt) else ""

    # ---- 16 table C: corrections to the trade file (k USD)
    r16 = wb["16_Data_RePull"]
    P["corrections"] = {(r[0], r[1], str(r[2]), int(r[3])): float(r[5]) for r in _table(r16, "C. Corrections the model applies")}
    return P


def read_trade(P):
    """Contained Ni (t) by importer, partner, form, year, recomputed from trade values (corrections applied)."""
    wb = openpyxl.load_workbook(P["trade_file"], data_only=True)
    out, used = {}, set()
    for y in YEARS:
        ws = wb[f"Battery_precursor_only_{y}"]
        for row in ws.iter_rows(min_row=2, values_only=True):
            imp, par, hs = row[0], row[1], str(row[2])
            if imp not in ("China", "Japan") or hs not in FORM or row[6] is None:
                continue
            key = (imp, par, hs, y)
            val = P["corrections"].get(key, row[6])
            used.add(key) if key in P["corrections"] else None
            tni = val * 1000.0 / (P["lme_trade"] * P["pay"][y][FORM[hs]])
            out[(imp, par, FORM[hs], y)] = tni
    missing = set(P["corrections"]) - used
    assert not missing, f"16_Data_RePull table C rows not found in the trade file: {missing}"
    return out


def main(weights="importer", out=OUT):
    """weights: "importer" = US recorded import weights (base case); "exporter" = the weights that China, Japan and the
    Philippines report for their exports to the USA, other partners as in the base case (sensitivity; NAH, 22 Dec 2026)."""
    P = read_data_workbook()
    if weights == "exporter":
        P["dem"] = [(p, node, P["exp_kg"].get(p, kg)) for p, node, kg in P["dem"]]
        for k, y in enumerate(YEARS):         # same recorded import value over the new tonnage
            t = sum(kg[k] for _, _, kg in P["dem"]) / 1000.0 * P["grade_NiOH"][y]
            P["pay"][y]["NiOH"] = P["imp_value"][y] * 1000.0 / t / P["lme"][y]
    trade = read_trade(P)
    lme, pay, dem, dist_x, dist_y, demo = P["lme"], P["pay"], P["dem"], P["dist_x"], P["dist_y"], P["demo"]
    conv_ef, greet, wgi, iso_of = P["conv_ef"], P["greet"], P["wgi"], P["iso_of"]

    # --- demand and observed deliveries (t Ni) ---
    D, yobs, row_vals = {}, {}, {}
    for t_i, y in enumerate(YEARS):
        tot = 0.0
        for p, node, vals in dem:
            v = vals[t_i]
            tni = v / 1000.0 * P["grade_NiOH"][y]          # t Ni = net weight x Ni grade (value / LME until 19 Dec 2026)
            yobs[(node, y)] = yobs.get((node, y), 0.0) + tni
            tot += tni
            if node == "ROW" and v > 0:
                row_vals.setdefault(y, {})[p] = v
        D[y] = tot

    # --- feedstock flows by arc and feed mix (t Ni) ---
    arcflow, mix = {}, {}
    oth_members = {}
    for (imp, par, form, y), tni in trade.items():
        sup = SUP_MAP.get(par, "OtherSup")
        arcflow[(sup, imp, y)] = arcflow.get((sup, imp, y), 0.0) + tni
        mix[(imp, form, y)] = mix.get((imp, form, y), 0.0) + tni
        if sup == "OtherSup":
            oth_members.setdefault(y, {})
            oth_members[y][par] = oth_members[y].get(par, 0.0) + tni
    for (j, i, y) in list(arcflow):
        assert (j, i) in ARCS, f"unexpected arc {j}->{i}"

    # --- check: table A conversion EF of China and Japan = GREET routes (table E1) x corrected 2022 to 2024 feed mix ---
    for i, (mhp_route, sulf_route) in greet.items():
        if conv_ef[i][1] != "FILLED":
            continue
        tot = sum(mix.get((i, f, y), 0.0) for f in ("MHP", "matte", "sulfate") for y in YEARS)
        w_s = sum(mix.get((i, "sulfate", y), 0.0) for y in YEARS) / tot
        expect = (1 - w_s) * mhp_route + w_s * sulf_route
        assert abs(conv_ef[i][0] / expect - 1) < 0.005, f"sheet 09 table A EF for {i} ({conv_ef[i][0]}) differs from table E1 x feed mix ({expect:.1f})"

    # --- gamma = 1 - WGI score / 100 (score based, Tusar's choice 12 Nov 2026) ---
    #     an estimate based alternative, (2.5 - estimate) / 5, is stored for sensitivity (Settings: gamma_method)
    def g(country, y, method="score"):
        est, sc = wgi[(iso_of[country], y)]
        return 1.0 - sc / 100.0 if method == "score" else (2.5 - est) / 5.0

    def g_weighted(weights, y, method="score"):
        miss = [c for c, w in weights.items() if w > 0 and (iso_of.get(c), y) not in wgi]
        assert not miss, f"08_Risk_Inputs has no WGI row for {miss} in {y} (add the country, or its trade name in column Q)"
        num = sum(w * g(c, y, method) for c, w in weights.items() if (iso_of.get(c), y) in wgi)
        den = sum(w for c, w in weights.items() if (iso_of.get(c), y) in wgi)
        return num / den

    gam_sup, gam_conv = {}, {}
    for meth in ("score", "estimate"):
        for y in YEARS:
            gam_sup[("Indonesia", y, meth)] = g("Indonesia", y, meth)
            gam_sup[("Philippines_up", y, meth)] = g("Philippines", y, meth)
            gam_sup[("AUSsup", y, meth)] = g("Australia", y, meth)
            gam_sup[("OtherSup", y, meth)] = g_weighted(oth_members[y], y, meth)
            gam_conv[("China", y, meth)] = g("China", y, meth)
            gam_conv[("Japan", y, meth)] = g("Japan", y, meth)
            gam_conv[("Philippines", y, meth)] = g("Philippines", y, meth)
            gam_conv[("ROW", y, meth)] = g_weighted(row_vals[y], y, meth)

    # --- converter capacity: capture share x demonstrated export capability ---
    demo_t = {}
    for (ex, node), vals in demo.items():
        for t_i, y in enumerate(YEARS):
            tni = vals[t_i] / 1000.0 * P["grade_NiOH"][y]
            demo_t[(node, y)] = demo_t.get((node, y), 0.0) + tni
    # demonstrated capability is OUTPUT (t Ni in product); eq. (8) caps INPUT, so divide by yield
    # a cap is never set below the delivery recorded in that year (binds for the Philippines in 2022; NAH, 22 Dec 2026)
    cap = {(i, y): max(P["capture_share"][i] * demo_t[(i, y)], yobs[(i, y)]) / P["eta"][i] for i in CONVERTERS for y in YEARS}
    for i in CONVERTERS:
        for y in YEARS:
            assert cap[(i, y)] * P["eta"][i] >= yobs[(i, y)] - 1e-6, f"observed {i} {y} exceeds capacity"

    # --- supplier capacity: observed total flow into the modelled converters ---
    Q = {(j, y): sum(arcflow.get((j, i, y), 0.0) for i in ("China", "Japan")) for j in SUPPLIERS for y in YEARS}

    # --- S0 supplier shares of each converter's feed ---
    share = {}
    for i in ("China", "Japan"):
        for y in YEARS:
            tot = sum(arcflow.get((j, i, y), 0.0) for j in SUPPLIERS)
            for j in SUPPLIERS:
                if (j, i) in ARCS:
                    share[(i, j, y)] = arcflow.get((j, i, y), 0.0) / tot

    # --- ramping: evidence rate x mean observed US-attributable supplier flow, never tighter than observed ---
    tot_flow = {(j, y): Q[(j, y)] for j in SUPPLIERS for y in YEARS}
    ramp_rate = {j: abs(tot_flow[(j, 2024)] - tot_flow[(j, 2022)]) / 2.0 / tot_flow[(j, 2022)] for j in SUPPLIERS}
    xobs = {}
    for y in YEARS:
        for i in ("China", "Japan"):
            feed = yobs[(i, y)] / P["eta"][i]
            for j in SUPPLIERS:
                if (j, i) in ARCS:
                    xobs[(j, y)] = xobs.get((j, y), 0.0) + feed * share[(i, j, y)]
    ramp_abs = {}
    for j in SUPPLIERS:
        xref = sum(xobs[(j, y)] for y in YEARS) / len(YEARS)
        obs_max = max(abs(xobs[(j, YEARS[k])] - xobs[(j, YEARS[k - 1])]) for k in range(1, len(YEARS)))
        ramp_abs[j] = max(ramp_rate[j] * xref, obs_max)

    # ======================================================================
    # write workbook
    # ======================================================================
    wb = openpyxl.Workbook(); wb.remove(wb.active)
    HDR = Font(name="Arial", bold=True, color="FFFFFF"); HF = PatternFill("solid", fgColor="2C6E8F")
    FILL = {"SOURCED": "C6EFCE", "DERIVED": "DDEBF7", "ASSUMPTION": "FFEB9C", "PLACEHOLDER": "F8CBAD", "SETTING": "E4DFEC"}

    def sheet(name, headers, rows, widths=None):
        ws = wb.create_sheet(name)
        for c, h in enumerate(headers, 1):
            x = ws.cell(1, c, h); x.font = HDR; x.fill = HF
        sc = headers.index("Status") + 1 if "Status" in headers else None
        for r, row in enumerate(rows, 2):
            for c, v in enumerate(row, 1):
                x = ws.cell(r, c, v); x.font = Font(name="Arial", size=10)
            if sc and row[sc - 1] in FILL:
                for c in range(1, len(row) + 1):
                    ws.cell(r, c).fill = PatternFill("solid", fgColor=FILL[row[sc - 1]])
        for c in range(1, len(headers) + 1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(c)].width = (widths[c - 1] if widths else 16)
        ws.freeze_panes = "A2"
        return ws

    ws = wb.create_sheet("README")
    lines = [
        "v9 MODEL INPUTS: retrospective horizon 2022 to 2024 (Scenarios S0 and S1)",
        "Generated by build_inputs_v9.py. Rerun it after the data collection workbook changes; or edit values here directly.",
        "",
        "Status colours: green SOURCED (cited value) | blue DERIVED (computed from sourced values) | yellow ASSUMPTION (modelling convention)",
        "                | orange PLACEHOLDER (no source yet; results that depend on it are illustrative) | purple SETTING (run option).",
        "",
        "Source of every value: filled_Case_Study_Data_Collection_v9.xlsx (sheet and table named in each Source note), plus the",
        "companion MFA trade file " + os.path.basename(P["trade_file"]) + " (" + str(P["trade_src"]) + ").",
        f"Corrections applied to the trade file on reading: {len(P['corrections'])} rows of data wb 16 table C (UN Comtrade, SRC-045):",
        "  China matte 2022 cells held 2023 values; Japan 2023 cells were copies of 2021. The trade file itself is unchanged.",
        "  Japan 2024 Korea/Finland sulphate contained Ni was shifted; all contained Ni is recomputed from trade values.",
        "Risk score gamma = 1 - WGI 2026 Political Stability score / 100 (governance only; refining shares not available).",
        "  OtherSup gamma: weighted by member feed flows; ROW gamma: weighted by member US import weights (same year).",
        "Converter capacity (input side, eq. 8) = capture share x demonstrated HS 282540 export capability (all destinations) of the year / yield, and never below the recorded delivery.",
        "Contained Ni of HS 282540 trade = UN Comtrade net weight x 0.633 (22 Dec 2026; it was value / LME before).",
        "Supplier capacity = observed total feed flow into China + Japan of the year (non-binding in practice).",
        "Values are stored at full precision (rounding broke the exact feasibility of the observed flows).",
    ]
    for r, l in enumerate(lines, 1):
        ws.cell(r, 1, l).font = Font(name="Arial", size=10, bold=(r == 1))
    ws.column_dimensions["A"].width = 130

    st = {k: v for k, v, _ in P["settings"]}
    assert str(st["years"]).replace(" ", "") == ",".join(map(str, YEARS)), "19 table E years must be 2022,2023,2024 for this build"
    srows = [[k, v, "SETTING", n] for k, v, n in P["settings"]]
    srows.insert(6, ["switch_mult_base", P["switch_mult_base"], "PLACEHOLDER",
                     "Entry/exit cost = multiplier x recurring fixed cost (data wb 19 table C; 11_Costs B not sourced)"])
    srows.append(["m_changes_per_year", P["m_t"], "SETTING", "Eq. (13): empty = off (data wb 14, B27)"])
    srows.append(["v0_initial_inventory", P["v0"], "SETTING", "Eq. (5) initial inventory, t Ni (data wb 14, B25)"])
    sheet("Settings", ["Key", "Value", "Status", "Note"], srows, [24, 14, 14, 70])

    rows = []
    for y in YEARS:
        rows.append([y, lme[y], pay[y]["NiOH"], pay[y]["MHP"], pay[y]["matte"], pay[y]["sulfate"], D[y], P["beta"][y],
                     P["freight"][y], P["ship_ef"][y], P["grade_NiOH"][y], P["h_share"],
                     "MIXED", "LME: data wb 01 G-01 (USGS MCS). D: US imports HS 282540, net weight x grade (data wb 04). pay_NiOH: recorded import value per t Ni / LME (01 G-02). Payabilities, grade, beta: data wb 01. "
                     f"Freight: {P['freight_src']}. Ship EF: data wb 01 G-08 ({P['ship_src']}). h: data wb 14 / 19 table D."])
    sheet("Years", ["Year", "LME_USD_per_tNi", "pay_NiOH", "pay_MHP", "pay_matte", "pay_sulfate", "Demand_tNi", "beta",
                    "freight_USD_per_tkm", "ship_EF_kg_per_tkm", "grade_NiOH", "h_share_per_yr", "Status", "Source"], rows)

    rows = []
    for i in CONVERTERS:
        rows.append([i, P["pass_through"][i], P["eta"][i], P["premium"][i], P["grade_feed"].get(i, ""), dist_y[i],
                     conv_ef[i][0], P["F"][i], P["mu"], P["init_active"][i], 1, 0, "",
                     "PLACEHOLDER", f"dist: data wb 05 (searoute, SRC-020). pass_through, eta, premium, grade_feed: data wb 19 table B. "
                     f"conv_EF: data wb 09 table A, {conv_ef[i][1]} ({conv_ef[i][2]}). F: data wb 11 table A, {P['F_status'][i]}. "
                     f"init_active: data wb 14 table A."])
    sheet("Converters", ["Node", "pass_through", "eta", "premium_x_LME", "grade_feed", "dist_to_USA_km", "conv_EF_kg_per_tNi",
                         "F_fixed_USD_yr", "mu", "init_active", "admissible_S1", "prospective", "t_on", "Status", "Source"], rows)

    rows = []
    for i in CONVERTERS:
        for y in YEARS:
            rows.append([i, y, cap[(i, y)], 1.0, gam_conv[(i, y, "score")], gam_conv[(i, y, "estimate")], yobs[(i, y)], demo_t[(i, y)],
                         "DERIVED", f"cap (input side) = {P['capture_share'][i]} x demonstrated capability (net weight x grade), not below y_obs, / eta (data wb 07, SRC-056; capture share: data wb 19 table B). gamma: WGI 2026 (SRC-040). y_obs: data wb 04."])
    sheet("Converters_byYear", ["Node", "Year", "cap_tNi", "kappa", "gamma", "gamma_est", "y_obs_tNi", "demonstrated_tNi", "Status", "Source"], rows)

    rows = [[j, P["F"][j], P["init_active"][j], ramp_rate[j], ramp_abs[j], "PLACEHOLDER",
             f"F: data wb 11 table A, {P['F_status'][j]}. ramp: evidence rate 2022 to 2024 (corrected MFA flows), never tighter than observed US-attributable change."]
            for j in SUPPLIERS]
    sheet("Suppliers", ["Node", "F_fixed_USD_yr", "init_active", "ramp_rate", "ramp_abs_tNi", "Status", "Source"], rows)

    rows = []
    for j in SUPPLIERS:
        for y in YEARS:
            rows.append([j, y, Q[(j, y)], 1.0, gam_sup[(j, y, "score")], gam_sup[(j, y, "estimate")], "DERIVED",
                         "Q: observed total feed into China+Japan (MFA, corrected). gamma: WGI 2026 (SRC-040)" + (", flow weighted" if j == "OtherSup" else "")])
    sheet("Suppliers_byYear", ["Node", "Year", "Q_tNi", "delta", "gamma", "gamma_est", "Status", "Source"], rows)

    rows = [[j, i, dist_x[(j, i)], "SOURCED", "searoute, data wb 05 (SRC-020)"] for (j, i) in ARCS]
    sheet("Arcs", ["From", "To", "dist_km", "Status", "Source"], rows)

    rows = []
    for i in ("China", "Japan"):
        for y in YEARS:
            tot = sum(mix.get((i, f, y), 0.0) for f in ("MHP", "matte", "sulfate"))
            rows.append([i, y] + [mix.get((i, f, y), 0.0) / tot for f in ("MHP", "matte", "sulfate")] +
                        [round(tot / 1000, 3), "DERIVED", "MFA trade rows, contained Ni recomputed from values; corrections applied"])
    sheet("FeedMix_byYear", ["Converter", "Year", "w_MHP", "w_matte", "w_sulfate", "total_feed_ktNi", "Status", "Source"], rows)

    rows = []
    for (i, j, y), s in sorted(share.items()):
        rows.append([i, j, y, s, round(arcflow.get((j, i, y), 0.0) / 1000, 3), "DERIVED", "MFA trade rows (corrected)"])
    sheet("S0_SupplierShares", ["Converter", "Supplier", "Year", "share", "flow_ktNi", "Status", "Source"], rows)

    rows = []
    for y in YEARS:
        for c, w in sorted(oth_members[y].items()):
            rows.append(["OtherSup", y, c, round(w / 1000, 4), round(g(c, y), 5) if (iso_of.get(c), y) in wgi else ""])
        for c, w in sorted(row_vals[y].items()):
            rows.append(["ROW", y, c, round(w, 3), round(g(c, y), 5) if (iso_of.get(c), y) in wgi else ""])
    sheet("Gamma_weights", ["Aggregate", "Year", "Member", "Weight (OtherSup: kt Ni; ROW: kg)", "member_gamma"], rows, [12, 8, 22, 34, 14])

    wb.properties.creator = AUTHOR; wb.properties.lastModifiedBy = AUTHOR
    wb.save(out)
    print("saved", out)
    for y in YEARS:
        print(f"  {y}: D = {D[y]:,.1f} t Ni | " + " ".join(f"{i} y_obs {yobs[(i, y)]:,.0f}/cap {cap[(i, y)]:,.0f}" for i in CONVERTERS))
    print("  feed totals (kt Ni):", {f"{i} {y}": round(sum(mix.get((i, f, y), 0) for f in ('MHP', 'matte', 'sulfate')) / 1000, 3)
                                     for i in ("China", "Japan") for y in YEARS})


if __name__ == "__main__":
    main("exporter", OUT_EXP)
    main()
