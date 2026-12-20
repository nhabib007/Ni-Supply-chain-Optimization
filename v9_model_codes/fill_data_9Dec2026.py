"""
Coded by Nasib Al Habib
fill_data_9Dec2026.py: one off update of filled_Case_Study_Data_Collection_v9.xlsx for the
prospective horizon (2025 to 2030) and the remaining open cells, 9 December 2026.

Every value written here is either taken from a file already in the project (GREET 2025 via
sheet 09 table E, WGI 2026 raw file, company figures already logged in sheet 12) or is a stated
modelling assumption. Assumptions get status CONFIRM and are listed, with the reason and what
would strengthen them, in the new sheet 24_Verification_Flags.

Run once from this folder:   python fill_data_9Dec2026.py
"""
import os
from copy import copy
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
CSRT = os.path.abspath(os.path.join(HERE, "..", ".."))
DATA_WB = os.path.join(CSRT, "filled_Case_Study_Data_Collection_v9.xlsx")
WGI_RAW = os.path.join(CSRT, "WGI 2026 Governance Estimates and Scores (1996-2025).xlsx")
TODAY = "2026-12-09"
ASSUME = "Assumption (Nasib, 9 Dec 2026)"

# GREET 2025 Rev1 national grid factors (Nickel sheet rows 31, 47 to 49, read 9 Dec 2026), g CO2e/kWh,
# same construction as greet_extract_v9.py: CO2 + 29.8 CH4 + 273 N2O, per mmBtu / 293.07107
GREET_GRID_RAW = {"Australia": (204080.07966462593, 350.9809416805639, 4.714888543652654),
                  "Canada": (33172.22030664035, 65.68225212769082, 0.944602344877643),
                  "World (Others)": (150128.25346923852, 265.0116901295769, 3.628731211964246)}
GREET_US_GRID = 396.7          # sheet 09 table E2 (GREET1_Import_Export B328, C328)
NISO4_NI = 0.2233              # t Ni per t NiSO4.6H2O (as in sheet 09 table C)
CRF_7_20 = 0.07 / (1 - 1.07 ** -20)


def grid(c):
    co2, ch4, n2o = GREET_GRID_RAW[c]
    return (co2 + 29.8 * ch4 + 273 * n2o) / 293.07107


def style_like(ws, src, dst):
    for c in range(1, ws.max_column + 1):
        ws.cell(dst, c)._style = copy(ws.cell(src, c)._style)


def find(ws, text, col=1):
    for r in range(1, ws.max_row + 1):
        v = ws.cell(r, col).value
        if isinstance(v, str) and v.strip().startswith(text):
            return r
    raise KeyError(text)


def main():
    wb = openpyxl.load_workbook(DATA_WB)
    vals = openpyxl.load_workbook(DATA_WB, data_only=True)
    flags = []          # (sheet, cell or item, value, flag, why, what would strengthen it)

    # ------------------------------------------------------------------ 09 table A: remaining conversion EFs
    e, ev = wb["09_Emission_Factors"], vals["09_Emission_Factors"]
    pts = [(float(ev.cell(r, 4).value), float(ev.cell(r, 2).value)) for r in range(47, 51)]   # (grid, MHP/matte route)
    n = len(pts); mx = sum(p[0] for p in pts) / n; my = sum(p[1] for p in pts) / n
    b = sum((x - mx) * (y - my) for x, y in pts) / sum((x - mx) ** 2 for x, _ in pts); a = my - b * mx
    resid = max(abs(a + b * x - y) for x, y in pts)
    assert resid < 2.0, resid          # GREET route EF is linear in grid intensity (both steps electricity swapped)
    ef = {"Philippines": float(ev.cell(49, 2).value),
          "ROW": a + b * grid("World (Others)"),
          "AUSconv": a + b * grid("Australia"),
          "NAconv": a + b * GREET_US_GRID}
    notes = {
        "Philippines": "GREET 2025 (table E1), MHP or matte to Ni(OH)2 route on the Philippine grid; same process boundary as China and Japan. Verify what the Philippines ships under HS 282540 (probably MHP from Coral Bay / Taganito, in which case the conversion happens after export).",
        "ROW": f"GREET 2025 route (table E1 line: {a:.1f} + {b:.4f} x grid) on GREET's World (Others) grid, {grid('World (Others)'):.1f} g/kWh. Same boundary as China and Japan. Members are Netherlands, Belgium, Korea and others; a member weighted grid would be better.",
        "AUSconv": f"GREET 2025 route (table E1 line) on GREET's Australian grid, {grid('Australia'):.1f} g/kWh. Feed is sulfide matte or concentrate; route proxy as for Japan.",
        "NAconv": f"GREET 2025 route (table E1 line) on GREET's U.S. grid, {GREET_US_GRID} g/kWh (base site Natchez, Mississippi). On the Canadian grid ({grid('Canada'):.1f} g/kWh) it would be {a + b * grid('Canada'):.0f}.",
    }
    for r in range(7, 13):
        node = e.cell(r, 1).value
        if node in ef:
            e.cell(r, 3).value = round(ef[node], 1); e.cell(r, 4).value = "CONFIRM"; e.cell(r, 6).value = "SRC-046"
            e.cell(r, 8).value = notes[node]
            flags.append(("09_Emission_Factors", f"C{r} {node}", round(ef[node], 1), "VERIFY",
                          "Derived from GREET by grid substitution, not a plant specific value.",
                          "Plant or country specific Scope 1+2 data (operator sustainability reports)."))
    for r in range(16, 21):
        e.cell(r, 4).value = "NOT FOUND"
        e.cell(r, 8).value = "Not used: the model applies the conversion step boundary (decision 1, sheet 18). " + str(e.cell(r, 8).value or "")

    # ------------------------------------------------------------------ 13: horizon, demand paths, LME 2029 and 2030
    h = wb["13_Prospective_Horizon"]
    d4 = vals["04_Demand_Retro"]
    # demand 2022 to 2024 (t Ni) as built by build_inputs_v9.py: value / (LME x payability)
    import build_inputs_v9 as B
    P = B.read_data_workbook()
    D = {}
    for t_i, y in enumerate(B.YEARS):
        D[y] = sum(v[t_i] for _, _, v in P["dem"]) * 1000.0 / (P["lme"][y] * P["pay"][y]["NiOH"])
    h["B5"] = 2030; h["C5"] = "FILLED"; h["D5"] = "Decision (Nasib, 9 Dec 2026): horizon 2025 to 2030."
    h["B6"] = round(D[2024], 1); h["D6"] = "04_Demand_Retro 2024 / USGS LME 2024 (as in the model)."
    low = (D[2022] + D[2023] + D[2024]) / 3
    prev = {"low": D[2024], "base": D[2024], "high": D[2024]}
    for k, y in enumerate(range(2025, 2031)):
        r = 9 + k
        dem = {"low": low, "base": D[2024] * (1 + 0.5 * (y - 2024) / 6), "high": D[2024] * (1 + 1.0 * (y - 2024) / 6)}
        for col, key in (("B", "low"), ("C", "base"), ("D", "high")):
            h[f"{col}{r}"] = round(dem[key] / prev[key] - 1, 4)
        h[f"G{r}"], h[f"H{r}"], h[f"I{r}"] = round(dem["low"], 1), round(dem["base"], 1), round(dem["high"], 1)
        h[f"J{r}"], h[f"K{r}"] = round(1.5 * dem["base"], 1), round(2.0 * dem["base"], 1)
        h[f"E{r}"] = "CONFIRM"; h[f"F{r}"] = ASSUME
        h[f"L{r}"] = ("Stated demand paths: low = flat at the 2022 to 2024 mean; base = linear to 1.5 x 2024 by 2030; "
                      "high = linear to 2 x 2024 by 2030. Growth columns are the implied year on year changes." if k == 0 else None)
        prev = dem
    flags.append(("13_Prospective_Horizon", "B9:I14 demand paths", "low / base / high", "ASSUMPTION",
                  "No published projection of US battery grade Ni(OH)2 import demand exists; paths are stated scenarios.",
                  "IEA Global EV Outlook nickel demand for the US, or announced US pCAM / cathode plant capacity (decision 8)."))
    for r in (26, 27):
        h[f"B{r}"] = 17500; h[f"C{r}"] = "CONFIRM"; h[f"D{r}"] = "SRC-037"
        h[f"E{r}"] = "Held at the 2028 World Bank CMO forecast (forecasts stop at 2028). " + str(h[f"E{r}"].value or "")
    flags.append(("13_Prospective_Horizon", "B26:B27 LME 2029 and 2030", 17500, "ASSUMPTION",
                  "World Bank CMO forecasts stop at 2028; the 2028 value is held.",
                  "Australia Resources and Energy Quarterly long term forecast, or a consensus forecast."))
    flags.append(("13_Prospective_Horizon", "B22 LME 2025", 15000, "VERIFY",
                  "USGS MCS 2026 estimate; World Bank CMO gives 15,162 (actual).",
                  "Use the final 2025 annual average once USGS MCS 2027 is out."))

    # ------------------------------------------------------------------ 12 table B: allied capacity in the model
    p = wb["12_Prospective_Projects"]
    r0 = 18
    title = ["B. Allied conversion capacity used by the model (Scenario 2 base case). Contained Ni capacity before the capture share."]
    head = ["Project", "Model node", "Product", "Capacity as stated", "Contained Ni (t / yr)", "Basis", "Earliest operating year in model",
            "In base case?", "Status", "Source ID(s)", "Notes"]
    rows = [
        ["BHP Kwinana nickel sulphate plant (restart)", "AUSconv", "Ni sulfate", "100,000 t NiSO4 / yr", round(100000 * NISO4_NI),
         "x 0.2233 t Ni / t NiSO4.6H2O", 2028, "Yes", "CONFIRM", "SRC-021, SRC-022",
         "Restart assumed one year after BHP's review due by February 2027. Hexahydrate basis assumed."],
        ["QPM TECH Stage 1", "AUSconv", "Ni sulfate", "15,992 t NiSO4 / yr", round(15992 * NISO4_NI), "x 0.2233", 2029, "Yes", "CONFIRM",
         "SRC-027, SRC-028, SRC-029", "Pre FID; the 2026 target is stale. 2029 assumes FID in 2026 and a three year build."],
        ["Westwin Elements Phase 1", "NAconv", "Class 1 Ni", "18,000 t Ni / yr", 18000, "as stated", 2029, "Yes", "CONFIRM",
         "SRC-034, SRC-035, SRC-036", "Company target year. Metal to Ni(OH)2 needs a dissolution step: included in the NAconv conversion EF."],
        ["Westwin Elements Phase 2", "NAconv", "Class 1 Ni", "+16,000 t Ni / yr by 2030", 16000, "as stated", 2030, "Yes", "CONFIRM",
         "SRC-034, SRC-035, SRC-036", "Company target; treat as optimistic."],
        ["Ravensthorpe (restart)", "AUSconv", "MHP", "50,000 t Ni in MHP", 50000, "as stated", "", "No (high case)", "CONFIRM",
         "SRC-023, SRC-024, SRC-025", "Care and maintenance; MHP needs refining. Covered by the capture share sweep, not the base."],
        ["Murrin Murrin, Long Harbour, Copper Cliff", "AUSconv / NAconv", "Ni metal", "see rows 9, 12, 13", "", "", "", "No", "CONFIRM",
         "SRC-026, SRC-032, SRC-033", "Operating metal refineries with existing customers; not counted as battery conversion capacity."],
        ["Sherritt Fort Saskatchewan", "NAconv", "Ni metal", "38,200 t Ni + Co / yr", "", "", "", "No", "CONFIRM", "SRC-030, SRC-031",
         "Stopped June 2026 (no feed). A restart on allied feed is possible but undocumented."],
    ]
    p.cell(r0, 1, title[0])._style = copy(p["A1"]._style)
    for c, v in enumerate(head, 1):
        p.cell(r0 + 1, c, v)._style = copy(p.cell(6, c)._style)
    for k, row in enumerate(rows):
        for c, v in enumerate(row, 1):
            p.cell(r0 + 2 + k, c, v)._style = copy(p.cell(7, c)._style)
    flags.append(("12_Prospective_Projects", "table B (rows 20 to 26)", "AUSconv 22,330 (2028) and 25,901 (2029+); NAconv 18,000 (2029), 34,000 (2030)",
                  "ASSUMPTION", "Start years are company targets or inferred from status; project realisation is uncertain.",
                  "Recheck BHP's February 2027 decision, QPM FID, Westwin financing; the capture share sweep covers the range."))
    cap_gross = {}
    for row in rows:
        if row[7] == "Yes":
            for y in range(int(row[6]), 2031):
                cap_gross[(row[1], y)] = cap_gross.get((row[1], y), 0) + row[4]

    # ------------------------------------------------------------------ 07 table B: prospective capacities
    c7, c7v = wb["07_Converter_Capacity"], vals["07_Converter_Capacity"]
    demo24 = {}
    for r in range(7, 15):
        node = c7v.cell(r, 2).value
        demo24[node] = demo24.get(node, 0.0) + float(c7v.cell(r, 5).value or 0) * 1000.0 / (P["lme"][2024] * P["pay"][2024]["NiOH"])
    for r in range(18, 72):
        node, y, hz = c7.cell(r, 1).value, c7.cell(r, 2).value, c7.cell(r, 3).value
        if hz != "Prospective":
            continue
        y = int(y)
        if node in ("AUSconv", "NAconv"):
            c7.cell(r, 6).value = cap_gross.get((node, y), 0)
            c7.cell(r, 10).value = "Gross allied capacity of the base projects online in this year (12 table B); the model applies the allied capture share (19 table B)."
            c7.cell(r, 8).value = "12 table B"
        else:
            c7.cell(r, 6).value = round(demo24[node], 1)
            c7.cell(r, 10).value = "Held at the 2024 demonstrated capability (07 table A, 2024 value / 2024 LME); capture share applied by the model."
            c7.cell(r, 8).value = "SRC-010"
        c7.cell(r, 7).value = "CONFIRM"
    flags.append(("07_Converter_Capacity", "F21:F71 existing nodes 2025 to 2030", "2024 demonstrated, held", "ASSUMPTION",
                  "No forward capacity by country; 2024 export capability is held flat.",
                  "Company capacity plans (Sumitomo Metal Mining, Umicore); INSG data."))

    # ------------------------------------------------------------------ 05: domestic routes
    f5 = wb["05_Flows_and_Distances"]
    f5["I28"], f5["J28"], f5["K28"], f5["L28"], f5["M28"] = "Kalgoorlie, WA", "Kwinana, WA", 650, "CONFIRM", "-"
    f5["N28"] = "Rail (Kalgoorlie to Kwinana, about 650 km), priced at the sea freight rate and ship EF in the model (understates rail cost and emissions slightly)."
    f5["I29"], f5["J29"], f5["K29"], f5["L29"], f5["M29"] = "Sudbury, ON", "Natchez, MS", 2300, "CONFIRM", "-"
    f5["N29"] = "Rail, approximate route length Sudbury to Natchez (Westwin commercial site). Priced at the sea freight rate in the model."
    f5["I39"], f5["J39"], f5["K39"], f5["L39"], f5["M39"] = "Natchez, MS", "US cathode plants (TN / KY)", 800, "CONFIRM", "-"
    f5["N39"] = "Rail or truck to US cathode / pCAM plants (about 800 km). Approximate."
    flags.append(("05_Flows_and_Distances", "K28, K29, K39 domestic routes", "650 / 2,300 / 800 km", "VERIFY",
                  "Approximate rail distances; priced at sea rates in the model.", "Rail distance calculator; a rail freight rate and EF if a reviewer asks."))

    # ------------------------------------------------------------------ 08 table C: WGI 2025 (prospective)
    w = wb["08_Risk_Inputs"]
    raw = {}
    for row in openpyxl.load_workbook(WGI_RAW, read_only=True)["pv"].iter_rows(min_row=2, values_only=True):
        if row[5] == 2025:
            raw[row[2]] = (row[8], row[12], row[7])
    names = {}
    for r in range(7, find(w, "Reference only")):
        if w.cell(r, 16).value:
            names[w.cell(r, 16).value] = (w.cell(r, 1).value, w.cell(r, 2).value, w.cell(r, 17).value)
    names["USA"] = ("United States", "NAconv (site)", "United States; USA")
    start = w.max_row + 3
    w.cell(start, 1, "C. WGI 2026 edition, year 2025: used for every year of the prospective horizon (held 2025 to 2030)")._style = copy(w["A78"]._style)
    for c in range(1, 18):
        w.cell(start + 1, c, w.cell(6, c).value)._style = copy(w.cell(6, c)._style)
    for k, iso in enumerate(sorted(names)):
        r = start + 2 + k
        style_like(w, 7, r)
        nm, node, alias = names[iso]
        est, sc, ns = raw[iso]
        for c in range(1, 18):
            w.cell(r, c).value = None
        w.cell(r, 1, nm); w.cell(r, 2, node); w.cell(r, 3, 2025); w.cell(r, 4, est); w.cell(r, 5, sc); w.cell(r, 6, "FILLED")
        w.cell(r, 14, "SRC-040"); w.cell(r, 15, f"WGI 2026 edition, {ns} source(s). Held constant 2026 to 2030 (assumption)."); w.cell(r, 16, iso); w.cell(r, 17, alias)
    flags.append(("08_Risk_Inputs", f"table C (rows {start + 2} on)", "WGI 2025 held to 2030", "ASSUMPTION",
                  "Governance scores are held at their latest value over the prospective horizon.", "None available; standard practice. Mention in limitations."))
    flags.append(("08_Risk_Inputs", "USA row, table C", "score 60.3", "DECISION",
                  "The US scores below China on Political Stability (60.3 vs 66.0). The model treats US domestic conversion (NAconv) as gamma = 0, following the GeoPolRisk convention that domestic supply carries no import risk; Canada (gamma 0.20) is the sensitivity.",
                  "Confirm with Kwame / Haitao; state in Section 5.2."))
    flags.append(("08_Risk_Inputs", "column G refining shares", "NOT FOUND", "STRONGER REF",
                  "Risk score uses governance only; concentration half of GeoPolRisk not available.", "IEA Critical Minerals data annex (refining by country)."))

    # ------------------------------------------------------------------ 11: fixed and switching costs
    c11 = wb["11_Costs"]
    unit_capex = 502e6 / 18000
    for r in range(7, 18):
        node = c11.cell(r, 1).value
        if node in ("AUSconv", "NAconv"):
            capfin = cap_gross[(node, 2030)]
            F = 0.10 * capfin * unit_capex * (CRF_7_20 + 0.03)
            c11.cell(r, 4).value = round(F, -3); c11.cell(r, 5).value = "CONFIRM"; c11.cell(r, 7).value = "SRC-034"
            c11.cell(r, 9).value = (f"= capture share 0.10 x 2030 capacity {capfin:,} t Ni x unit capex {unit_capex:,.0f} USD per t/yr "
                                    f"(Westwin US$502 M for 18 kt) x (CRF 7%, 20 yr = {CRF_7_20:.4f} + fixed O&M 3% of capex). Recomputed by the model in the capture share sweep.")
        else:
            c11.cell(r, 5).value = "NOT FOUND"
            c11.cell(r, 9).value = "No public source; the placeholder in column F is used (stated assumption). Results that depend on it are reported as illustrative and swept."
    for r in range(21, 32):
        c11.cell(r, 5).value = "NOT FOUND"
        c11.cell(r, 9).value = "No public source. The model sets entry and exit cost = switching multiplier x recurring fixed cost (19 table C) and sweeps the multiplier 0, 1, 3, 10."
    flags.append(("11_Costs", "D16:D17 allied fixed cost", "AUSconv / NAconv annualised", "ASSUMPTION",
                  "Westwin unit capex applied to both nodes (BHP Kwinana is an existing plant, so its restart is probably cheaper); 3% O&M assumed.",
                  "Restart cost for Kwinana; NREL / DOE refinery cost benchmarks."))
    flags.append(("11_Costs", "D7:D15, table B", "placeholders 0.5 to 1.0 M USD / yr", "ASSUMPTION",
                  "Relationship and qualification costs are not published.", "Cathode qualification cost studies (Argonne); reported as sensitivity."))

    # ------------------------------------------------------------------ 14: starting network and parameters
    m = wb["14_MultiPeriod_Params"]
    m["D16"] = 0; m["E16"] = "FILLED"; m["F16"] = "Decision (9 Dec 2026): AUSconv is a prospective restart node only (sheet 18, decision 5)."
    m["C16"] = 0
    m["B22"] = None; m["D22"] = "NOT FOUND"; m["G22"] = "No public US offtake contract for HS 282540. Eq. (21) inactive."
    m["D23"] = "NOT FOUND"; m["G23"] = "As above."
    m["B24"] = 0.20; m["D24"] = "CONFIRM"; m["E24"] = ASSUME; m["G24"] = "Industry convention 15 to 25% per year of product value; 0.20 used, sensitivity 0.10 to 0.30."
    m["D25"] = "FILLED"
    m["B26"] = 0; m["D26"] = "FILLED"; m["E26"] = "Decision"; m["G26"] = "0 = off in the base runs."
    m["D27"] = "FILLED"; m["G27"] = "Off in the base runs (empty)."
    flags.append(("14_MultiPeriod_Params", "B24 holding cost", 0.20, "STRONGER REF", "Convention without a citation.",
                  "Cite an inventory management text (e.g. Silver, Pyke and Thomas) for 15 to 25 percent per year."))

    # ------------------------------------------------------------------ 01: freight and beta
    g = wb["01_Global_Retro"]
    g["G13"] = "NOT FOUND"; g["J13"] = "No free source in USD / t-km. Model uses 0.02 (19 table D), swept 0.01 to 0.04; freight is about 3% of f1."
    g["G15"] = "FILLED"; g["J15"] = "Decision: 0.95 in every year (both horizons)."
    for r in (8, 9, 10, 11):
        flags.append(("01_Global_Retro", f"C{r}:E{r} {g.cell(r, 2).value}", g.cell(r, 3).value, "STRONGER REF",
                      "Convention from the companion MFA (SRC-011); every tonnage depends on it.",
                      "Fastmarkets / SMM payable indices (paywalled) or company offtake disclosures; at least cite a range."))
    flags.append(("01_Global_Retro", "G-07 freight", 0.02, "ASSUMPTION", "No free source.", "UNCTAD Review of Maritime Transport freight cost shares."))

    # ------------------------------------------------------------------ 19: new converters, allied settings, prospective run settings
    s = wb["19_Model_Settings"]
    rb = find(s, "B. Converter parameters") + 1
    last = rb
    while s.cell(last + 1, 1).value not in (None, ""):
        last += 1
    s.insert_rows(last + 1, 2)
    for k, (node, note) in enumerate((("AUSconv", "Prospective allied converter (Australia). Capture share = share of allied output available to the US; base 0.10, swept 0 to 0.5."),
                                       ("NAconv", "Prospective allied converter (North America, base site Natchez MS). Capture share as AUSconv.")), 1):
        r = last + k
        style_like(s, last, r)
        for c, v in enumerate([node, 0, 0.98, 1, 0.70, 0.10, "CONFIRM", ASSUME, note], 1):
            s.cell(r, c).value = v
    flags.append(("19_Model_Settings", "AUSconv / NAconv capture share", 0.10, "DECISION",
                  "Share of allied output that serves US Ni(OH)2 demand; drives the S2 results, so it is swept 0 to 0.5 (investment curve).", "None (policy lever)."))
    flags.append(("19_Model_Settings", "AUSconv / NAconv yield, premium, feed grade", "0.98 / 1.0 / 0.70", "ASSUMPTION",
                  "Same yield and price convention as Japan; matte feed grade.", "Operator data; an allied cost premium could be added as sensitivity."))
    rc = find(s, "C. Other parameters") + 2
    while s.cell(rc, 1).value not in (None, ""):
        rc += 1
    s.insert_rows(rc, 4)
    extra = [("allied_unit_capex", round(unit_capex, 1), "USD per t Ni / yr capacity", "CONFIRM", "SRC-034", "Westwin Phase 1: US$502 M for 18,000 t / yr."),
             ("allied_fixed_om_share", 0.03, "fraction of capex per yr", "CONFIRM", "-", ASSUME),
             ("allied_crf", round(CRF_7_20, 6), "capital recovery factor", "FILLED", "SRC-038", "7% real (OMB A-94), 20 years."),
             ("discount_rate", 0.07, "real, per yr", "FILLED", "SRC-038", "13_Prospective_Horizon B31; f1 on the prospective horizon is discounted to 2025.")]
    for k, row in enumerate(extra):
        style_like(s, rc - 1, rc + k)
        for c, v in enumerate(row[:5], 1):
            s.cell(rc + k, c).value = v
        s.cell(rc + k, 9).value = row[5]
    re_ = find(s, "E. Run settings") + 2
    while s.cell(re_, 1).value not in (None, ""):
        re_ += 1
    runs = [("years_prospective", "2025,2026,2027,2028,2029,2030", "Prospective horizon (decision 7)"),
            ("demand_path", "base", "low / base / high (13 table A)"),
            ("allied_capture_sweep", "0,0.025,0.05,0.1,0.2,0.3,0.5", "Investment curve, Scenario 2"),
            ("china_kappa_cases", "0.75,0.5,0", "C25, C50, C100 (15_Disruptions); one year = 2027, or full horizon"),
            ("gamma_domestic", 0, "NAconv conversion in the US: gamma = 0 (GeoPolRisk domestic convention). Set 'CAN' to use Canada's score.")]
    for k, (key, v, note) in enumerate(runs):
        style_like(s, re_ - 1, re_ + k)
        s.cell(re_ + k, 1).value = key; s.cell(re_ + k, 2).value = v; s.cell(re_ + k, 9).value = note

    # ------------------------------------------------------------------ 18: record decisions
    q = wb["18_Decisions_for_Nasib"]
    res = {1: "Conversion step boundary (a), with GREET 2025 route factors for every converter.",
           2: "Governance only: gamma = 1 - WGI score / 100 (refining shares not available); estimate based form as sensitivity.",
           3: "Placeholders used and stated; recurring fixed costs are small next to procurement and are swept.",
           4: "Swept 0, 1, 3, 10 x fixed cost; value of flexibility reported as an output.",
           5: "Prospective restart only (initial state 0 at end 2024).",
           6: "Keep aggregate ROW.",
           7: "2030.",
           8: "Stated low / base / high paths (13 table A); literature growth paths left as future work.",
           9: "7% real (OMB A-94 base case)."}
    for r in range(7, 16):
        k = q.cell(r, 1).value
        if k in res:
            q.cell(r, 5).value = "FILLED"
            q.cell(r, 6).value = f"Resolved 9 Dec 2026: {res[k]}" + (f" ({q.cell(r, 6).value})" if q.cell(r, 6).value else "")

    # ------------------------------------------------------------------ other open items worth flagging
    flags += [
        ("09_Emission_Factors", "B34:B42 grid intensities", "aggregator values", "STRONGER REF", "Not used by the model (GREET grids are).", "Ember yearly data, if quoted in the text."),
        ("12_Prospective_Projects", "H13 Copper Cliff 65 kt", 65000, "VERIFY", "Read from a machine summary of Vale's technical report.", "Vale technical report, table of plant capacities."),
        ("05_Flows_and_Distances", "F17, F20, F23, F26 (Japan 2023)", "RE-PULL", "VERIFY",
         "Status cells still say RE-PULL although the model uses the Comtrade 2023 replacement (16 table C).", "Set to FILLED after a final look."),
        ("17_Validation", "independent tonnage anchors", "NOT FOUND", "STRONGER REF", "Comtrade API refused HS 282540 export queries.",
         "Manual Comtrade web download of HS 282540 exports to the US by China and Japan."),
        ("References", "[8], [39], [41], Helbig et al. 2016 pages", "-", "VERIFY", "Flagged in the manuscript.", "EndNote check before submission."),
    ]

    # ------------------------------------------------------------------ 24_Verification_Flags
    if "24_Verification_Flags" in wb.sheetnames:
        del wb["24_Verification_Flags"]
    fs = wb.create_sheet("24_Verification_Flags")
    fs["A1"] = "Values that need verification, a stronger reference, or a decision (9 December 2026)"
    fs["A1"]._style = copy(wb["README"]["A1"]._style)
    fs["A2"] = ("VERIFY = value in use, check it against the primary source. STRONGER REF = value in use, find a citable source. "
                "ASSUMPTION = stated modelling assumption, cite as such in the paper. DECISION = modelling choice for Nasib to confirm.")
    hd = ["Sheet", "Cell / item", "Value in use", "Flag", "Why", "What would strengthen it", "Done?"]
    for c, v in enumerate(hd, 1):
        fs.cell(4, c, v)._style = copy(wb["02_Progress"].cell(5, 1)._style)
    for k, row in enumerate(flags):
        for c, v in enumerate(list(row) + ["No"], 1):
            fs.cell(5 + k, c, v if not isinstance(v, float) else round(v, 4))
    for col, wdt in zip("ABCDEFG", (24, 34, 22, 14, 70, 60, 8)):
        fs.column_dimensions[col].width = wdt
    fs.freeze_panes = "A5"

    wb.properties.creator = "Nasib Al Habib"; wb.properties.lastModifiedBy = "Nasib Al Habib"
    wb.save(DATA_WB)
    print(f"saved {DATA_WB}; {len(flags)} flags")
    for k, v in ef.items():
        print(f"  conv EF {k}: {v:.1f}")
    print("  allied gross capacity:", {k: v for k, v in sorted(cap_gross.items())})


if __name__ == "__main__":
    main()
