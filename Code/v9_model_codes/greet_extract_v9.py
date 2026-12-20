"""
Coded by Nasib Al Habib
greet_extract_v9.py: reads emission factors for the v9 case study from
R&D GREET2_2025_Rev1.xlsm (Argonne National Laboratory) and writes them into the data
workbook (filled_Case_Study_Data_Collection_v9.xlsx, sheet 09_Emission_Factors, table E),
so that all model data stay in one file. build_inputs_v9.py then reads them from there.

GREET values are grams per SHORT ton of product (2,000 lb) with GREET's own GWP100 setting
(AR6: CH4 29.8, N2O 273). They are converted here to kg CO2e per METRIC tonne of contained Ni.
Grid adjustments use GREET's own national grid factors (sheet Nickel, rows 31 and 47 to 49).

Run from this folder (writes table E; nothing else in the workbook is touched):
    python greet_extract_v9.py "<path to R&D GREET2_2025_Rev1.xlsm>"
"""
import sys, os
import openpyxl
from copy import copy

HERE = os.path.dirname(os.path.abspath(__file__))
DATA_WB = os.path.abspath(os.path.join(HERE, "..", "..", "filled_Case_Study_Data_Collection_v9.xlsx"))
SHEET = "09_Emission_Factors"
SRC = "SRC-046"
START = 44                      # first row of table E (below table D, which ends at row 42)
SHORT_TO_METRIC = 1.0 / 0.90718474


def greet_factors(path):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True, keep_vba=False)
    ni, td, g1 = wb["Nickel"], wb["GREET2_Factors_T_D"], wb["GREET1_Import_Export"]
    v = lambda ws, c: float(ws[c].value)
    gwp_ch4, gwp_n2o = v(g1, "B51"), v(g1, "B52")
    ni_oh, ni_so4 = v(ni, "D8"), v(ni, "K89")          # t Ni per t Ni(OH)2; t Ni per t NiSO4 (anhydrous)
    kg_per_t_ni = lambda g, frac: g / 1e3 / frac * SHORT_TO_METRIC
    grid = {}
    for col in "HIJKLMNOPQRSTU":
        grid[ni[f"{col}31"].value] = v(ni, f"{col}49") + gwp_ch4 * v(ni, f"{col}47") + gwp_n2o * v(ni, f"{col}48")
    us = v(g1, "B328") + v(g1, "C328")
    assert abs(v(ni, "E49") - v(ni, "P49")) < 1e-6, "GREET MHP refining is expected to use the China grid"
    mhp_ref, oh = kg_per_t_ni(v(ni, "J167"), ni_so4), kg_per_t_ni(v(ni, "O167"), ni_oh)
    e_mhp, e_oh = v(ni, "R114"), v(ni, "AB114")     # mmBtu electricity per short ton NiSO4 / Ni(OH)2
    conv = []
    for c in ("China", "Japan", "Philippines", "Finland"):
        oh_c = oh + kg_per_t_ni(e_oh * (grid[c] - us), ni_oh)
        mhp_c = mhp_ref + kg_per_t_ni(e_mhp * (grid[c] - grid["China"]), ni_so4)
        conv.append((c, mhp_c + oh_c, oh_c, grid[c] / 293.07107))
    miles = v(td, "J48")
    ship = (v(td, "J75") + gwp_ch4 * v(td, "J73") + gwp_n2o * v(td, "J74")) / miles / (0.90718474 * 1.609344) / 1000
    ref = [
        ("MHP refining to NiSO4, China grid (conversion step)", mhp_ref, "kg CO2e / t Ni", "Nickel!J167, K89"),
        ("NiSO4 to Ni(OH)2, GREET default U.S. grid (conversion step)", oh, "kg CO2e / t Ni", "Nickel!O167, D8"),
        ("MHP production, mining and HPAL, GREET PNG route (upstream)", kg_per_t_ni(v(ni, "H167") + v(ni, "I167"), ni_so4), "kg CO2e / t Ni", "Nickel!H167, I167"),
        ("NiSO4 from MHP, cradle to gate", kg_per_t_ni(v(ni, "AH167"), ni_so4), "kg CO2e / t Ni", "Nickel!AH167"),
        ("Class 1 Ni, sulfide ore, cradle to gate", v(ni, "Z167") / 1e3 * SHORT_TO_METRIC, "kg CO2e / t Ni", "Nickel!Z167"),
        ("Class 1 Ni, laterite ore via HPAL, cradle to gate (looks high; check before use)", v(ni, "V167") / 1e3 * SHORT_TO_METRIC, "kg CO2e / t Ni", "Nickel!V167"),
        ("Virgin Ni(OH)2, cradle to gate, GREET default mix", kg_per_t_ni(v(ni, "AN167"), ni_oh), "kg CO2e / t Ni", "Nickel!AN167"),
        ("Ocean tanker, well to wake, incl. back haul", ship, "kg CO2e / t-km", "GREET2_Factors_T_D!J48, J73:J75"),
        ("Electricity, U.S. mix (GREET)", us / 293.07107, "g CO2e / kWh", "GREET1_Import_Export!B328, C328"),
    ]
    return conv, ref


def write_table_e(conv, ref, data_wb=DATA_WB):
    wb = openpyxl.load_workbook(data_wb)
    ws = wb[SHEET]
    title_style, head_style, body_style = ws["A32"], ws["A33"], ws["B34"]
    for r in range(START, START + 40):
        for c in range(1, 11):
            cell = ws.cell(r, c)
            cell.value = None
            cell._style = copy(ws["A43"]._style)

    def put(r, vals, style):
        for c, val in enumerate(vals, start=1):
            cell = ws.cell(r, c, val)
            cell._style = copy(style._style)

    r = START
    put(r, ["E. GREET 2025 Rev1 values (Argonne). Written by Code/v9_model_codes/greet_extract_v9.py; do not edit by hand"] + [None] * 7, title_style)
    r += 1
    put(r, ["E1. Conversion step by route, on each country grid. Used for table A."] + [None] * 7, title_style)
    r += 1
    put(r, ["Grid", "MHP or matte to Ni(OH)2 (kg CO2e / t Ni)", "Sulfate to Ni(OH)2 (kg CO2e / t Ni)", "Grid (g CO2e / kWh)",
            "Status", "Source ID", "GREET cells", "Notes"], head_style)
    for c, mhp, oh, g in conv:
        r += 1
        put(r, [c, round(mhp, 1), round(oh, 1), round(g, 1), "FILLED", SRC, "Nickel!J167, O167, R114, AB114, rows 31 and 47 to 49",
                "MHP refining (GREET, China grid) plus NiSO4 to Ni(OH)2, electricity swapped to this grid. GREET has no matte leaching route: MHP refining is the proxy (IEEFA matte to product about 2,000, SRC-002)."], body_style)
    r += 2
    put(r, ["E2. Reference values (not used by the model at present)"] + [None] * 7, title_style)
    r += 1
    put(r, ["Item", "Value", "Unit", "Status", "Source ID", "GREET cells", "Notes", None], head_style)
    for item, val, unit, cells in ref:
        r += 1
        put(r, [item, round(val, 6) if val < 1 else round(val, 1), unit, "FILLED", SRC, cells,
                "Per metric tonne of contained Ni; GREET short ton values converted; GWP100 AR6." if "Ni" in unit else "", None], body_style)
    wb.save(data_wb)
    return r


if __name__ == "__main__":
    conv, ref = greet_factors(sys.argv[1])
    last = write_table_e(conv, ref, sys.argv[2] if len(sys.argv) > 2 else DATA_WB)
    for c, mhp, oh, g in conv:
        print(f"{c:<12} MHP or matte to Ni(OH)2 {mhp:8.1f}   sulfate to Ni(OH)2 {oh:8.1f}   grid {g:6.1f} g/kWh")
    for item, val, unit, cells in ref:
        print(f"{val:12.4f}  {unit:<15} {item}")
    print("table E written to rows", START, "to", last)
