"""
Coded by Nasib Al Habib (NAH), 10 December 2026
fill_data_10Dec2026.py: one off update of filled_Case_Study_Data_Collection_v9.xlsx after the internal
review of Manuscript v10 (Doc_files/Manuscript_v10_Review.pdf). Already run; do not run again.

  1. 12 table B: QPM TECH removed from the base case (feed is imported New Caledonian laterite, not
     Australian feed; pre FID). Westwin Phase 2 removed (not in the October 2026 Natchez announcement,
     which covers an 18,000 t/yr first phase with commissioning targeted for 2029).
  2. 07 table B: AUSconv and NAconv gross capacities recomputed from the base rows of 12 table B.
  3. 12 table C (new): domestic Missouri scenario, US Strategic Metals' Madison mine complex at
     Fredericktown (nickel sulfate from its own cobalt nickel ore), used by the S2D variant.
  4. 24_Verification_Flags: rows for the above.
"""
import os
from copy import copy
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
DATA_WB = os.path.abspath(os.path.join(HERE, "..", "..", "filled_Case_Study_Data_Collection_v9.xlsx"))
LB = 0.45359237


def main():
    wb = openpyxl.load_workbook(DATA_WB)
    p = wb["12_Prospective_Projects"]
    for r in range(20, 27):
        name = str(p.cell(r, 1).value or "")
        if name.startswith("QPM TECH"):
            p.cell(r, 8).value = "No (extension)"
            p.cell(r, 11).value = ("Removed from the base case (10 Dec 2026, internal review): TECH processes laterite ore imported from "
                                   "New Caledonia, so its feed is not Australian; pre FID. Its sulfate would also need a step to hydroxide.")
        if name.startswith("Westwin Elements Phase 2"):
            p.cell(r, 8).value = "No"
            p.cell(r, 11).value = ("Removed (10 Dec 2026): the October 2026 Natchez announcement covers an 18,000 t/yr first phase "
                                   "(Class 1 nickel by carbonyl refining) with commissioning targeted for 2029; no second phase announced.")
        if name.startswith("Westwin Elements Phase 1"):
            p.cell(r, 11).value = ("Natchez, Mississippi, announced 5 October 2026: 18,000 t/yr Class 1 nickel, commissioning targeted 2029, "
                                   "construction contingent on financing and permitting. Product serves alloys, aerospace and defense; "
                                   "conversion of metal to hydroxide included in the NAconv EF.")
    base = {}
    for r in range(20, 27):
        if p.cell(r, 8).value == "Yes":
            node, cap, y0 = p.cell(r, 2).value, float(p.cell(r, 5).value), int(p.cell(r, 7).value)
            for y in range(y0, 2031):
                base[(node, y)] = base.get((node, y), 0.0) + cap
    c7 = wb["07_Converter_Capacity"]
    for r in range(18, 72):
        node, y = c7.cell(r, 1).value, c7.cell(r, 2).value
        if node in ("AUSconv", "NAconv") and c7.cell(r, 3).value == "Prospective":
            c7.cell(r, 6).value = base.get((node, int(y)), 0)

    # 12 table C: domestic Missouri scenario
    r0 = 29
    p.cell(r0, 1, "C. Domestic scenario (S2D): Missouri cobalt nickel production feeding US hydroxide conversion")._style = copy(p["A18"]._style)
    head = ["Key", "Value", "Unit", "Status", "Source", "Notes"]
    for c, v in enumerate(head, 1):
        p.cell(r0 + 1, c, v)._style = copy(p.cell(19, c)._style)
    ni = round(6.0e6 * LB / 1000.0)          # 6 million lb -> t
    rows = [
        ("node", "USconv", "-", "FILLED", "-", "Domestic conversion node (Fredericktown, Missouri), fed by Missouri ore (supplier node MOsup)."),
        ("project", "US Strategic Metals, Madison mine complex", "-", "CONFIRM", "SRC-050",
         "Planned products include battery grade cobalt and nickel sulfate from mined ore, re-mined tailings, outside concentrates and battery waste."),
        ("gross_capacity", ni, "t Ni / yr", "CONFIRM", "SRC-050",
         "6 million lb/yr nickel from the redeveloped mine (company plan). Later company statements quote far larger Phase 1 figures that include outside feed; the mine based figure is used."),
        ("start_year", 2028, "year", "CONFIRM", "SRC-050", "Company statements: site opening by end 2027 or early 2028. Assumption."),
        ("capture_share", 0.25, "fraction", "DECISION", "-", "Share of domestic output available to US hydroxide buyers; swept 0.1, 0.25, 0.5, 1.0."),
        ("gamma", 0.0, "-", "FILLED", "[33, 34]", "Domestic supply carries no import risk (GeoPolRisk convention), for both mine and conversion."),
        ("conv_EF", 3080.0, "kg CO2e / t Ni", "CONFIRM", "SRC-046", "GREET route on the US grid, as NAconv."),
        ("dist_mine_to_conv", 10, "km", "FILLED", "-", "On site."),
        ("dist_to_USA", 800, "km", "CONFIRM", "-", "Fredericktown to southeastern US cathode plants, approximate."),
    ]
    for k, row in enumerate(rows):
        for c, v in enumerate(row, 1):
            p.cell(r0 + 2 + k, c, v)._style = copy(p.cell(20, c)._style)

    src = wb["22_Source_Log"]
    rs = next(r for r in range(7, src.max_row + 1) if src.cell(r, 1).value == "SRC-050")
    assert not src.cell(rs, 2).value, "SRC-050 already used"
    for c, v in enumerate(["SRC-050", "US Strategic Metals (2021 to 2026). Madison mine complex, Fredericktown, Missouri: company statements as reported by Industrial Info Resources and Engineering News; AIPG field trip guide (October 2025).",
                           "https://www.industrialinfo.com/news/article/us-cobalt-boom-finds-its-epicenter-in-idaho--315041", "Mine plan: 5 Mlb/yr Co, 6 Mlb/yr Ni, 22 Mlb/yr Cu",
                           "2026-12-10", "12", "company", "Claude", "Company plan figures; verify against a technical report when available."], 1):
        src.cell(rs, c, v)

    f = wb["24_Verification_Flags"]
    n = f.max_row + 1
    for k, row in enumerate([
        ("12_Prospective_Projects", "QPM TECH", "removed", "DECISION", "Feed is New Caledonian laterite (internal review, confirmed).", "Model as an extension with New Caledonian feed if wanted."),
        ("12_Prospective_Projects", "Westwin Phase 2", "removed", "VERIFY", "Not in the October 2026 announcement.", "Company disclosure of a second phase."),
        ("12_Prospective_Projects", "Westwin battery relevance", "Class 1 powder", "VERIFY", "Westwin markets aerospace, defense, alloys; battery offtake not documented.", "Offtake or sulfate circuit disclosure."),
        ("12_Prospective_Projects", "table C Missouri capacity", ni, "VERIFY", "Company plan, not a technical report.", "NI 43-101 / S-K 1300 report or USGS."),
        ("12_Prospective_Projects", "table C capture share", 0.25, "DECISION", "Share of domestic output for US hydroxide buyers.", "Swept 0.1 to 1.0.")]):
        for c, v in enumerate(list(row) + ["No"], 1):
            f.cell(n + k, c, v)
    wb.properties.creator = "Nasib Al Habib"; wb.properties.lastModifiedBy = "Nasib Al Habib"
    wb.save(DATA_WB)
    print("base allied capacity:", {k: v for k, v in sorted(base.items())}, "Missouri t Ni:", ni)


if __name__ == "__main__":
    main()
