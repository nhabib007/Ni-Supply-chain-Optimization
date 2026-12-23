"""
Coded by Nasib Al Habib (NAH), 22 December 2026
fill_data_22Dec2026.py: one off update of filled_Case_Study_Data_Collection_v9.xlsx (tonnage correction).
Already run; kept as a record. Do not run again.

Why: until 19 December 2026 the contained nickel of HS 282540 trade was computed as value / (LME x payability 1.0).
UN Comtrade reports net weights for this heading, and the value based tonnage exceeds the nickel that the recorded
weight can hold in all three years. Contained nickel is now net weight x nickel grade of Ni(OH)2 (0.633).

What changes
  04  net weights by partner (kg), demand in t Ni from weight, recorded 2025 imports, product price
  07  net weights of exports (kg), demonstrated capability from weight; 2025 to 2030 rows follow the 2024 value
  01  G-02 is now the observed price of the product relative to LME, not an assumed payability of 1.0
  13  demand paths start from the recorded 2025 imports; product price column added
  04  rows 60 on: weights that the exporters report for the same trade, and monthly US imports from China in 2023
  17, 20, 22, 24  validation check, grade range, sources, verification flags
Also: sheet names in formulas are quoted (names that start with a digit need it) and formula results are stored.
"""
import os
import re
import copy
import shutil
import subprocess
import tempfile
import zipfile
import openpyxl
from openpyxl.styles import Font
from xml.sax.saxutils import escape

HERE = os.path.dirname(os.path.abspath(__file__))
CSRT = os.path.abspath(os.path.join(HERE, "..", ".."))
WB = os.path.join(CSRT, "filled_Case_Study_Data_Collection_v9.xlsx")

# net weight, kg, UN Comtrade, HS 282540, reporter USA, imports (SRC-056)
IMP = {"China": (2197351, 2549162, 1072596), "Philippines": (397138, 234003, 98800), "Japan": (301246, 158746, 83517),
       "Netherlands": (49515, 108731, 137844), "Other Asia, nes": (46273, 27141, 68875), "Belgium": (154000, 0, 20000),
       "Korea, Rep.": (71437, 0, 1900), "Finland": (3900, 0, 68501), "Czech Republic": (0, 40349, 17930),
       "France": (32000, 0, 0), "Germany": (18000, 19159, 0), "Hong Kong, China": (0, 0, 19966), "Canada": (11268, 1847, 608),
       "South Africa": (4160, 0, 0), "Australia": (0, 0, 10968), "Norway": (0, 2, 1756), "Turkey": (0, 0, 2487),
       "Russian Federation": (0, 0, 100), "Switzerland": (0, 0, 2), "India": (0, 0, 50)}
WORLD = (3286288, 3139140, 1605900)
IMP25 = [("China", 43969.033, 1786080), ("Japan", 3482.105, 213799), ("Philippines", 3334.177, 199000)]
WORLD25 = (55909.409, 2640078)
# net weight, kg, exports to world by reporter
EXP = {"China": (55136524, 60893776, 42957488), "Japan": (1932650, 1278377, 1915692), "Philippines": (664412, 725779, 538661),
       "Australia": (78935530, 84339270, 1134330), "Canada": (51985, 27926, 13475), "Netherlands": (477826, 419477, 1679587),
       "Belgium": (1628286, 552301, 346514), "Korea, Rep.": (499948, 460718, 290898)}
G, DR, CC = "'01_Global_Retro'", "'04_Demand_Retro'", "'07_Converter_Capacity'"


def style(dst, src):
    dst.font, dst.fill, dst.border = copy.copy(src.font), copy.copy(src.fill), copy.copy(src.border)
    dst.alignment, dst.number_format = copy.copy(src.alignment), src.number_format


def put(ws, ref, v, like=None, fmt=None):
    c = ws[ref]
    if like:
        style(c, ws[like])
    c.value = v
    if fmt:
        c.number_format = fmt
    return c


def update(wb):
    # ------------------------------------------------------------------ 04 demand
    ws = wb["04_Demand_Retro"]
    ws["A2"] = "What this sheet is for: recorded US imports of HS 282540 (value and net weight) that define demand and the observed import shares."
    for col, y in zip("IJK", (2022, 2023, 2024)):
        put(ws, f"{col}6", f"{y} net weight (kg)", "C6")
        ws.column_dimensions[col].width = 16
    put(ws, "L6", "Weight source", "C6"); put(ws, "M6", "Weight notes", "C6")
    ws.column_dimensions["L"].width = 14; ws.column_dimensions["M"].width = 60
    for r in range(7, 27):
        for col, kg in zip("IJK", IMP[ws.cell(r, 1).value]):
            put(ws, f"{col}{r}", kg, "C7", "#,##0")
        put(ws, f"L{r}", "SRC-056", "G7")
    for k, col in enumerate("IJK"):
        assert abs(sum(v[k] for v in IMP.values()) - WORLD[k]) <= 60, (col, sum(v[k] for v in IMP.values()), WORLD[k])
        put(ws, f"{col}27", f"=SUM({col}7:{col}26)", "C27", "#,##0")
    put(ws, "M10", "2023: supplementary quantity (kg); the net weight field is an estimate for this partner and year.", "H10")
    put(ws, "M27", "Reported world totals: 3,286,288; 3,139,140; 1,605,900 kg.", "H10")
    ws["A29"] = "Demand by model node and year (formulas: net weight x nickel grade of Ni(OH)2, 01 G-06; corrected 22 December 2026)"
    ws["E30"] = "Share of year (by weight)"
    put(ws, "F30", "Unit value (USD / kg)", "E30")
    gcol = {2022: "C", 2023: "D", 2024: "E"}; wcol = {2022: "I", 2023: "J", 2024: "K"}
    for r in range(31, 43):
        y = int(ws.cell(r, 2).value)
        ws[f"D{r}"] = f"=SUMIF($B$7:$B$26,$A{r},{wcol[y]}$7:{wcol[y]}$26)*{G}!${gcol[y]}$12/1000"
        ws[f"E{r}"] = f"=D{r}/D${43 + y - 2021 + 1}"
        put(ws, f"F{r}", f"=C{r}*1000/(D{r}*1000/{G}!${gcol[y]}$12)", f"D{r}", "0.00")
    put(ws, "C44", "Value (k USD)", "C30"); put(ws, "D44", "Demand (t Ni)", "C30")
    put(ws, "E44", "Product price (USD / t Ni)", "C30"); put(ws, "F44", "Unit value (USD / kg)", "C30")
    put(ws, "G44", "Former value based t Ni", "C30")
    for r, y in ((45, 2022), (46, 2023), (47, 2024)):
        ws[f"D{r}"] = f"={wcol[y]}27*{G}!${gcol[y]}$12/1000"
        put(ws, f"E{r}", f"=C{r}*1000/D{r}", f"D{r}", "#,##0")
        put(ws, f"F{r}", f"=C{r}*1000/{wcol[y]}27", f"D{r}", "0.00")
        put(ws, f"G{r}", f"=C{r}*1000/{G}!${gcol[y]}$7", f"D{r}", "#,##0.0")
    ws["A49"] = ("Tonnage correction, 22 December 2026: value / LME (column G) gave 2,679.4, 2,716.7 and 2,231.5 t Ni, more than the recorded weight can "
                 "hold even as pure NiO (78.6 percent Ni). The recorded unit value of the heading is far above the LME value of its nickel, so value "
                 "is not a measure of tonnage here.")
    put(ws, "A51", "Recorded 2025 imports (start of the demand paths in sheet 13)", "A29")
    for c, h in zip("ABCDEFGH", ("Partner", "Model node", "Value (k USD)", "Net weight (kg)", "Demand (t Ni)", "Share of year (by weight)", "Source ID", "Notes")):
        put(ws, f"{c}52", h, "A30")
    rows = [(n, n, v, w) for n, v, w in IMP25] + [("All other partners", "ROW", "=C57-SUM(C53:C55)", "=D57-SUM(D53:D55)"),
                                                 ("TOTAL", "", WORLD25[0], WORLD25[1])]
    for r, (a, b, v, w) in enumerate(rows, 53):
        put(ws, f"A{r}", a, "A7"); put(ws, f"B{r}", b, "A7")
        put(ws, f"C{r}", v, "C7", "#,##0.0"); put(ws, f"D{r}", w, "C7", "#,##0")
        put(ws, f"E{r}", f"=D{r}*{G}!$E$12/1000", "D31", "#,##0.0"); put(ws, f"F{r}", f"=D{r}/D$57", "E31"); put(ws, f"G{r}", "SRC-056", "G7")
    put(ws, "A58", "Product price, 2025 (USD / t Ni)", "A7"); put(ws, "E58", "=C57*1000/E57", "D31", "#,##0")
    put(ws, "H58", "Held in constant 2025 USD to 2030 (sheet 13, column C of the price table).", "H10")

    # ------------------------------------------------------------------ 07 demonstrated capability
    ws = wb["07_Converter_Capacity"]
    ws["A5"] = "A. Demonstrated capability: total HS 282540 exports of each country (all destinations), t Ni = net weight (columns L to N) x 0.633"
    for col, y in zip("LMN", (2022, 2023, 2024)):
        put(ws, f"{col}6", f"{y} net weight (kg)", "C6"); ws.column_dimensions[col].width = 16
    put(ws, "O6", "Weight source", "C6")
    for r in range(7, 15):
        for col, kg in zip("LMN", EXP[ws.cell(r, 1).value]):
            put(ws, f"{col}{r}", kg, "C7", "#,##0")
        put(ws, f"O{r}", "SRC-056", "J7")
        for tc, kc, gc in zip("FGH", "LMN", "CDE"):
            ws[f"{tc}{r}"] = f"={kc}{r}*{G}!${gc}$12/1000"
    ws["K7"] = "34.9, 38.5 and 27.2 kt Ni: more than an order of magnitude above US demand, so 'effectively uncapped' is defensible."
    ws["K8"] = "Model uses 50% capture of this surplus."
    ws["K9"] = "2022 weight is a Comtrade estimate (gross weight 708,595 kg). US imports from the Philippines in 2022 (251 t Ni) exceed 50% of it; the cap is then the observed delivery."
    ws["K10"] = "Unit values of 5.3 (2022) and 3.7 USD/kg (2023) point to MHP, not finished hydroxide, so t Ni at 0.633 is overstated. Not used by the model."
    ws["K11"] = "Genuinely small: 33 t falling to 9 t."
    ws["K12"] = "Rising. 2023 is the supplementary quantity (kg)."
    src = {"China": "=$H$7", "Japan": "=$H$8", "Philippines": "=$H$9", "ROW": "=SUM($H$12:$H$14)"}
    for r in range(18, 72):
        if ws.cell(r, 3).value == "Prospective" and ws.cell(r, 1).value in src:
            ws.cell(r, 6).value = src[ws.cell(r, 1).value]
            ws.cell(r, 10).value = "Held at the 2024 demonstrated capability (07 table A, net weight x 0.633); capture share applied by the model."

    # ------------------------------------------------------------------ 01 price of the finished product
    ws = wb["01_Global_Retro"]
    ws["B8"] = "Price of finished product relative to LME"
    for c, r in zip("CDE", (45, 46, 47)):
        ws[f"{c}8"] = f"={DR}!E{r}/{c}7"; ws[f"{c}8"].number_format = "0.000"; ws[f"{c}8"].font = Font(name="Arial", size=10, color="FF000000")
    ws["G8"], ws["H8"], ws["I8"] = "FILLED", "SRC-010, SRC-056", "04_Demand_Retro rows 45 to 47"
    ws["J8"] = ("Recorded US import value per t of contained Ni / LME, so product spending equals the recorded import value. Before 22 December 2026 "
                "this was an assumed payability of 1.0 that also converted value to tonnage.")
    ws["J12"] = "Ni / Ni(OH)2 molar mass ratio. Now converts net weight to contained Ni (04, 07). Upper bound for the heading: NiO, 0.786 (sheet 20)."

    # ------------------------------------------------------------------ 13 demand paths and product price
    ws = wb["13_Prospective_Horizon"]
    ws["A6"], ws["B6"], ws["D6"] = "Base year demand, 2025 (t Ni)", f"={DR}!E57", "Recorded 2025 US imports, net weight x 0.633 (04_Demand_Retro row 57, SRC-056)."
    ws["B6"].number_format = "#,##0.0"
    put(ws, "A7", "Demand in 2030 relative to 2025", "A6")
    for c, v in zip("BCD", (1.0, 1.5, 2.0)):
        put(ws, f"{c}7", v, "B6", "0.0")
    put(ws, "E7", "CONFIRM", "E9"); put(ws, "F7", "Assumption (Nasib): linear paths from the recorded 2025 level", "F9")
    for r in range(9, 15):
        for dc, mc in zip("GHI", "BCD"):
            ws[f"{dc}{r}"] = f"=$B$6*(1+(${mc}$7-1)*($A{r}-2025)/5)"
            prev = f"{DR}!$D$47" if r == 9 else f"{dc}{r - 1}"
            ws[f"{mc}{r}"] = f"={dc}{r}/{prev}-1"
            ws[f"{mc}{r}"].font = Font(name="Arial", size=10, color="FF000000")
        ws[f"J{r}"], ws[f"K{r}"] = f"=1.5*H{r}", f"=2*H{r}"
        ws[f"F{r}"] = "SRC-056 (2025); assumption after" if r == 9 else "Assumption (Nasib, 22 Dec 2026)"
    put(ws, "F21", "Product price (USD / t Ni, constant 2025 USD)", "B21"); put(ws, "G21", "Notes on the product price", "B21")
    for r in range(22, 28):
        put(ws, f"F{r}", f"={DR}!$E$58", "G9", "#,##0")
    put(ws, "G22", "Recorded 2025 unit value, held. The unit value stayed between 18.6 and 23.4 USD/kg from 2022 to 2025 while LME fell 42 percent, so it is not tied to the LME path.", "E22")

    # ------------------------------------------------------------------ 17, 19, 20
    ws = wb["17_Validation"]
    r = 20
    ws[f"B{r}"], ws[f"D{r}"], ws[f"E{r}"], ws[f"F{r}"] = 3286.288, "2022", "FILLED", "SRC-056"
    ws[f"A{r}"] = "US reported net weight of HS 282540 imports from the world"
    ws[f"H{r}"] = "UN Comtrade reports net weight for the US imports: 3,286.3 (2022), 3,139.1 (2023), 1,605.9 t (2024). Basis of 04 since 22 December 2026."
    put(ws, "A24", "C. Physical check: nickel share of the recorded weight implied by each tonnage", "A17")
    for c, h in zip("ABCDEFG", ("Year", "Net weight (t)", "Value based t Ni (former)", "Implied Ni share", "Weight based t Ni (in use)", "Implied Ni share", "Reading")):
        put(ws, f"{c}25", h, "A18")
    for r, dr, wc in ((26, 45, "I"), (27, 46, "J"), (28, 47, "K")):
        put(ws, f"A{r}", 2022 + r - 26, "A7"); put(ws, f"B{r}", f"={DR}!{wc}27/1000", "E7", "#,##0.0")
        put(ws, f"C{r}", f"={DR}!G{dr}", "E7", "#,##0.0"); put(ws, f"D{r}", f"=C{r}/B{r}", "F7", "0.0%")
        put(ws, f"E{r}", f"={DR}!D{dr}", "E7", "#,##0.0"); put(ws, f"F{r}", f"=E{r}/B{r}", "F7", "0.0%")
        put(ws, f"G{r}", "Former tonnage impossible: above pure NiO (78.6%)", "H7")
    ws = wb["19_Model_Settings"]
    ws["D13"] = "Price premium (x product price)"
    ws = wb["20_Sensitivity_Ranges"]
    r = ws.max_row + 1
    for c, v in zip("ABCDEFGHI", ("Ni grade of HS 282540 product", 0.633, 0.633, 0.786, "t Ni / t product", "All tonnages of the heading", "FILLED", "SRC-056",
                                  "Low and base: Ni(OH)2; high: NiO. Tested in sensitivity_v9.py and run_prospective_v9.py.")):
        put(ws, f"{c}{r}", v, f"{c}{r - 1}")

    # ------------------------------------------------------------------ 22 sources, 24 flags
    ws = wb["22_Source_Log"]
    src = {"SRC-056": ("United Nations (2026). UN Comtrade Database: annual trade in HS 282540, value and net weight; reporter USA (imports 2022 to 2025) and exports to world of China, Japan, Philippines, Netherlands, Belgium, Korea, Australia, Canada (2022 to 2024).",
                       "https://comtradeplus.un.org/", "Public preview API, one period per query; netWgt, altQty for Netherlands 2023", "2026-12-22", "04, 07, 13, 17", "official", "NAH",
                       "Net weights are reported, not estimated, except: Netherlands to USA 2023 and Netherlands exports 2023 (supplementary quantity in kg used), Philippines exports 2022 (Comtrade estimate)."),
           "SRC-057": ("U.S. Customs and Border Protection (2021). Ruling NY N321599: tariff classification of nickel cobalt manganese hydroxide.",
                       "https://rulings.cbp.gov/ruling/N321599", "Holding", "2026-12-22", "24", "official", "NAH", "Mixed NCM hydroxide goes to 2825.90.9000, outside HS 282540."),
           "SRC-058": ("U.S. Customs and Border Protection (2009). Ruling HQ H026743: tariff classification of a nickel cobalt hydroxide precursor.",
                       "https://rulings.cbp.gov/ruling/H026743", "Holding", "2026-12-22", "24", "official", "NAH", "Mixed Ni Co hydroxide classified in heading 2853, outside HS 282540.")}
    for r in range(7, ws.max_row + 1):
        if ws.cell(r, 1).value in src and not ws.cell(r, 2).value:
            for c, v in enumerate(src[ws.cell(r, 1).value], 2):
                ws.cell(r, c).value = v; style(ws.cell(r, c), ws.cell(53, c))
    ws = wb["24_Verification_Flags"]
    for r in range(5, ws.max_row + 1):
        a, b = ws.cell(r, 1).value, str(ws.cell(r, 2).value)
        if a == "01_Global_Retro" and "finished Ni(OH)2" in b:
            ws.cell(r, 3).value = "1.288 / 1.367 / 2.195"
            ws.cell(r, 8).value = "Replaced on 22 December 2026: tonnage now comes from recorded net weight, and this row is the observed price relative to LME (04, 01 G-02)."
        if a == "13_Prospective_Horizon" and "demand paths" in b:
            ws.cell(r, 8).value = "Updated 22 December 2026: paths start at the recorded 2025 imports (1,671 t Ni) and reach 1.0, 1.5 and 2.0 times that level in 2030."
        if a == "17_Validation":
            ws.cell(r, 8).value = "Resolved 22 December 2026: UN Comtrade net weights obtained for US imports and for partner exports (SRC-056)."
    new = [("04_Demand_Retro", "I7:K27 net weight x 0.633", "2,080.2 / 1,987.1 / 1,016.5 t Ni", "ASSUMPTION", "The heading covers nickel oxides and hydroxides; the grade of each shipment is not reported.", "Ten digit US statistics by product, or importer data.", "Yes", "Base 0.633 (Ni(OH)2); 0.786 (NiO) tested as an upper bound."),
           ("04_Demand_Retro", "HS 282540 as proxy for battery grade product", "whole heading", "VERIFY", "Mixed Ni Co Mn hydroxide precursors are classified outside the heading (SRC-057, SRC-058), and grade is not distinguished within it.", "US ten digit data for 2825.90 and 2853; interviews with importers.", "Open", "Disclosed as a limitation in Sections 5.1 and 7.5."),
           ("04_Demand_Retro", "price differences by origin", "2024: China 27.7, Japan 16.5 USD/kg", "ASSUMPTION", "One product price per year is used for all origins, although recorded unit values differ by origin.", "Specification level price data.", "Yes", "Disclosed in Section 5.2; does not affect exposure."),
           ("07_Converter_Capacity", "Philippines cap where 0.5 x exports is below the delivery", "2022: 251 t Ni; high path 2029 and 2030", "ASSUMPTION", "The cap of an existing node is never set below what it is recorded, or under business as usual assumed, to deliver.", "None needed.", "Yes", "Applied by build_inputs_v9.py and model_v9.py; the base and low paths are not affected.")]
    r0 = ws.max_row
    for k, row in enumerate(new, 1):
        for c, v in enumerate(row, 1):
            ws.cell(r0 + k, c).value = v; style(ws.cell(r0 + k, c), ws.cell(r0, c))
    # notes that begin with "=" are text, not formulas
    for ref in ("I16", "I17"):
        c = wb["11_Costs"][ref]
        if isinstance(c.value, str) and c.value.startswith("="):
            c.value = "Formula: " + c.value[1:].strip()


# net weight, kg, and value, USD, UN Comtrade, HS 282540, exports to the USA by reporter, 2022 to 2024 (China also 2025) (SRC-059)
XUS = {"China": ((1372501, 1157413, 1344657, 1789123), (51629029, 46900722, 35664820, 43214274)),
       "Japan": ((255690, 136154, 77940), (5803937.4, 3215293.0, 1344387.7)),
       "Philippines": ((168258, 144846.5, 127324.17), (3756310, 3304440, 2285790))}
# US imports from China by month of 2023: net weight (kg), value (USD) (SRC-056)
MON = [(371892, 3000649), (291625, 5130555), (306022, 7039320), (213279, 9134986), (102571, 4939657), (144474, 4860600),
       (198122, 2702680), (240840, 2100100), (436602, 3516820), (141738, 1141900), (68000, 2172280), (34000, 1028680)]


def update_exporter(wb):
    """Second part: cross check of the US weights against the exporters' own records."""
    ws = wb["04_Demand_Retro"]
    put(ws, "A60", "Cross check: net weight of the same trade as reported by the exporter (kg). Read by build_inputs_v9.py for the sensitivity case 'Exporter reported weights'", "A29")
    for c, h in zip("ABCDEFGHIJKLM", ("Exporter", "Model node", "2022 (kg)", "2023 (kg)", "2024 (kg)", "2025 (kg)", "Source ID", "Notes", "US weight / exporter weight 2022", "2023", "2024",
                                      "2025", "Exporter value 2022; 2023; 2024 (k USD)")):
        put(ws, f"{c}62", h, "A30")
    for r, (n, ur) in enumerate((("China", 7), ("Japan", 9), ("Philippines", 8)), 63):
        kg, usd = XUS[n]
        put(ws, f"A{r}", n, "A7"); put(ws, f"B{r}", n, "A7"); put(ws, f"G{r}", "SRC-059", "G7")
        for c, v in zip("CDEF", kg):
            put(ws, f"{c}{r}", v, "C7", "#,##0")
        for c, uc, xc in zip("IJK", "IJK", "CDE"):
            put(ws, f"{c}{r}", f"={uc}{ur}/{xc}{r}", "D31", "0.00")
        put(ws, f"M{r}", "; ".join(f"{v / 1000:,.1f}" for v in usd[:3]), "A7")
    put(ws, "L63", "=D53/F63", "D31", "0.00")
    put(ws, "H63", "Values agree within 1.2 percent in 2022 and 2023, weights do not; 2025 weights agree within 0.2 percent.", "H10")
    put(ws, "A67", "US imports from China by month, 2023", "A29")
    for c, h in zip("ABCDEH", ("Month", "Net weight (kg)", "Value (USD)", "Unit value (USD / kg)", "Below LME value of its Ni", "Notes")):
        put(ws, f"{c}68", h, "A30")
    for k, (kg, usd) in enumerate(MON, 1):
        r = 68 + k
        put(ws, f"A{r}", k, "A7"); put(ws, f"B{r}", kg, "C7", "#,##0"); put(ws, f"C{r}", usd, "C7", "#,##0")
        put(ws, f"D{r}", f"=C{r}/B{r}", "D31", "0.00"); put(ws, f"E{r}", f'=IF(D{r}<{G}!$D$7*{G}!$D$12/1000,"yes","")', "A7")
    put(ws, "H69", "Test in column E: unit value below the 2023 LME price x 0.633 (13.6 USD/kg). January and August to October hold 47 percent of the year's weight at 8.1 to 8.7 USD/kg: overstated weight or material with less nickel.", "H10")
    ws = wb["22_Source_Log"]
    for r in range(7, ws.max_row + 1):
        if ws.cell(r, 1).value == "SRC-059" and not ws.cell(r, 2).value:
            for c, v in enumerate(("United Nations (2026). UN Comtrade Database: annual exports of HS 282540 to the USA, value and net weight, reporters China (2022 to 2025), Japan and Philippines (2022 to 2024).",
                                   "https://comtradeplus.un.org/", "Public preview API, one period per query; all weights reported, none estimated", "2026-12-22", "04", "official", "NAH",
                                   "Mirror of the US import records in SRC-056."), 2):
                ws.cell(r, c).value = v; style(ws.cell(r, c), ws.cell(53, c))
    ws = wb["24_Verification_Flags"]
    r0 = ws.max_row
    for c, v in enumerate(("04_Demand_Retro", "US against exporter weights, 2022 to 2024", "China: 1.60, 2.20 and 0.80 times", "VERIFY",
                           "US customs and the exporters report the same value but different weights in 2022 and 2023; 2025 agrees.", "Shipment level or ten digit US Census data.", "Open",
                           "Base case keeps the US records; exporter weights are a sensitivity case (Sections 5.1, 6.4, 6.5, 7.5)."), 1):
        ws.cell(r0 + 1, c).value = v; style(ws.cell(r0 + 1, c), ws.cell(r0, c))


def quote_names(wb):
    names = [n for n in wb.sheetnames if n[0].isdigit()]
    pat = re.compile(r"(?<!['\w])(" + "|".join(map(re.escape, names)) + r")!")
    for ws in wb:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("="):
                    c.value = pat.sub(r"'\1'!", c.value)


def store_results(path):
    """Write the value of every formula next to it (openpyxl leaves it empty), computed by LibreOffice."""
    tmp = tempfile.mkdtemp()
    subprocess.run(["soffice", "--headless", "--convert-to", "xlsx", "--outdir", tmp, path], check=True, capture_output=True)
    val = openpyxl.load_workbook(os.path.join(tmp, os.path.basename(path)), data_only=True)
    names = openpyxl.load_workbook(path, read_only=True).sheetnames
    out = path + ".tmp"
    with zipfile.ZipFile(path) as zi, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zo:
        for it in zi.infolist():
            data = zi.read(it.filename)
            m = re.fullmatch(r"xl/worksheets/sheet(\d+)\.xml", it.filename)
            if m:
                ws = val[names[int(m.group(1)) - 1]]

                def fix(g):
                    v = ws[g.group(1)].value
                    attrs = re.sub(r'\s+t="[^"]*"', "", g.group(2))
                    if v is None:
                        v = ""
                    if isinstance(v, (int, float)) and not isinstance(v, bool):
                        return f'<c r="{g.group(1)}"{attrs}><f>{g.group(3)}</f><v>{v!r}</v></c>'
                    return f'<c r="{g.group(1)}"{attrs} t="str"><f>{g.group(3)}</f><v>{escape(str(v))}</v></c>'
                data = re.sub(r'<c r="([A-Z]+\d+)"([^>]*)><f>([^<]*)</f><v\s*(?:/>|></v>)</c>', fix, data.decode("utf8")).encode("utf8")
            zo.writestr(it, data)
    shutil.move(out, path)


if __name__ == "__main__":
    wb = openpyxl.load_workbook(WB)
    first, second = wb["04_Demand_Retro"]["I6"].value is None, wb["04_Demand_Retro"]["A60"].value is None
    assert first or second, "this update has already been applied"
    if first:
        update(wb)
    if second:
        update_exporter(wb)
    quote_names(wb)
    wb.properties.creator = wb.properties.lastModifiedBy = "Nasib Al Habib"
    wb.save(WB)
    store_results(WB)
    print("updated", WB)
