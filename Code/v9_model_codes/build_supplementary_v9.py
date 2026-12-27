"""
Coded by Nasib Al Habib (NAH), 19 December 2026; updated 22 December 2026
build_supplementary_v9.py: builds Supplementary_Data_S1.xlsx for the manuscript from the two model
input files (v9_model_inputs.xlsx, v9_model_inputs_prospective.xlsx) and the source log of
filled_Case_Study_Data_Collection_v9.xlsx. Internal status and note columns are left out; the
values are exactly those the model reads. Run after run_all_v9.py.
"""
import os
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
CSRT = os.path.abspath(os.path.join(HERE, "..", ".."))
RETRO = os.path.join(HERE, "v9_model_inputs.xlsx")
PROS = os.path.join(HERE, "v9_model_inputs_prospective.xlsx")
DATA_WB = os.path.join(CSRT, "filled_Case_Study_Data_Collection_v9.xlsx")
OUT = os.path.join(HERE, "manuscript_outputs", "Supplementary_Data_S1.xlsx")
DROP = {"Status", "Source", "Note", "Notes"}
HEAD = Font(name="Arial", bold=True)
BODY = Font(name="Arial")
FILL = PatternFill("solid", fgColor="E8F0F4")

NODES = [
    ("Indonesia", "Supplier", "Indonesian feedstock (MHP, matte, sulfate)"),
    ("Philippines_up", "Supplier", "Philippine HPAL intermediates into Japan"),
    ("AUSsup", "Supplier", "Australian feedstock (matte, MHP, sulfate)"),
    ("OtherSup", "Supplier", "Other origins (Papua New Guinea, New Caledonia, Finland, Republic of Korea, South Africa), flow weighted"),
    ("CANsup", "Supplier (prospective)", "Allied feed for the North American refinery (base case scored at Canada's risk)"),
    ("MOsup", "Supplier (Scenario 2D)", "Madison mine, Fredericktown, Missouri (US Strategic Metals)"),
    ("China", "Converter", "Conversion to Ni(OH)2 in China"),
    ("Japan", "Converter", "Conversion to Ni(OH)2 in Japan"),
    ("Philippines", "Pass through", "Direct Philippine exports of HS 282540 to the United States"),
    ("ROW", "Pass through", "Rest of world exporters to the United States (Netherlands, Other Asia n.e.s., Belgium, others)"),
    ("AUSconv", "Converter (prospective)", "Kwinana nickel sulfate restart, Western Australia, from 2028"),
    ("NAconv", "Converter (prospective)", "Westwin Elements refinery, Natchez, Mississippi, from 2029"),
    ("USconv", "Converter (Scenario 2D)", "Missouri hydrometallurgical route (US Strategic Metals)"),
]
COLS = [
    ("pay_NiOH", "Price of the finished product relative to LME: recorded import value per t of contained Ni / LME"),
    ("LME_USD_per_tNi", "LME nickel price, USD per t Ni (prospective: constant 2025 USD)"),
    ("pay_MHP / pay_matte / pay_sulfate", "Payability of each feedstock as a share of the LME price"),
    ("Demand_tNi / Demand_low / Demand_base / Demand_high", "United States demand, t Ni per year (retrospective: recorded net weight of HS 282540 imports x 0.633; prospective: three paths)"),
    ("beta", "Minimum demand coverage share"),
    ("freight_USD_per_tkm", "Sea freight, USD per t km of product"),
    ("ship_EF_kg_per_tkm", "Ship emission factor, kg CO2e per t km"),
    ("h_share_per_yr", "Inventory holding cost, share of product value per year"),
    ("disc", "Discount factor to 2025 at the 7 percent real rate"),
    ("eta", "Conversion yield"), ("premium_x_LME", "Price premium of the node, multiple of the product price"),
    ("grade_feed", "Nickel grade of the converter's feed"), ("dist_to_USA_km", "Sea distance to the United States, km"),
    ("conv_EF_kg_per_tNi", "Conversion emission factor, kg CO2e per t Ni"),
    ("F_fixed_USD_yr", "Recurring fixed cost of an active node or relationship, USD per year"),
    ("F_per_tcap", "Allied recurring cost per t of annual capacity (annualized capex plus fixed O&M), USD"),
    ("t_on", "First operating year of a prospective node"),
    ("admissible_*", "1 if the node may be used in the scenario"),
    ("cap_tNi", "Converter input capacity, t Ni per year (existing nodes: at least the recorded delivery; the model raises it to the business as usual delivery of the demand path where larger)"), ("kappa", "Converter availability factor (1 = no disruption)"),
    ("gamma", "Geopolitical risk score, 1 minus WGI Political Stability score / 100"),
    ("gamma_est", "Alternative risk score from the WGI estimate (sensitivity)"),
    ("y_obs_tNi", "Observed deliveries to the United States, t Ni"), ("share_S0F", "Business as usual delivery share (2024)"),
    ("capture_share", "Share of a node's output available to United States hydroxide buyers"),
    ("Q_tNi", "Supplier capacity, t Ni per year"), ("delta", "Supplier availability factor"),
    ("ramp_rate / ramp_abs_tNi", "Ramping limit between consecutive years"),
    ("pre_tNi", "2024 attributed supplier volume, anchor for the 2025 ramp"),
    ("w_MHP / w_matte / w_sulfate", "Feed mix shares of each converter"),
    ("share / flow_ktNi", "Observed supplier shares and flows behind each converter (Scenario 0)"),
]
ASSUMPTIONS = [
    ("Sea freight", "0.02 USD per t km", "No free citable rate series; order of magnitude consistent with trans-Pacific container rates", "0.01 to 0.04", "5.2, 6.4"),
    ("Recurring fixed cost of nodes and relationships", "1.0 M USD/yr (China, Japan); 0.5 M USD/yr (others)", "Qualification and relationship costs are not published", "x0 to x2", "5.2, 6.4"),
    ("Transition (entry or exit) cost", "1 x recurring fixed cost", "Not published", "0, 1, 3, 10 x; fixed network regime", "5.4, 6.3"),
    ("Inventory holding cost", "20 percent of product value per year", "Convention within the 20 to 30 percent range used in practice", "10 to 30 percent", "5.2, 6.4"),
    ("Payabilities of feedstock", "MHP 0.77; matte 0.825; sulfate 1.03", "Companion MFA convention; payabilities cancel in the cost of a delivered tonne", "-0.05 and +0.05", "5.2, 6.4"),
    ("Nickel content of HS 282540", "0.633 t Ni per t of recorded net weight (Ni(OH)2)", "The heading covers nickel oxides and hydroxides; the grade of each shipment is not reported", "0.786 (NiO)", "5.1, 6.4, 6.5"),
    ("Weights of recorded imports, 2022 to 2024", "US customs records", "Exporters report other weights for the same trade (China 2022: 1,373 against 2,197 t; 2023: 1,157 against 2,549 t; 2024: 1,345 against 1,073 t); 2025 agrees within 0.2 percent", "Exporter reported weights", "5.1, 6.4, 6.5, 7.5"),
    ("Product price", "Recorded unit value of US imports by year; 2025 value held to 2030 in constant USD; one price for all origins", "The unit value stayed between 18.6 and 23.4 USD per kg from 2022 to 2025 while the LME price fell 42 percent", "LME value of contained nickel", "5.2, 5.3, 6.4, 6.5"),
    ("Capture share of existing converters", "1.0 (China); 0.5 (others), never below the recorded or business as usual delivery", "Share of demonstrated export capability available to US buyers", "Varied", "5.2, 6.4"),
    ("Ramping limits", "Observed 2022 to 2024 change rates", "Derived from corrected trade flows", "x0.5 to x1.5", "5.2, 6.4, 6.5"),
    ("Conversion emission factors (Philippines, rest of world, allied nodes)", "GREET 2025 route on the country grid", "No plant level data published", "Emissions reported in relative terms", "5.2, 5.3"),
    ("Demand paths 2025 to 2030", "2025 recorded (1,671 t Ni); 2030: low 1,671, base 2,507, high 3,342", "No projection of US imports of HS 282540 exists; US EV battery deployment stagnated in 2025", "Three paths", "5.3, 6.5"),
    ("LME price after 2028", "17,500 USD nominal, held", "World Bank forecast ends in 2028; Australian forecast of about 18,500 by 2031 makes this conservative", "Absolute costs only", "5.3"),
    ("Inflation", "2 percent per year", "Federal Reserve inflation goal", "None", "5.3"),
    ("Existing network after 2024", "2024 shares, feed mix, capacities, ramps held", "No forward capacity by country", "None", "5.3, 7.5"),
    ("Risk score", "1 minus WGI Political Stability score / 100, on feedstock and delivery flows", "Governance component of the geopolitical supply risk indicator, one published source for every score", "WGI estimate normalization; feedstock risk added to the direct routes; China +0.15 to +0.61; Indonesia +0.43 with China +0.31; both combined; rest of world as re-exported Chinese product", "5.2, 6.4, 7.5"),
    ("First year change, retrospective horizon", "Not limited in 2022", "2021 volumes are not reconstructed", "Limited from the observed 2022 volumes: 37.0 percent cut (reallocation), 27.3 percent (deliveries only)", "3.4, 6.4"),
    ("Governance scores after 2025", "WGI 2025 held to 2030", "Standard practice", "None", "5.3, 7.5"),
    ("US sited conversion risk", "gamma = 0", "Import risk convention of the geopolitical supply risk method", "Canada's score (40.7 percent cut)", "5.2, 6.5"),
    ("Allied capture share", "0.10", "Share of allied output serving US hydroxide buyers", "0 to 0.5 (investment curve)", "5.3, 6.5"),
    ("Allied start years", "Kwinana 2028; Westwin 2029", "Company targets; Westwin subject to financing and permitting; Kwinana review due February 2027", "Two year delay; each plant on its own", "5.3, 6.5"),
    ("Allied feed origin (Westwin)", "Allied feed scored at Canada's risk", "Contracted MHP from a trader, origin not disclosed", "Indonesian origin: 39.2 percent cut (S2), 50.4 percent (S2D)", "5.3, 6.5, 7.5"),
    ("Allied recurring cost", "Westwin capex 27,889 USD per t of annual capacity, 7 percent, 20 years, plus 3 percent O&M", "Applied to both nodes; overstates the Kwinana restart cost", "x0.5 to x2: premium 4.3 to 19.3 percent (S2), 4.8 to 22.7 percent (S2D, Missouri cost scaled too), 1.1 to 6.6 percent (Natchez only); cuts unchanged", "5.3, 6.5"),
    ("Allied start up", "Canadian supply reaches full volume over 2 years", "Not published", "1 to 3 years", "5.3, 6.5"),
    ("Allied yield, price premium, feed grade", "0.98; 1.0; 0.70", "Same convention as Japan; matte feed grade", "None", "5.3"),
    ("Missouri capacity and share", "2,722 t Ni/yr from 2028; capture share 0.25", "Company mine plan, not a published reserve", "Capture 0.1 to 1", "5.3, 6.5"),
    ("Domestic routes", "650, 2,300, 800 km by rail, priced at sea rates", "Approximate distances", "None", "5.3"),
    ("Take or pay contracts", "None", "No contracts documented", "Inactive", "5.4"),
]


def autosize(ws, maxw=60):
    for j, col in enumerate(ws.columns, 1):
        w = max((len(str(c.value)) for c in col if c.value is not None), default=8)
        ws.column_dimensions[get_column_letter(j)].width = min(maxw, max(10, w + 2))


def table(ws, header, rows, wrap=False):
    ws.append(header)
    for c in ws[ws.max_row]:
        c.font = HEAD; c.fill = FILL
    for r in rows:
        ws.append(list(r))
    for row in ws.iter_rows(min_row=2):
        for c in row:
            if c.font != HEAD:
                c.font = BODY
            if wrap:
                c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.freeze_panes = "A2"


def copy_inputs(src, prefix, wb_out):
    wb = openpyxl.load_workbook(src, data_only=True)
    for ws in wb:
        if ws.title == "README":
            continue
        rows = list(ws.iter_rows(values_only=True))
        hdr = list(rows[0])
        keep = [j for j, h in enumerate(hdr) if h not in DROP]
        if ws.title == "Settings":
            keep = [0, 1]
        name = (prefix + ws.title)[:31]
        o = wb_out.create_sheet(name)
        seen = set()
        body = []
        for r in rows[1:]:
            if ws.title == "Settings":
                if r[0] in seen:
                    continue
                seen.add(r[0])
            body.append([r[j] for j in keep])
        table(o, [hdr[j] for j in keep], body)
        autosize(o)


def main():
    out = openpyxl.Workbook()
    rd = out.active
    rd.title = "README"
    lines = [
        ("Supplementary Data S1", True),
        ("Habib NA, Awuah-Offei K, Li H. Manuscript on the United States battery grade nickel hydroxide supply network (multi period, multi objective MILP), submitted to Resources Policy.", False),
        ("", False),
        ("Contents", True),
        ("Provenance: parameters, values, sources and status as in Table 5 of the paper (numbers in brackets refer to the paper's reference list).", False),
        ("Assumptions: every value that rests on judgment rather than a published source, with the range tested and the section where it is discussed.", False),
        ("Sources: the data sources behind the inputs.", False),
        ("R_ sheets: retrospective model inputs, 2022 to 2024 (Scenarios 0 and 1), exactly as read by the model.", False),
        ("P_ sheets: prospective model inputs, 2025 to 2030 (Scenarios 0F, 1F, 2 and 2D), exactly as read by the model.", False),
        ("Nodes and Columns: node codes and column definitions.", False),
        ("", False),
        ("Units", True),
        ("Material quantities in tonnes of contained nickel (t Ni). Retrospective costs in nominal USD; prospective costs in constant 2025 USD. Emissions in kg CO2e.", False),
        ("Values are stored at full precision; rounding them can break the exact feasibility of the observed Scenario 0 flows.", False),
        ("", False),
        ("Reproduction", True),
        ("Code: https://github.com/nhabib007/Ni-Supply-chain-Optimization. run_all_v9.py rebuilds these inputs, runs every scenario and regenerates all numbers, tables and figures (about 2 minutes, Python with PuLP and HiGHS).", False),
        ("The bilateral trade flows come from the companion reconstruction (Habib NA, Awuah-Offei K, 2026, SSRN 7351688).", False),
    ]
    for t, b in lines:
        rd.append([t])
        rd.cell(row=rd.max_row, column=1).font = HEAD if b else BODY
    rd.column_dimensions["A"].width = 150

    # Table 5 of the manuscript, read from the provenance list written by the analysis
    pv = out.create_sheet("Provenance")
    table(pv, ["Parameter", "Value", "Source", "Status"], PROVENANCE, wrap=True)
    for col, w in zip("ABCD", (34, 70, 34, 30)):
        pv.column_dimensions[col].width = w

    asm = out.create_sheet("Assumptions")
    table(asm, ["Parameter", "Value used", "Basis", "Range tested", "Section"], ASSUMPTIONS, wrap=True)
    for col, w in zip("ABCDE", (34, 40, 60, 34, 12)):
        asm.column_dimensions[col].width = w

    src = out.create_sheet("Sources")
    wb = openpyxl.load_workbook(DATA_WB, data_only=True)
    log = wb["22_Source_Log"]
    rows = []
    for r in log.iter_rows(min_row=7, values_only=True):
        if r[0] and r[1]:
            cit = str(r[1])
            if r[0] == "SRC-011":
                cit = "Habib NA, Awuah-Offei K (2026). Reconstructing battery relevant nickel intermediate flows feeding Ni(OH)2 precursor production: a trade based material flow analysis of major refining hubs. SSRN 7351688 (payability table)."
            rows.append([r[0], cit, r[2], r[3], r[6]])
    table(src, ["ID", "Citation", "URL", "Location in source", "Type"], rows, wrap=True)
    for col, w in zip("ABCDE", (10, 80, 50, 40, 14)):
        src.column_dimensions[col].width = w

    copy_inputs(RETRO, "R_", out)
    copy_inputs(PROS, "P_", out)

    nd = out.create_sheet("Nodes")
    table(nd, ["Code", "Role", "Description"], NODES, wrap=True)
    for col, w in zip("ABC", (16, 24, 90)):
        nd.column_dimensions[col].width = w
    cl = out.create_sheet("Columns")
    table(cl, ["Column", "Definition"], COLS, wrap=True)
    for col, w in zip("AB", (40, 100)):
        cl.column_dimensions[col].width = w

    out.properties.creator = "Nasib Al Habib"
    out.properties.lastModifiedBy = "Nasib Al Habib"
    out.save(OUT)
    print("wrote", OUT, "sheets:", out.sheetnames)


PROVENANCE = []  # filled from the manuscript's Table 5 by the caller (see __main__)

if __main__ := (__name__ == "__main__"):
    import json
    prov = os.path.join(HERE, "manuscript_outputs", "table5_provenance.json")
    if os.path.exists(prov):
        PROVENANCE = json.load(open(prov))
    main()
