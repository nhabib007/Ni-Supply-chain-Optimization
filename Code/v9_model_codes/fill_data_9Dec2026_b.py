"""
Coded by Nasib Al Habib (NAH), 9 December 2026 (afternoon)
fill_data_9Dec2026_b.py: one off addition to filled_Case_Study_Data_Collection_v9.xlsx, sheet 19 table C:
  inflation_deflator     0.02  deflates the nominal World Bank LME forecasts to constant 2025 USD, so that
                               prices and the 7% REAL discount rate are on the same (real) basis
  allied_startup_years   2     a new allied supply relationship (CANsup) reaches its full US attributable
                               volume over this many years: ramp limit = final volume / years
and adds both to 24_Verification_Flags. Already run; do not run again.
"""
import os
from copy import copy
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
DATA_WB = os.path.abspath(os.path.join(HERE, "..", "..", "filled_Case_Study_Data_Collection_v9.xlsx"))


def main():
    wb = openpyxl.load_workbook(DATA_WB)
    s = wb["19_Model_Settings"]
    r = next(r for r in range(1, s.max_row + 1) if str(s.cell(r, 1).value or "").startswith("C. Other parameters")) + 2
    while s.cell(r, 1).value not in (None, ""):
        if s.cell(r, 1).value in ("inflation_deflator", "allied_startup_years"):
            raise SystemExit("already added")
        r += 1
    s.insert_rows(r, 2)
    rows = [("inflation_deflator", 0.02, "per yr", "CONFIRM", "-",
             "Federal Reserve longer run inflation goal (2 percent). Deflates the nominal LME forecasts of 13 table B to constant 2025 USD (real basis, consistent with the 7% real discount rate)."),
            ("allied_startup_years", 2, "years", "CONFIRM", "-",
             "Assumption (Nasib, 9 Dec 2026): a new allied supply relationship (CANsup) ramps to its full US attributable volume over two years; ramp limit = final volume / 2.")]
    for k, row in enumerate(rows):
        for c in range(1, s.max_column + 1):
            s.cell(r + k, c)._style = copy(s.cell(r - 1, c)._style)
        for c, v in enumerate(row[:5], 1):
            s.cell(r + k, c).value = v
        s.cell(r + k, 9).value = row[5]
    f = wb["24_Verification_Flags"]
    n = f.max_row + 1
    for k, row in enumerate([
        ("19_Model_Settings", "inflation_deflator", 0.02, "ASSUMPTION", "Converts nominal World Bank forecasts to 2025 USD.", "Use the World Bank's own real (constant USD) forecast series if preferred."),
        ("19_Model_Settings", "allied_startup_years", 2, "ASSUMPTION", "Start-up ramp of the new Canadian supply relationship.", "Westwin commissioning schedule; tested at 1 and 3 years in the paper."),
        ("14_MultiPeriod_Params", "table C ramp evidence", "2022 to 2024 change rates", "VERIFY", "Ramp limits bind at the risk floor; estimated from value based flows during the Australian contraction.", "Tested at x0.5 and x1.5 in Section 6.4.")]):
        for c, v in enumerate(list(row) + ["No"], 1):
            f.cell(n + k, c, v)
    wb.save(DATA_WB)
    print("added to 19 table C and 24_Verification_Flags")


if __name__ == "__main__":
    main()
