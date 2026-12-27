"""
Coded by Nasib Al Habib (NAH), 9 December 2026; updated 27 December 2026
run_all_v9.py: runs the complete v9 pipeline in the right order and regenerates every
input file, check, number, table and figure used in Manuscript_Draft_v14.

Steps (each is a separate script in this folder):
  1. build_inputs_v9.py          retrospective inputs  -> v9_model_inputs.xlsx
  2. build_prospective_v9.py     prospective inputs    -> v9_model_inputs_prospective.xlsx
  3. validate_v9.py              retrospective checks  (must end with ALL CHECKS PASSED)
  4. validate_prospective_v9.py  prospective checks    (must end with ALL CHECKS PASSED)
  5. run_v9.py all               S0, S1 frontier and flexibility CSVs
  6. analysis_v9_manuscript.py   Sections 5 to 6.4: Tables 6 to 8, Figures 1 to 6
  7. sensitivity_v9.py           Section 6.4: Table 9
  8. run_prospective_v9.py       Sections 6.5 and 6.6: Tables 10 and 11, Figures 7 to 10
  9. cost_ramp_tests_v9.py       Section 6.5: plant cost test; Section 6.4: first year ramp test (27.3 percent)
 10. risk_score_test_v9.py       Section 7.5: risk score test
 11. build_supplementary_v9.py   Supplementary_Data_S1.xlsx (model inputs, sources, assumptions)
All outputs go to manuscript_outputs/. The run stops at the first step that fails.

How to run: open this file in IDLE and press Run Module (F5), or from a terminal in this folder:
    python run_all_v9.py               full run, about 2 minutes
    python run_all_v9.py --no-build    skip steps 1 and 2 (use when the data workbook has not changed)
"""
import os
import subprocess
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
STEPS = [
    ("build_inputs_v9.py", [], True, False),
    ("build_prospective_v9.py", [], True, False),
    ("validate_v9.py", [], False, True),
    ("validate_prospective_v9.py", [], False, True),
    ("run_v9.py", ["all"], False, False),
    ("analysis_v9_manuscript.py", [], False, False),
    ("sensitivity_v9.py", [], False, False),
    ("run_prospective_v9.py", [], False, False),
    ("cost_ramp_tests_v9.py", [], False, False),
    ("risk_score_test_v9.py", [], False, False),
    ("build_supplementary_v9.py", [], False, False),
]


def main():
    skip_build = "--no-build" in sys.argv
    t_all = time.time()
    print(f"v9 pipeline, Python {sys.version.split()[0]}, folder {HERE}\n")
    for script, args, is_build, is_check in STEPS:
        if skip_build and is_build:
            print(f"--  {script:<30} skipped (--no-build)")
            continue
        t0 = time.time()
        print(f">>  {script} {' '.join(args)}".rstrip(), flush=True)
        res = subprocess.run([sys.executable, os.path.join(HERE, script)] + args, cwd=HERE,
                             capture_output=True, text=True)
        out = (res.stdout or "") + (res.stderr or "")
        lines = [l for l in out.strip().splitlines() if l.strip()]
        for l in lines[-3:]:
            print("    " + l)
        if res.returncode != 0:
            print(f"\nSTOPPED: {script} failed (exit code {res.returncode}). Full output:\n")
            print(out)
            sys.exit(1)
        if is_check and "ALL CHECKS PASSED" not in out:
            print(f"\nSTOPPED: {script} did not report ALL CHECKS PASSED. Full output:\n")
            print(out)
            sys.exit(1)
        print(f"    done in {time.time() - t0:.0f} s\n")
    outdir = os.path.join(HERE, "manuscript_outputs")
    figs = sorted(f for f in os.listdir(outdir) if f.startswith("fig") and f.endswith(".png"))
    print(f"ALL STEPS COMPLETED in {time.time() - t_all:.0f} s")
    print(f"{len(figs)} figures in manuscript_outputs: {', '.join(figs)}")


if __name__ == "__main__":
    main()
