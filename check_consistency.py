"""
Consistency check: the workbook's computed values must match the Python model.

This is the same idea as Silent Failure's test suite, applied to the valuation.
It recalculates the workbook with LibreOffice, reads the fair-value cells, and
asserts they match compute_model.py within a small tolerance. If someone edits a
formula and breaks the link to the assumptions, this goes red.

    python check_consistency.py          # needs LibreOffice (soffice) on PATH

Exit code is 0 only if every checked cell matches.
"""

import os
import subprocess
import sys
import tempfile

import openpyxl
import compute_model as cm

HERE = os.path.dirname(os.path.abspath(__file__))
WB = os.path.join(HERE, "ASML_DCF_Model.xlsx")
TOL = 1.0  # euro per share

# label -> (expected python value, sheet, cell)
CHECKS = {
    "base, perpetuity growth": (cm.run()["per_share"], "DCF", "B19"),
    "base, exit multiple":     (cm.run()["per_share_exit"], "DCF", "B29"),
    "bear case":               (cm.run(**cm.BEAR)["per_share"], "Scenarios", "B5"),
    "bull case":               (cm.run(**cm.BULL)["per_share"], "Scenarios", "B7"),
}


def recalc(path):
    """Return a path to a LibreOffice-recalculated copy, or None if soffice is absent."""
    tmp = tempfile.mkdtemp()
    try:
        subprocess.run(["soffice", "--headless", "--calc", "--convert-to", "xlsx",
                        "--outdir", tmp, path], capture_output=True, timeout=180)
    except (FileNotFoundError, subprocess.TimeoutExpired):
        return None
    out = os.path.join(tmp, os.path.basename(path))
    return out if os.path.exists(out) else None


def main():
    if not os.path.exists(WB):
        sys.exit("Build the workbook first: python build_workbook.py")

    recalced = recalc(WB)
    if recalced is None:
        sys.exit("LibreOffice (soffice) not found. Open the workbook in Excel once "
                 "to cache values, or install LibreOffice, then re-run.")

    wb = openpyxl.load_workbook(recalced, data_only=True)
    print(f"{'check':<26}{'python':>10}{'workbook':>11}{'diff':>8}  result")
    ok = True
    for label, (expected, sheet, cell) in CHECKS.items():
        got = wb[sheet][cell].value
        if got is None:
            ok = False
            print(f"{label:<26}{expected:>10,.0f}{'(none)':>11}{'':>8}  NO VALUE")
            continue
        diff = abs(got - expected)
        passed = diff <= TOL
        ok = ok and passed
        print(f"{label:<26}{expected:>10,.1f}{got:>11,.1f}{diff:>8.2f}  {'ok' if passed else 'MISMATCH'}")

    print("\nAll checks pass." if ok else "\nMismatch found.")
    sys.exit(0 if ok else 1)


if __name__ == "__main__":
    main()
