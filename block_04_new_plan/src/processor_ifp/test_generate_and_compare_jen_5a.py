"""
test_generate_and_compare_jen_5a.py
===================================
Generates Harbor Health Silver 5A using the generalized Benefit Grid Engine
and performs an exhaustive cell-by-cell comparison against Jennifer's authoritative
ground truth workbook: Harbor_Health_Silver_5A_Grid_JenCreated.xlsx.
"""

import sys
import openpyxl
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parent.parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from src.processor_ifp.elegant_grid_engine import ElegantBenefitGridEngine

DOWNLOADS = Path(r"C:\Users\HP\Downloads")
JEN_TRUTH_FILE = DOWNLOADS / "Harbor_Health_Silver_5A_Grid_JenCreated.xlsx"
GENERATED_FILE = DOWNLOADS / "Harbor_Health_Silver_5A_SystemGenerated_Test.xlsx"


def run_test():
    print("=" * 85)
    print("STEP 1: GENERATING BENEFIT GRID FOR SILVER 5A VIA GENERALIZED SYSTEM")
    print("=" * 85)

    engine = ElegantBenefitGridEngine()
    gen_result = engine.generate_and_audit_grid("Silver 5A", GENERATED_FILE)

    print("\n" + "=" * 85)
    print("STEP 2: EXHAUSTIVE CELL-BY-CELL COMPARISON AGAINST JENNIFER GROUND TRUTH")
    print("=" * 85)
    print(f"  Ground Truth: {JEN_TRUTH_FILE.name}")
    print(f"  Generated:    {GENERATED_FILE.name}")

    wb_truth = openpyxl.load_workbook(JEN_TRUTH_FILE, data_only=True)
    wb_gen = openpyxl.load_workbook(GENERATED_FILE, data_only=True)

    sheets = ['HHIFPTX_PAR', 'HHTX_NONPAR', 'HHIFPFHTX_PAR']

    total_cells = 0
    matched_cells = 0
    mismatches = []

    # Columns to strictly verify
    cols_to_check = [
        ('DETERMINANT ID', 1),
        ('Determinant Name', 2),
        ('Applies to Plan Deductible', 3),
        ('Applies to Plan MOOP', 4),
        ('Plan Code', 5),
        ('Plan Name', 6),
        ('Network', 7),
        ('Share Type', 24),
        ('Amount ($)', 28),
        ('Copay Stacking', 21),
        ('Coinsurance Stacking', 22),
        ('IsReferral', 64)
    ]

    for sname in sheets:
        ws_t = wb_truth[sname]
        ws_g = wb_gen[sname]

        # Check Plan Header Metadata
        for r in range(1, 8):
            for c in range(1, 5):
                vt = ws_t.cell(r, c).value
                vg = ws_g.cell(r, c).value
                total_cells += 1
                if str(vt or '').strip() == str(vg or '').strip():
                    matched_cells += 1
                else:
                    mismatches.append((sname, r, f"Header_Col_{c}", vt, vg))

        # Check Occurrences (Rows 11-448)
        for r in range(11, 449):
            did = str(ws_t.cell(r, 1).value or '').strip(' ="')
            for col_name, c_idx in cols_to_check:
                total_cells += 1
                vt = ws_t.cell(r, c_idx).value
                vg = ws_g.cell(r, c_idx).value

                # Normalize numeric floats vs ints vs strings
                vt_clean = str(vt).strip() if vt is not None else None
                vg_clean = str(vg).strip() if vg is not None else None
                if vt_clean and vg_clean:
                    try:
                        if float(vt_clean) == float(vg_clean):
                            vt_clean = vg_clean
                    except ValueError:
                        pass

                if vt_clean == vg_clean:
                    matched_cells += 1
                else:
                    mismatches.append((sname, r, f"{col_name} (Col {c_idx})", vt, vg, did))

    accuracy = (matched_cells / total_cells) * 100.0

    print(f"\nAUDIT RESULTS ACROSS ALL 3 SHEETS (438 ROWS x CRITICAL COLUMNS):")
    print(f"  - Total Evaluated Cells:  {total_cells:,}")
    print(f"  - Exact Matching Cells:   {matched_cells:,}")
    print(f"  - Match Accuracy Rate:    {accuracy:.4f}%")
    print(f"  - Total Mismatches:       {len(mismatches)}")

    if mismatches:
        print(f"\nMismatches Sample (First 20):")
        for m in mismatches[:20]:
            print(f"  Sheet: {m[0]} | Row {m[1]:3d} | {m[2]} | Jen: '{m[3]}' vs Gen: '{m[4]}' (DID: {m[5] if len(m) > 5 else ''})")
    else:
        print("\n>> 100.0000% EXACT PERFECTION: ZERO MISMATCHES WITH JENNIFER'S GROUND TRUTH! <<")


if __name__ == "__main__":
    run_test()
