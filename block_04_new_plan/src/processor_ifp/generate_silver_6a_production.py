import sys
import os
import shutil
from pathlib import Path
import openpyxl
import pandas as pd

PROJECT_ROOT = Path(__file__).resolve().parent.parent.parent
sys.path.insert(0, str(PROJECT_ROOT))
sys.path.insert(0, str(PROJECT_ROOT / "src"))

from src.processor_ifp.grid_generation_agent import HarborHealthGridGeneratorAgent

USER_DOWNLOADS_GRID = r"C:\Users\HP\Downloads\Harbor_Health_Silver_6A_2027_Grid.xlsx"
BASELINE_FILE = str(PROJECT_ROOT / 'data/inputs/harbor_health/archive_baselines/BenefitIndexItem_Result11_12_2026 (9).xls')

def main():
    print("================================================================================")
    print("RUNNING PRODUCTION GENERATION FOR HARBOR HEALTH SILVER 6A")
    print("================================================================================")
    
    agent = HarborHealthGridGeneratorAgent()
    out_multitab, out_unified = agent.generate_grid_for_plan(
        plan_code='Silver_6A',
        plan_name='Harbor Health Silver 6A',
        baseline_file_path=BASELINE_FILE
    )
    
    print(f"\n[Generated Output] Multi-Tab Grid: {out_multitab}")
    print(f"[Generated Output] Benefit Index:  {out_unified}")
    
    # Copy generated grid directly to user's Downloads file location
    shutil.copy2(out_multitab, USER_DOWNLOADS_GRID)
    print(f"\n[Deployed] Successfully updated: {USER_DOWNLOADS_GRID}")
    
    # Now run forensic verification on the deployed production grid
    wb = openpyxl.load_workbook(USER_DOWNLOADS_GRID, data_only=True)
    ws = wb['HHIFPTX_PAR']
    headers = [ws.cell(10, c).value for c in range(1, ws.max_column + 1)]
    
    did_col = headers.index('DETERMINANT ID') + 1
    dname_col = headers.index('Determinant Name') + 1
    amt_col = headers.index('Amount ($)') + 1
    st_col = headers.index('Share Type') + 1
    from_col = headers.index('From') + 1
    to_col = headers.index('To') + 1
    ord_col = headers.index('Order') + 1
    ref_col = headers.index('IsReferral') + 1
    pcode_col = headers.index('Plan Code') + 1
    pname_col = headers.index('Plan Name') + 1
    ded_col = headers.index('Applies to Plan Deductible') + 1
    
    print("\n--- FORENSIC VERIFICATION OF PRODUCTION GRID ---")
    print(f"Total Grid Rows (PAR): {ws.max_row - 10}")
    print(f"Plan Code: {ws.cell(11, pcode_col).value} | Plan Name: {ws.cell(11, pname_col).value}")
    
    # 1. From / To / Order Types
    from_vals = set(ws.cell(r, from_col).value for r in range(11, ws.max_row + 1))
    to_vals = set(ws.cell(r, to_col).value for r in range(11, ws.max_row + 1))
    print(f"From distinct values: {from_vals} (types: {[type(x) for x in from_vals]})")
    print(f"To distinct values:   {to_vals} (types: {[type(x) for x in to_vals]})")
    
    # 2. Referral Analysis
    ref_yes_rows = []
    for r in range(11, ws.max_row + 1):
        if ws.cell(r, ref_col).value == 'Yes':
            ref_yes_rows.append(ws.cell(r, did_col).value)
    unique_ref_dids = sorted(list(set(ref_yes_rows)))
    print(f"Total Occurrences with IsReferral='Yes': {len(ref_yes_rows)}")
    print(f"Unique Determinants with IsReferral='Yes': {len(unique_ref_dids)}")
    
    # 3. Cost Share Checks for Schedule Rows
    test_dids = [
        ('AMBULANCE_EMERGENT_GROUND', 20, 'Ambulance (Schedule Row 20)'),
        ('SURGERY_OPH_1', 30, 'OPH Surgery (Schedule Row 27)'),
        ('CT_SCANS_OPH_1', 30, 'OPH Advanced Imaging (Schedule Row 30)'),
        ('LABS_OPH_1', 30, 'OPH Network Lab (Schedule Row 34)'),
        ('X_RAY_OPH_1', 30, 'OPH X-ray (Schedule Row 38)'),
        ('SURGERY_ASC_1', 20, 'ASC Surgery (Schedule Row 26)'),
        ('CT_SCANS_PHYS_SVCS_1', 20, 'Freestanding Imaging (Schedule Row 29)'),
        ('X_RAY_PHYS_SVCS_1', 20, 'Freestanding X-ray (Schedule Row 37)'),
        ('ALLERGY_TEST_SPEC_COM', 20, 'Specialist Care (Schedule Row 18)'),
        ('ER_IN_FACILITY_SVCS', 20, 'Emergency Room (Schedule Row 21)'),
        ('URGENT_CARE_1', 30, 'Urgent Care (Schedule Row 23)'),
        ('PCP_PHYS_SVCS_1', 0, 'PCP Routine (Schedule Row 17)')
    ]
    
    print("\n--- SCHEDULE COST SHARE VERIFICATION ---")
    all_passed = True
    for t_did, expected_amt, desc in test_dids:
        found = False
        for r in range(11, ws.max_row + 1):
            did = str(ws.cell(r, did_col).value).strip()
            if did == t_did:
                amt = ws.cell(r, amt_col).value
                st = ws.cell(r, st_col).value
                ref = ws.cell(r, ref_col).value
                passed = (amt == expected_amt)
                status = "PASS" if passed else f"FAIL (got {amt})"
                print(f"  [{status}] {desc:35s} | DID: {did:26s} | Amt: {amt} ({st}) | Ref: {ref}")
                found = True
                if not passed: all_passed = False
                break
        if not found:
            print(f"  [MISSING] {desc:35s} | DID: {t_did:26s}")
            
    print(f"\nAll critical schedule cost share tests passed: {all_passed}")

if __name__ == '__main__':
    main()
