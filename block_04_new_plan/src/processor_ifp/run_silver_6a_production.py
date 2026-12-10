import os
import sys
import time
import shutil
import openpyxl
from pathlib import Path

# Add project root to sys.path
PROJECT_ROOT = Path(__file__).resolve().parent.parent.parent
sys.path.insert(0, str(PROJECT_ROOT))

from src.processor_ifp.grid_generation_agent import HarborHealthGridGeneratorAgent

def run_silver_6a():
    print("=" * 80)
    print("STARTING LIVE ZERO-CACHE PRODUCTION GENERATION: SILVER 6A")
    print("=" * 80)
    
    start_time = time.time()
    
    baseline_path = str(PROJECT_ROOT / "data/inputs/harbor_health/archive_baselines/BenefitIndexItem_Result11_12_2026 (9).xls")
    
    agent = HarborHealthGridGeneratorAgent()
    out_path, idx_path = agent.generate_grid_for_plan(
        plan_code="Silver 6A",
        plan_name="Harbor Health Silver 6A",
        baseline_file_path=baseline_path
    )
    
    elapsed = time.time() - start_time
    print(f"\n[Generation Complete] Finished in {elapsed:.1f}s.")
    print(f"Generated Grid: {out_path}")
    print(f"Generated Benefit Index: {idx_path}")
    
    # Deploy to Downloads
    dl_grid = r"C:\Users\HP\Downloads\Harbor_Health_Silver_6A_2027_Grid.xlsx"
    shutil.copy2(out_path, dl_grid)
    print(f"[Deploy] Copied grid directly to: {dl_grid}")
    
    # Comprehensive Verification of Generated Grid
    print("\n" + "=" * 80)
    print("VERIFICATION OF GENERATED SILVER 6A GRID")
    print("=" * 80)
    
    wb = openpyxl.load_workbook(out_path, data_only=True)
    ws = wb['HHIFPTX_PAR']
    
    # Check headers
    hrow = 10
    cols = {ws.cell(hrow, c).value: c for c in range(1, ws.max_column + 1) if ws.cell(hrow, c).value}
    
    det_c = cols['DETERMINANT ID']
    st_c = cols['Share Type']
    amt_c = cols['Amount ($)']
    ded_c = cols['Applies to Plan Deductible']
    moop_c = cols['Applies to Plan MOOP']
    lim_v_c = cols['Primary Limit Value']
    lim_t_c = cols['Primary Limit Type']
    ref_c = cols.get('IsReferral') or cols.get('Is Referral Required')
    stat_c = cols['Status']
    
    total_rows = ws.max_row - hrow
    print(f"Total Occurrence Rows Generated on HHIFPTX_PAR: {total_rows}")
    
    # Audit 1: Deductibles (Silver 6 has $0 plan deductible -> Applies to Plan Deductible MUST be None/blank)
    ded_yes_count = sum(1 for r in range(hrow + 1, ws.max_row + 1) if str(ws.cell(r, ded_c).value or '').strip() == 'Yes')
    print(f"Audit 1 - Deductible Flags (Should be 0 Yes for $0 ded plan): {ded_yes_count} Yes -> {'PASS' if ded_yes_count == 0 else 'FAIL'}")
    
    # Audit 2: Referrals (Silver HMO network dynamically loads exactly 112 Yes flags across 101 DIDs)
    ref_yes_count = sum(1 for r in range(hrow + 1, ws.max_row + 1) if str(ws.cell(r, ref_c).value or '').strip() == 'Yes')
    print(f"Audit 2 - Referral Flags (Silver HMO expected 112): {ref_yes_count} Yes -> {'PASS' if ref_yes_count == 112 else 'FAIL'}")
    
    # Audit 3: Rate Verification across Key Categories (with 94% CSR Tier structure)
    print("\nAudit 3 - Spot Check Key Services in Generated Grid (94% CSR Structure):")
    test_dids = [
        ('Preventive', 'ANNUAL_PHYSICAL_EXAM', 'Co-insurance', 0.0),
        ('PCP Office', 'PCP_PHYS_SVCS_1', 'Co-insurance', 0.0),
        ('Express Care', 'HH_EXPRESS_URGENT_CARE', 'Co-insurance', 0.0),
        ('Urgent Care', 'URGENT_CARE_VISITS', 'Co-payment', 30.0),
        ('Ambulance', 'AMBULANCE_EMERGENT_GROUND', 'Co-insurance', 10.0),
        ('Emergency Room', 'EMERGENCY_ROOM_OPH', 'Co-insurance', 10.0),
        ('Inpatient', 'IP_HOSP_ADMIT', 'Co-insurance', 20.0),
        ('Specialist', 'SPEC_SVCS_EVAL_MGMNT', 'Co-insurance', 20.0),
        ('ASC Surgery', 'SURGERY_ASC_FACILITY_1_TIER', 'Co-insurance', 10.0),
        ('OPH Surgery', 'SURGERY_OPH_1', 'Co-insurance', 20.0),
        ('Freestanding Imaging', 'CT_SCANS_PHY_SVCS_1', 'Co-insurance', 20.0),
        ('OPH Imaging', 'CT_SCANS_OPH_1', 'Co-insurance', 20.0),
        ('Preferred Lab', 'GENETIC_TEST_LABS_TIER', 'Co-insurance', 10.0),
        ('Network Lab', 'GENETIC_TEST_LABS', 'Co-insurance', 20.0),
        ('Enteral Nutrition', 'ENTERNAL_PARENTERAL_THERAPY_1', 'Co-payment', 15.0),
        ('Habilitative Therapy', 'PT_OT_ST_OPH_1_MOD_96_HABILITATIVE', 'Co-insurance', 20.0),
        ('Rehabilitative Therapy', 'PT_OPH_1', 'Co-insurance', 20.0),
        ('Hearing Aids', 'HEARING_AIDS', 'Co-insurance', 20.0),
        ('DME', 'DME_OPH_HH_1', 'Co-insurance', 20.0),
    ]
    
    matched = 0
    for cat, did, exp_st, exp_amt in test_dids:
        # Find row in grid
        found = False
        for r in range(hrow + 1, ws.max_row + 1):
            if str(ws.cell(r, det_c).value or '').strip() == did:
                act_st = ws.cell(r, st_c).value
                act_amt = ws.cell(r, amt_c).value
                act_ref = ws.cell(r, ref_c).value
                act_lim = f"{ws.cell(r, lim_v_c).value} {ws.cell(r, lim_t_c).value}" if ws.cell(r, lim_v_c).value else "None"
                
                status_ok = (act_st == exp_st and float(act_amt or 0) == float(exp_amt))
                if status_ok: matched += 1
                res = "PASS" if status_ok else f"DIFF (exp {exp_st} {exp_amt})"
                print(f"  {cat:<22} | {did:<42} | Act: {act_st} {act_amt} | Ref: {str(act_ref):<3} | Lim: {act_lim:<15} | {res}")
                found = True
                break
        if not found:
            print(f"  {cat:<22} | {did:<42} | NOT FOUND IN GRID | FAIL")
            
    match_pct = (matched / len(test_dids)) * 100
    print(f"\nSpot Check Match Percentage: {matched}/{len(test_dids)} ({match_pct:.1f}%)")

if __name__ == '__main__':
    run_silver_6a()
