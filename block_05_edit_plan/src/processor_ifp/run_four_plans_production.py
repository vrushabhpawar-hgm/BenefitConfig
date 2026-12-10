import os
import sys
import time
import shutil
import openpyxl
import pandas as pd
from pathlib import Path

# Add project root to sys.path
PROJECT_ROOT = Path(__file__).resolve().parent.parent.parent
sys.path.insert(0, str(PROJECT_ROOT))

from src.processor_ifp.grid_generation_agent import HarborHealthGridGeneratorAgent

def run_four_plans():
    print("=" * 80)
    print("STARTING PRODUCTION RUN & AUDIT FOR 4 TARGET PLANS:")
    print("  1. Silver_4xs (Standard Silver - 73 CSR, IFP504)")
    print("  2. Silver_2x  (Non-Standard Silver AI/AN $0 Cost Share, IFP202)")
    print("  3. Gold_3x    (Non-Standard Gold AI/AN Limited Cost Share, IFP103)")
    print("  4. Silver_1xs (Standard Silver, IFP501)")
    print("=" * 80)
    
    plans = [
        {
            "plan_code": "Silver_4xs",
            "plan_name": "Harbor Health Silver 4xs",
            "baseline": str(PROJECT_ROOT / "data/inputs/harbor_health/archive_baselines/BenefitIndexItem_Result11_12_2026 (17).xls"),
            "expected_ded": (2900, 5800),
            "expected_moop": (9000, 18000),
            "is_epo": True,
            "metal": "Silver"
        },
        {
            "plan_code": "Silver_2x",
            "plan_name": "Harbor Health Silver 2x",
            "baseline": str(PROJECT_ROOT / "data/inputs/harbor_health/archive_baselines/BenefitIndexItem_Result11_12_2026 (5).xls"),
            "expected_ded": (0, 0),
            "expected_moop": (0, 0),
            "is_epo": False,
            "metal": "Silver"
        },
        {
            "plan_code": "Gold_3x",
            "plan_name": "Harbor Health Gold 3x",
            "baseline": str(PROJECT_ROOT / "data/inputs/harbor_health/archive_baselines/BenefitIndexItem_Result11_12_2026 (3).xls"),
            "expected_ded": (0, 0),
            "expected_moop": (9950, 19900),
            "is_epo": False,
            "metal": "Gold"
        },
        {
            "plan_code": "Silver_1xs",
            "plan_name": "Harbor Health Silver 1xs",
            "baseline": str(PROJECT_ROOT / "data/inputs/harbor_health/archive_baselines/BenefitIndexItem_Result11_12_2026 (14).xls"),
            "expected_ded": (6400, 12800),
            "expected_moop": (10300, 20600),
            "is_epo": True,
            "metal": "Silver"
        }
    ]
    
    agent = HarborHealthGridGeneratorAgent()
    overall_scorecard = []
    
    for pinfo in plans:
        pcode = pinfo["plan_code"]
        pname = pinfo["plan_name"]
        base_path = pinfo["baseline"]
        
        print("\n" + "#" * 80)
        print(f"EXECUTING GENERATION PIPELINE FOR: {pname} ({pcode})")
        print("#" * 80)
        
        t0 = time.time()
        out_path, idx_path = agent.generate_grid_for_plan(
            plan_code=pcode,
            plan_name=pname,
            baseline_file_path=base_path
        )
        elapsed = time.time() - t0
        
        # Copy to Downloads
        clean_code = pcode.replace(' ', '_')
        dl_grid = rf"C:\Users\HP\Downloads\Harbor_Health_{clean_code}_2027_Grid.xlsx"
        shutil.copy2(out_path, dl_grid)
        print(f"[Deploy] Copied grid to: {dl_grid} (Generation took {elapsed:.1f}s)")
        
        # Comprehensive Verification Audit
        wb = openpyxl.load_workbook(out_path, data_only=True)
        ws = wb['HHIFPTX_PAR']
        
        # 1. Header Banner Audit (Rows 1-9)
        c1_val = ws.cell(1, 1).value
        d6_val = ws.cell(6, 2).value
        e6_val = ws.cell(6, 3).value
        d7_val = ws.cell(7, 2).value
        e7_val = ws.cell(7, 3).value
        
        ded_pass = (d6_val == pinfo["expected_ded"][0] and e6_val == pinfo["expected_ded"][1])
        moop_pass = (d7_val == pinfo["expected_moop"][0] and e7_val == pinfo["expected_moop"][1])
        
        # 2. Data Rows Audit (Rows 11-448)
        hrow = 10
        cols = {ws.cell(hrow, c).value: c for c in range(1, ws.max_column + 1) if ws.cell(hrow, c).value}
        
        det_c = cols['DETERMINANT ID']
        st_c = cols['Share Type']
        amt_c = cols['Amount ($)']
        ded_c = cols['Applies to Plan Deductible']
        moop_c = cols['Applies to Plan MOOP']
        ref_c = cols.get('IsReferral') or cols.get('Is Referral Required')
        stat_c = cols['Status']
        
        total_rows = ws.max_row - hrow
        
        # Deductible flags count
        ded_yes_count = sum(1 for r in range(hrow + 1, ws.max_row + 1) if str(ws.cell(r, ded_c).value or '').strip() == 'Yes')
        if pinfo["expected_ded"][0] == 0:
            ded_flag_pass = (ded_yes_count == 0)
        else:
            ded_flag_pass = (ded_yes_count > 0)
            
        # Referral flags count
        ref_yes_count = sum(1 for r in range(hrow + 1, ws.max_row + 1) if str(ws.cell(r, ref_c).value or '').strip() == 'Yes')
        if pinfo["is_epo"]:
            ref_pass = (ref_yes_count == 0) # EPO products do not require referrals
        else:
            ref_pass = (ref_yes_count > 0) # HMO requires referrals
            
        # Key Schedule Rates Verification
        # Check PCP (Row 17), Urgent Care (Row 23), Emergency Room (Row 21)
        rates_audit = {}
        for r in range(hrow + 1, ws.max_row + 1):
            did = str(ws.cell(r, det_c).value or '').strip()
            if did == 'PCP_PHYS_SVCS_1':
                rates_audit['PCP'] = (ws.cell(r, st_c).value, ws.cell(r, amt_c).value)
            elif did == 'URGENT_CARE_VISITS':
                rates_audit['Urgent Care'] = (ws.cell(r, st_c).value, ws.cell(r, amt_c).value)
            elif did == 'EMERGENCY_ROOM_OPH':
                rates_audit['Emergency Room'] = (ws.cell(r, st_c).value, ws.cell(r, amt_c).value)
            elif did == 'IP_HOSP_ADMIT':
                rates_audit['Inpatient'] = (ws.cell(r, st_c).value, ws.cell(r, amt_c).value)
                
        print(f"\n--- AUDIT SUMMARY FOR {pcode} ---")
        print(f"  Rows Generated       : {total_rows}")
        print(f"  Banner Plan Name (C1): {c1_val}")
        print(f"  Deductible (D6, E6)  : {d6_val}/{e6_val} (Exp: {pinfo['expected_ded'][0]}/{pinfo['expected_ded'][1]}) -> {'PASS' if ded_pass else 'FAIL'}")
        print(f"  MOOP (D7, E7)        : {d7_val}/{e7_val} (Exp: {pinfo['expected_moop'][0]}/{pinfo['expected_moop'][1]}) -> {'PASS' if moop_pass else 'FAIL'}")
        print(f"  Deductible 'Yes' Cnt : {ded_yes_count} -> {'PASS' if ded_flag_pass else 'FAIL'}")
        print(f"  Referral 'Yes' Cnt   : {ref_yes_count} (EPO: {pinfo['is_epo']}) -> {'PASS' if ref_pass else 'FAIL'}")
        print(f"  Key Benefit Rates    : {rates_audit}")
        
        banner_ded_str = f"${int(d6_val):,} / ${int(e6_val):,}" if (d6_val is not None and e6_val is not None) else f"{d6_val} / {e6_val}"
        banner_moop_str = f"${int(d7_val):,} / ${int(e7_val):,}" if (d7_val is not None and e7_val is not None) else f"{d7_val} / {e7_val}"

        overall_scorecard.append({
            "Plan Code": pcode,
            "Plan Name": pname,
            "Elapsed (s)": round(elapsed, 1),
            "Rows": total_rows,
            "Banner Deductible": banner_ded_str,
            "Expected Deductible": f"${pinfo['expected_ded'][0]:,} / ${pinfo['expected_ded'][1]:,}",
            "Deductible Status": "PASS" if ded_pass else "FAIL",
            "Banner MOOP": banner_moop_str,
            "Expected MOOP": f"${pinfo['expected_moop'][0]:,} / ${pinfo['expected_moop'][1]:,}",
            "MOOP Status": "PASS" if moop_pass else "FAIL",
            "Deductible Yes Flags": ded_yes_count,
            "Referral Yes Flags": ref_yes_count,
            "PCP Rate": f"{rates_audit.get('PCP', ('-', '-'))[0]} {rates_audit.get('PCP', ('-', '-'))[1]}",
            "Inpatient Rate": f"{rates_audit.get('Inpatient', ('-', '-'))[0]} {rates_audit.get('Inpatient', ('-', '-'))[1]}",
            "Emergency Room Rate": f"{rates_audit.get('Emergency Room', ('-', '-'))[0]} {rates_audit.get('Emergency Room', ('-', '-'))[1]}"
        })

    # Save Official Batch Scorecard
    df_scorecard = pd.DataFrame(overall_scorecard)
    sc_path = r"C:\Users\HP\Downloads\Harbor_Health_Four_Plans_Production_Scorecard.xlsx"
    df_scorecard.to_excel(sc_path, index=False)
    print("\n" + "=" * 80)
    print("BATCH RUN COMPLETE ACROSS ALL 4 TARGET PLANS")
    print(f"Saved Official Scorecard to: {sc_path}")
    print("=" * 80)
    print(df_scorecard.to_string())

if __name__ == '__main__':
    run_four_plans()
