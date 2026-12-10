import os
import sys
import time
import shutil
import openpyxl
from pathlib import Path
from collections import Counter

PROJECT_ROOT = Path(__file__).resolve().parent.parent.parent
sys.path.insert(0, str(PROJECT_ROOT))

from src.processor_ifp.grid_generation_agent import HarborHealthGridGeneratorAgent

def run_silver_4xs_clean():
    print("=" * 80)
    print("STARTING ZERO-CACHE LIVE PRODUCTION RUN: SILVER_4XS (HARBOR HEALTH S4S / IFP504)")
    print("=" * 80)
    
    cache_path = PROJECT_ROOT / "data/outputs/harbor_health/llm_cache_Silver_4xs.json"
    if os.path.exists(cache_path):
        os.remove(cache_path)
        print(f"[Cache Wipe] Deleted cache: {cache_path}")
    else:
        print(f"[Cache Check] Confirmed cold start - no cache at: {cache_path}")

    bpath = str(PROJECT_ROOT / "data/inputs/harbor_health/archive_baselines/BenefitIndexItem_Result11_12_2026 (17).xls")
    
    agent = HarborHealthGridGeneratorAgent()
    
    t0 = time.time()
    out_path, idx_path = agent.generate_grid_for_plan(
        plan_code="Silver_4xs",
        plan_name="Harbor Health Silver 4xs",
        baseline_file_path=bpath
    )
    elapsed = time.time() - t0
    
    dl_grid = r"C:\Users\HP\Downloads\Harbor_Health_Silver_4xs_2027_Grid.xlsx"
    shutil.copy2(out_path, dl_grid)
    print(f"\n[Deploy] Grid copied to: {dl_grid} (Total run time: {elapsed:.1f}s)")
    
    # Comprehensive Verification of Generated Grid
    print("\n" + "=" * 80)
    print("FULL MULTI-NETWORK AUDIT FOR SILVER_4XS")
    print("=" * 80)
    
    wb = openpyxl.load_workbook(dl_grid, data_only=True)
    
    for sname in ['HHIFPTX_PAR', 'HHTX_NONPAR', 'HHIFPFHTX_PAR']:
        ws = wb[sname]
        print(f"\n--- SHEET: {sname} (Rows: {ws.max_row - 10}) ---")
        
        # Banner checks
        c1 = ws['C1'].value
        d6, e6 = ws['D6'].value, ws['E6'].value
        d7, e7 = ws['D7'].value, ws['E7'].value
        print(f"  Plan Name (C1)       : {c1}")
        print(f"  Deductible (D6, E6)  : {d6}/{e6} (Expected: 3000/6000) -> {'PASS' if (d6==3000 and e6==6000) else 'FAIL'}")
        print(f"  MOOP (D7, E7)        : {d7}/{e7} (Expected: 7400/14800) -> {'PASS' if (d7==7400 and e7==14800) else 'FAIL'}")
        
        headers = {c: str(ws.cell(10, c).value or '').strip() for c in range(1, ws.max_column + 1) if ws.cell(10, c).value}
        
        auth_col = [c for c, h in headers.items() if 'AUTHORIZATION' in h.upper() and ('REQUIRED' in h.upper() or 'Y/N' in h.upper())][0]
        ded_col = [c for c, h in headers.items() if 'APPLIES TO PLAN DEDUCTIBLE' in h.upper()][0]
        ref_col = [c for c, h in headers.items() if 'REFERRAL' in h.upper()][0]
        st_col = [c for c, h in headers.items() if h.upper() == 'SHARE TYPE'][0]
        amt_col = [c for c, h in headers.items() if h.upper() == 'AMOUNT ($)'][0]
        did_col = [c for c, h in headers.items() if h.upper() == 'DETERMINANT ID'][0]
        
        auth_cnt = Counter(str(ws.cell(r, auth_col).value or '').strip() for r in range(11, ws.max_row + 1))
        ded_cnt = Counter(str(ws.cell(r, ded_col).value or '').strip() for r in range(11, ws.max_row + 1))
        ref_cnt = Counter(str(ws.cell(r, ref_col).value or '').strip() for r in range(11, ws.max_row + 1))
        
        expected_auth_yes = 388 if sname == 'HHTX_NONPAR' else 120
        expected_auth_no = 50 if sname == 'HHTX_NONPAR' else 318
        
        auth_pass = (auth_cnt.get('Yes', 0) == expected_auth_yes and auth_cnt.get('No', 0) == expected_auth_no)
        ded_pass = (ded_cnt.get('Yes', 0) == 215)
        ref_pass = (ref_cnt.get('Yes', 0) == 0)
        
        print(f"  Authorization Counts : {dict(auth_cnt)} (Exp: Yes={expected_auth_yes}, No={expected_auth_no}) -> {'PASS' if auth_pass else 'FAIL'}")
        print(f"  Deductible Counts    : {dict(ded_cnt)} (Exp: Yes=215) -> {'PASS' if ded_pass else 'FAIL'}")
        print(f"  Referral Counts      : {dict(ref_cnt)} (Exp: Yes=0, Open Access EPO) -> {'PASS' if ref_pass else 'FAIL'}")

if __name__ == '__main__':
    run_silver_4xs_clean()
