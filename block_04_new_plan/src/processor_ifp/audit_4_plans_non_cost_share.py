"""
audit_4_plans_non_cost_share.py
===============================
Rigorous field-by-field verification of all non-cost-share columns
across the 4 specific target plans:
  1. Harbor Health Silver 4xs (Open Access / EPO)
  2. Harbor Health Silver 2x  (HMO - AI/AN $0 Cost Share)
  3. Harbor Health Gold 3x    (HMO - Standard Cost Share)
  4. Harbor Health Silver 1xs (Open Access / EPO)

Compares all non-cost-share fields against Jennifer's archetype benchmarks
based on Plan Type:
  - HMO plans (Silver 2x, Gold 3x) -> Compared to Jennifer's HMO Benchmark: Silver_5A_Grid_JenCreated.xlsx
  - Open Access plans (Silver 1xs, Silver 4xs) -> Compared to Jennifer's Open Access Benchmark: Silver_5AS_Grid_JenCreated.xlsx

Evaluates across all 3 network tabs:
  - HHIFPTX_PAR
  - HHTX_NONPAR
  - HHIFPFHTX_PAR
"""

import openpyxl
from pathlib import Path
import pandas as pd

DOWNLOADS = Path(r"C:\Users\HP\Downloads")

# Target workbooks in exact order requested by user
TARGET_PLANS = [
    {
        "code": "Silver_4xs",
        "name": "Harbor Health Silver 4xs",
        "type": "Open Access / EPO",
        "file": DOWNLOADS / "Harbor_Health_Silver_4xs_2027_Grid.xlsx",
        "benchmark": DOWNLOADS / "Harbor_Health_Silver_5AS_Grid_JenCreated.xlsx",
        "expected_referral_yes": 0
    },
    {
        "code": "Silver_2x",
        "name": "Harbor Health Silver 2x",
        "type": "HMO (AI/AN $0 Cost Share)",
        "file": DOWNLOADS / "Harbor_Health_Silver_2x_2027_Grid.xlsx",
        "benchmark": DOWNLOADS / "Harbor_Health_Silver_5A_Grid_JenCreated.xlsx",
        "expected_referral_yes": 112
    },
    {
        "code": "Gold_3x",
        "name": "Harbor Health Gold 3x",
        "type": "HMO",
        "file": DOWNLOADS / "Harbor_Health_Gold_3x_2027_Grid.xlsx",
        "benchmark": DOWNLOADS / "Harbor_Health_Silver_5A_Grid_JenCreated.xlsx",
        "expected_referral_yes": 112
    },
    {
        "code": "Silver_1xs",
        "name": "Harbor Health Silver 1xs",
        "type": "Open Access / EPO",
        "file": DOWNLOADS / "Harbor_Health_Silver_1xs_2027_Grid.xlsx",
        "benchmark": DOWNLOADS / "Harbor_Health_Silver_5AS_Grid_JenCreated.xlsx",
        "expected_referral_yes": 0
    }
]

# Primary cost-share columns (amount, type, deductible/MOOP applicability & amounts)
COST_SHARE_COLS = {
    3,   # Applies to Plan Deductible
    4,   # Applies to Plan MOOP
    5,   # Plan Code
    6,   # Plan Name
    16,  # Deductible Amount ($)
    18,  # Out of Pocket Amount ($)
    21,  # Copay Stacking (cost-share dependent)
    22,  # Coinsurance Stacking (cost-share dependent)
    24,  # Share Type (Copay / Coinsurance)
    28   # Amount ($)
}

TABS = ["HHIFPTX_PAR", "HHTX_NONPAR", "HHIFPFHTX_PAR"]

def run_audit():
    print("=" * 110)
    print("NON-COST-SHARE FIELD VERIFICATION AUDIT: Silver_4xs, Silver_2x, Gold_3x, Silver_1xs")
    print("=" * 110)
    print(f"Total Columns Evaluated: 54 Non-Cost-Share Constant & Plan-Type Columns")
    print(f"Excluded Cost-Share Columns: {sorted(list(COST_SHARE_COLS))}")
    print(f"Networks Evaluated: {TABS}\n")
    
    summary_rows = []
    
    for plan_info in TARGET_PLANS:
        code = plan_info["code"]
        name = plan_info["name"]
        ptype = plan_info["type"]
        pfile = plan_info["file"]
        bfile = plan_info["benchmark"]
        exp_ref = plan_info["expected_referral_yes"]
        
        wb_test = openpyxl.load_workbook(pfile, data_only=True)
        wb_bench = openpyxl.load_workbook(bfile, data_only=True)
        
        plan_total_cells = 0
        plan_matched_cells = 0
        plan_mismatches = []
        
        tab_stats = {}
        
        for tab in TABS:
            ws_test = wb_test[tab]
            ws_bench = wb_bench[tab]
            
            tab_total = 0
            tab_matched = 0
            ref_yes_count = 0
            auth_yes_count = 0
            auth_2k_count = 0
            auth_0_count = 0
            
            max_r = min(ws_test.max_row, ws_bench.max_row)
            
            for r in range(11, max_r + 1):
                # Check Referral Flag in Col 64
                ref_val = ws_test.cell(row=r, column=64).value
                if str(ref_val).strip().lower() == "yes":
                    ref_yes_count += 1
                
                # Check Auth Flag in Col 33
                auth_req = ws_test.cell(row=r, column=33).value
                auth_amt = ws_test.cell(row=r, column=35).value
                if str(auth_req).strip().lower() == "yes":
                    auth_yes_count += 1
                    try:
                        amt_flt = float(auth_amt)
                        if amt_flt == 2000.0:
                            auth_2k_count += 1
                        elif amt_flt == 0.0:
                            auth_0_count += 1
                    except:
                        pass
                
                # Compare all 54 non-cost-share columns
                for c in range(1, 65):
                    if c in COST_SHARE_COLS:
                        continue
                    
                    v_t = ws_test.cell(row=r, column=c).value
                    v_b = ws_bench.cell(row=r, column=c).value
                    
                    tab_total += 1
                    plan_total_cells += 1
                    
                    s_t = str(v_t).strip() if v_t is not None else ""
                    s_b = str(v_b).strip() if v_b is not None else ""
                    
                    matched = False
                    try:
                        if float(s_t) == float(s_b):
                            matched = True
                    except:
                        pass
                    
                    if not matched and s_t.lower() == s_b.lower():
                        matched = True
                        
                    if matched:
                        tab_matched += 1
                        plan_matched_cells += 1
                    else:
                        header_name = ws_test.cell(row=10, column=c).value
                        plan_mismatches.append((tab, r, c, header_name, s_b, s_t))
            
            pct_tab = (tab_matched / tab_total) * 100 if tab_total > 0 else 0
            tab_stats[tab] = {
                "total": tab_total,
                "matched": tab_matched,
                "pct": pct_tab,
                "ref_yes": ref_yes_count,
                "auth_yes": auth_yes_count,
                "auth_0": auth_0_count,
                "auth_2k": auth_2k_count
            }
        
        overall_pct = (plan_matched_cells / plan_total_cells) * 100 if plan_total_cells > 0 else 0
        
        summary_rows.append({
            "Plan Code": code,
            "Plan Name": name,
            "Plan Type": ptype,
            "Total Cells Checked": plan_total_cells,
            "Matched Cells": plan_matched_cells,
            "Match %": f"{overall_pct:.4f}%",
            "Mismatches": len(plan_mismatches),
            "PAR Referral (Col 64)": f"{tab_stats.get('HHIFPTX_PAR', {}).get('ref_yes', 0)} (Exp: {exp_ref})",
            "PAR Auth Yes (Col 33)": f"{tab_stats.get('HHIFPTX_PAR', {}).get('auth_yes', 0)} ($0:{tab_stats.get('HHIFPTX_PAR', {}).get('auth_0', 0)}, $2k:{tab_stats.get('HHIFPTX_PAR', {}).get('auth_2k', 0)})",
            "NONPAR Auth Yes": f"{tab_stats.get('HHTX_NONPAR', {}).get('auth_yes', 0)}",
            "FHTX_PAR Auth Yes": f"{tab_stats.get('HHIFPFHTX_PAR', {}).get('auth_yes', 0)}"
        })
    
    df_summary = pd.DataFrame(summary_rows)
    print(df_summary.to_string(index=False))
    
    scorecard_path = DOWNLOADS / "Audit_Scorecard_4_Plans_Non_Cost_Share.xlsx"
    df_summary.to_excel(scorecard_path, index=False)
    print(f"\n[Scorecard] Saved executive scorecard to: {scorecard_path}")

if __name__ == "__main__":
    run_audit()
