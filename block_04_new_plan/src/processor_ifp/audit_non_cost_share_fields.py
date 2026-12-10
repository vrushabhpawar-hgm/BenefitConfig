"""
audit_non_cost_share_fields.py
==============================
Rigorous field-by-field verification of all non-cost-share columns
across the 4 priority plans:
  1. Harbor Health Gold 1A (HMO)
  2. Harbor Health Silver 5A (HMO)
  3. Harbor Health Silver 6A (HMO)
  4. Harbor Health Gold 1AS (Open Access / EPO)

Compares all non-cost-share fields against Jennifer's archetype benchmarks
based on Plan Type (HMO benchmark: Silver_5A_Grid_JenCreated;
Open Access benchmark: Silver_5AS_Grid_JenCreated).

Evaluates across all 3 network tabs:
  - HHIFPTX_PAR
  - HHTX_NONPAR
  - HHIFPFHTX_PAR
"""

import openpyxl
from pathlib import Path
import pandas as pd

DOWNLOADS = Path(r"C:\Users\HP\Downloads")

# Target workbooks
PLANS = [
    {
        "code": "Gold_1A",
        "name": "Harbor Health Gold 1A",
        "type": "HMO",
        "file": DOWNLOADS / "Harbor_Health_Gold_1A_2027_Grid.xlsx",
        "benchmark": DOWNLOADS / "Harbor_Health_Silver_5A_Grid_JenCreated.xlsx",
        "expected_referral_yes": 112
    },
    {
        "code": "Silver_5A",
        "name": "Harbor Health Silver 5A",
        "type": "HMO",
        "file": DOWNLOADS / "Harbor_Health_Silver_5A_2027_Grid.xlsx",
        "benchmark": DOWNLOADS / "Harbor_Health_Silver_5A_Grid_JenCreated.xlsx",
        "expected_referral_yes": 112
    },
    {
        "code": "Silver_6A",
        "name": "Harbor Health Silver 6A",
        "type": "HMO",
        "file": DOWNLOADS / "Harbor_Health_Silver_6A_2027_Grid.xlsx",
        "benchmark": DOWNLOADS / "Harbor_Health_Silver_5A_Grid_JenCreated.xlsx",
        "expected_referral_yes": 112
    },
    {
        "code": "Gold_1AS",
        "name": "Harbor Health Gold 1AS",
        "type": "Open Access",
        "file": DOWNLOADS / "Harbor_Health_Gold_1AS_2027_Grid.xlsx",
        "benchmark": DOWNLOADS / "Harbor_Health_Silver_5AS_Grid_JenCreated.xlsx",
        "expected_referral_yes": 0
    }
]

# Columns excluded from constant comparison because they are cost-share amounts / plan headers
COST_SHARE_COLS = {
    3,   # Applies to Plan Deductible
    4,   # Applies to Plan MOOP
    5,   # Plan Code
    6,   # Plan Name
    16,  # Deductible Amount ($)
    18,  # Out of Pocket Amount ($)
    24,  # Share Type (Copay / Coinsurance)
    28   # Amount ($)
}

TABS = ["HHIFPTX_PAR", "HHTX_NONPAR", "HHIFPFHTX_PAR"]

def run_audit():
    print("=" * 100)
    print("NON-COST-SHARE FIELD VERIFICATION AUDIT ACROSS 4 CORE PLANS")
    print("=" * 100)
    print(f"Total Columns Evaluated: 56 Non-Cost-Share Columns (out of 64 total)")
    print(f"Excluded Cost-Share Columns: {sorted(list(COST_SHARE_COLS))}")
    print(f"Networks Evaluated: {TABS}\n")
    
    summary_rows = []
    
    for plan_info in PLANS:
        code = plan_info["code"]
        name = plan_info["name"]
        ptype = plan_info["type"]
        pfile = plan_info["file"]
        bfile = plan_info["benchmark"]
        exp_ref = plan_info["expected_referral_yes"]
        
        print(f"--> AUDITING PLAN: {name} [{ptype}]")
        print(f"    Deliverable: {pfile.name}")
        print(f"    Benchmark:   {bfile.name}")
        
        wb_test = openpyxl.load_workbook(pfile, data_only=True)
        wb_bench = openpyxl.load_workbook(bfile, data_only=True)
        
        plan_total_cells = 0
        plan_matched_cells = 0
        plan_mismatches = []
        
        tab_stats = {}
        
        for tab in TABS:
            if tab not in wb_test.sheetnames or tab not in wb_bench.sheetnames:
                print(f"    [WARN] Tab {tab} missing in one of the workbooks!")
                continue
            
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
                
                # Compare all 56 non-cost-share columns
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
                        plan_mismatches.append((tab, r, c, ws_test.cell(row=10, column=c).value, s_b, s_t))
            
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
            print(f"      Tab: {tab:<14} | Cells: {tab_matched:>5}/{tab_total:>5} ({pct_tab:8.4f}%) | "
                  f"Ref 'Yes': {ref_yes_count:>3} (exp {exp_ref if tab=='HHIFPTX_PAR' else 0}) | "
                  f"Auth 'Yes': {auth_yes_count:>3} ($0: {auth_0_count:>3}, $2k: {auth_2k_count:>2})")
        
        overall_pct = (plan_matched_cells / plan_total_cells) * 100 if plan_total_cells > 0 else 0
        print(f"    --> Overall Non-Cost-Share Match: {plan_matched_cells}/{plan_total_cells} = {overall_pct:.4f}%\n")
        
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
        
        if plan_mismatches:
            print(f"    [FAIL] Found {len(plan_mismatches)} mismatches in {name}:")
            for m in plan_mismatches[:5]:
                print(f"      Tab {m[0]}, Row {m[1]}, Col {m[2]} ({m[3]}): Benchmark='{m[4]}' vs Test='{m[5]}'")
    
    df_summary = pd.DataFrame(summary_rows)
    print("=" * 100)
    print("EXECUTIVE VERIFICATION SUMMARY")
    print("=" * 100)
    print(df_summary.to_string(index=False))
    
    # Save scorecard
    scorecard_path = DOWNLOADS / "Non_Cost_Share_Fields_Verification_Scorecard.xlsx"
    df_summary.to_excel(scorecard_path, index=False)
    print(f"\n[Scorecard] Saved executive scorecard to: {scorecard_path}")

if __name__ == "__main__":
    run_audit()
