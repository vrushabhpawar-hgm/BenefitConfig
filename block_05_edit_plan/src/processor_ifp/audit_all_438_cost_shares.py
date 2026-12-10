"""
audit_all_438_cost_shares.py
============================
Audits EVERY SINGLE ONE OF THE 438 ROWS specifically for:
  - Column 24: Share Type (Co-payment / Co-insurance)
  - Column 28: Amount ($)
  - Column 03: Applies to Plan Deductible (Yes / None)
  - Column 04: Applies to Plan MOOP (Yes / None)

Compares Jennifer's Ground Truth vs Generated Deliverable across all 3 plans:
  1. Silver_5AS (Open Access / EPO)
  2. Silver_5A  (HMO Gatekeeper)
  3. Silver_6AS (Open Access / EPO - 94% CSR)
"""

import openpyxl
from pathlib import Path
import pandas as pd

DOWNLOADS = Path(r"C:\Users\HP\Downloads")

PLANS = [
    ("Silver_5AS", DOWNLOADS / "Harbor_Health_Silver_5AS_Grid_JenCreated.xlsx", DOWNLOADS / "Harbor_Health_Silver_5AS_ServiceLevel_2027_Grid.xlsx", "Open Access / EPO"),
    ("Silver_5A",  DOWNLOADS / "Harbor_Health_Silver_5A_Grid_JenCreated.xlsx",  DOWNLOADS / "Harbor_Health_Silver_5A_ServiceLevel_2027_Grid.xlsx",  "HMO Gatekeeper"),
    ("Silver_6AS", DOWNLOADS / "Harbor_Health_Silver_6AS_Grid_JenCreated.xlsx", DOWNLOADS / "Harbor_Health_Silver_6AS_ServiceLevel_2027_Grid.xlsx", "Open Access / EPO (94% CSR)")
]

COST_SHARE_COLS = [
    (24, "Share Type"),
    (28, "Amount ($)"),
    (3,  "Applies to Plan Deductible"),
    (4,  "Applies to Plan MOOP")
]

print("=" * 115)
print("AUDITING COST SHARE FIELDS ACROSS ALL 438 ROWS IN THE 3 JENNIFER BENCHMARKS")
print("=" * 115)

overall_summary = []

for plan_code, p_jen, p_gen, model_type in PLANS:
    wb_j = openpyxl.load_workbook(p_jen, data_only=True)
    wb_g = openpyxl.load_workbook(p_gen, data_only=True)
    
    ws_j = wb_j["HHIFPTX_PAR"]
    ws_g = wb_g["HHIFPTX_PAR"]
    
    col_results = {}
    plan_mismatches = []
    
    for col_idx, col_name in COST_SHARE_COLS:
        matched = 0
        total = 0
        for r in range(11, 449):
            total += 1
            v_j = ws_j.cell(row=r, column=col_idx).value
            v_g = ws_g.cell(row=r, column=col_idx).value
            
            s_j = str(v_j).strip() if v_j is not None else ""
            s_g = str(v_g).strip() if v_g is not None else ""
            
            m = False
            try:
                if float(s_j) == float(s_g):
                    m = True
            except:
                pass
            if not m and s_j.lower() == s_g.lower():
                m = True
                
            if m:
                matched += 1
            else:
                did = ws_j.cell(row=r, column=1).value
                plan_mismatches.append((col_name, r, did, s_j, s_g))
                
        pct = (matched / total) * 100
        col_results[col_name] = f"{matched}/{total} ({pct:.2f}%)"
        
    print(f"\n>>> PLAN: {plan_code} [{model_type}]")
    print(f"    Deliverable: {p_gen.name}")
    print(f"    Benchmark:   {p_jen.name}")
    for col_name, res in col_results.items():
        print(f"    {col_name:<30}: {res}")
    print(f"    Total Cost-Share Field Mismatches: {len(plan_mismatches)}")
    
    if plan_mismatches:
        print("    Mismatches detail:")
        for m in plan_mismatches:
            print(f"      Row {m[1]} ({m[2]}): {m[0]} -> Jen={m[3]!r} vs Gen={m[4]!r}")
            
    overall_summary.append({
        "Plan Code": plan_code,
        "Model Type": model_type,
        "Share Type (Col 24)": col_results["Share Type"],
        "Amount ($) (Col 28)": col_results["Amount ($)"],
        "Deductible (Col 3)": col_results["Applies to Plan Deductible"],
        "MOOP (Col 4)": col_results["Applies to Plan MOOP"],
        "Mismatches": len(plan_mismatches)
    })

print("\n" + "=" * 115)
print("EXECUTIVE COST-SHARE AUDIT SCORECARD")
print("=" * 115)
df_summary = pd.DataFrame(overall_summary)
print(df_summary.to_string(index=False))
