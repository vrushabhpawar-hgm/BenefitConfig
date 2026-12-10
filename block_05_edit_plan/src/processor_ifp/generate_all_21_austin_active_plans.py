import sys, os, time
from pathlib import Path
import openpyxl
import pandas as pd

PROJECT_ROOT = Path(__file__).resolve().parent.parent.parent
sys.path.insert(0, str(PROJECT_ROOT))
from src.processor_ifp.unified_grid_engine import UnifiedBenefitGridEngine

ALL_21_ACTIVE_AUSTIN_PLANS = [
    # Gold HMO (Non-Standard)
    (2, "Gold_1A", "Harbor Health Gold 1A", "HMO (Standard On-Exchange)"),
    (3, "Gold_1AOFF", "Harbor Health Gold 1AOFF", "HMO (Off-Exchange)"),
    (4, "Gold_2A", "Harbor Health Gold 2A", "HMO (AI/AN $0 Cost Share)"),
    (5, "Gold_3A", "Harbor Health Gold 3A", "HMO (AI/AN Ltd Cost Share)"),
    
    # Silver HMO (Non-Standard)
    (7, "Silver_1AOFF", "Harbor Health Silver 1AOFF", "HMO (Off-Exchange)"),
    (8, "Silver_2A", "Harbor Health Silver 2A", "HMO (AI/AN $0 Cost Share)"),
    (9, "Silver_3A", "Harbor Health Silver 3A", "HMO (AI/AN Ltd Cost Share)"),
    (10, "Silver_4A", "Harbor Health Silver 4A", "HMO (CSR 73%)"),
    (11, "Silver_5A", "Harbor Health Silver 5A", "HMO (CSR 87%)"),
    (12, "Silver_6A", "Harbor Health Silver 6A", "HMO (CSR 94%)"),
    
    # Specialty Off-Exchange
    (23, "Silver_8AOFF", "Harbor Health Silver 8AOFF", "HMO (Off-Exchange)"),
    (25, "Platinum_PAOFF", "Harbor Health Platinum PAOFF", "HMO (Platinum 90% AV)"),
    
    # Gold Open Access / EPO
    (27, "Gold_1AS", "Harbor Health Gold 1AS", "Open Access (Standard On-Exchange)"),
    (28, "Gold_2AS", "Harbor Health Gold 2AS", "Open Access (AI/AN $0 Cost Share)"),
    (29, "Gold_3AS", "Harbor Health Gold 3AS", "Open Access (AI/AN Ltd Cost Share)"),
    
    # Silver Open Access / EPO
    (30, "Silver_1AS", "Harbor Health Silver 1AS", "Open Access (Base Silver)"),
    (31, "Silver_2AS", "Harbor Health Silver 2AS", "Open Access (AI/AN $0 Cost Share)"),
    (32, "Silver_3AS", "Harbor Health Silver 3AS", "Open Access (AI/AN Ltd Cost Share)"),
    (33, "Silver_4AS", "Harbor Health Silver 4AS", "Open Access (CSR 73%)"),
    (34, "Silver_5AS", "Harbor Health Silver 5AS", "Open Access (CSR 87%)"),
    (35, "Silver_6AS", "Harbor Health Silver 6AS", "Open Access (CSR 94%)")
]

def main():
    print("=" * 90)
    print("STARTING COMPLETE BATCH GENERATION FOR ALL 21 ACTIVE 2027 AUSTIN RCSR PLANS")
    print(f"Total Plans in Queue: {len(ALL_21_ACTIVE_AUSTIN_PLANS)}")
    print("=" * 90)
    
    engine = UnifiedBenefitGridEngine()
    scorecard = []
    t_start = time.time()
    
    for idx, (col_idx, pcode, pname, pmodel) in enumerate(ALL_21_ACTIVE_AUSTIN_PLANS, 1):
        t0 = time.time()
        print(f"\n>>> [{idx:2d}/21] GENERATING: {pname} ({pcode}) | Col {col_idx} | {pmodel} <<<")
        
        try:
            out_path = engine.generate_grid_for_plan(pcode)
            elapsed = time.time() - t0
            
            # Audit the generated grid
            wb = openpyxl.load_workbook(out_path, data_only=True)
            ws = wb['HHIFPTX_PAR']
            
            ded_ind = ws.cell(6, 2).value
            ded_fam = ws.cell(6, 3).value
            moop_ind = ws.cell(7, 2).value
            moop_fam = ws.cell(7, 3).value
            
            scorecard.append({
                "Col": col_idx,
                "Plan Code": pcode,
                "Plan Name": pname,
                "Model": pmodel,
                "Deductible (Ind/Fam)": f"${int(ded_ind):,} / ${int(ded_fam):,}" if ded_ind is not None else "-",
                "MOOP (Ind/Fam)": f"${int(moop_ind):,} / ${int(moop_fam):,}" if moop_ind is not None else "-",
                "Elapsed (s)": round(elapsed, 1),
                "Status": "PASS"
            })
            print(f"    SUCCESS in {elapsed:.1f}s -> Saved & Deployed to Downloads")
        except Exception as e:
            print(f"    ERROR for {pname}: {e}")
            scorecard.append({
                "Col": col_idx, "Plan Code": pcode, "Plan Name": pname, "Model": pmodel,
                "Deductible (Ind/Fam)": "ERROR", "MOOP (Ind/Fam)": "ERROR", "Elapsed (s)": 0, "Status": f"FAIL: {e}"
            })

    total_time = time.time() - t_start
    print("\n" + "=" * 90)
    print(f"ALL 21 ACTIVE PLANS PROCESSED IN {total_time:.1f}s ({total_time/60:.2f} min)")
    print("=" * 90)
    
    df_sc = pd.DataFrame(scorecard)
    sc_file = r"C:\Users\HP\Downloads\Harbor_Health_All_21_Active_Plans_Production_Scorecard.xlsx"
    df_sc.to_excel(sc_file, index=False)
    print(f"Saved Complete Portfolio Scorecard to: {sc_file}\n")
    print(df_sc.to_string())

if __name__ == '__main__':
    main()
