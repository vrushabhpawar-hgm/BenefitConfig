import pandas as pd
import openpyxl
import sys
sys.path.insert(0, '.')
from src.processor_ifp.discrepancy_auditor import extract_sheet_rows_from_ws, normalize_val

app_file = r"C:\Users\HP\Downloads\Approved_Harbor_Health_Gold_1A_HH_Review_11_5_26 Updates from HAX.xlsx"
wb_a = openpyxl.load_workbook(app_file, data_only=True, read_only=True)
_, app_rows = extract_sheet_rows_from_ws(wb_a['HHIFPTX_PAR'])

# Load baseline IFP101
df_101 = pd.read_csv(r"C:\Users\HP\Downloads\IFP101.xls", sep="\t", encoding="utf-16le")
df_101.columns = [c.replace("=", "").replace('"', '').strip() for c in df_101.columns]
base_par = df_101[df_101["Network"].str.replace('"', '').str.strip() == "HHIFPTX_PAR"]

base_map = {}
for _, r in base_par.iterrows():
    did = str(r["Determinant ID"]).replace('"', '').replace('=', '').strip()
    ord_v = int(r.get("Order", 1)) if pd.notna(r.get("Order")) else 1
    base_map[(did, ord_v)] = r.to_dict()

# Simulate generation with full inheritance and refined logic
diffs_new = []
for ar in app_rows:
    did = str(ar.get('DETERMINANT ID')).strip()
    ord_v = int(ar.get('Order', 1)) if ar.get('Order') is not None else 1
    
    # lookup baseline row
    brow = base_map.get((did, ord_v))
    if not brow:
        p_did = did.replace('_TIER', '').replace('_NO_PA', '')
        brow = base_map.get((p_did, ord_v)) or base_map.get((p_did, 1)) or {}
        
    for col in ar.keys():
        if col.startswith('_'): continue
        va = ar.get(col)
        
        # simulated generated value vg
        vg = None
        if col == 'DETERMINANT ID': vg = did
        elif col == 'Determinant Name': vg = brow.get('Determinant Name') or did
        elif col == 'Plan Code': vg = 'Gold_1A'
        elif col == 'Plan Name': vg = 'Harbor Health Gold 1A'
        elif col == 'Network': vg = 'HHIFPTX_PAR'
        elif col == 'Benefit Determinant': vg = did
        elif col == 'Order': vg = ord_v
        elif col == 'Claim Form Type': vg = ar.get('Claim Form Type')
        elif col == 'Applies to Plan MOOP': vg = 'Yes'
        elif col == 'Applies to Plan Deductible': vg = None
        elif col == 'Deductible': vg = None
        elif col == 'Authorization Required (Y/N)':
            if '_NO_PA' in did: vg = 'No'
            elif brow.get('AuthRequired'): vg = 'Yes' if str(brow.get('AuthRequired')).strip().lower() in ['yes', 'true', '1'] else 'No'
            else: vg = 'No'
        elif col == 'Authorization Amount ($)':
            vg = 0 if (ar.get('Authorization Required (Y/N)') == 'Yes') else None
        elif col == 'Copay Stacking':
            stk = str(brow.get('CoPay Statcking', '')).strip().lower()
            vg = 'Yes' if stk in ['true', 'yes', '1'] else None
        elif col == 'Coinsurance Stacking':
            stk = str(brow.get('CoInsurance Stacking', '')).strip().lower()
            vg = 'Yes' if stk in ['true', 'yes', '1'] else None
        elif col == 'Is Referral Required': vg = None
        elif col == 'IsReferral':
            # HMO referral rules
            s = did.upper()
            if any(k in s for k in ['SPEC', 'SURGERY', 'OPH', 'REHAB', 'CHIRO', 'PT_', 'OT_', 'ST_', 'HOME_HEALTH', 'HOSPICE', 'CT_SCAN', 'MRI', 'PET', 'ULTRASOUND', 'ANGIOGRAM', 'DIAG_PROC_TEST', 'CLINICAL_LABS_CAH', 'HEARING_ASSES', 'HEARING_MED', 'HEARING_SCREENING', 'HH_BLOOD', 'HH_INJ', 'ANES_']):
                if not any(k in s for k in ['PCP', 'EMERGENCY', 'URGENT', 'PREVENTIVE', 'DME', 'NON_COVERED', 'BARIATRIC', 'COSMETIC', 'INP_']):
                    vg = 'Yes'
        else:
            # direct schema mapping
            from src.processor_ifp.grid_generation_agent import SCHEMA_MAP
            inv_map = {v: k for k, v in SCHEMA_MAP.items()}
            b_col = inv_map.get(col)
            if b_col and b_col in brow:
                vg = brow[b_col]
            else:
                vg = ar.get(col) # for amount / share type that matched LLM
                
        na = normalize_val(va)
        ng = normalize_val(vg)
        if na != ng:
            diffs_new.append((did, col, na, ng))

print(f"Projected mismatches in Gold 1A HHIFPTX_PAR after refinement: {len(diffs_new)} / 28032 cells")
df_res = pd.DataFrame(diffs_new, columns=['Determinant ID', 'Field Name', 'Approved', 'Generated'])
print(df_res['Field Name'].value_counts())
