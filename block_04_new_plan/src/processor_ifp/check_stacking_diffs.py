import openpyxl, sys
sys.path.insert(0, '.')
from src.processor_ifp.discrepancy_auditor import extract_sheet_rows_from_ws

app_file = r"C:\Users\HP\Downloads\Approved_Harbor_Health_Gold_1A_HH_Review_11_5_26 Updates from HAX.xlsx"
wb = openpyxl.load_workbook(app_file, data_only=True, read_only=True)
ws = wb['HHIFPTX_PAR']
_, app_rows = extract_sheet_rows_from_ws(ws)

import pandas as pd
df_101 = pd.read_csv(r"C:\Users\HP\Downloads\IFP101.xls", sep="\t", encoding="utf-16le")
df_101.columns = [c.replace("=", "").replace('"', "").strip() for c in df_101.columns]
base_par = df_101[df_101["Network"].str.replace('"', '').str.strip() == "HHIFPTX_PAR"]

base_stack = {}
for _, r in base_par.iterrows():
    did = str(r["Determinant ID"]).replace('"', '').replace('=', '').strip()
    ord_v = int(r.get("Order", 1)) if pd.notna(r.get("Order")) else 1
    stk = str(r.get("CoPay Statcking", "")).strip().lower()
    base_stack[(did, ord_v)] = "Yes" if stk in ["true", "yes", "1"] else None

diffs = []
for ar in app_rows:
    did = str(ar["DETERMINANT ID"]).strip()
    ord_v = int(ar.get("Order", 1)) if ar.get("Order") is not None else 1
    v_app = ar.get("Copay Stacking")
    norm_app = "Yes" if str(v_app).strip().lower() in ["yes", "true", "1"] else None
    
    # lookup
    b_val = base_stack.get((did, ord_v))
    if b_val is None:
        # try parent
        p_did = did.replace("_TIER", "").replace("_NO_PA", "")
        b_val = base_stack.get((p_did, ord_v)) or base_stack.get((p_did, 1))
        
    if norm_app != b_val:
        diffs.append((did, ord_v, b_val, norm_app))

print(f"Total Stacking diffs: {len(diffs)}")
for d in diffs[:15]:
    print(" ", d)
