import sys
from pathlib import Path
sys.path.insert(0, '.')
sys.path.insert(0, './src')
import pandas as pd
import openpyxl

app_file = r"C:\Users\HP\Downloads\Approved_Harbor_Health_Gold_1A_HH_Review_11_5_26 Updates from HAX.xlsx"
wb_app = openpyxl.load_workbook(app_file, data_only=True, read_only=True)
ws_app = wb_app["HHIFPTX_PAR"]

from src.processor_ifp.discrepancy_auditor import extract_sheet_rows_from_ws

_, app_rows = extract_sheet_rows_from_ws(ws_app)
print(f"Loaded {len(app_rows)} approved rows.")

# Load baseline IFP101
df_101 = pd.read_csv(r"C:\Users\HP\Downloads\IFP101.xls", sep="\t", encoding="utf-16le")
df_101.columns = [c.replace("=", "").replace('"', "").strip() for c in df_101.columns]
base_par = df_101[df_101["Network"].str.replace('"', '').str.strip() == "HHIFPTX_PAR"]

base_ref_map = {}
for _, r in base_par.iterrows():
    did = str(r["Determinant ID"]).replace('"', '').strip()
    ord_v = int(r.get("Order", 1)) if pd.notna(r.get("Order")) else 1
    ref = r.get("Is Ref Required")
    base_ref_map[(did, ord_v)] = str(ref).strip() if pd.notna(ref) else None

matches = 0
diffs = []
for ar in app_rows:
    did = str(ar["DETERMINANT ID"]).strip()
    ord_v = int(ar.get("Order", 1)) if ar.get("Order") is not None else 1
    v_app = ar.get("IsReferral")
    v_base = base_ref_map.get((did, ord_v))
    
    # Normalize
    norm_app = "Yes" if str(v_app).strip().lower() in ["yes", "true", "1", "y"] else ("No" if str(v_app).strip().lower() in ["no", "false", "0", "n"] else None)
    norm_base = "Yes" if str(v_base).strip().lower() in ["yes", "true", "1", "y"] else ("No" if str(v_base).strip().lower() in ["no", "false", "0", "n"] else None)
    
    if norm_app == norm_base:
        matches += 1
    else:
        diffs.append((did, ord_v, norm_base, norm_app, v_app))

print(f"Baseline carry-forward match with Approved IsReferral: {matches} / {len(app_rows)} ({matches/len(app_rows)*100:.2f}%)")
print(f"Total diffs: {len(diffs)}")
if diffs:
    print("Sample diffs (did, ord, base, app, raw_app):")
    for d in diffs[:10]:
        print(" ", d)
