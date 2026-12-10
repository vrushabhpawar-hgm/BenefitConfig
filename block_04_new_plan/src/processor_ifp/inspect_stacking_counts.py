import openpyxl, sys
sys.path.insert(0, '.')
from src.processor_ifp.discrepancy_auditor import extract_sheet_rows_from_ws

app_file = r"C:\Users\HP\Downloads\Approved_Harbor_Health_Gold_1A_HH_Review_11_5_26 Updates from HAX.xlsx"
wb = openpyxl.load_workbook(app_file, data_only=True, read_only=True)
ws = wb['HHIFPTX_PAR']
_, rows = extract_sheet_rows_from_ws(ws)

import pandas as pd
df_app = pd.DataFrame(rows)
print("Approved Copay Stacking counts:")
print(df_app['Copay Stacking'].value_counts(dropna=False))
print("\nApproved Coinsurance Stacking counts:")
print(df_app['Coinsurance Stacking'].value_counts(dropna=False))

# Check baseline IFP101
df_101 = pd.read_csv(r"C:\Users\HP\Downloads\IFP101.xls", sep="\t", encoding="utf-16le")
df_101.columns = [c.replace("=", "").replace('"', "").strip() for c in df_101.columns]
base_par = df_101[df_101["Network"].str.replace('"', '').str.strip() == "HHIFPTX_PAR"]
print("\nBaseline IFP101 CoPay Statcking counts:")
print(base_par['CoPay Statcking'].value_counts(dropna=False))
print("\nBaseline IFP101 CoInsurance Stacking counts:")
print(base_par['CoInsurance Stacking'].value_counts(dropna=False))
