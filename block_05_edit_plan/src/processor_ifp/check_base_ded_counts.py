import pandas as pd
import openpyxl

# 101
df_101 = pd.read_csv(r"C:\Users\HP\Downloads\IFP101.xls", sep="\t", encoding="utf-16le")
df_101.columns = [c.replace("=", "").replace('"', "").strip() for c in df_101.columns]
print("IFP101 'Is Deductible' value counts:")
print(df_101["Is Deductible"].astype(str).str.replace('"', '').value_counts())

# 401
wb_401 = openpyxl.load_workbook(r"C:\Users\HP\Downloads\IFP401.xlsx", data_only=True)
ws_401 = wb_401.active
headers_401 = [str(ws_401.cell(1, c).value or '').strip() for c in range(1, ws_401.max_column + 1)]
idx_ded = headers_401.index("Is Deductible") + 1
vals_401 = [str(ws_401.cell(r, idx_ded).value) for r in range(2, ws_401.max_row + 1)]
print("\nIFP401 'Is Deductible' value counts:")
print(pd.Series(vals_401).value_counts())

# 204
wb_204 = openpyxl.load_workbook(r"C:\Users\HP\Downloads\IFP204.xlsx", data_only=True)
ws_204 = wb_204.active
headers_204 = [str(ws_204.cell(1, c).value or '').strip() for c in range(1, ws_204.max_column + 1)]
idx_ded_204 = headers_204.index("Is Deductible") + 1
vals_204 = [str(ws_204.cell(r, idx_ded_204).value) for r in range(2, ws_204.max_row + 1)]
print("\nIFP204 'Is Deductible' value counts:")
print(pd.Series(vals_204).value_counts())
