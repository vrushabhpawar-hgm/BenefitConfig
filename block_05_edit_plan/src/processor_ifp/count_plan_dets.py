import openpyxl
import pandas as pd

# Load IFP101
df_101 = pd.read_csv(r"C:\Users\HP\Downloads\IFP101.xls", sep="\t", encoding="utf-16le")
df_101.columns = [c.replace("=", "").replace('"', "").strip() for c in df_101.columns]
dets_101 = set(df_101["Determinant ID"].dropna().astype(str).str.replace('"', '').str.strip())
print(f"IFP101 unique determinants: {len(dets_101)}")

# Load IFP401
wb_401 = openpyxl.load_workbook(r"C:\Users\HP\Downloads\IFP401.xlsx", read_only=True)
ws_401 = wb_401.active
dets_401 = set()
for r in range(2, ws_401.max_row + 1):
    v = ws_401.cell(r, 1).value
    if v: dets_401.add(str(v).strip())
print(f"IFP401 unique determinants: {len(dets_401)}")

# Load IFP204
wb_204 = openpyxl.load_workbook(r"C:\Users\HP\Downloads\IFP204.xlsx", read_only=True)
ws_204 = wb_204.active
dets_204 = set()
for r in range(2, ws_204.max_row + 1):
    v = ws_204.cell(r, 1).value
    if v: dets_204.add(str(v).strip())
print(f"IFP204 unique determinants: {len(dets_204)}")
