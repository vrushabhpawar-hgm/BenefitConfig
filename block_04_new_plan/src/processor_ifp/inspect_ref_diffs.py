import pandas as pd

excel_path = r"data/outputs/harbor_health/Harbor_Health_2027_Grid_Mismatch_Report.xlsx"
df_all = pd.read_excel(excel_path, sheet_name="All Discrepancies", skiprows=2)
df_g1 = df_all[(df_all["Plan Code"] == "Gold_1A") & (df_all["Network"] == "HHIFPTX_PAR")]
df_ref = df_g1[df_g1["Field Name"] == "IsReferral"]
print(f"Total IsReferral diffs in Gold 1A HHIFPTX_PAR: {len(df_ref)}")
print(df_ref[["Determinant ID", "Order", "Approved Value", "Generated Value"]].head(25).to_string())
