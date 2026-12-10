import pandas as pd

excel_path = r"data/outputs/harbor_health/Harbor_Health_2027_Grid_Mismatch_Report.xlsx"
df_bk = pd.read_excel(excel_path, sheet_name="Discrepancy Breakdown", skiprows=1)
df_g1 = df_bk[df_bk.iloc[:, 0] == "Gold_1A"]
print("Gold_1A Discrepancies by Field Name:")
print(df_g1.groupby(df_g1.columns[2])[df_g1.columns[4]].sum().sort_values(ascending=False))
