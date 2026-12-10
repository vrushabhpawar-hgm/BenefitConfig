import pandas as pd

excel_path = r"data/outputs/harbor_health/Harbor_Health_2027_Grid_Mismatch_Report.xlsx"
df_all = pd.read_excel(excel_path, sheet_name="All Discrepancies", skiprows=2)
print("Total discrepancy rows:", len(df_all))
print("Columns:", df_all.columns.tolist())

# Inspect samples for Gold_1A HHIFPTX_PAR
df_g1 = df_all[(df_all["Plan Code"] == "Gold_1A") & (df_all["Network"] == "HHIFPTX_PAR")]
print("\nTop mismatched fields in Gold_1A HHIFPTX_PAR:")
print(df_g1["Field Name"].value_counts())

print("\nSample discrepancies for IsReferral:")
print(df_g1[df_g1["Field Name"] == "IsReferral"][["Determinant ID", "Order", "Field Name", "Approved Value", "Generated Value"]].head(10))

print("\nSample discrepancies for Amount ($):")
print(df_g1[df_g1["Field Name"] == "Amount ($)"][["Determinant ID", "Order", "Field Name", "Approved Value", "Generated Value"]].head(10))

print("\nSample discrepancies for Authorization Required (Y/N):")
print(df_g1[df_g1["Field Name"] == "Authorization Required (Y/N)"][["Determinant ID", "Order", "Field Name", "Approved Value", "Generated Value"]].head(10))

print("\nSample discrepancies for Copay Stacking:")
print(df_g1[df_g1["Field Name"] == "Copay Stacking"][["Determinant ID", "Order", "Field Name", "Approved Value", "Generated Value"]].head(10))
