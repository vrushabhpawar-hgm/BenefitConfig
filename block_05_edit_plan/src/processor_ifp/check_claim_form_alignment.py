import pandas as pd

catalog_path = r"data/outputs/harbor_health/Harbor_Health_Universal_Determinant_to_Service_Mapping.xlsx"
df_occ = pd.read_excel(catalog_path, sheet_name="Grid Occurrence Level Detail")

# Inspect determinants where claim form is HCFA vs UB vs Outpatient
print("Cross-tab of Claim Form Type vs Market Service Category:")
ct = pd.crosstab(df_occ["Claim Form Type"], df_occ["Market Service Category"])
print(ct)

# Check specifically determinants with 'FACILITY' or 'OPH' or 'ASC' or 'SURGERY' in their ID
print("\nCheck determinants with SURGERY:")
surgery_dets = df_occ[df_occ["Determinant ID"].str.contains("SURGERY", case=False, na=False)]
print(surgery_dets[["Determinant ID", "Occurrence Order", "Claim Form Type", "Market Schedule Row", "Market Service Category"]].drop_duplicates())
