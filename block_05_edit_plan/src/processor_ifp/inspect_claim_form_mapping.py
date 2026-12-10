import pandas as pd

catalog_path = r"data/outputs/harbor_health/Harbor_Health_Universal_Determinant_to_Service_Mapping.xlsx"
df_map = pd.read_excel(catalog_path, sheet_name="Unique Determinants Mapping")
df_occ = pd.read_excel(catalog_path, sheet_name="Grid Occurrence Level Detail")

# Join occurrence claim form type with determinant mapping
merged = pd.merge(df_occ, df_map, on="Determinant ID", how="left")
print("Claim Form Type distribution across occurrences:")
print(merged["Claim Form Type"].value_counts())

print("\nSample occurrences with Claim Form Type and Market Schedule Row:")
sample_cols = ["Determinant ID", "Order", "Claim Form Type", "Market Schedule Row", "Care Setting / Subcategory"]
print(merged[sample_cols].drop_duplicates().head(25))
