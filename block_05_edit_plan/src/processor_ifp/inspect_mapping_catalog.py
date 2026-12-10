import pandas as pd

catalog_path = r"data/outputs/harbor_health/Harbor_Health_Universal_Determinant_to_Service_Mapping.xlsx"
df_map = pd.read_excel(catalog_path, sheet_name="Unique Determinants Mapping")
print("Total rows:", len(df_map))
print(df_map.head(15)[["Determinant ID", "Determinant Name", "Market Schedule Row", "Care Setting / Subcategory", "Benefit Status"]])

# Check distribution of Market Schedule Row
print("\nMarket Schedule Row counts:")
print(df_map["Market Schedule Row"].value_counts().head(20))
