import pandas as pd
df = pd.read_csv(r"C:\Users\HP\Downloads\IFP101.xls", sep="\t", encoding="utf-16le")
df.columns = [c.replace("=", "").replace('"', '').strip() for c in df.columns]
sub = df[df['Determinant ID'].str.contains('SURGERY_ASC_FACILITY_1_NO_PA', case=False, na=False)]
print(sub[['Determinant ID', 'Network', 'AuthRequired']].drop_duplicates())
