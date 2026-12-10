import pandas as pd
df = pd.read_csv(r"C:\Users\HP\Downloads\IFP101.xls", sep="\t", encoding="utf-16le")
df.columns = [c.replace("=", "").replace('"', '').strip() for c in df.columns]
nopas = df[df['Determinant ID'].str.contains('_NO_PA', case=False, na=False)]['Determinant ID'].unique()
print("Determinants with _NO_PA already in baseline IFP101:")
for d in nopas[:15]:
    print(" ", d)
