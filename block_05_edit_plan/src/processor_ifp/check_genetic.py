import pandas as pd
df = pd.read_csv(r"C:\Users\HP\Downloads\IFP101.xls", sep="\t", encoding="utf-16le")
df.columns = [c.replace("=", "").replace('"', '').strip() for c in df.columns]
sub = df[df['Determinant ID'].str.contains('GENETIC_TEST_LABS', case=False, na=False)]
print(sub[['Determinant ID', 'Network', 'Order', 'Amount', 'ShareType', 'AuthRequired']].drop_duplicates())
