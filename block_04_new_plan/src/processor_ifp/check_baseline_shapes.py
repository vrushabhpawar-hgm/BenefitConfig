import pandas as pd

for p, name in [
    (r"C:\Users\HP\Downloads\IFP101.xls", "IFP101"),
    (r"C:\Users\HP\Downloads\IFP401.xlsx", "IFP401"),
    (r"C:\Users\HP\Downloads\IFP204.xlsx", "IFP204")
]:
    df = pd.read_excel(p)
    did_col = "Determinant ID" if "Determinant ID" in df.columns else df.columns[0]
    print(f"{name}: shape={df.shape}, unique dets={df[did_col].nunique()}, occurrences={len(df)}")
