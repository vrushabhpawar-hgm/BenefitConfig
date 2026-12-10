import glob
import pandas as pd
import openpyxl

print("=== BASELINE ARCHIVES ===")
files = glob.glob(r'data/inputs/harbor_health/archive_baselines/*.xls')
for f in files[:3]:
    df = pd.read_csv(f, sep='\t', encoding='utf-16le')
    df.columns = [c.replace('=', '').replace('"', '').strip() for c in df.columns]
    req_col = df['AuthRequired'].astype(str).str.replace('=', '').str.replace('"', '').str.strip()
    amt_col = df['Auth Amount'].astype(str).str.replace('=', '').str.replace('"', '').str.strip()
    
    pairs = df.groupby([req_col, amt_col]).size().reset_index(name='count')
    print(f"\nFile: {f}")
    print(pairs.head(10))

print("\n=== APPROVED WORKBOOKS ===")
app_files = glob.glob(r'C:\Users\HP\Downloads\*Approved*.xlsx')
for af in app_files:
    wb = openpyxl.load_workbook(af, data_only=True)
    ws = wb['HHIFPTX_PAR']
    headers = [ws.cell(10, c).value for c in range(1, min(ws.max_column+1, 80))]
    areq_idx = headers.index('Authorization Required (Y/N)') + 1 if 'Authorization Required (Y/N)' in headers else None
    aamt_idx = headers.index('Authorization Amount ($)') + 1 if 'Authorization Amount ($)' in headers else None
    
    pairs = {}
    for r in range(11, ws.max_row+1):
        req = ws.cell(r, areq_idx).value if areq_idx else None
        amt = ws.cell(r, aamt_idx).value if aamt_idx else None
        pairs[(req, amt)] = pairs.get((req, amt), 0) + 1
    print(f"\nApproved: {af}")
    for p, c in sorted(pairs.items(), key=lambda x: -x[1])[:8]:
        print(f"  {p}: {c}")
