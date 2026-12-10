import sys
import pandas as pd
import openpyxl

# 1. Inspect IFP101.xls
df_101 = pd.read_csv(r'C:\Users\HP\Downloads\IFP101.xls', sep='\t', encoding='utf-16le')
df_101.columns = [c.replace('=', '').replace('"', '').strip() for c in df_101.columns]

print('=' * 90)
print('BASELINE FILE: C:\\Users\\HP\\Downloads\\IFP101.xls (Baseline for Harbor Health Gold 1A)')
print('=' * 90)
print(f'Total Rows: {len(df_101)}')
print(f'Total Columns: {len(df_101.columns)}')
nets = [str(x) for x in df_101['Network'].unique() if pd.notna(x)]
print(f'Networks Present: {nets}')
print('\nRows per Network:')
for n in nets:
    print(f'  - {n:20s}: {len(df_101[df_101["Network"] == n])} rows')

print('\nExact 61 Column Names in Baseline Database:')
for i, c in enumerate(df_101.columns, 1):
    print(f'  {i:2d}. {c}')

# Show 3 distinct determinants with full column values
print('\n' + '=' * 90)
print('SAMPLE RAW BASELINE ROWS FROM IFP101.XLS (HHIFPTX_PAR):')
print('=' * 90)

par_101 = df_101[df_101['Network'] == 'HHIFPTX_PAR']
for idx in [0, 15, 60]:
    r = par_101.iloc[idx]
    print(f"\n=== Row {idx+1}: {r.get('Determinant ID')} | Name: '{r.get('Determinant Name')}' | Order: {r.get('Order')} ===")
    for col in df_101.columns:
        val = r[col]
        if pd.notna(val) and str(val).strip() not in ['', 'nan', 'Unnamed: 61']:
            print(f"  {col:35s}: {val}")

# Also inspect IFP401.xlsx to show differences
print('\n' + '=' * 90)
print('BASELINE FILE: C:\\Users\\HP\\Downloads\\IFP401.xlsx (Baseline for Harbor Health Gold 1AS)')
print('=' * 90)
wb_401 = openpyxl.load_workbook(r'C:\Users\HP\Downloads\IFP401.xlsx', data_only=True)
ws_401 = wb_401.active
headers_401 = [str(ws_401.cell(1, c).value or '').strip() for c in range(1, ws_401.max_column + 1)]
print(f'Sheet Name: {ws_401.title}')
print(f'Total Rows: {ws_401.max_row}')
print(f'Total Columns: {len(headers_401)}')
print('Headers in IFP401.xlsx:', headers_401[:15], '...')

match_dme_401 = None
for r in range(2, ws_401.max_row + 1):
    net_val = ws_401.cell(r, headers_401.index('Network') + 1).value
    did_val = ws_401.cell(r, headers_401.index('Determinant ID') + 1).value
    if net_val == 'HHIFPTX_PAR' and did_val == 'DURABLE_MEDICAL_EQUIPMENT_1':
        match_dme_401 = {h: ws_401.cell(r, i + 1).value for i, h in enumerate(headers_401)}
        break

if match_dme_401:
    print("\nDME in IFP401 baseline (HHIFPTX_PAR):")
    for k in ['Determinant ID', 'Determinant Name', 'ShareType', 'Amount', 'AuthRequired', 'Auth Amount', 'Is Deductible', 'CoPay Statcking', 'CoInsurance Stacking', 'Is Ref Required']:
        print(f"  {k:30s}: {match_dme_401.get(k)}")
