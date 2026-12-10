import openpyxl
import pandas as pd

p = r'C:\Users\HP\Downloads\Harbor_Health_Silver_6A_2027_Grid.xlsx'
wb = openpyxl.load_workbook(p, data_only=True)
ws = wb['HHIFPTX_PAR']

# Load baseline for S6
b_path = 'data/inputs/harbor_health/archive_baselines/BenefitIndexItem_Result11_12_2026 (9).xls'
df_base = pd.read_csv(b_path, sep='\t', encoding='utf-16le')
cols = [c.replace('=', '').replace('"', '').strip() for c in df_base.columns]
df_base.columns = cols
for c in df_base.columns:
    df_base[c] = df_base[c].astype(str).str.replace('=', '').str.replace('"', '').str.strip()
par_base = df_base[df_base['Network'] == 'HHIFPTX_PAR']
base_dids = set(par_base['Determinant ID'].unique())

# Also check approved workbooks
app_files = {
    'Gold 1AS': r'C:\Users\HP\Downloads\Approved_Harbor_Health_Gold_1AS_Grid_HH_Review_11_8_26_Corrections needed.xlsx',
    'Gold 1A': r'C:\Users\HP\Downloads\Approved_Harbor_Health_Gold_1A_HH_Review_11_5_26 Updates from HAX.xlsx',
    'Silver 4A': r'C:\Users\HP\Downloads\Approved_Harbor_Health_Silver_4A_Grid_11_8_26.xlsx'
}
app_dids = {}
for name, fp in app_files.items():
    wb_a = openpyxl.load_workbook(fp, data_only=True)
    ws_a = wb_a['HHIFPTX_PAR']
    app_dids[name] = set(ws_a.cell(r, 4).value for r in range(11, ws_a.max_row + 1) if ws_a.cell(r, 4).value)

# Inspect highlighted DIDs in Silver 6A
hl_dids = []
for r in range(11, ws.max_row + 1):
    c_did = ws.cell(r, 4)
    fill = c_did.fill
    if fill and str(getattr(fill.start_color, 'rgb', '')) == 'FFF9CB9C':
        hl_dids.append((r, c_did.value, ws.cell(r, 5).value))

print(f'Total highlighted DID cells: {len(hl_dids)}')
unique_hl_dids = set(x[1] for x in hl_dids)
print(f'Unique highlighted DIDs: {len(unique_hl_dids)}')

in_base = [d for d in unique_hl_dids if d in base_dids]
not_in_base = [d for d in unique_hl_dids if d not in base_dids]
print(f'Highlighted DIDs in 2026 Baseline: {len(in_base)}')
print(f'Highlighted DIDs NOT in 2026 Baseline: {len(not_in_base)}')

print('\nSample highlighted DIDs NOT in 2026 baseline:')
for d in not_in_base[:20]:
    print(' ', d)

print('\nSample highlighted DIDs that ARE in 2026 baseline:')
for d in in_base[:20]:
    print(' ', d)
