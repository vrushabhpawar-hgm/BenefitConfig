import openpyxl
import pandas as pd

# Load Approved
wb_app = openpyxl.load_workbook(r'C:\Users\HP\Downloads\Approved_Harbor_Health_Gold_1A_HH_Review_11_5_26 Updates from HAX.xlsx', data_only=True)
ws_app = wb_app['HHIFPTX_PAR']
app_map = {}
for r in range(11, ws_app.max_row + 1):
    did = ws_app.cell(r, 5).value
    ord_v = ws_app.cell(r, 27).value
    c_stack = ws_app.cell(r, 25).value
    ci_stack = ws_app.cell(r, 26).value
    if did: app_map[(did, ord_v)] = (c_stack, ci_stack)

# Load baseline IFP101
df = pd.read_csv(r'C:\Users\HP\Downloads\IFP101.xls', sep='\t', encoding='utf-16le')
df.columns = [c.replace('=', '').replace('"', '').strip() for c in df.columns]
for col in ['Network', 'Determinant ID', 'Order', 'CoPay Statcking', 'CoInsurance Stacking']:
    if col in df.columns:
        df[col] = df[col].astype(str).str.replace('=', '').str.replace('"', '').str.strip()
df_par = df[df['Network'] == 'HHIFPTX_PAR']

matches_c = 0
matches_ci = 0
total = 0
for k, (app_c, app_ci) in app_map.items():
    did, ord_v = k
    m = df_par[(df_par['Determinant ID'] == did) & (df_par['Order'] == str(ord_v))]
    if len(m) > 0:
        total += 1
        b_c = m['CoPay Statcking'].values[0]
        b_ci = m['CoInsurance Stacking'].values[0]
        c_val = 'Yes' if str(b_c).lower() in ['true', 'yes', '1'] else None
        ci_val = 'Yes' if str(b_ci).lower() in ['true', 'yes', '1'] else None
        if c_val == app_c: matches_c += 1
        if ci_val == app_ci: matches_ci += 1

print(f'Total occurrences evaluated: {total}')
print(f'Copay Stacking Match: {matches_c}/{total} ({matches_c/total*100:.2f}%)')
print(f'Coinsurance Stacking Match: {matches_ci}/{total} ({matches_ci/total*100:.2f}%)')
