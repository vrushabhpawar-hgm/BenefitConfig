import openpyxl
import os
import pandas as pd
from collections import defaultdict

wb_sme = openpyxl.load_workbook(r'C:\Users\HP\Downloads\Harbor_Health_Silver_6A_SME_Reviewed_Peach_Highlights.xlsx', data_only=True)
wb_gen = openpyxl.load_workbook(r'C:\Users\HP\Downloads\Harbor_Health_Silver_6A_2027_Grid.xlsx', data_only=True)

ws_sme = wb_sme['HHIFPTX_PAR']
ws_gen = wb_gen['HHIFPTX_PAR']

total_rows = ws_gen.max_row - 10

fields_to_check = [
    'DETERMINANT ID', 'Determinant Name', 'Share Type', 'Amount ($)',
    'Applies to Plan Deductible', 'Applies to Plan MOOP',
    'Authorization Required (Y/N)', 'Member Responsible (Y/N)',
    'IsReferral', 'Status', 'Primary Limit Value', 'Primary Limit Type',
    'Plan Code', 'Network', 'Order', 'Quantity Basis', 'Claim Form Type'
]

col_map_sme = {ws_sme.cell(10, c).value: c for c in range(1, ws_sme.max_column + 1) if ws_sme.cell(10, c).value}
col_map_gen = {ws_gen.cell(10, c).value: c for c in range(1, ws_gen.max_column + 1) if ws_gen.cell(10, c).value}

field_stats = {f: {'match': 0, 'diff': 0, 'diff_examples': []} for f in fields_to_check}

for r in range(11, ws_gen.max_row + 1):
    did = ws_gen.cell(r, col_map_gen['DETERMINANT ID']).value
    for f in fields_to_check:
        c_s = col_map_sme.get(f)
        c_g = col_map_gen.get(f)
        v_s = ws_sme.cell(r, c_s).value if c_s else None
        v_g = ws_gen.cell(r, c_g).value if c_g else None
        
        # normalize
        if f == 'Amount ($)':
            try: v_s = float(v_s) if v_s is not None else None
            except: pass
            try: v_g = float(v_g) if v_g is not None else None
            except: pass
        else:
            v_s = str(v_s).strip() if v_s is not None else ''
            v_g = str(v_g).strip() if v_g is not None else ''
            if v_s in ['None', 'nan']: v_s = ''
            if v_g in ['None', 'nan']: v_g = ''
            
        if v_s == v_g:
            field_stats[f]['match'] += 1
        else:
            field_stats[f]['diff'] += 1
            if len(field_stats[f]['diff_examples']) < 3:
                field_stats[f]['diff_examples'].append((r, did, v_s, v_g))

print('=' * 85)
print('FULL-GRID COMPREHENSIVE FIELD AUDIT ACROSS ALL 438 ROWS (HHIFPTX_PAR)')
print('=' * 85)
print(f"{'Field Name':<30} | {'Matches':<10} | {'Diffs':<8} | {'Match %':<10} | {'Status'}")
print('-' * 85)
for f, s in field_stats.items():
    pct = (s['match'] / total_rows) * 100
    res = '100.0% PASS' if s['diff'] == 0 else f"{s['diff']} DIFFS"
    print(f"{f:<30} | {s['match']:<10} | {s['diff']:<8} | {pct:<9.1f}% | {res}")

print('\n' + '=' * 85)
print('SUMMARY OF ALL 438 DETERMINANT OCCURRENCE ROWS:')
print('=' * 85)
print(f"Total Occurrence Rows in Generated Grid: {total_rows}")
print(f"Active 2027 Participating Networks Generated: {len([s for s in wb_gen.sheetnames if 'PAR' in s])}")
for sname in wb_gen.sheetnames:
    ws = wb_gen[sname]
    print(f"  Network Sheet: {sname:<18} | Total Rows: {ws.max_row} | Data Rows: {ws.max_row - 10}")

# Let's inspect rows 11 to 30 of all 438 rows to show the full grid structure
print('\n' + '=' * 85)
print('SAMPLE FULL-GRID EXCERPT (ROWS 11 - 35 OF 438):')
print('=' * 85)
print(f"{'Row':<4} | {'Determinant ID':<32} | {'ST':<12} | {'Amt':<6} | {'Ded':<4} | {'Ref':<4} | {'Auth':<5} | {'Limit':<15}")
print('-' * 85)
for r in range(11, 36):
    did = str(ws_gen.cell(r, col_map_gen['DETERMINANT ID']).value or '').strip()
    st = str(ws_gen.cell(r, col_map_gen['Share Type']).value or '').strip()
    amt = str(ws_gen.cell(r, col_map_gen['Amount ($)']).value or '').strip()
    ded = str(ws_gen.cell(r, col_map_gen['Applies to Plan Deductible']).value or '-').strip()
    ref = str(ws_gen.cell(r, col_map_gen['IsReferral']).value or '-').strip()
    auth = str(ws_gen.cell(r, col_map_gen['Authorization Required (Y/N)']).value or '-').strip()
    lim_v = ws_gen.cell(r, col_map_gen['Primary Limit Value']).value
    lim_t = ws_gen.cell(r, col_map_gen['Primary Limit Type']).value
    lim = f"{lim_v} {lim_t}" if lim_v else "-"
    print(f"{r:<4} | {did:<32} | {st:<12} | {amt:<6} | {ded:<4} | {ref:<4} | {auth:<5} | {lim:<15}")

print(f"... and {total_rows - 25} more rows across the full 438-occurrence grid.")
