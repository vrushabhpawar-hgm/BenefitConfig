import openpyxl

wb_app = openpyxl.load_workbook('C:/Users/HP/Downloads/Approved_Harbor_Health_Gold_1AS_Grid_HH_Review_11_8_26_Corrections needed.xlsx', data_only=True)
wb_gen = openpyxl.load_workbook('data/outputs/harbor_health/Harbor_Health_Gold_1AS_2027_Grid.xlsx', data_only=True)
wb_base = openpyxl.load_workbook('C:/Users/HP/Downloads/IFP401.xlsx', data_only=True)

s_app = wb_app['HHIFPTX_PAR']
s_gen = wb_gen['HHIFPTX_PAR']
s_base = wb_base.active

# Base mapping
base_headers = [c.value for c in s_base[1]]
did_b = base_headers.index('Determinant ID') + 1
ord_b = base_headers.index('Order') + 1
net_b = base_headers.index('Network') + 1
coins_b = base_headers.index('CoInsurance Stacking') + 1

base_rows = {}
for r in range(2, s_base.max_row+1):
    net = s_base.cell(row=r, column=net_b).value
    if net == 'HHIFPTX_PAR':
        did = s_base.cell(row=r, column=did_b).value
        ord_v = s_base.cell(row=r, column=ord_b).value or 1
        base_rows[f'{did}_{ord_v}'] = s_base.cell(row=r, column=coins_b).value

headers_app = [s_app.cell(row=10, column=c).value for c in range(1, s_app.max_column+1)]
headers_gen = [s_gen.cell(row=10, column=c).value for c in range(1, s_gen.max_column+1)]

coins_app_idx = headers_app.index('Co-insurance Stacking') + 1
coins_gen_idx = headers_gen.index('Co-insurance Stacking') + 1
did_idx = headers_app.index('DETERMINANT ID') + 1
ord_idx = headers_app.index('Order') + 1
name_idx = headers_app.index('Determinant Name') + 1

diffs = []
for r in range(11, s_app.max_row+1):
    did = s_app.cell(row=r, column=did_idx).value
    ord_v = s_app.cell(row=r, column=ord_idx).value or 1
    dname = s_app.cell(row=r, column=name_idx).value
    k = f'{did}_{ord_v}'
    
    app_val = s_app.cell(row=r, column=coins_app_idx).value
    gen_val = s_gen.cell(row=r, column=coins_gen_idx).value
    base_raw = base_rows.get(k)
    
    # Check normalized mismatch
    norm_app = 'Yes' if str(app_val).strip().lower() in ['yes', 'true', '1'] else None
    norm_gen = 'Yes' if str(gen_val).strip().lower() in ['yes', 'true', '1'] else None
    
    if norm_app != norm_gen:
        rev_11_8 = s_app.cell(row=r, column=1).value
        rev_11_5 = s_app.cell(row=r, column=3).value
        diffs.append({
            'key': k,
            'name': dname,
            'app': app_val,
            'gen': gen_val,
            'base': base_raw,
            'rev_11_8': rev_11_8,
            'rev_11_5': rev_11_5
        })

print(f"Total Co-insurance Stacking differences: {len(diffs)}\n")
for i, d in enumerate(diffs, 1):
    print(f"{i:02d}. {d['key']} ({d['name']})")
    print(f"    Approved='{d['app']}' | Generated='{d['gen']}' | Baseline='{d['base']}'")
    if d['rev_11_8'] or d['rev_11_5']:
        print(f"    11/8 Note: {repr(d['rev_11_8'])} | 11/5 Note: {repr(d['rev_11_5'])}")
