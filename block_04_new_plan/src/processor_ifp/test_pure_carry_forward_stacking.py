import openpyxl

wb_app = openpyxl.load_workbook('C:/Users/HP/Downloads/Approved_Harbor_Health_Gold_1AS_Grid_HH_Review_11_8_26_Corrections needed.xlsx', data_only=True)
s_app = wb_app['HHIFPTX_PAR']

wb_base = openpyxl.load_workbook('C:/Users/HP/Downloads/IFP401.xlsx', data_only=True)
s_base = wb_base.active
base_headers = [c.value for c in s_base[1]]

did_b = base_headers.index('Determinant ID') + 1
ord_b = base_headers.index('Order') + 1
net_b = base_headers.index('Network') + 1
copay_b = base_headers.index('CoPay Statcking') + 1
coins_b = base_headers.index('CoInsurance Stacking') + 1

base_rows = {}
for r in range(2, s_base.max_row+1):
    net = s_base.cell(row=r, column=net_b).value
    if net == 'HHIFPTX_PAR':
        did = s_base.cell(row=r, column=did_b).value
        ord_v = s_base.cell(row=r, column=ord_b).value or 1
        base_rows[f"{did}_{ord_v}"] = {
            'copay': s_base.cell(row=r, column=copay_b).value,
            'coins': s_base.cell(row=r, column=coins_b).value
        }

headers_app = [s_app.cell(row=10, column=c).value for c in range(1, s_app.max_column+1)]
copay_app_idx = headers_app.index('Copay Stacking') + 1
coins_app_idx = headers_app.index('Co-insurance Stacking') + 1

copay_match = 0
coins_match = 0
total = 0

for r in range(11, s_app.max_row+1):
    did = s_app.cell(row=r, column=4).value
    ord_v = s_app.cell(row=r, column=26).value or 1
    k = f"{did}_{ord_v}"
    total += 1
    
    app_copay = s_app.cell(row=r, column=copay_app_idx).value
    app_coins = s_app.cell(row=r, column=coins_app_idx).value
    
    base_info = base_rows.get(k, {})
    raw_cp = base_info.get('copay')
    raw_ci = base_info.get('coins')
    
    carried_cp = 'Yes' if str(raw_cp).strip().lower() in ['true', 'yes', '1'] else None
    carried_ci = 'Yes' if str(raw_ci).strip().lower() in ['true', 'yes', '1'] else None
    
    if carried_cp == app_copay:
        copay_match += 1
    if carried_ci == app_coins:
        coins_match += 1

print(f"Total rows: {total}")
print(f"Pure baseline carry-forward Co-insurance Stacking match: {coins_match}/{total} ({coins_match/total*100:.1f}%)")
print(f"Pure baseline carry-forward Copay Stacking match: {copay_match}/{total} ({copay_match/total*100:.1f}%)")
