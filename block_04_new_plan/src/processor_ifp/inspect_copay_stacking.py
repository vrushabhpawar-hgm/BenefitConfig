import openpyxl

wb_app = openpyxl.load_workbook('C:/Users/HP/Downloads/Approved_Harbor_Health_Gold_1AS_Grid_HH_Review_11_8_26_Corrections needed.xlsx', data_only=True)
wb_gen = openpyxl.load_workbook('data/outputs/harbor_health/Harbor_Health_Gold_1AS_2027_Grid.xlsx', data_only=True)
s_app = wb_app['HHIFPTX_PAR']
s_gen = wb_gen['HHIFPTX_PAR']

headers_app = [s_app.cell(row=10, column=c).value for c in range(1, s_app.max_column+1)]
headers_gen = [s_gen.cell(row=10, column=c).value for c in range(1, s_gen.max_column+1)]

c_idx_app = headers_app.index('Copay Stacking') + 1
c_idx_gen = headers_gen.index('Copay Stacking') + 1

wb_base = openpyxl.load_workbook('C:/Users/HP/Downloads/IFP401.xlsx', data_only=True)
s_base = wb_base.active
base_headers = [c.value for c in s_base[1]]
did_b = base_headers.index('Determinant ID') + 1
ord_b = base_headers.index('Order') + 1
net_b = base_headers.index('Network') + 1
copay_stk_b = base_headers.index('CoPay Statcking') + 1

base_map = {}
for r in range(2, s_base.max_row+1):
    net = s_base.cell(row=r, column=net_b).value
    if net == 'HHIFPTX_PAR':
        did = s_base.cell(row=r, column=did_b).value
        ord_v = s_base.cell(row=r, column=ord_b).value or 1
        base_map[f'{did}_{ord_v}'] = s_base.cell(row=r, column=copay_stk_b).value

diffs = []
for r in range(11, s_app.max_row+1):
    did = s_app.cell(row=r, column=4).value
    ord_v = s_app.cell(row=r, column=26).value or 1
    k = f'{did}_{ord_v}'
    v_app = s_app.cell(row=r, column=c_idx_app).value
    v_gen = s_gen.cell(row=r, column=c_idx_gen).value
    if v_app != v_gen:
        v_base = base_map.get(k)
        diffs.append((k, v_app, v_gen, v_base))

print(f"Total Copay Stacking diffs: {len(diffs)}")
for d in diffs[:15]:
    print(f"Key: {d[0]} | Approved: {d[1]} | Generated: {d[2]} | Baseline: {d[3]}")
