import openpyxl

wb_app = openpyxl.load_workbook('C:/Users/HP/Downloads/Approved_Harbor_Health_Gold_1AS_Grid_HH_Review_11_8_26_Corrections needed.xlsx', data_only=True)
wb_gen = openpyxl.load_workbook('data/outputs/harbor_health/Harbor_Health_Gold_1AS_2027_Grid.xlsx', data_only=True)
s_app = wb_app['HHIFPTX_PAR']
s_gen = wb_gen['HHIFPTX_PAR']

headers_app = [s_app.cell(row=10, column=c).value for c in range(1, s_app.max_column+1)]
headers_gen = [s_gen.cell(row=10, column=c).value for c in range(1, s_gen.max_column+1)]

c_idx_app = headers_app.index('Co-insurance Stacking') + 1
c_idx_gen = headers_gen.index('Co-insurance Stacking') + 1

def build_map(sheet, headers):
    did_col = headers.index('DETERMINANT ID') + 1
    ord_col = headers.index('Order') + 1
    rows_map = {}
    for r in range(11, sheet.max_row+1):
        did = sheet.cell(row=r, column=did_col).value
        ord_v = sheet.cell(row=r, column=ord_col).value or 1
        if did:
            rows_map[f'{did}_{ord_v}'] = {headers[c-1]: sheet.cell(row=r, column=c).value for c in range(1, len(headers)+1) if headers[c-1]}
    return rows_map

app_map = build_map(s_app, headers_app)
gen_map = build_map(s_gen, headers_gen)

diffs = []
for k, r_app in app_map.items():
    if k not in gen_map: continue
    r_gen = gen_map[k]
    v_a = r_app.get('Co-insurance Stacking')
    v_g = r_gen.get('Co-insurance Stacking')
    if v_a != v_g:
        diffs.append((k, r_app.get('Determinant Name'), v_a, v_g, r_app.get('HH Review 11/8/26'), r_app.get('HH Review 11/5/26')))

print(f"Total differences in Co-insurance Stacking: {len(diffs)}")
with_notes = [d for d in diffs if d[4] or d[5]]
without_notes = [d for d in diffs if not d[4] and not d[5]]

print(f"\n--- Differing rows WITH a Review Note ({len(with_notes)}) ---")
for d in with_notes:
    print(f"Key: {d[0]} ({d[1]}) | App: {d[2]} vs Gen: {d[3]}")
    print(f"   11/8: {repr(d[4])} | 11/5: {repr(d[5])}")

print(f"\n--- Differing rows WITHOUT a Review Note ({len(without_notes)}) ---")
for d in without_notes:
    print(f"Key: {d[0]} ({d[1]}) | App: {d[2]} vs Gen: {d[3]}")
