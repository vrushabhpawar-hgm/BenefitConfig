import openpyxl

wb_app = openpyxl.load_workbook('C:/Users/HP/Downloads/Approved_Harbor_Health_Gold_1AS_Grid_HH_Review_11_8_26_Corrections needed.xlsx', data_only=True)
wb_gen = openpyxl.load_workbook('data/outputs/harbor_health/Harbor_Health_Gold_1AS_2027_Grid.xlsx', data_only=True)

s_app = wb_app['HHIFPTX_PAR']
s_gen = wb_gen['HHIFPTX_PAR']

def build_map(sheet, header_row=10):
    headers = [sheet.cell(row=header_row, column=c).value for c in range(1, sheet.max_column+1)]
    did_col = headers.index('DETERMINANT ID') + 1
    ord_col = headers.index('Order') + 1
    rows_map = {}
    for r in range(header_row+1, sheet.max_row+1):
        did = sheet.cell(row=r, column=did_col).value
        ord_v = sheet.cell(row=r, column=ord_col).value
        if did:
            row_dict = {headers[c-1]: sheet.cell(row=r, column=c).value for c in range(1, len(headers)+1) if headers[c-1]}
            rows_map[f'{did}_{ord_v}'] = row_dict
    return headers, rows_map

app_headers, app_map = build_map(s_app)
gen_headers, gen_map = build_map(s_gen)

print(f"App total rows: {len(app_map)} | Gen total rows: {len(gen_map)}")

# Missing determinants
missing_in_gen = set(app_map.keys()) - set(gen_map.keys())
missing_in_app = set(gen_map.keys()) - set(app_map.keys())
print(f"Missing in Gen ({len(missing_in_gen)}): {sorted(list(missing_in_gen))}")
print(f"Extra in Gen ({len(missing_in_app)}): {sorted(list(missing_in_app))}")

# Check columns
missing_cols = set(app_headers) - set(gen_headers)
extra_cols = set(gen_headers) - set(app_headers)
print(f"Columns in Approved missing from Gen: {missing_cols}")
print(f"Columns in Gen extra: {extra_cols}")

# Differences on common keys & columns
common_keys = set(app_map.keys()) & set(gen_map.keys())
common_cols = [c for c in app_headers if c and c in gen_headers and 'Review' not in c]

diffs_by_col = {}
for k in common_keys:
    r_app = app_map[k]
    r_gen = gen_map[k]
    for col in common_cols:
        v_app = r_app.get(col)
        v_gen = r_gen.get(col)
        
        # normalize
        s_app_v = str(v_app).strip() if v_app is not None else None
        s_gen_v = str(v_gen).strip() if v_gen is not None else None
        if s_app_v in ['', 'None', 'nan']: s_app_v = None
        if s_gen_v in ['', 'None', 'nan']: s_gen_v = None
        
        # float normalize
        try:
            if s_app_v is not None and s_gen_v is not None:
                if float(s_app_v) == float(s_gen_v):
                    continue
        except:
            pass
            
        if s_app_v != s_gen_v:
            diffs_by_col.setdefault(col, []).append((k, v_app, v_gen))

print("\n--- DIFFERENCES BY COLUMN ---")
for col, diffs in sorted(diffs_by_col.items(), key=lambda x: len(x[1]), reverse=True):
    print(f"Column '{col}': {len(diffs)} differences")
    for d in diffs[:5]:
        print(f"   {d[0]}: Approved='{d[1]}' vs Generated='{d[2]}'")
