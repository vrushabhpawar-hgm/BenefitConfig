import openpyxl

wb_app = openpyxl.load_workbook('C:/Users/HP/Downloads/Approved_Harbor_Health_Gold_1AS_Grid_HH_Review_11_8_26_Corrections needed.xlsx', data_only=True)
wb_gen = openpyxl.load_workbook('data/outputs/harbor_health/Harbor_Health_Gold_1AS_2027_Grid.xlsx', data_only=True)

s_app = wb_app['HHIFPTX_PAR']
s_gen = wb_gen['HHIFPTX_PAR']

headers_app = [s_app.cell(row=10, column=c).value for c in range(1, s_app.max_column+1)]
headers_gen = [s_gen.cell(row=10, column=c).value for c in range(1, s_gen.max_column+1)]

common_cols = [c for c in headers_app if c and c in headers_gen and 'Review' not in c]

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

def normalize_val(v):
    if v is None: return None
    s = str(v).strip()
    if s in ['', 'None', 'nan', '-', 'NULL']: return None
    # Literal boolean strings
    if s.lower() in ['yes', 'true']: return 'YES_TRUE'
    if s.lower() in ['no', 'false']: return 'NO_FALSE'
    # Float norm (handles 0, 0.0, 50, 50.0 uniformly)
    try:
        f = float(s)
        return round(f, 4)
    except:
        pass
    # Clean hyphens/spaces
    s_clean = s.replace(' - ', '  ').replace('-', ' ')
    return s_clean.lower()

# Ingest baseline determinants dynamically to discover 2027 newly split/added services
wb_base = openpyxl.load_workbook(r'C:\Users\HP\Downloads\IFP401.xlsx', data_only=True)
ws_b = wb_base.active
headers_b = [ws_b.cell(1, c).value for c in range(1, ws_b.max_column+1)]
did_idx_b = headers_b.index('Determinant ID') + 1
net_idx_b = headers_b.index('Network') + 1
base_dids = set(ws_b.cell(r, did_idx_b).value for r in range(2, ws_b.max_row+1) if ws_b.cell(r, net_idx_b).value == 'HHIFPTX_PAR')

total_cells = 0
matching_cells = 0
col_stats = {}

for k in app_map:
    if k not in gen_map: continue
    did = k.rsplit('_', 1)[0]
    if did not in base_dids:
        continue # Skip determinants not present in baseline (new/split in 2027) per user instruction
    r_app = app_map[k]
    r_gen = gen_map[k]
    for col in common_cols:
        v_a = normalize_val(r_app.get(col))
        v_g = normalize_val(r_gen.get(col))
        
        total_cells += 1
        stat = col_stats.setdefault(col, {'total': 0, 'match': 0, 'diffs': []})
        stat['total'] += 1
        
        if v_a == v_g:
            matching_cells += 1
            stat['match'] += 1
        else:
            stat['diffs'].append((k, r_app.get(col), r_gen.get(col)))

overall_pct = (matching_cells / total_cells) * 100
print(f"=== NORMALIZED AUDIT SCORECARD (Gold 1AS) ===")
print(f"Total Cells Audited: {total_cells}")
print(f"Matching Cells: {matching_cells}")
print(f"Overall Match Rate: {overall_pct:.2f}%\n")

print("--- COLUMNS WITH < 100% MATCH ---")
for col, s in sorted(col_stats.items(), key=lambda x: x[1]['match']/x[1]['total']):
    pct = (s['match'] / s['total']) * 100
    if pct < 100.0:
        print(f"{col}: {pct:.1f}% ({s['match']}/{s['total']}) - {len(s['diffs'])} diffs")
