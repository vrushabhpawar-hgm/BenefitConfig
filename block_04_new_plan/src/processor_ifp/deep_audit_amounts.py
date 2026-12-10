import openpyxl
import pandas as pd

# 1. Load user's file
p = r'C:\Users\HP\Downloads\Harbor_Health_Silver_6A_2027_Grid.xlsx'
wb = openpyxl.load_workbook(p, data_only=True)
ws = wb['HHIFPTX_PAR']
headers = [ws.cell(10, c).value for c in range(1, ws.max_column + 1)]

# 2. Load baseline (9).xls
b_path = 'data/inputs/harbor_health/archive_baselines/BenefitIndexItem_Result11_12_2026 (9).xls'
df_base = pd.read_csv(b_path, sep='\t', encoding='utf-16le')
cols = [c.replace('=', '').replace('"', '').strip() for c in df_base.columns]
df_base.columns = cols
for c in df_base.columns:
    df_base[c] = df_base[c].astype(str).str.replace('=', '').str.replace('"', '').str.strip()
par_base = df_base[df_base['Network'] == 'HHIFPTX_PAR']
base_map = {}
for _, r in par_base.iterrows():
    did = r['Determinant ID']
    ord_v = str(r.get('Order', 1)).split('.')[0]
    base_map[f"{did}_{ord_v}"] = r.to_dict()

# 3. Load mapping
wb_map = openpyxl.load_workbook('data/outputs/harbor_health/Harbor_Health_Universal_Determinant_to_Service_Mapping.xlsx', data_only=True)
ws_map = wb_map.active
map_headers = [ws_map.cell(1, c).value for c in range(1, ws_map.max_column + 1)]
mapping = {}
for r in range(2, ws_map.max_row + 1):
    did = ws_map.cell(r, 1).value
    if did:
        mapping[did] = {map_headers[c-1]: ws_map.cell(r, c).value for c in range(1, len(map_headers)+1)}

# 4. Load Austin CT
wb_sch = openpyxl.load_workbook('data/inputs/harbor_health/FINAL_2027 IFP Plans by Market_8.8.26 10.2.26.xlsx', data_only=True)
ws_sch = wb_sch['Austin CT']
sched = {}
for r in range(1, 65):
    desc = ws_sch.cell(r, 1).value
    col10 = ws_sch.cell(r, 10).value
    col19 = ws_sch.cell(r, 19).value
    sched[f"Row {r}"] = {'desc': desc, 'col10_S6': col10, 'col19_S6S': col19}

# Compare highlighted Amount rows
amt_col = headers.index('Amount ($)') + 1
st_col = headers.index('Share Type') + 1

hl_amt_rows = []
for r in range(11, ws.max_row + 1):
    c_amt = ws.cell(r, amt_col)
    if c_amt.fill and str(getattr(c_amt.fill.start_color, 'rgb', '')) == 'FFF9CB9C':
        did = ws.cell(r, 4).value
        ord_v = str(ws.cell(r, 26).value or 1).split('.')[0]
        st = ws.cell(r, st_col).value
        amt = c_amt.value
        
        base_row = base_map.get(f"{did}_{ord_v}") or base_map.get(f"{did}_1") or {}
        b_st = base_row.get('ShareType')
        b_amt = base_row.get('Amount')
        
        map_entry = mapping.get(did, {})
        m_row = map_entry.get('Market Schedule Row')
        m_cat = map_entry.get('Market Service Category')
        
        # schedule info
        sch_info = sched.get(m_row, {}) if m_row else {}
        
        hl_amt_rows.append({
            'row': r, 'did': did, 'ord': ord_v, 'grid_st': st, 'grid_amt': amt,
            'base_st': b_st, 'base_amt': b_amt,
            'map_row': m_row, 'map_cat': m_cat,
            'sched_S6': sch_info.get('col10_S6'),
            'sched_S6S': sch_info.get('col19_S6S')
        })

print(f'Total highlighted Amount rows: {len(hl_amt_rows)}')
print('\nSample 30 rows:')
for x in hl_amt_rows[:30]:
    print(f"Row {x['row']:3d} | {x['did']:32s} | Grid: {x['grid_st']} {x['grid_amt']} | Base: {x['base_st']} {x['base_amt']} | Map: {x['map_row']} ({x['map_cat']})")
    print(f"   Sched S6 (Col 10): {repr(x['sched_S6'])[:50]}")
