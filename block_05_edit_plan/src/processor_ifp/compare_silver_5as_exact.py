import openpyxl
from collections import defaultdict
import json

wb_g = openpyxl.load_workbook(r'C:\Users\HP\Downloads\Harbor_Health_Silver_5AS_2027_Grid.xlsx', data_only=True)
wb_j = openpyxl.load_workbook(r'C:\Users\HP\Downloads\Harbor_Health_Silver_5AS_Grid_JenCreated.xlsx', data_only=True)

sheets = ['HHIFPTX_PAR', 'HHTX_NONPAR', 'HHIFPFHTX_PAR']

def norm(v):
    if v is None:
        return ''
    v_str = str(v).strip()
    try:
        f = float(v_str)
        if f.is_integer():
            return str(int(f))
        return str(f)
    except:
        return v_str

# 1. Compare Header rows 1 to 10
header_diffs = []
for s in sheets:
    ws_g = wb_g[s]
    ws_j = wb_j[s]
    for r in range(1, 11):
        for c in range(1, 15):
            vg = ws_g.cell(r, c).value
            vj = ws_j.cell(r, c).value
            if norm(vg) != norm(vj):
                header_diffs.append({
                    'sheet': s, 'row': r, 'col': c, 'gen': vg, 'jen': vj
                })

print("=" * 80)
print(f"HEADER ROWS 1-10 MISMATCHES (Total: {len(header_diffs)})")
print("=" * 80)
for hd in header_diffs:
    print(f"[{hd['sheet']}] Row {hd['row']}, Col {hd['col']}: Gen='{hd['gen']}' vs Jen='{hd['jen']}'")

# 2. Compare Rows 11 to 448
diffs_by_col = defaultdict(list)
total_matched_cells = 0
total_diffs = 0

for s in sheets:
    ws_g = wb_g[s]
    ws_j = wb_j[s]
    
    headers_g = [ws_g.cell(10, c).value for c in range(1, 65)]
    headers_j = [ws_j.cell(10, c).value for c in range(1, 65)]
    
    map_g = {}
    for r in range(11, ws_g.max_row + 1):
        did = ws_g.cell(r, 1).value
        ord_v = ws_g.cell(r, 20).value or '1'
        claim = ws_g.cell(r, 10).value or ''
        key = (did, str(ord_v), str(claim))
        if key in map_g:
            key = (did, str(ord_v), str(claim), r)
        map_g[key] = r

    map_j = {}
    for r in range(11, ws_j.max_row + 1):
        did = ws_j.cell(r, 1).value
        ord_v = ws_j.cell(r, 20).value or '1'
        claim = ws_j.cell(r, 10).value or ''
        key = (did, str(ord_v), str(claim))
        if key in map_j:
            key = (did, str(ord_v), str(claim), r)
        map_j[key] = r

    common_keys = set(map_g.keys()) & set(map_j.keys())
    only_g = set(map_g.keys()) - set(map_j.keys())
    only_j = set(map_j.keys()) - set(map_g.keys())
    
    if only_g or only_j:
        print(f"Sheet {s}: Only in Gen: {len(only_g)}, Only in Jen: {len(only_j)}")

    for k in common_keys:
        rg = map_g[k]
        rj = map_j[k]
        did = k[0]
        for c in range(1, 65):
            col_name = headers_g[c-1]
            vg = ws_g.cell(rg, c).value
            vj = ws_j.cell(rj, c).value
            
            total_matched_cells += 1
            if norm(vg) != norm(vj):
                total_diffs += 1
                diffs_by_col[col_name].append({
                    'sheet': s,
                    'did': did,
                    'gen_row': rg,
                    'jen_row': rj,
                    'col': c,
                    'col_name': col_name,
                    'gen_val': vg,
                    'jen_val': vj
                })

print("\n" + "=" * 80)
print(f"TOTAL EXACT 1:1 SILVER_5AS DETERMINANT OCCURRENCES COMPARED")
print(f"Total cells compared across 3 sheets: {total_matched_cells}")
print(f"Total field mismatches: {total_diffs}")
print("=" * 80)
for col, diff_list in sorted(diffs_by_col.items(), key=lambda x: len(x[1]), reverse=True):
    print(f'Column: "{col}" -> {len(diff_list)} mismatches')

with open('data/outputs/harbor_health/diffs_silver_5as_summary.json', 'w') as f:
    json.dump({k: len(v) for k, v in diffs_by_col.items()}, f, indent=2)

with open('data/outputs/harbor_health/diffs_silver_5as_detailed.json', 'w') as f:
    json.dump(diffs_by_col, f, indent=2, default=str)
