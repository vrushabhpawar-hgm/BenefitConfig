import openpyxl
from collections import defaultdict
import json

wb_g = openpyxl.load_workbook(r'C:\Users\HP\Downloads\Harbor_Health_Silver_4xs_2027_Grid.xlsx', data_only=True)
wb_j = openpyxl.load_workbook(r'C:\Users\HP\Downloads\Harbor_Health_Silver_5AS_Grid_JenCreated.xlsx', data_only=True)

sheets = ['HHIFPTX_PAR', 'HHTX_NONPAR', 'HHIFPFHTX_PAR']

headers = {}
for s in sheets:
    headers[s] = [wb_g[s].cell(10, c).value for c in range(1, 65)]

diffs_by_col = defaultdict(list)
total_diffs = 0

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

for s in sheets:
    ws_g = wb_g[s]
    ws_j = wb_j[s]
    for r in range(11, 449):
        did_g = ws_g.cell(r, 1).value
        did_j = ws_j.cell(r, 1).value
        claim = ws_g.cell(r, 10).value
        
        if did_g != did_j:
            diffs_by_col['ROW_DID_ALIGNMENT'].append({
                'sheet': s, 'row': r, 'gen_did': did_g, 'jen_did': did_j
            })
            continue
            
        for c in range(1, 65):
            col_name = headers[s][c-1]
            vg = ws_g.cell(r, c).value
            vj = ws_j.cell(r, c).value
            
            if norm(vg) != norm(vj):
                total_diffs += 1
                diffs_by_col[col_name].append({
                    'sheet': s,
                    'row': r,
                    'did': did_g,
                    'claim': claim,
                    'col': c,
                    'col_name': col_name,
                    'gen_val': vg,
                    'jen_val': vj
                })

print(f'Total field mismatches across all 3 sheets: {total_diffs}')
print('=' * 80)
for col, diff_list in sorted(diffs_by_col.items(), key=lambda x: len(x[1]), reverse=True):
    print(f'Column: "{col}" -> {len(diff_list)} mismatches')

# Now let us sample and categorize each column
with open('data/outputs/harbor_health/diffs_summary.json', 'w') as f:
    json.dump({k: len(v) for k, v in diffs_by_col.items()}, f, indent=2)

with open('data/outputs/harbor_health/diffs_detailed.json', 'w') as f:
    json.dump(diffs_by_col, f, indent=2, default=str)
