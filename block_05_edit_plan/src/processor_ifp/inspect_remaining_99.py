import json
from collections import defaultdict
import openpyxl

wb_g = openpyxl.load_workbook(r'C:\Users\HP\Downloads\Harbor_Health_Silver_5AS_2027_Grid.xlsx', data_only=True)
wb_j = openpyxl.load_workbook(r'C:\Users\HP\Downloads\Harbor_Health_Silver_5AS_Grid_JenCreated.xlsx', data_only=True)

sheets = ['HHIFPTX_PAR', 'HHTX_NONPAR', 'HHIFPFHTX_PAR']

def norm(v):
    if v is None: return ''
    v_str = str(v).strip()
    try:
        f = float(v_str)
        if f.is_integer(): return str(int(f))
        return str(f)
    except:
        return v_str

diffs_by_col = defaultdict(list)
for s in sheets:
    ws_g = wb_g[s]
    ws_j = wb_j[s]
    headers = [ws_g.cell(10, c).value for c in range(1, 65)]
    
    for r in range(11, ws_g.max_row+1):
        did = ws_g.cell(r, 1).value
        for c in range(1, 65):
            vg = ws_g.cell(r, c).value
            vj = ws_j.cell(r, c).value
            if norm(vg) != norm(vj):
                col_name = headers[c-1]
                diffs_by_col[col_name].append((did, vg, vj))

for col in ['Claim Form Type', 'Primary Limit Value Per Type', 'Quantity Basis', 'Amount ($)', 'Share Type']:
    items = diffs_by_col[col]
    val_groups = defaultdict(list)
    for did, vg, vj in items:
        val_groups[(str(vg), str(vj))].append(did)
    print(f"\n==================== {col} ({len(items)} diffs) ====================")
    for (vg, vj), did_list in sorted(val_groups.items(), key=lambda x: len(x[1]), reverse=True):
        uniq_dids = sorted(list(set(did_list)))
        print(f"Gen: '{vg}' vs Jen: '{vj}' -> {len(did_list)} rows ({len(uniq_dids)} DIDs: {', '.join(uniq_dids[:8])})")
