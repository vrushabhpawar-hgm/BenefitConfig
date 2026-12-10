import openpyxl
from collections import defaultdict

wb_g = openpyxl.load_workbook(r'C:\Users\HP\Downloads\Harbor_Health_Silver_5AS_TestFixed.xlsx', data_only=True)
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

# Row 1-10 check
h_diffs = 0
for s in sheets:
    for r in range(1, 11):
        for c in range(1, 15):
            vg = wb_g[s].cell(r, c).value
            vj = wb_j[s].cell(r, c).value
            if norm(vg) != norm(vj):
                h_diffs += 1
                print(f"Header diff [{s}] ({r},{c}): Gen='{vg}' vs Jen='{vj}'")
print(f"Total Header diffs: {h_diffs}")

diffs_by_col = defaultdict(list)
total_diffs = 0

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
                total_diffs += 1
                diffs_by_col[headers[c-1]].append((s, r, did, headers[c-1], vg, vj))

print(f'\nTOTAL FIELD MISMATCHES REMAINING: {total_diffs}')
print('=' * 80)
for col, items in sorted(diffs_by_col.items(), key=lambda x: len(x[1]), reverse=True):
    print(f'Column: "{col}" -> {len(items)} mismatches')
