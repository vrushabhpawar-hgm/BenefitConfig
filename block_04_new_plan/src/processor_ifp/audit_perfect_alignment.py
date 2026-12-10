import openpyxl
from collections import defaultdict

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

# 1. Header rows 1-10 check
h_diffs = []
for s in sheets:
    for r in range(1, 11):
        for c in range(1, 15):
            vg = wb_g[s].cell(r, c).value
            vj = wb_j[s].cell(r, c).value
            if norm(vg) != norm(vj):
                h_diffs.append((s, r, c, vg, vj))

print("=" * 80)
print(f"HEADER ROWS 1-10 MISMATCHES: {len(h_diffs)}")
print("=" * 80)
for hd in h_diffs:
    print(f"[{hd[0]}] Row {hd[1]}, Col {hd[2]}: Gen='{hd[3]}' vs Jen='{hd[4]}'")

# 2. Rows 11-448 check (Row-by-Row, Cell-by-Cell)
diffs_by_col = defaultdict(list)
total_diffs = 0
total_cells = 0

for s in sheets:
    ws_g = wb_g[s]
    ws_j = wb_j[s]
    headers = [ws_g.cell(10, c).value for c in range(1, 65)]
    
    for r in range(11, ws_g.max_row+1):
        did_g = ws_g.cell(r, 1).value
        did_j = ws_j.cell(r, 1).value
        
        for c in range(1, 65):
            total_cells += 1
            col_name = headers[c-1]
            vg = ws_g.cell(r, c).value
            vj = ws_j.cell(r, c).value
            if norm(vg) != norm(vj):
                total_diffs += 1
                diffs_by_col[col_name].append({
                    'sheet': s,
                    'row': r,
                    'did': did_g,
                    'col': c,
                    'col_name': col_name,
                    'gen_val': vg,
                    'jen_val': vj
                })

print("\n" + "=" * 80)
print(f"TOTAL ROW-BY-ROW, CELL-BY-CELL CELLS COMPARED: {total_cells}")
print(f"TOTAL FIELD MISMATCHES REMAINING: {total_diffs} (Accuracy: {(total_cells - total_diffs)/total_cells*100:.2f}%)")
print("=" * 80)
for col, items in sorted(diffs_by_col.items(), key=lambda x: len(x[1]), reverse=True):
    print(f'Column: "{col}" -> {len(items)} mismatches')
