import openpyxl

g1as_gen = r'data/outputs/harbor_health/Harbor_Health_Gold_1AS_2027_Grid.xlsx'
g1as_app = r'C:\Users\HP\Downloads\Approved_Harbor_Health_Gold_1AS_Grid_HH_Review_11_8_26_Corrections needed.xlsx'

wb_g = openpyxl.load_workbook(g1as_gen, data_only=True)
wb_a = openpyxl.load_workbook(g1as_app, data_only=True)

ws_g = wb_g['HHIFPTX_PAR']
ws_a = wb_a['HHIFPTX_PAR']

headers_g = [ws_g.cell(10, c).value for c in range(1, 65)]
headers_a = [ws_a.cell(10, c).value for c in range(1, ws_a.max_column + 1)]

col_map = {}
for i, h in enumerate(headers_g):
    if h in headers_a:
        col_map[i + 1] = headers_a.index(h) + 1

print(f"Mapped {len(col_map)} / 64 columns between generated and approved Gold 1AS.")

g_rows = {}
for r in range(11, ws_g.max_row + 1):
    did = ws_g.cell(r, 1).value
    ord_v = int(ws_g.cell(r, 23).value or 1)
    g_rows[(did, ord_v)] = {h: ws_g.cell(r, i + 1).value for i, h in enumerate(headers_g)}

a_rows = {}
did_col_a = headers_a.index('DETERMINANT ID') + 1
ord_col_a = headers_a.index('Order') + 1
for r in range(11, ws_a.max_row + 1):
    did = ws_a.cell(r, did_col_a).value
    try: ord_v = int(ws_a.cell(r, ord_col_a).value or 1)
    except: ord_v = 1
    a_rows[(did, ord_v)] = {h: ws_a.cell(r, col_map[i+1]).value for i, h in enumerate(headers_g) if (i+1) in col_map}

print(f"Total Occurrences: Gen = {len(g_rows)}, App = {len(a_rows)}")

matched_cells = 0
diff_cells = 0
sample_diffs = []

common_keys = set(g_rows.keys()) & set(a_rows.keys())
print(f"Common occurrence keys: {len(common_keys)}")

for k in common_keys:
    rg = g_rows[k]
    ra = a_rows[k]
    for h in rg:
        if h not in ra: continue
        vg = '' if rg[h] is None else str(rg[h]).strip()
        va = '' if ra[h] is None else str(ra[h]).strip()
        try:
            if float(vg) == float(va):
                matched_cells += 1
                continue
        except: pass
        if vg == va:
            matched_cells += 1
        else:
            diff_cells += 1
            if len(sample_diffs) < 15:
                sample_diffs.append((k, h, vg, va))

tot = matched_cells + diff_cells
print(f"Gold 1AS Comparison: Matched={matched_cells:,} / {tot:,} ({matched_cells/tot*100:.2f}%) | Diffs={diff_cells}")
if sample_diffs:
    print("Sample diffs:")
    for k, h, vg, va in sample_diffs[:10]:
        print(f"  {k} Col '{h}': Gen='{vg}' vs Approved='{va}'")
