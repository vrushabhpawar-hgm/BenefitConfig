import openpyxl

g1a_gen = r'data/outputs/harbor_health/Harbor_Health_Gold_1A_2027_Grid.xlsx'
g1a_app = r'C:\Users\HP\Downloads\Approved_Harbor_Health_Gold_1A_HH_Review_11_5_26 Updates from HAX.xlsx'

wb_g = openpyxl.load_workbook(g1a_gen, data_only=True)
wb_a = openpyxl.load_workbook(g1a_app, data_only=True)

ws_g = wb_g['HHIFPTX_PAR']
ws_a = wb_a['HHIFPTX_PAR']

headers_g = [ws_g.cell(10, c).value for c in range(1, 65)]
headers_a = [ws_a.cell(10, c).value for c in range(1, ws_a.max_column + 1)]

col_map = {}
for i, h in enumerate(headers_g):
    if h in headers_a:
        col_map[i + 1] = headers_a.index(h) + 1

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

diffs = []
for k in g_rows:
    if k not in a_rows: continue
    rg = g_rows[k]
    ra = a_rows[k]
    for h in rg:
        if h not in ra: continue
        vg = '' if rg[h] is None else str(rg[h]).strip()
        va = '' if ra[h] is None else str(ra[h]).strip()
        try:
            if float(vg) == float(va): continue
        except: pass
        if vg != va:
            diffs.append((k, h, vg, va))

print(f"Total Field Differences between Generated Gold 1A and Approved Gold 1A SME Grid: {len(diffs)}")
print("=" * 80)
for (did, ord_v), col_name, gen_val, app_val in sorted(diffs, key=lambda x: (x[1], x[0])):
    print(f"DID: {did:35s} (Ord {ord_v}) | Col: {col_name:25s} | Gen: '{gen_val}' vs Approved SME: '{app_val}'")
