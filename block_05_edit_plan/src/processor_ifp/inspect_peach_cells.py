import openpyxl

p = r'C:\Users\HP\Downloads\Harbor_Health_Silver_6A_2027_Grid.xlsx'
wb = openpyxl.load_workbook(p, data_only=True)
ws = wb['HHIFPTX_PAR']

headers = [ws.cell(10, c).value for c in range(1, ws.max_column + 1)]

peach_cells = []
for r in range(11, ws.max_row + 1):
    for c in range(1, ws.max_column + 1):
        cell = ws.cell(r, c)
        fill = cell.fill
        if fill and fill.fill_type:
            c_val = getattr(fill.start_color, 'rgb', None)
            if str(c_val) == 'FFF9CB9C':
                did = ws.cell(r, 4).value
                dname = ws.cell(r, 5).value
                col_name = headers[c-1]
                val = cell.value
                rev11_8 = ws.cell(r, 1).value
                rev11_5 = ws.cell(r, 3).value
                peach_cells.append({
                    'row': r, 'col_idx': c, 'col_name': col_name,
                    'did': did, 'dname': dname, 'val': val,
                    'rev11_8': rev11_8, 'rev11_5': rev11_5
                })

print(f'Total FFF9CB9C cells: {len(peach_cells)}')

# Group by column name
by_col = {}
for item in peach_cells:
    cn = item['col_name']
    by_col[cn] = by_col.get(cn, 0) + 1

print('\nBreakdown of highlighted cells by column:')
for cn, cnt in sorted(by_col.items(), key=lambda x: -x[1]):
    print(f'  {cn:35s}: {cnt}')

# Sample rows
print('\nSample highlighted rows:')
sample_rows = sorted(list(set(x['row'] for x in peach_cells)))[:10]
for r in sample_rows:
    r_items = [x for x in peach_cells if x['row'] == r]
    cols_highlighted = [f"{x['col_name']}={x['val']}" for x in r_items]
    did = r_items[0]['did']
    dname = r_items[0]['dname']
    rev8 = r_items[0]['rev11_8']
    print(f'Row {r:3d} | DID: {did:35s} | Rev11/8: {rev8}')
    print(f'   Cols: {cols_highlighted}')
