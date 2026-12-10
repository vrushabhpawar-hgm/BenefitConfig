import openpyxl
import pandas as pd
from collections import defaultdict

p = r'C:\Users\HP\Downloads\Harbor_Health_Silver_6A_2027_Grid.xlsx'
wb = openpyxl.load_workbook(p, data_only=True)
ws = wb['HHIFPTX_PAR']

headers = [ws.cell(10, c).value for c in range(1, ws.max_column + 1)]

# Collect all highlighted cells
hl_cells_by_col = defaultdict(list)
hl_rows = set()

for r in range(11, ws.max_row + 1):
    for c in range(1, ws.max_column + 1):
        cell = ws.cell(r, c)
        fill = cell.fill
        if fill and str(getattr(fill.start_color, 'rgb', '')) == 'FFF9CB9C':
            did = ws.cell(r, 4).value
            dname = ws.cell(r, 5).value
            col_name = headers[c-1]
            val = cell.value
            hl_cells_by_col[col_name].append({
                'row': r, 'did': did, 'dname': dname, 'val': val
            })
            hl_rows.add(r)

print(f'Total highlighted rows: {len(hl_rows)}')
print('\nHighlighted counts by column:')
for col, items in sorted(hl_cells_by_col.items(), key=lambda x: -len(x[1])):
    print(f'  {col:35s}: {len(items)} cells')

# Let's inspect the columns other than Plan Code, Plan Name, From, To
print('\n================ NON-TRIVIAL HIGHLIGHTED COLUMNS ================')
for col, items in hl_cells_by_col.items():
    if col in ['Plan Code', 'Plan Name', 'From', 'To']:
        continue
    print(f'\n--- Column: {col} ({len(items)} highlighted) ---')
    val_counts = defaultdict(int)
    for x in items:
        val_counts[str(x['val'])] += 1
    for v, count in sorted(val_counts.items(), key=lambda x: -x[1]):
        print(f'    Value: {repr(v):20s} -> Count: {count}')
    
    # Show first 10 examples
    print('    Examples:')
    for x in items[:10]:
        print(f"      Row {x['row']:3d} | DID: {x['did']:35s} | Val: {repr(x['val'])}")
