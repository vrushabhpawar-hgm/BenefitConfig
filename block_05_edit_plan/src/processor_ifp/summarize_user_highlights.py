import openpyxl
from collections import defaultdict

p = r'C:\Users\HP\Downloads\Harbor_Health_Silver_6A_2027_Grid.xlsx'
wb = openpyxl.load_workbook(p, data_only=True)
ws = wb['HHIFPTX_PAR']
headers = [ws.cell(10, c).value for c in range(1, ws.max_column + 1)]

highlighted_rows = defaultdict(dict)
for r in range(11, ws.max_row + 1):
    for c in range(1, ws.max_column + 1):
        cell = ws.cell(r, c)
        if cell.fill and str(getattr(cell.fill.start_color, 'rgb', '')) == 'FFF9CB9C':
            highlighted_rows[r][headers[c-1]] = cell.value

print(f'Total rows with at least one highlight: {len(highlighted_rows)}')

# Let's see which columns are highlighted across rows
col_summary = defaultdict(list)
for r, cols in highlighted_rows.items():
    did = ws.cell(r, 4).value
    dname = ws.cell(r, 5).value
    for cname, val in cols.items():
        col_summary[cname].append((r, did, dname, val))

print('\nSummary of highlighted columns:')
for cname, occurrences in sorted(col_summary.items(), key=lambda x: -len(x[1])):
    print(f'  {cname:35s}: {len(occurrences)} cells')
