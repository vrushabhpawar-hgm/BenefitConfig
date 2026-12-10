import openpyxl

wb1 = openpyxl.load_workbook(r'C:\Users\HP\Downloads\Harbor_Health_Silver_6A_2027_Grid.xlsx', data_only=True)
wb2 = openpyxl.load_workbook(r'data\outputs\harbor_health\Harbor_Health_Silver_6A_2027_Grid.xlsx', data_only=True)

print('Sheets in wb1:', wb1.sheetnames)
print('Sheets in wb2:', wb2.sheetnames)

s1 = wb1['HHIFPTX_PAR']
s2 = wb2['HHIFPTX_PAR']

print(f'wb1 rows: {s1.max_row}, cols: {s1.max_column}')
print(f'wb2 rows: {s2.max_row}, cols: {s2.max_column}')

h1 = [s1.cell(10, c).value for c in range(1, s1.max_column + 1)]
h2 = [s2.cell(10, c).value for c in range(1, s2.max_column + 1)]

print(f'Headers match: {h1 == h2}')

# Check diffs
diffs = []
for r in range(11, min(s1.max_row, s2.max_row) + 1):
    did1 = s1.cell(r, 4).value
    did2 = s2.cell(r, 4).value
    for c in range(1, min(s1.max_column, s2.max_column) + 1):
        v1 = s1.cell(r, c).value
        v2 = s2.cell(r, c).value
        if str(v1) != str(v2):
            diffs.append((r, c, h1[c-1], did1, v1, v2))

print(f'Total cell value differences: {len(diffs)}')
for d in diffs[:25]:
    print(f'  Row {d[0]:3d}, Col {d[1]:2d} ({d[2]}): wb1={repr(d[4])} vs wb2={repr(d[5])}')
