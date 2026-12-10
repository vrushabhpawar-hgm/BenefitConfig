import openpyxl

p = r'C:\Users\HP\Downloads\Harbor_Health_Silver_6A_2027_Grid.xlsx'
wb = openpyxl.load_workbook(p, data_only=True)
ws = wb['HHIFPTX_PAR']
headers = [ws.cell(10, c).value for c in range(1, ws.max_column + 1)]

cols_to_check = ['IsReferral', 'Authorization Amount ($)', 'Pay Actions', 'Adjustment Reason Code', 'Quantity Basis', 'System Order', 'Primary Limit Value']

for target_col in cols_to_check:
    c_idx = headers.index(target_col) + 1
    print(f'=== Highlights in {target_col} ===')
    for r in range(11, ws.max_row + 1):
        cell = ws.cell(r, c_idx)
        if cell.fill and str(getattr(cell.fill.start_color, 'rgb', '')) == 'FFF9CB9C':
            did = ws.cell(r, 4).value
            dname = ws.cell(r, 5).value
            print(f"  Row {r:3d} | DID: {did:35s} | Val: {repr(cell.value)}")
