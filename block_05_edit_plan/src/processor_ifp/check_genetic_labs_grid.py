import openpyxl

wb = openpyxl.load_workbook(r'data\outputs\harbor_health\Harbor_Health_Silver_6x_2027_Grid.xlsx', data_only=True)
ws = wb['HHIFPTX_PAR']
headers = [ws.cell(10, c).value for c in range(1, ws.max_column + 1)]

for r in range(11, ws.max_row + 1):
    did = ws.cell(r, 4).value
    if did == 'GENETIC_TEST_LABS_NO_PA':
        row_dict = {headers[c-1]: ws.cell(r, c).value for c in range(1, len(headers)+1) if headers[c-1]}
        print('GENETIC_TEST_LABS_NO_PA in Silver_6x:')
        for k in ['DETERMINANT ID', 'Share Type', 'Amount ($)', 'Quantity Basis', 'System Order', 'Copay Stacking', 'Co-insurance Stacking', 'Is Referral Required', 'IsReferral']:
            print(f'  {k}: {repr(row_dict.get(k))}')
