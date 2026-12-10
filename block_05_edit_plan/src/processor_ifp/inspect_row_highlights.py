import openpyxl

p = r'C:\Users\HP\Downloads\Harbor_Health_Silver_6A_2027_Grid.xlsx'
wb = openpyxl.load_workbook(p, data_only=True)
ws = wb['HHIFPTX_PAR']

headers = [ws.cell(10, c).value for c in range(1, ws.max_column + 1)]

print('--- ROWS WHERE DETERMINANT ID IS HIGHLIGHTED ---')
sample_count = 0
for r in range(11, ws.max_row + 1):
    c_did = ws.cell(r, 4)
    if c_did.fill and str(getattr(c_did.fill.start_color, 'rgb', '')) == 'FFF9CB9C':
        sample_count += 1
        hl_cols = []
        all_vals = {}
        for c in range(1, ws.max_column + 1):
            cell = ws.cell(r, c)
            if cell.fill and str(getattr(cell.fill.start_color, 'rgb', '')) == 'FFF9CB9C':
                hl_cols.append(headers[c-1])
            all_vals[headers[c-1]] = cell.value
        if sample_count <= 15:
            did = c_did.value
            st = all_vals.get('Share Type')
            amt = all_vals.get('Amount ($)')
            auth = all_vals.get('Authorization Required (Y/N)')
            mresp = all_vals.get('Member Responsible (Y/N)')
            ref = all_vals.get('IsReferral')
            print(f"Row {r:3d} | DID: {did:35s} | ST: {st} | Amt: {amt} | Auth: {auth} | MResp: {mresp} | Ref: {ref}")
            print(f"   Highlighted Cols in this row: {hl_cols}")
