import openpyxl

p = r'C:\Users\HP\Downloads\Harbor_Health_Silver_6A_2027_Grid.xlsx'
wb = openpyxl.load_workbook(p, data_only=True)
ws = wb['HHIFPTX_PAR']

headers = [ws.cell(10, c).value for c in range(1, ws.max_column + 1)]

print('--- CHECKING AMOUNT ($) VALUES THAT ARE HIGHLIGHTED ---')
amt_col = headers.index('Amount ($)') + 1
st_col = headers.index('Share Type') + 1
did_col = headers.index('DETERMINANT ID') + 1
dname_col = headers.index('Determinant Name') + 1
ref_col1 = headers.index('Is Referral Required') + 1 if 'Is Referral Required' in headers else -1
ref_col2 = headers.index('IsReferral') + 1 if 'IsReferral' in headers else -1

amt_counts = {}
for r in range(11, ws.max_row + 1):
    c_amt = ws.cell(r, amt_col)
    fill = c_amt.fill
    is_hl = fill and str(getattr(fill.start_color, 'rgb', '')) == 'FFF9CB9C'
    amt_v = c_amt.value
    st_v = ws.cell(r, st_col).value
    did = ws.cell(r, did_col).value
    dname = ws.cell(r, dname_col).value
    
    if is_hl:
        k = (st_v, amt_v)
        amt_counts[k] = amt_counts.get(k, 0) + 1

print('Highlighted (Share Type, Amount): count')
for k, cnt in sorted(amt_counts.items(), key=lambda x: -x[1]):
    print(f'  {k}: {cnt}')

print('\n--- ALL ROWS WITH HIGHLIGHTED AMOUNT ---')
for r in range(11, ws.max_row + 1):
    c_amt = ws.cell(r, amt_col)
    fill = c_amt.fill
    if fill and str(getattr(fill.start_color, 'rgb', '')) == 'FFF9CB9C':
        did = ws.cell(r, did_col).value
        dname = ws.cell(r, dname_col).value
        st_v = ws.cell(r, st_col).value
        amt_v = c_amt.value
        rev = ws.cell(r, 1).value
        print(f'Row {r:3d} | DID: {did:35s} | ST: {st_v:10s} | Amt: {str(amt_v):6s} | Rev11/8: {rev}')

print('\n--- REFERRAL COLUMNS INSPECTION ---')
ref_vals1 = {}
ref_vals2 = {}
for r in range(11, ws.max_row + 1):
    v1 = ws.cell(r, ref_col1).value if ref_col1 > 0 else None
    v2 = ws.cell(r, ref_col2).value if ref_col2 > 0 else None
    ref_vals1[v1] = ref_vals1.get(v1, 0) + 1
    ref_vals2[v2] = ref_vals2.get(v2, 0) + 1

print(f'Is Referral Required (Col {ref_col1}): {ref_vals1}')
print(f'IsReferral (Col {ref_col2}): {ref_vals2}')
