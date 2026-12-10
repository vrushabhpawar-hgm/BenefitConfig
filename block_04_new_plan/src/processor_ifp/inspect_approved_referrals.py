import openpyxl

files = {
    'Approved Gold 1A': r'C:\Users\HP\Downloads\Approved_Harbor_Health_Gold_1A_HH_Review_11_5_26 Updates from HAX.xlsx',
    'Approved Silver 4A': r'C:\Users\HP\Downloads\Approved_Harbor_Health_Silver_4A_Grid_11_8_26.xlsx'
}

for name, fp in files.items():
    wb = openpyxl.load_workbook(fp, data_only=True)
    ws = wb['HHIFPTX_PAR']
    headers = [ws.cell(10, c).value for c in range(1, ws.max_column + 1)]
    did_col = headers.index('DETERMINANT ID') + 1
    dname_col = headers.index('Determinant Name') + 1
    
    # find referral columns
    ref_cols = [(idx, h) for idx, h in enumerate(headers, 1) if h and any(x in str(h).lower() for x in ['referral', 'ref'])]
    print(f'=== {name} ===')
    print('Referral columns found:', ref_cols)
    
    for c_idx, c_name in ref_cols:
        vals = {}
        for r in range(11, ws.max_row + 1):
            v = ws.cell(r, c_idx).value
            vals[v] = vals.get(v, 0) + 1
        print(f'  Col {c_idx} ({c_name}): {vals}')
        
    # List first 20 determinants where IsReferral == 'Yes'
    is_ref_idx = [idx for idx, h in ref_cols if h == 'IsReferral'][0]
    yes_rows = []
    for r in range(11, ws.max_row + 1):
        if ws.cell(r, is_ref_idx).value == 'Yes':
            yes_rows.append((ws.cell(r, did_col).value, ws.cell(r, dname_col).value))
    print(f'Total Yes in {name}: {len(yes_rows)}')
    print('Sample Yes determinants:')
    for did, dname in yes_rows[:15]:
        print(f'   {did:35s} | {dname}')
