import openpyxl

files = {
    'Approved Gold 1A': r'C:\Users\HP\Downloads\Approved_Harbor_Health_Gold_1A_HH_Review_11_5_26 Updates from HAX.xlsx',
    'Approved Silver 4A': r'C:\Users\HP\Downloads\Approved_Harbor_Health_Silver_4A_Grid_11_8_26.xlsx',
    'Silver 6A (User)': r'C:\Users\HP\Downloads\Harbor_Health_Silver_6A_2027_Grid.xlsx',
    'Silver 6x (Batch)': r'data\outputs\harbor_health\Harbor_Health_Silver_6x_2027_Grid.xlsx'
}

for name, fp in files.items():
    wb = openpyxl.load_workbook(fp, data_only=True)
    ws = wb['HHIFPTX_PAR']
    headers = [ws.cell(10, c).value for c in range(1, ws.max_column + 1)]
    did_col = headers.index('DETERMINANT ID') + 1
    ref_req_col = headers.index('Is Referral Required') + 1 if 'Is Referral Required' in headers else -1
    is_ref_col = headers.index('IsReferral') + 1 if 'IsReferral' in headers else -1
    
    yes_dids = []
    for r in range(11, ws.max_row + 1):
        did = ws.cell(r, did_col).value
        v1 = ws.cell(r, ref_req_col).value if ref_req_col > 0 else None
        v2 = ws.cell(r, is_ref_col).value if is_ref_col > 0 else None
        if v1 in ['Yes', 'True', True] or v2 in ['Yes', 'True', True]:
            yes_dids.append((did, v1, v2))
            
    print(f'=== {name} ===')
    print(f'  Total rows with Referral=Yes: {len(yes_dids)}')
    print(f'  Unique DIDs with Referral=Yes: {len(set(x[0] for x in yes_dids))}')
    print(f'  Sample DIDs with Referral=Yes: {[x[0] for x in yes_dids[:10]]}')
