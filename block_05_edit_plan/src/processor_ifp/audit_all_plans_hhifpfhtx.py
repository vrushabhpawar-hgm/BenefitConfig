import openpyxl, os

workbooks = [
    # Jennifer's Ground Truths
    ("Jennifer Nov 16 Ground Truth", r"C:\Users\HP\Downloads\Harbor_Health_Silver_5A_Grid_JenCreated.xlsx"),
    ("Jennifer Nov 16 Ground Truth", r"C:\Users\HP\Downloads\Harbor_Health_Silver_5AS_Grid_JenCreated.xlsx"),
    ("Jennifer Nov 16 Ground Truth", r"C:\Users\HP\Downloads\Harbor_Health_Silver_6AS_Grid_JenCreated.xlsx"),
    
    # Approved Client References
    ("Client Approved Reference", r"C:\Users\HP\Downloads\Approved_Harbor_Health_Gold_1A_HH_Review_11_5_26 Updates from HAX.xlsx"),
    ("Client Approved Reference", r"C:\Users\HP\Downloads\Approved_Harbor_Health_Gold_1AS_Grid_HH_Review_11_8_26_Corrections needed.xlsx"),
    ("Client Approved Reference", r"C:\Users\HP\Downloads\Approved_Harbor_Health_Silver_4A_Grid_11_8_26.xlsx"),
    
    # Production Deliverables Generated
    ("Production Deliverable", r"C:\Users\HP\Downloads\Harbor_Health_Gold_1A_2027_Grid.xlsx"),
    ("Production Deliverable", r"C:\Users\HP\Downloads\Harbor_Health_Gold_1AS_2027_Grid.xlsx"),
    ("Production Deliverable", r"C:\Users\HP\Downloads\Harbor_Health_Gold_3x_2027_Grid.xlsx"),
    ("Production Deliverable", r"C:\Users\HP\Downloads\Harbor_Health_Silver_1xs_2027_Grid.xlsx"),
    ("Production Deliverable", r"C:\Users\HP\Downloads\Harbor_Health_Silver_2x_2027_Grid.xlsx"),
    ("Production Deliverable", r"C:\Users\HP\Downloads\Harbor_Health_Silver_4xs_2027_Grid.xlsx"),
    ("Production Deliverable", r"C:\Users\HP\Downloads\Harbor_Health_Silver_5A_2027_Grid.xlsx"),
    ("Production Deliverable", r"C:\Users\HP\Downloads\Harbor_Health_Silver_5AS_2027_Grid.xlsx"),
    ("Production Deliverable", r"C:\Users\HP\Downloads\Harbor_Health_Silver_6A_2027_Grid.xlsx"),
    ("Production Deliverable", r"C:\Users\HP\Downloads\Harbor_Health_Silver_6AS_2027_Grid.xlsx"),
]

print("="*150)
print(f"{'Category':<27} | {'Workbook File':<42} | {'Rows':<5} | {'Auth Yes':<8} | {'Auth $0':<8} | {'Auth $2k':<8} | {'Visit Capture Grouped Networks'}")
print("="*150)

for cat, fpath in workbooks:
    if not os.path.exists(fpath):
        continue
    fname = os.path.basename(fpath)
    wb = openpyxl.load_workbook(fpath, data_only=True)
    
    # Determine which sheet to read
    if 'HHIFPFHTX_PAR' in wb.sheetnames:
        ws = wb['HHIFPFHTX_PAR']
        is_split = True
    elif 'Master Plan Grid' in wb.sheetnames:
        ws = wb['Master Plan Grid']
        is_split = False
    else:
        ws = wb.worksheets[0]
        is_split = False
        
    # Find header row
    header_row_idx = None
    headers = []
    for r in range(1, 25):
        row_vals = [str(cell.value).strip() if cell.value is not None else '' for cell in ws[r]]
        if any('Determinant Name' in v for v in row_vals) or any('Authorization Required' in v for v in row_vals):
            header_row_idx = r
            headers = row_vals
            break
            
    if header_row_idx is None:
        print(f"ERROR: Could not find header row in {fname}")
        continue

    # Find columns
    auth_req_col = None
    auth_amt_col = None
    vc_col = None
    net_col = None
    det_name_col = None
    
    for idx, h in enumerate(headers):
        if 'Authorization Required' in h:
            auth_req_col = idx
        elif 'Authorization Amount' in h:
            auth_amt_col = idx
        elif 'Visit Capture Grouped Networks' in h or 'Visit Capture Networks' in h:
            vc_col = idx
        elif h == 'Network' or h == 'Network ID':
            net_col = idx
        elif 'Determinant Name' in h:
            det_name_col = idx
            
    total_net_rows = 0
    yes_cnt = 0
    zero_cnt = 0
    twok_cnt = 0
    vc_strings = set()
    
    for row in ws.iter_rows(min_row=header_row_idx + 1, values_only=True):
        if not is_split:
            if net_col is not None and row[net_col] != 'HHIFPFHTX_PAR':
                continue
        
        # Check if determinant name exists
        if det_name_col is not None:
            if row[det_name_col] is None or str(row[det_name_col]).strip() == '':
                continue
        else:
            if all(c is None for c in row):
                continue
            
        total_net_rows += 1
        
        auth_req = str(row[auth_req_col]).strip().lower() if auth_req_col is not None and row[auth_req_col] is not None else ''
        auth_amt = row[auth_amt_col] if auth_amt_col is not None else None
        vc = str(row[vc_col]).strip() if vc_col is not None and row[vc_col] is not None else ''
        
        if auth_req == 'yes' or auth_req == 'y':
            yes_cnt += 1
            if auth_amt in [2000, '2000', 2000.0, '2000.00', '$2,000']:
                twok_cnt += 1
            elif auth_amt in [0, '0', 0.0, '0.00', '0.0', '0.000', '$0']:
                zero_cnt += 1
            else:
                try:
                    fval = float(str(auth_amt).replace('$', '').replace(',', '').strip())
                    if fval == 2000.0:
                        twok_cnt += 1
                    elif fval == 0.0:
                        zero_cnt += 1
                except:
                    pass
                
        if vc and vc != 'None':
            vc_strings.add(vc)
            
    vc_disp = str(sorted(list(vc_strings)))
    print(f"{cat:<27} | {fname:<42} | {total_net_rows:<5} | {yes_cnt:<8} | {zero_cnt:<8} | {twok_cnt:<8} | {vc_disp}")

print("="*150)
