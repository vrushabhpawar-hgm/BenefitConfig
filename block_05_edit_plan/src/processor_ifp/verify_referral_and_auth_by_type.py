import openpyxl, os

workbooks = [
    # 4 Jennifer Review Plans
    ("Silver 5A", "HMO (Non-Standard)", r"C:\Users\HP\Downloads\Harbor_Health_Silver_5A_2027_Grid.xlsx"),
    ("Silver 5AS", "Open Access / EPO", r"C:\Users\HP\Downloads\Harbor_Health_Silver_5AS_2027_Grid.xlsx"),
    ("Silver 6A", "HMO (Non-Standard)", r"C:\Users\HP\Downloads\Harbor_Health_Silver_6A_2027_Grid.xlsx"),
    ("Silver 6AS", "Open Access / EPO", r"C:\Users\HP\Downloads\Harbor_Health_Silver_6AS_2027_Grid.xlsx"),
    
    # 4 Target Plans
    ("Silver 4xs", "Open Access / EPO (Standard 73 CSR)", r"C:\Users\HP\Downloads\Harbor_Health_Silver_4xs_2027_Grid.xlsx"),
    ("Silver 2x", "HMO (AI/AN $0 Cost Share)", r"C:\Users\HP\Downloads\Harbor_Health_Silver_2x_2027_Grid.xlsx"),
    ("Gold 3x", "HMO (AI/AN Ltd Cost Share)", r"C:\Users\HP\Downloads\Harbor_Health_Gold_3x_2027_Grid.xlsx"),
    ("Silver 1xs", "Open Access / EPO (Standard Silver)", r"C:\Users\HP\Downloads\Harbor_Health_Silver_1xs_2027_Grid.xlsx"),
    
    # Gold Reference Plans
    ("Gold 1A", "HMO (Non-Standard)", r"C:\Users\HP\Downloads\Harbor_Health_Gold_1A_2027_Grid.xlsx"),
    ("Gold 1AS", "Open Access / EPO", r"C:\Users\HP\Downloads\Harbor_Health_Gold_1AS_2027_Grid.xlsx"),
]

print("="*160)
print(f"{'Plan Code':<12} | {'Plan Type / Model':<35} | {'Network Tab':<15} | {'Referral Yes':<12} | {'Ref Status':<12} | {'Auth Yes':<9} | {'Auth $0':<8} | {'Auth $2k':<8} | {'Auth No':<8} | {'Auth Status'}")
print("="*160)

for pcode, ptype, fpath in workbooks:
    if not os.path.exists(fpath):
        print(f"File not found: {fpath}")
        continue
        
    wb = openpyxl.load_workbook(fpath, data_only=True)
    is_hmo = "HMO" in ptype
    
    for sname in ['HHIFPTX_PAR', 'HHIFPFHTX_PAR', 'HHTX_NONPAR']:
        if sname not in wb.sheetnames:
            continue
        ws = wb[sname]
        
        # Header row 10
        headers = [str(ws.cell(10, c).value or '').strip() for c in range(1, ws.max_column + 1)]
        
        # Columns: Target Col 64 (IsReferral) explicitly
        ref_col = headers.index('IsReferral') + 1 if 'IsReferral' in headers else 64
                
        auth_req_col = None
        auth_amt_col = None
        for idx, h in enumerate(headers, 1):
            if 'Authorization Required' in h:
                auth_req_col = idx
            elif 'Authorization Amount' in h:
                auth_amt_col = idx
                
        ref_yes = 0
        auth_yes = 0
        auth_zero = 0
        auth_twok = 0
        auth_no = 0
        
        for r in range(11, ws.max_row + 1):
            # Referral check
            rval = str(ws.cell(r, ref_col).value or '').strip().lower()
            if rval in ['yes', 'true', '1']:
                ref_yes += 1
                    
            # Auth check
            if auth_req_col:
                aval = str(ws.cell(r, auth_req_col).value or '').strip().lower()
                aamt = ws.cell(r, auth_amt_col).value if auth_amt_col else None
                
                if aval in ['yes', 'true', '1']:
                    auth_yes += 1
                    try:
                        famt = float(str(aamt).replace('$', '').replace(',', '').strip())
                        if famt == 2000.0:
                            auth_twok += 1
                        elif famt == 0.0:
                            auth_zero += 1
                    except:
                        pass
                elif aval in ['no', 'false', '0']:
                    auth_no += 1
                    
        # Verification expectations:
        # Referral: HMO expects 112 on In-Network (or >0); EPO expects 0 on all
        if is_hmo:
            ref_verif = "PASS (HMO)" if ref_yes > 0 else f"FAIL ({ref_yes})"
        else:
            ref_verif = "PASS (EPO)" if ref_yes == 0 else f"FAIL ({ref_yes})"
            
        # Auth: In-Network expects 120 Yes (17 @ $2k, 103 @ $0), 318 No
        # Non-Par expects 388 Yes (@ $0), 50 No
        if sname in ['HHIFPTX_PAR', 'HHIFPFHTX_PAR']:
            auth_verif = "PASS (120/17/103)" if (auth_yes == 120 and auth_twok == 17 and auth_zero == 103 and auth_no == 318) else f"FAIL ({auth_yes}/{auth_twok}/{auth_zero})"
        else:
            auth_verif = "PASS (388/0/388)" if (auth_yes == 388 and auth_zero == 388 and auth_no == 50) else f"FAIL ({auth_yes}/{auth_zero})"
            
        print(f"{pcode:<12} | {ptype:<35} | {sname:<15} | {ref_yes:<12} | {ref_verif:<12} | {auth_yes:<9} | {auth_zero:<8} | {auth_twok:<8} | {auth_no:<8} | {auth_verif}")
    print("-" * 160)
