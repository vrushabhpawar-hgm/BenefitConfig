import openpyxl

files = {
    'Silver_4xs (Generated)': r'C:\Users\HP\Downloads\Harbor_Health_Silver_4xs_2027_Grid.xlsx',
    'Silver_2x (Generated)': r'C:\Users\HP\Downloads\Harbor_Health_Silver_2x_2027_Grid.xlsx',
    'Gold_3x (Generated)': r'C:\Users\HP\Downloads\Harbor_Health_Gold_3x_2027_Grid.xlsx',
    'Silver_1xs (Generated)': r'C:\Users\HP\Downloads\Harbor_Health_Silver_1xs_2027_Grid.xlsx',
    'Silver_5AS (JenCreated)': r'C:\Users\HP\Downloads\Harbor_Health_Silver_5AS_Grid_JenCreated.xlsx'
}

for label, fpath in files.items():
    wb = openpyxl.load_workbook(fpath, data_only=True)
    print(f"\n================================================================================")
    print(f"AUDITING SME DISCREPANCIES (C1 - C12) FOR: {label}")
    print(f"================================================================================")
    
    # C1 & C2: NONPAR Authorization
    ws_nonpar = wb['HHTX_NONPAR']
    c1_yes = sum(1 for r in range(11, ws_nonpar.max_row+1) if ws_nonpar.cell(r, 33).value == 'Yes')
    c1_amt_0 = sum(1 for r in range(11, ws_nonpar.max_row+1) if ws_nonpar.cell(r, 35).value in (0, '0', 0.0))
    c2_amt_2000 = sum(1 for r in range(11, ws_nonpar.max_row+1) if ws_nonpar.cell(r, 35).value in (2000, '2000', 2000.0))
    print(f"C1 & C2 (NONPAR Auth): Auth Required='Yes': {c1_yes}/438 | Auth Amount=$0: {c1_amt_0} | Auth Amount=$2000: {c2_amt_2000}")
    
    # C3: Limit Per Type
    per_types = set()
    for sname in ['HHIFPTX_PAR', 'HHTX_NONPAR', 'HHIFPFHTX_PAR']:
        ws = wb[sname]
        for r in range(11, ws.max_row+1):
            pt = ws.cell(r, 41).value
            if pt:
                per_types.add(pt)
    print(f"C3 (Limit Per Type values present): {per_types}")
    
    # C4: Visit Capture Grouped Networks
    vc_nets = set()
    for sname in ['HHIFPTX_PAR', 'HHTX_NONPAR', 'HHIFPFHTX_PAR']:
        ws = wb[sname]
        for r in range(11, ws.max_row+1):
            vn = ws.cell(r, 61).value
            if vn:
                vc_nets.add(vn)
    print(f"C4 (Visit Capture Networks present): {vc_nets}")
    
    # C6: Quantity Basis for office/infusion/genetic
    qb_counts = {}
    for r in range(11, wb['HHIFPTX_PAR'].max_row+1):
        did = wb['HHIFPTX_PAR'].cell(r, 1).value
        qb = wb['HHIFPTX_PAR'].cell(r, 26).value
        if did in ['GENETIC_TEST_LABS_PCP_NO_PA', 'INJ_ADMIN_FEES_COM_PCP', 'DIAG_PROC_TEST_PHY_SVCS_1_PCP']:
            qb_counts[did] = qb
    print(f"C6 (Sample Quantity Basis): {qb_counts}")
    
    # C7: Pediatric Routine Vision Exam limit
    ped_vis_limits = []
    for r in range(11, wb['HHIFPTX_PAR'].max_row+1):
        did = wb['HHIFPTX_PAR'].cell(r, 1).value
        if did == 'VISION_PEDIATRIC_ROUTINE_EXAM':
            ped_vis_limits.append((wb['HHIFPTX_PAR'].cell(r, 38).value, wb['HHIFPTX_PAR'].cell(r, 39).value, wb['HHIFPTX_PAR'].cell(r, 41).value))
    print(f"C7 (Pediatric Routine Vision Limit): {ped_vis_limits}")
    
    # C8: Chemo and Express Urgent Care Pay Actions
    chemo_pacts = []
    for sname in ['HHIFPTX_PAR', 'HHTX_NONPAR', 'HHIFPFHTX_PAR']:
        ws = wb[sname]
        for r in range(11, ws.max_row+1):
            did = ws.cell(r, 1).value
            if did in ['CHEMO_SVCS_1', 'HH_EXPRESS_URGENT_CARE']:
                pact = ws.cell(r, 53).value
                if pact:
                    chemo_pacts.append((sname, did, pact))
    print(f"C8 (Chemo / Urgent Care remaining pay actions): {chemo_pacts if chemo_pacts else 'NONE (Clean)'}")
    
    # C9: Visit Capture Grouped Determinants
    vc_dets = set()
    for sname in ['HHIFPTX_PAR', 'HHTX_NONPAR', 'HHIFPFHTX_PAR']:
        ws = wb[sname]
        for r in range(11, ws.max_row+1):
            vd = ws.cell(r, 62).value
            if vd:
                vc_dets.add(vd[:50] + "...")
    print(f"C9 (Visit Capture Grouped Determinant signatures): {len(vc_dets)} patterns found -> {vc_dets}")
    
    # C10: Plan Code formatting
    pcode_sample = wb['HHIFPTX_PAR'].cell(11, 5).value
    print(f"C10 (Plan Code format): {pcode_sample}")
    
    # C11: System Order
    so_blank = sum(1 for r in range(11, wb['HHIFPTX_PAR'].max_row+1) if not wb['HHIFPTX_PAR'].cell(r, 30).value)
    print(f"C11 (System Order blank rows in PAR): {so_blank}/438")
    
    # C12: Stacking
    stk_violations = 0
    for r in range(11, wb['HHIFPTX_PAR'].max_row+1):
        amt = wb['HHIFPTX_PAR'].cell(r, 28).value
        stat = wb['HHIFPTX_PAR'].cell(r, 19).value
        cp = wb['HHIFPTX_PAR'].cell(r, 21).value
        co = wb['HHIFPTX_PAR'].cell(r, 22).value
        try:
            val = float(amt)
            if val > 0 and stat != 'Not Covered' and (cp != 'Yes' or co != 'Yes'):
                stk_violations += 1
        except:
            pass
    print(f"C12 (Stacking violations where Amount > 0 and Status != 'Not Covered'): {stk_violations}")
