import openpyxl, os, glob
import pandas as pd

plans = [
    # Jennifer Ground Truth Plans
    {"code": "Silver 5A", "type": "HMO (CSR 87%)", "file": r"C:\Users\HP\Downloads\Harbor_Health_Silver_5A_2027_Grid.xlsx"},
    {"code": "Silver 5AS", "type": "Open Access (CSR 87%)", "file": r"C:\Users\HP\Downloads\Harbor_Health_Silver_5AS_2027_Grid.xlsx"},
    {"code": "Silver 6A", "type": "HMO (CSR 94%)", "file": r"C:\Users\HP\Downloads\Harbor_Health_Silver_6A_2027_Grid.xlsx"},
    {"code": "Silver 6AS", "type": "Open Access (CSR 94%)", "file": r"C:\Users\HP\Downloads\Harbor_Health_Silver_6AS_2027_Grid.xlsx"},
    
    # Priority Target Plans
    {"code": "Silver 4xs", "type": "Open Access (CSR 73%)", "file": r"C:\Users\HP\Downloads\Harbor_Health_Silver_4xs_2027_Grid.xlsx"},
    {"code": "Silver 2x", "type": "HMO (AI/AN $0)", "file": r"C:\Users\HP\Downloads\Harbor_Health_Silver_2x_2027_Grid.xlsx"},
    {"code": "Gold 3x", "type": "HMO (AI/AN Ltd)", "file": r"C:\Users\HP\Downloads\Harbor_Health_Gold_3x_2027_Grid.xlsx"},
    {"code": "Silver 1xs", "type": "Open Access (Base)", "file": r"C:\Users\HP\Downloads\Harbor_Health_Silver_1xs_2027_Grid.xlsx"},
    
    # Approved Gold Plans
    {"code": "Gold 1A", "type": "HMO (Non-Standard)", "file": r"C:\Users\HP\Downloads\Harbor_Health_Gold_1A_2027_Grid.xlsx"},
    {"code": "Gold 1AS", "type": "Open Access (Non-Standard)", "file": r"C:\Users\HP\Downloads\Harbor_Health_Gold_1AS_2027_Grid.xlsx"},
]

key_dids = {
    'PCP_PHYS_SVCS_1': 'PCP Visit',
    'SPEC_SVCS_EVAL_MGMNT': 'Specialist Visit',
    'URGENT_CARE_VISITS': 'Urgent Care',
    'EMERGENCY_ROOM_OPH': 'Emergency Room',
    'IP_HOSP_ADMIT': 'Inpatient Hospital',
    'SURGERY_ASC_FACILITY_1_TIER': 'Outpatient Surgery',
    'AMBULANCE_GROUND': 'Ambulance'
}

print("="*175)
print(f"{'Plan Code':<11} | {'Plan Model / Tier':<25} | {'Deductible (Ind/Fam)':<22} | {'MOOP (Ind/Fam)':<20} | {'PCP Rate':<12} | {'Specialist':<14} | {'Urgent Care':<13} | {'Emergency Rm':<16} | {'Inpatient':<16} | {'Outpatient'}")
print("="*175)

for p in plans:
    fpath = p['file']
    if not os.path.exists(fpath):
        continue
    wb = openpyxl.load_workbook(fpath, data_only=True)
    ws = wb['HHIFPTX_PAR']
    
    # Metadata
    ded_ind = ws.cell(6, 2).value
    ded_fam = ws.cell(6, 3).value
    moop_ind = ws.cell(7, 2).value
    moop_fam = ws.cell(7, 3).value
    
    try:
        ded_str = f"${int(ded_ind):,} / ${int(ded_fam):,}" if ded_ind is not None else "-"
    except:
        ded_str = f"{ded_ind} / {ded_fam}"
        
    try:
        moop_str = f"${int(moop_ind):,} / ${int(moop_fam):,}" if moop_ind is not None else "-"
    except:
        moop_str = f"{moop_ind} / {moop_fam}"
    
    # Headers
    hrow = 10
    headers = [str(ws.cell(hrow, c).value or '').strip() for c in range(1, ws.max_column + 1)]
    did_col = headers.index('DETERMINANT ID') + 1
    st_col = headers.index('Share Type') + 1
    amt_col = headers.index('Amount ($)') + 1
    ded_app_col = headers.index('Applies to Plan Deductible') + 1
    
    rates = {}
    for r in range(hrow + 1, ws.max_row + 1):
        did = str(ws.cell(r, did_col).value or '').strip()
        if did in key_dids:
            st = str(ws.cell(r, st_col).value or '').strip()
            amt = ws.cell(r, amt_col).value
            ded_app = str(ws.cell(r, ded_app_col).value or '').strip()
            
            # format rate
            if st.lower() in ['co-payment', 'copay']:
                rate_str = f"${int(amt)}" if amt is not None else "$0"
            elif st.lower() in ['co-insurance', 'coinsurance']:
                pct = int(amt * 100) if (amt is not None and amt <= 1.0) else (int(amt) if amt is not None else 0)
                rate_str = f"{pct}%" + (" (ded)" if ded_app.lower() == 'yes' else "")
            else:
                rate_str = "$0"
            rates[did] = rate_str
            
    pcp = rates.get('PCP_PHYS_SVCS_1', '-')
    spec = rates.get('SPEC_SVCS_EVAL_MGMNT', '-')
    urg = rates.get('URGENT_CARE_VISITS', '-')
    er = rates.get('EMERGENCY_ROOM_OPH', '-')
    inp = rates.get('IP_HOSP_ADMIT', '-')
    surg = rates.get('SURGERY_ASC_FACILITY_1_TIER', '-')
    
    print(f"{p['code']:<11} | {p['type']:<25} | {ded_str:<22} | {moop_str:<20} | {pcp:<12} | {spec:<14} | {urg:<13} | {er:<16} | {inp:<16} | {surg}")

print("="*175)
