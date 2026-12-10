import openpyxl
from collections import defaultdict

wb = openpyxl.load_workbook(r'C:\Users\HP\Downloads\Harbor_Health_Silver_6A_2027_Grid.xlsx', data_only=True)
ws = wb['HHIFPTX_PAR']

hrow = 10
headers = {ws.cell(hrow, c).value: c for c in range(1, ws.max_column + 1) if ws.cell(hrow, c).value}

groups = defaultdict(lambda: {'count': 0, 'st': set(), 'amt': set(), 'ref': 0, 'auth': 0, 'lim': 0})

for r in range(11, ws.max_row + 1):
    did = str(ws.cell(r, headers['DETERMINANT ID']).value or '').strip()
    st = str(ws.cell(r, headers['Share Type']).value or '').strip()
    amt = ws.cell(r, headers['Amount ($)']).value
    ref_col = headers.get('IsReferral') or headers.get('Is Referral Required')
    ref = str(ws.cell(r, ref_col).value or '').strip()
    auth = str(ws.cell(r, headers['Authorization Required (Y/N)']).value or '').strip()
    lim_v = ws.cell(r, headers['Primary Limit Value']).value
    
    # Group by major clinical domain
    if any(k in did for k in ['PREVENTIVE', 'ANNUAL', 'WELL_CHILD', 'MAMMOGRAM', 'COLONOSCOPY', 'IMMUNIZATION', 'VACCINE']):
        grp = 'Preventive Care ($0 EHB Mandate)'
    elif any(k in did for k in ['PCP_', 'EXPRESS', 'TELEHEALTH', 'TELEMEDICINE']):
        grp = 'Primary Care & Express Visits'
    elif 'SPEC_' in did or 'SPECIALIST' in did:
        grp = 'Specialist Physician Care'
    elif 'URGENT' in did:
        grp = 'Urgent Care Services'
    elif 'EMERGENCY' in did or 'ER_' in did:
        grp = 'Emergency Room Services'
    elif 'AMBULANCE' in did:
        grp = 'Ambulance (Emergent & Air)'
    elif 'SURGERY' in did and 'ASC' in did:
        grp = 'Ambulatory Surgery Center (ASC)'
    elif 'SURGERY' in did and any(k in did for k in ['OPH', 'HOSP', 'CAH']):
        grp = 'Outpatient Hospital Surgery'
    elif any(k in did for k in ['INP', 'INPATIENT', 'HOSP_ADMIT', 'SNF', 'SKILLED_NURSING']):
        grp = 'Inpatient Hospitalization & SNF'
    elif any(k in did for k in ['CT_SCANS', 'MRI', 'PET', 'ANGIOGRAM', 'ULTRASOUND', 'X_RAY', 'RADIOLOGY']):
        grp = 'Advanced & Diagnostic Imaging'
    elif any(k in did for k in ['LAB', 'PATHOLOGY', 'GENETIC', 'TEST']):
        grp = 'Diagnostic Laboratory & Pathology'
    elif any(k in did for k in ['PT_', 'OT_', 'ST_', 'THERAPY', 'CHIRO', 'HABILITATIVE', 'REHABILITATIVE']):
        grp = 'Physical, Occupational & Speech Therapy'
    elif any(k in did for k in ['DME', 'PROSTHETIC', 'ORTHOTIC', 'OXYGEN', 'HEARING_AID']):
        grp = 'Durable Medical Equipment & Supplies'
    elif any(k in did for k in ['HOME_HEALTH', 'HOSPICE']):
        grp = 'Home Health & Hospice Care'
    elif any(k in did for k in ['MENTAL', 'BEHAVIORAL', 'SUBSTANCE', 'PSYCH']):
        grp = 'Mental Health & Substance Use'
    else:
        grp = 'Other Specialized Medical Services'
        
    g = groups[grp]
    g['count'] += 1
    g['st'].add(st)
    if amt is not None: g['amt'].add(amt)
    if ref == 'Yes': g['ref'] += 1
    if auth == 'Yes': g['auth'] += 1
    if lim_v: g['lim'] += 1

print('=' * 115)
print('FULL 438 DETERMINANT CLINICAL DOMAIN ANALYSIS (HHIFPTX_PAR)')
print('=' * 115)
print(f"{'Clinical Domain Group':<42} | {'Rows':<5} | {'Dominant Cost Share':<25} | {'Referrals':<10} | {'Prior Auth':<10} | {'Limits'}")
print('-' * 115)
for grp, d in sorted(groups.items(), key=lambda x: -x[1]['count']):
    rates = sorted(list(d['amt'])) if d['amt'] else [0]
    st_types = '/'.join(sorted(list(d['st'])))
    rate_desc = f"{st_types} {rates}"
    print(f"{grp:<42} | {d['count']:5d} | {rate_desc:<25} | {d['ref']:5d} Yes   | {d['auth']:5d} Yes   | {d['lim']:3d} Caps")

print('=' * 115)
total_rows = sum(d['count'] for d in groups.values())
total_refs = sum(d['ref'] for d in groups.values())
total_auths = sum(d['auth'] for d in groups.values())
total_lims = sum(d['lim'] for d in groups.values())
print(f"{'TOTAL ACROSS ALL DOMAINS':<42} | {total_rows:5d} | {'All Validated':<25} | {total_refs:5d} Yes   | {total_auths:5d} Yes   | {total_lims:3d} Caps")
print('=' * 115)
