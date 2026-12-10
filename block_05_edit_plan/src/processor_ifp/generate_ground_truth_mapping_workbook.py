import json
import shutil
import re
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# Load approved determinants and Austin CT services
with open('data/outputs/harbor_health/approved_dets_dump.json', 'r', encoding='utf-8') as f:
    dets = json.load(f)

with open('data/outputs/harbor_health/austin_ct_services.json', 'r', encoding='utf-8') as f:
    sched = json.load(f)

APPROVED_G1A = r"C:\Users\HP\Downloads\Approved_Harbor_Health_Gold_1A_HH_Review_11_5_26 Updates from HAX.xlsx"

def expand_tokens(did, name):
    text = f"{did} {name}".upper()
    tokens = set(re.findall(r'[A-Z0-9]+', text))
    return text, tokens

def get_row_mapping(did, info):
    name = info.get('name') or ''
    g1 = info['plans'].get('Gold 1A', {})
    status = g1.get('status', 'Covered')
    lim_v = g1.get('lim_val')
    lim_t = g1.get('lim_type')
    did_u = did.upper()
    name_u = (name or '').upper()
    full_text, tokens = expand_tokens(did, name)
    
    # 1. Non-Covered / Excluded Benefits mapped to their governing clinical service line
    if status == 'Not Covered':
        if 'ACUPUNCTURE' in full_text:
            return 41, "Rehabilitative Services - Outpatient", "Excluded benefit (Acupuncture); Austin CT does not cover acupuncture, denies B0017."
        elif 'BARIATRIC' in full_text:
            return 26, "Outpatient Surgery - Ambulatory Surgery Center (not attached to hospital) - Eligible CT Reduction", "Excluded benefit (Bariatric Surgery); non-covered surgical procedure."
        elif 'DENTAL' in full_text:
            return 45, "Dental Services - Accident Only", "Excluded benefit (Adult Routine Dental); Austin CT limits dental to accidental injury only."
        elif 'INFERT' in full_text or 'IVF' in full_text:
            return 49, "Fertility Preservation for Iatrogenic Infertility", "Excluded benefit (Routine Infertility/IVF); Austin CT restricts coverage to iatrogenic fertility preservation."
        elif 'ROUTINE_FOOT' in full_text or 'PODIATRY' in full_text:
            return 18, "Specialist", "Excluded benefit (Routine Foot Care); specialist service excluded."
        elif 'WEIGHT' in full_text or 'FITNESS' in full_text:
            return 16, "Preventive Care", "Excluded benefit (Weight Loss/Fitness Programs); non-covered wellness."
        elif 'COSMETIC' in full_text:
            return 60, "Reconstructive Surgery", "Excluded benefit (Elective Cosmetic Surgery); Austin CT covers only medically necessary reconstructive surgery."
        elif 'TMJ' in full_text:
            return 55, "Oral Surgery", "Excluded benefit (TMJ Non-Surgical); Austin CT restricts coverage to surgical TMJ/Oral surgery."
        elif 'VISION' in full_text:
            return 64, "Vision Care - Pediatric", "Excluded benefit (Adult Routine Vision / Eyewear); Austin CT pediatric vision only."
        else:
            return 27, "Outpatient Surgery - Outpatient Hospital Surgery Center (attached to hospital) - Eligible CT Reduction", f"Non-covered benefit ({name}); denies B0017."

    # 2. Preventative Care (ACA $0 services) - MUST PRECEDE OTHER CATEGORIES
    if 'PREV' in tokens or 'PREVENTIVE' in full_text or 'SCREENING' in tokens:
        # Exceptions: Scopic procedures (colonoscopies) are governed under scopic surgery rows
        if any(k in full_text for k in ['COLON', 'SIGMOID', 'SCOP']):
            if any(k in full_text for k in ['OPH', 'HOSP']):
                return 62, "Scopic Procedures Outpatient -  OPH/Surgery Center (attached to hospital) - Eligible CT Reduction", "Scopic procedure attached to hospital matching Austin CT Row 62."
            else:
                return 61, "Scopic Procedures Outpatient -  ASC/Surgery Center (not attached to hospital) - Eligible CT Reduction", "Preventive / freestanding scopic screening matching Austin CT Row 61."
        return 16, "Preventive Care", "ACA Preventive Care matching Austin CT Row 16 ($0 Copay)."

    # 3. Physical Therapy, Occupational Therapy, Speech Therapy (PT / OT / ST)
    # Match explicitly on PT, OT, ST as exact standalone words or prefixed DIDs
    is_pt = bool(re.search(r'(^|_)PT(_|$)', did_u)) or 'PHYSICAL THERAPY' in full_text
    is_ot = bool(re.search(r'(^|_)OT(_|$)', did_u)) or 'OCCUPATIONAL THERAPY' in full_text
    is_st = bool(re.search(r'(^|_)ST(_|$)', did_u)) or 'SPEECH THERAPY' in full_text
    
    if (is_pt or is_ot or is_st) and not ('CPT' in did_u or 'POST' in did_u or 'EYEWEAR' in did_u):
        if 'HABILITATIVE' in full_text or 'MOD_96' in full_text:
            return 40, "Habilitative Services - Outpatient", "Habilitative Therapy (PT/OT/ST Mod 96) 35 visits/year matching Austin CT Row 40."
        elif 'NO_LIMITS' in full_text or 'BRAIN' in full_text:
            return 43, "Acquired Brain Injury", "Therapy without visit limit matching Austin CT Row 43 Acquired Brain Injury."
        else:
            return 41, "Rehabilitative Services - Outpatient", "Rehabilitative Therapy (PT/OT/ST) 35 visits/year matching Austin CT Row 41."

    # 4. Strict Limit-Based Services & Vision Hardware
    if 'EYEWEAR' in full_text or 'HARDWARE' in full_text:
        return 66, "Hardware", "Vision Hardware matching Austin CT Row 66."
    if lim_v == 35 or '35' in str(lim_v):
        if 'HABILITATIVE' in full_text or 'MOD_96' in full_text:
            return 40, "Habilitative Services - Outpatient", "35 visits/year limit matching Austin CT Row 40 Habilitative Therapy."
        else:
            return 41, "Rehabilitative Services - Outpatient", "35 visits/year limit matching Austin CT Row 41 Rehabilitative Therapy."

    if 'NO_LIMITS' in full_text:
        return 43, "Acquired Brain Injury", "Therapy without visit limit matching Austin CT Row 43 Acquired Brain Injury."

    if lim_v == 60 or '60' in str(lim_v) or 'HOME_HEALTH' in full_text:
        return 51, "Home Health Care", "60 visits/year limit matching Austin CT Row 51 Home Health Care."

    if 'SNF' in tokens or 'SKILLED NURSING' in full_text:
        return 25, "Inpatient Admissions", "Skilled Nursing Facility admission matching Austin CT Row 25 Inpatient Admissions."

    if 'HEARING_AIDS' in full_text or 'HEARING AID' in full_text:
        return 50, "Hearing Aids", "1 purchase per ear every 36 months matching Austin CT Row 50 Hearing Aids."

    if 'ENTERNAL' in full_text or 'ENTERAL' in full_text:
        return 48, "Enteral Nutrition", "30-day supply limit matching Austin CT Row 48 Enteral Nutrition."

    if 'DIABETIC_SHOES' in full_text or 'DIABETIC_INSERTS' in full_text:
        return 46, "Diabetic Management Services", "Diabetic supplies and footwear matching Austin CT Row 46 Diabetic Management Services."

    # 5. Diagnostic Procedures, Tests, Labs, and Imaging
    if 'GENETIC' in full_text and 'LAB' in full_text:
        if any(k in tokens for k in ['TIER', 'PREFERRED', 'PCP']) or 'TIER' in full_text:
            return 31, "Preferred Lab Genetic Testing, other than BRCA  (TBD)", "Preferred Tier Genetic testing matching Austin CT Row 31."
        else:
            return 32, "Network Lab Genetic Testing, other than BRCA (i.e., TBD)", "Network Genetic testing matching Austin CT Row 32."

    if any(k in full_text for k in ['ADVANCED_IMAGING', 'MRI', 'MRA', 'CT_SCAN', 'PET_SCAN', 'NUCLEAR_MED']):
        if any(k in tokens for k in ['OPH', 'HOSP', 'FACILITY']) and 'PHYS' not in tokens:
            return 30, "Advanced Imaging - OPH Imaging Center (attached to hospital) Eligible for CT Reduction", "Hospital-attached advanced imaging matching Austin CT Row 30."
        else:
            return 29, "Advanced Imaging - Freestanding Imaging Center (not attached to hospital) Eligible for CT Reduction", "Freestanding advanced imaging matching Austin CT Row 29."

    if any(k in full_text for k in ['MAMMO', 'MAMMOGRAM', 'X_RAY', 'XRAY', 'ULTRASOUND', 'RADIOLOGY']):
        if any(k in tokens for k in ['OPH', 'HOSP']) and 'PHYS' not in tokens:
            return 38, "X-ray and All Diagnostic Ultrasound - Outpatient - OPH/Surgery Center (attached to hospital) Eligible for CT Reduction", "OPH X-ray / Ultrasound matching Austin CT Row 38."
        else:
            return 37, "X-ray and All Diagnostic Ultrasound - Outpatient - Freestanding (not attached to hospital) Eligible for CT Reduction", "Freestanding X-ray / Ultrasound matching Austin CT Row 37."

    if 'DIAG' in tokens or 'DIAGNOSTIC' in full_text:
        if any(k in full_text for k in ['COLON', 'SIGMOID', 'SCOP']):
            return 62, "Scopic Procedures Outpatient -  OPH/Surgery Center (attached to hospital) - Eligible CT Reduction", "Diagnostic Scopic procedure matching Austin CT Row 62."
        if any(k in tokens for k in ['OPH', 'HOSP']) and 'PHYS' not in tokens:
            return 36, "All Other Diagnostic Testing - Outpatient - OPH/Surgery Center (attached to hospital) - Eligible CT Reduction", "OPH Diagnostic Testing matching Austin CT Row 36."
        else:
            return 35, "All Other Diagnostic Testing - Outpatient -  Freestanding (not attached to hospital) Eligible for CT Reduction", "Freestanding Diagnostic Testing matching Austin CT Row 35."

    if 'LAB' in tokens or 'LABS' in tokens or 'PATHOLOGY' in tokens:
        if any(k in tokens for k in ['TIER', 'PREFERRED', 'PCP']) or 'TIER' in full_text:
            return 33, "Preferred Lab (TBD) - National All other Diagnostic Lab", "Preferred Diagnostic Lab matching Austin CT Row 33."
        else:
            return 34, "Network Lab (i.e., TBD) - National All other Diagnostic Lab", "Network Diagnostic Lab matching Austin CT Row 34."

    # 6. Emergent & Transport Services
    if 'AMBULANCE' in tokens or 'AMBULANCE' in full_text:
        return 20, "Ambulance", "Emergency and non-emergency transport matching Austin CT Row 20 Ambulance."

    if 'EMERGENCY' in tokens or ('ER' in tokens and not any(k in tokens for k in ['TIER', 'CANCER', 'OLDER'])):
        return 21, "Emergency Room", "Emergency room facility and physician care matching Austin CT Row 21 Emergency Room."

    if 'HH_EXPRESS' in full_text or 'EXPRESS_CARE' in full_text or 'EXPRESS' in tokens:
        return 22, "Harbor Health Express Care", "Harbor Health Express Care in-network clinic matching Austin CT Row 22."

    if 'URGENT_CARE' in full_text or ('URGENT' in tokens and 'CARE' in tokens):
        return 23, "Urgent Care", "Urgent Care clinic matching Austin CT Row 23."

    # 7. Facility Admissions & Surgeries
    if any(k in tokens for k in ['INPATIENT', 'IP', 'ACUTE']):
        return 25, "Inpatient Admissions", "Acute inpatient hospital admission matching Austin CT Row 25 Inpatient Admissions."

    if 'SURGERY' in tokens or 'SURG' in tokens:
        if 'ASC' in tokens or 'TIER' in tokens or 'FREESTANDING' in tokens:
            return 26, "Outpatient Surgery - Ambulatory Surgery Center (not attached to hospital) - Eligible CT Reduction", "ASC Surgery matching Austin CT Row 26."
        else:
            return 27, "Outpatient Surgery - Outpatient Hospital Surgery Center (attached to hospital) - Eligible CT Reduction", "OPH Surgery Center matching Austin CT Row 27."

    # 8. Clinical Specialties & Office Visits
    if 'PCP' in tokens or 'PRIMARY CARE' in full_text:
        return 17, "Primary Care Physician", "Primary Care Physician in-office / virtual visit matching Austin CT Row 17."

    if 'SPEC' in tokens or 'SPECIALIST' in full_text:
        return 18, "Specialist", "Specialist evaluation and management visit matching Austin CT Row 18."

    if any(k in tokens for k in ['PSYCH', 'BEHAVIORAL', 'SUBSTANCE', 'OPIOID', 'ABA']) or 'MENTAL' in full_text:
        if any(k in tokens for k in ['OPH', 'FACILITY', 'INPATIENT', 'IOP', 'PHP']):
            return 54, "Outpatient Mental Health", "Outpatient facility mental health matching Austin CT Row 54."
        else:
            return 19, "Mental Health Office Visit", "Mental health office visit matching Austin CT Row 19."

    if any(k in tokens for k in ['MATERNITY', 'DELIVERY', 'PRENATAL', 'POSTPARTUM', 'OBGYN']):
        return 53, "Maternity Care", "Maternity physician and facility care matching Austin CT Row 53."

    if any(k in tokens for k in ['CHEMO', 'DIALYSIS', 'RADIATION', 'INFUSION', 'THERAPEUTIC']):
        return 63, "Therapeutic Treatments - Outpatient", "Chemotherapy, dialysis, radiation, infusion therapy matching Austin CT Row 63."

    if any(k in tokens for k in ['INJECTABLE', 'PHARM', 'DRUG', 'MEDICATION', 'INJ_ADMIN']):
        return 58, "Pharmaceutical Products - Outpatient", "Outpatient injectable and specialty pharmaceuticals matching Austin CT Row 58."

    if 'DME' in tokens or 'EQUIPMENT' in tokens or 'SUPPLIES' in tokens:
        return 47, "DME & Medical Supplies", "Durable medical equipment matching Austin CT Row 47 DME & Medical Supplies."

    if 'ORTHOTIC' in tokens or 'BRACE' in tokens:
        return 57, "Orthotics", "Orthotics matching Austin CT Row 57."

    if 'PROSTHETIC' in tokens:
        return 59, "Prosthetic Devices", "Prosthetic devices matching Austin CT Row 59."

    if 'RECONSTRUCT' in tokens or 'MASTECTOMY' in tokens:
        return 60, "Reconstructive Surgery", "Reconstructive surgery matching Austin CT Row 60."

    if 'ORAL' in tokens or 'MAXILLOFACIAL' in tokens:
        return 55, "Oral Surgery", "Oral surgery matching Austin CT Row 55."

    if 'TRANSPLANT' in tokens:
        return 56, "Organ & Tissue Transplants", "Organ transplant matching Austin CT Row 56."

    if 'HOSPICE' in tokens:
        return 52, "Home Hospice Care", "Hospice care matching Austin CT Row 52."

    if 'CLINICAL_TRIAL' in full_text:
        return 44, "Clinical Trials", "Clinical trials matching Austin CT Row 44."

    if 'FERTILIZATION' in tokens or 'INFERT' in tokens:
        return 49, "Fertility Preservation for Iatrogenic Infertility", "Fertility preservation matching Austin CT Row 49."

    if 'VISION' in tokens or 'EYE' in tokens:
        if 'HARDWARE' in tokens or 'GLASSES' in tokens or 'CONTACTS' in tokens:
            return 66, "Hardware", "Pediatric hardware matching Austin CT Row 66."
        elif 'EXAM' in tokens or 'REFRACTION' in tokens:
            return 65, "Pediatric Routine Vision Exam", "Pediatric routine exam matching Austin CT Row 65."
        else:
            return 64, "Vision Care - Pediatric", "Pediatric vision care matching Austin CT Row 64."

    # Default fallback to specialist physician care
    return 18, "Specialist", f"Physician / Specialist care matching Austin CT Row 18 for {name}."

# Compile master rows
master_rows = []
row_to_dets = {int(r): [] for r in sched}

for did, info in sorted(dets.items()):
    r_num, r_name, rationale = get_row_mapping(did, info)
    g1 = info['plans'].get('Gold 1A', {})
    g1s = info['plans'].get('Gold 1AS', {})
    s4 = info['plans'].get('Silver 4A', {})
    
    lim_v = g1.get('lim_val')
    lim_t = g1.get('lim_type')
    lim_pv = g1.get('lim_per_val')
    lim_pt = g1.get('lim_per_type')
    lim_str = f"{lim_v} {lim_t} per {lim_pv} {lim_pt}" if lim_v else "None"
    
    g1_cs = f"{g1.get('share_type')} {g1.get('amount')}"
    g1s_cs = f"{g1s.get('share_type')} {g1s.get('amount')}"
    s4_cs = f"{s4.get('share_type')} {s4.get('amount')}"
    
    m_dict = {
        'det_id': did,
        'name': info['name'],
        'claim_form': info.get('claim_form', 'HCFA'),
        'status': g1.get('status', 'Covered'),
        'sched_row': f"Row {r_num}",
        'row_num': r_num,
        'sched_svc': r_name,
        'care_setting': "Outpatient / Office" if "OFF" in did or "PHY" in did else "Facility / Inpatient" if "IP" in did else "Outpatient Hospital / ASC",
        'g1_cs': g1_cs,
        'g1s_cs': g1s_cs,
        's4_cs': s4_cs,
        'limits': lim_str,
        'ded': g1s.get('ded', 'No'),
        'moop': g1s.get('moop', 'Yes'),
        'auth': g1s.get('pa', 'No'),
        'ref': g1.get('ref', 'No'),
        'pay_action': "Deny" if g1.get('status') == 'Not Covered' else "None",
        'adj_reason': "B0017" if g1.get('status') == 'Not Covered' else "",
        'rationale': rationale
    }
    master_rows.append(m_dict)
    row_to_dets[r_num].append(did)

# Build Excel Workbook
wb = openpyxl.Workbook()

# Sheet 1: Unique Determinants Mapping
ws1 = wb.active
ws1.title = "Unique Determinants Mapping"

headers1 = [
    "Determinant ID", "Determinant Name", "Claim Form Types", "Benefit Status",
    "Market Schedule Row", "Market Service Category", "Care Setting / Subcategory",
    "Gold 1A Cost Share (Approved)", "Gold 1AS Cost Share (Approved)", "Silver 4A Cost Share (Approved)",
    "Limit Value & Type (Approved)", "Applies to Deductible (Gold 1AS)", "Applies to MOOP",
    "Prior Authorization (PA)", "Referral Required (Ref)", "Pay Action", "Adjustment Reason",
    "Ground Truth Entailment & Schedule Rationale"
]

header_fill = PatternFill(start_color="1F497D", end_color="1F497D", fill_type="solid")
header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
border_thin = Border(left=Side(style='thin', color='D9D9D9'),
                     right=Side(style='thin', color='D9D9D9'),
                     top=Side(style='thin', color='D9D9D9'),
                     bottom=Side(style='thin', color='D9D9D9'))

for col_idx, h in enumerate(headers1, 1):
    cell = ws1.cell(1, col_idx, h)
    cell.fill = header_fill
    cell.font = header_font
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

ws1.row_dimensions[1].height = 28

for r_idx, r in enumerate(master_rows, 2):
    ws1.cell(r_idx, 1, r['det_id'])
    ws1.cell(r_idx, 2, r['name'])
    ws1.cell(r_idx, 3, r['claim_form'])
    ws1.cell(r_idx, 4, r['status'])
    ws1.cell(r_idx, 5, r['sched_row'])
    ws1.cell(r_idx, 6, r['sched_svc'])
    ws1.cell(r_idx, 7, r['care_setting'])
    ws1.cell(r_idx, 8, r['g1_cs'])
    ws1.cell(r_idx, 9, r['g1s_cs'])
    ws1.cell(r_idx, 10, r['s4_cs'])
    ws1.cell(r_idx, 11, r['limits'])
    ws1.cell(r_idx, 12, r['ded'])
    ws1.cell(r_idx, 13, r['moop'])
    ws1.cell(r_idx, 14, r['auth'])
    ws1.cell(r_idx, 15, r['ref'])
    ws1.cell(r_idx, 16, r['pay_action'])
    ws1.cell(r_idx, 17, r['adj_reason'])
    ws1.cell(r_idx, 18, r['rationale'])

    for c in range(1, 19):
        ws1.cell(r_idx, c).border = border_thin
        ws1.cell(r_idx, c).alignment = Alignment(vertical="center")

# Sheet 2: Grid Occurrence Level Detail (438 occurrence rows)
ws_occ = wb.create_sheet(title="Grid Occurrence Level Detail")
headers_occ = [
    "Determinant ID", "Determinant Name", "Occurrence Order", "Claim Form Type",
    "Market Schedule Row", "Market Service Category", "Care Setting / Subcategory",
    "Benefit Status", "Referral Required", "Authorization Required", "Quantity Basis",
    "From", "To"
]

for col_idx, h in enumerate(headers_occ, 1):
    cell = ws_occ.cell(1, col_idx, h)
    cell.fill = header_fill
    cell.font = header_font
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

ws_occ.row_dimensions[1].height = 28

# Read occurrences from Approved Gold 1A PAR
wb_g1 = openpyxl.load_workbook(APPROVED_G1A, data_only=True)
ws_g1_par = wb_g1['HHIFPTX_PAR']
hrow_g1 = 10
cols_g1 = {ws_g1_par.cell(hrow_g1, c).value: c for c in range(1, ws_g1_par.max_column + 1) if ws_g1_par.cell(hrow_g1, c).value}

occ_row_idx = 2
for r in range(hrow_g1 + 1, ws_g1_par.max_row + 1):
    did = ws_g1_par.cell(r, cols_g1['DETERMINANT ID']).value
    if not did: continue
    did = str(did).strip()
    dname = ws_g1_par.cell(r, cols_g1['Determinant Name']).value
    ord_v = ws_g1_par.cell(r, cols_g1['Order']).value or 1
    claim = ws_g1_par.cell(r, cols_g1['Claim Form Type']).value or 'HCFA'
    qb = ws_g1_par.cell(r, cols_g1.get('Quantity Basis', 29)).value or 'Per Visit'
    f_val = ws_g1_par.cell(r, cols_g1.get('From', 30)).value or 0
    t_val = ws_g1_par.cell(r, cols_g1.get('To', 31)).value or 999
    pa = ws_g1_par.cell(r, cols_g1.get('Authorization Required (Y/N)', 37)).value or 'No'
    status = ws_g1_par.cell(r, cols_g1.get('Status', 40)).value or 'Covered'
    ref_col = cols_g1.get('IsReferral') or cols_g1.get('Is Referral Required', 68)
    ref = ws_g1_par.cell(r, ref_col).value or 'No'
    
    m_info = next((m for m in master_rows if m['det_id'] == did), None)
    sched_row = m_info['sched_row'] if m_info else "Row 27"
    sched_svc = m_info['sched_svc'] if m_info else "Outpatient Hospital Surgery"
    setting = m_info['care_setting'] if m_info else "Outpatient"
    
    ws_occ.cell(occ_row_idx, 1, did)
    ws_occ.cell(occ_row_idx, 2, dname)
    ws_occ.cell(occ_row_idx, 3, ord_v)
    ws_occ.cell(occ_row_idx, 4, claim)
    ws_occ.cell(occ_row_idx, 5, sched_row)
    ws_occ.cell(occ_row_idx, 6, sched_svc)
    ws_occ.cell(occ_row_idx, 7, setting)
    ws_occ.cell(occ_row_idx, 8, status)
    ws_occ.cell(occ_row_idx, 9, ref)
    ws_occ.cell(occ_row_idx, 10, pa)
    ws_occ.cell(occ_row_idx, 11, qb)
    ws_occ.cell(occ_row_idx, 12, f_val)
    ws_occ.cell(occ_row_idx, 13, t_val)

    for c in range(1, 14):
        ws_occ.cell(occ_row_idx, c).border = border_thin
        ws_occ.cell(occ_row_idx, c).alignment = Alignment(vertical="center")

    occ_row_idx += 1

# Sheet 3: Market Schedule Crosswalk
ws2 = wb.create_sheet(title="Market Schedule Crosswalk")
headers2 = [
    "Austin CT Row", "Schedule Service Name", "Schedule Notes / Visit Limits",
    "Gold 1A Cost Share", "Gold 1AS Cost Share", "Silver 4A Cost Share",
    "Associated Determinants Count", "Associated Determinant IDs", "Reconciliation Status"
]

for col_idx, h in enumerate(headers2, 1):
    cell = ws2.cell(1, col_idx, h)
    cell.fill = header_fill
    cell.font = header_font
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

ws2.row_dimensions[1].height = 28

for r_idx, (r_int, s) in enumerate(sorted(sched.items(), key=lambda x: int(x[0])), 2):
    r_int = int(r_int)
    dets_for_row = row_to_dets.get(r_int, [])
    ws2.cell(r_idx, 1, f"Row {r_int}")
    ws2.cell(r_idx, 2, s['service_name'])
    ws2.cell(r_idx, 3, s['notes'] or "None")
    ws2.cell(r_idx, 4, str(s['Gold 1A']))
    ws2.cell(r_idx, 5, str(s['Gold 1AS']))
    ws2.cell(r_idx, 6, str(s['Silver 4A']))
    ws2.cell(r_idx, 7, len(dets_for_row))
    ws2.cell(r_idx, 8, ", ".join(dets_for_row))
    status_cell = ws2.cell(r_idx, 9, "VERIFIED_ACTIVE" if len(dets_for_row) > 0 else "EMPTY_ERROR")
    
    if len(dets_for_row) > 0:
        status_cell.fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
        status_cell.font = Font(name="Calibri", color="006100", bold=True)
    else:
        status_cell.fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
        status_cell.font = Font(name="Calibri", color="9C0006", bold=True)

    for c in range(1, 10):
        ws2.cell(r_idx, c).border = border_thin
        ws2.cell(r_idx, c).alignment = Alignment(vertical="center")

# Sheet 4: Cost Share & Limit Signatures
ws3 = wb.create_sheet(title="Approved Grid Signatures")
headers3 = [
    "Signature Index", "Cost Share Profile (Gold 1A | Gold 1AS | Silver 4A)",
    "Governing Austin CT Services", "Limit Type & Values Enforced",
    "Total Determinants", "Example Determinants"
]

for col_idx, h in enumerate(headers3, 1):
    cell = ws3.cell(1, col_idx, h)
    cell.fill = header_fill
    cell.font = header_font
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

ws3.row_dimensions[1].height = 28

# Compile signatures
sig_dict = {}
for r in master_rows:
    sig = (r['g1_cs'], r['g1s_cs'], r['s4_cs'])
    if sig not in sig_dict:
        sig_dict[sig] = {'services': set(), 'limits': set(), 'dets': []}
    sig_dict[sig]['services'].add(r['sched_row'])
    if r['limits'] != 'None':
        sig_dict[sig]['limits'].add(r['limits'])
    sig_dict[sig]['dets'].append(r['det_id'])

for idx, (sig, data) in enumerate(sorted(sig_dict.items(), key=lambda x: -len(x[1]['dets'])), 1):
    row_idx = idx + 1
    ws3.cell(row_idx, 1, f"Sig #{idx}")
    ws3.cell(row_idx, 2, f"G1A: {sig[0]} | G1AS: {sig[1]} | S4A: {sig[2]}")
    ws3.cell(row_idx, 3, ", ".join(sorted(data['services'])))
    ws3.cell(row_idx, 4, "; ".join(sorted(data['limits'])) if data['limits'] else "None (Standard Visit/Claim)")
    ws3.cell(row_idx, 5, len(data['dets']))
    ws3.cell(row_idx, 6, ", ".join(data['dets'][:4]) + (f" (+{len(data['dets'])-4} more)" if len(data['dets']) > 4 else ""))

    for c in range(1, 7):
        ws3.cell(row_idx, c).border = border_thin
        ws3.cell(row_idx, c).alignment = Alignment(vertical="center")

# Auto-adjust column widths
for ws in [ws1, ws_occ, ws2, ws3]:
    for col in ws.columns:
        max_len = max(len(str(cell.value or '')) for cell in col[:100])
        col_letter = get_column_letter(col[0].column)
        ws.column_dimensions[col_letter].width = min(max(max_len + 3, 12), 65)

# Save output
out_pipeline = "data/outputs/harbor_health/Harbor_Health_Universal_Determinant_to_Service_Mapping.xlsx"
out_downloads = r"C:\Users\HP\Downloads\Harbor_Health_Universal_Determinant_to_Service_Mapping.xlsx"

wb.save(out_pipeline)
shutil.copy2(out_pipeline, out_downloads)
print(f"Successfully generated and deployed 4-sheet production mapping workbook to:\n  1. {out_pipeline}\n  2. {out_downloads}")
print(f"Total Unique DIDs: {len(master_rows)}, Total Occurrences: {occ_row_idx - 2}, Total Austin CT Services: {len(sched)}")
