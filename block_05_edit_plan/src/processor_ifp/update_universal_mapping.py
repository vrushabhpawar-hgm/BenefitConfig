import openpyxl
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parent.parent.parent
MAPPING_FILE = PROJECT_ROOT / "data/outputs/harbor_health/Harbor_Health_Universal_Determinant_to_Service_Mapping.xlsx"

# 1. Load approved Silver 4A to get the exact ground-truth 101 HMO referral determinants
wb_s4 = openpyxl.load_workbook(r'C:\Users\HP\Downloads\Approved_Harbor_Health_Silver_4A_Grid_11_8_26.xlsx', data_only=True)
ws_s4 = wb_s4['HHIFPTX_PAR']
h_s4 = [ws_s4.cell(10, c).value for c in range(1, ws_s4.max_column + 1)]
did_col_s4 = h_s4.index('DETERMINANT ID') + 1
ref_col_s4 = [idx for idx, h in enumerate(h_s4, 1) if h == 'IsReferral'][0]

hmo_referral_dids = set()
for r in range(11, ws_s4.max_row + 1):
    if ws_s4.cell(r, ref_col_s4).value == 'Yes':
        hmo_referral_dids.add(str(ws_s4.cell(r, did_col_s4).value).strip())

print(f"Loaded {len(hmo_referral_dids)} HMO referral determinants from Approved Silver 4A.")

# 2. Detailed determinant-to-row classification function
def get_accurate_market_row(did: str, dname: str, curr_row: str):
    s = (did + ' ' + (dname or '')).upper()
    
    # Ambulance
    if 'AMBULANCE' in s:
        return 'Row 20', 'Ambulance', 'Emergency Care / Transport'
        
    # Advanced Imaging
    if any(x in s for x in ['CT_SCAN', 'MRI_', 'MRA_', 'PET_SCAN', 'NUCLEAR_MED', 'ANGIOGRAM']):
        if any(x in s for x in ['OPH', 'HOSP', 'FACILITY']):
            return 'Row 30', 'Advanced Imaging - OPH Imaging Center', 'Hospital Outpatient Department'
        return 'Row 29', 'Advanced Imaging - Freestanding', 'Freestanding Diagnostic Center'
        
    # X-ray & Ultrasound
    if any(x in s for x in ['X_RAY', 'ULTRASOUND', 'RADIOLOGY_MOD_26', 'RADIOLOGY_PHYS', 'RADIOLOGY_OPH', 'RADIOLOGY_ADD']):
        if any(x in s for x in ['OPH', 'HOSP', 'FACILITY']):
            return 'Row 38', 'X-ray and All Diagnostic Ultrasound - OPH Center', 'Hospital Outpatient Department'
        return 'Row 37', 'X-ray and All Diagnostic Ultrasound - Freestanding', 'Freestanding Diagnostic Facility'
        
    # Outpatient Surgery
    if any(x in s for x in ['SURGERY_OPH', 'SPEC_SURG_SVCS', 'BARIATRIC_SURGERY', 'ANES_IN_FACILITY', 'ANES_PHYS', 'ANES_VISION']):
        return 'Row 27', 'Outpatient Surgery - Outpatient Hospital Surgery Center', 'Hospital Outpatient Surgery'
    if any(x in s for x in ['SURGERY_ASC']):
        return 'Row 26', 'Outpatient Surgery - Ambulatory Surgery Center', 'Ambulatory Surgery Center (ASC)'
        
    # Diagnostic Procedures & Tests
    if any(x in s for x in ['DIAG_PROC_TEST', 'SLEEP_STUDY']):
        if any(x in s for x in ['OPH', 'HOSP', 'FACILITY']):
            return 'Row 36', 'All Other Diagnostic Testing - OPH / Surgery Center', 'Hospital Outpatient Department'
        return 'Row 35', 'All Other Diagnostic Testing - Freestanding', 'Freestanding Diagnostic Facility'
        
    # DME & Medical Supplies
    if any(x in s for x in ['DURABLE_MEDICAL', 'DME', 'DIABETIC_EQUIP', 'DIABETIC_SUPP', 'GLUCOMETER']):
        return 'Row 47', 'DME & Medical Supplies', 'Durable Medical Equipment'
        
    # Diabetic Management
    if any(x in s for x in ['DIABETIC_SHOES', 'DIABETIC_INSERTS']):
        return 'Row 46', 'Diabetic Management Services', 'Diabetic Care'
        
    # Orthotics & Prosthetics
    if any(x in s for x in ['PROS_MED', 'PROSTHETIC']):
        return 'Row 59', 'Prosthetic Devices', 'Prosthetics'
    if any(x in s for x in ['ORTHOTIC']):
        return 'Row 57', 'Orthotics', 'Orthotics'
        
    # Clinical Trials
    if 'CLINICAL_TRIAL' in s:
        return 'Row 44', 'Clinical Trials', 'Clinical Trials'
        
    # Dental Anesthesia
    if 'DENTAL_ANESTHESIA' in s:
        return 'Row 45', 'Dental Services - Accident Only', 'Dental Services'
        
    # Fertility
    if any(x in s for x in ['FERTILIZATION', 'INFERT']):
        return 'Row 49', 'Fertility Preservation for Iatrogenic Infertility', 'Fertility Care'
        
    # Enteral Nutrition
    if any(x in s for x in ['ENTERNAL', 'ENTERAL', 'PARENTERAL']):
        return 'Row 48', 'Enteral Nutrition', 'Medical Nutrition'
        
    # Therapeutic Treatments
    if any(x in s for x in ['CHEMO', 'DIALYSIS', 'RADIATION_THERAPY', 'BLOOD_SVCS', 'INFUSION', 'INJ_ADMIN', 'INJECTABLE_DRUGS', 'RADIOPHARMCEU', 'LYMPHEDEMA']):
        return 'Row 63', 'Therapeutic Treatments - Outpatient', 'Therapeutic Outpatient'
        
    # Labs
    if any(x in s for x in ['CLINICAL_LABS', 'LABS_OPH', 'LABS_SVCS_OPH']):
        return 'Row 34', 'Network Lab (Outpatient Hospital / CAH)', 'Hospital / Network Lab'
    if any(x in s for x in ['LABS_INDEPENDENT', 'LABS_OFFICE_SPEC', 'LABS_SVCS_ALLERGY', 'GENETIC_TEST_LABS']):
        return 'Row 33', 'Preferred Lab / Independent Lab', 'Independent Clinical Lab'
        
    # Specialist Services
    if any(x in s for x in ['CHRONIC_CARE_MGMT_SPEC', 'EVAL_MGMNT_VISITS_INP_SPEC', 'EVAL_MGMNT_VISITS_NF_SPEC', 'OPH_CLINIC_VISITS', 'SPEC_SVCS', 'TELEHEALTH_PHY_SVCS_SPEC', 'TELEMED_PHY_SVCS_SPEC', 'PODIATRY', 'VISION_MEDICAL', 'VISION_THERAPY']):
        return 'Row 18', 'Specialist In-Person/Telemedicine', 'Specialist Care'
        
    # Mental Health Outpatient
    if any(x in s for x in ['APPLIED_BEHAVIOR_ANALYSIS', 'PARTIAL_HOSP_OPH', 'MENTAL_HEALTH_OPH', 'SUBSTANCE_ABUSE']):
        return 'Row 54', 'Outpatient Mental Health', 'Mental Health / Substance Abuse'
        
    # Therapy / Rehab
    if any(x in s for x in ['PT_', 'OT_', 'ST_', 'CHIRO_', 'CARDIAC_REHAB', 'PULMONARY_REHAB', 'SUPERVISED_EXERCISE', 'POST_COCHLEAR']):
        return 'Row 40 / 41', 'Habilitative / Rehabilitative Therapy Services', 'Physical Therapy / Rehab'
        
    # Routine PCP
    if any(x in s for x in ['_PCP', 'PCP_']):
        return 'Row 17', 'Primary Care Physician', 'PCP In-Office'
        
    # Emergency / Urgent
    if 'ER_' in s:
        return 'Row 21', 'Emergency Room', 'Emergency Care'
    if 'URGENT_CARE' in s:
        return 'Row 23', 'Urgent Care', 'Urgent Care'
        
    # Excluded
    if any(x in s for x in ['ACUPUNCTURE', 'INP_FACILITY_PRV_ROOM']):
        return 'N/A - Excluded', 'Excluded Benefit', 'Excluded'

    return curr_row, None, None

# 3. Update the Mapping Workbook
wb_map = openpyxl.load_workbook(MAPPING_FILE)
ws = wb_map['Unique Determinants Mapping']
headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]

mrow_col = headers.index('Market Schedule Row') + 1
mcat_col = headers.index('Market Service Category') + 1
mset_col = headers.index('Care Setting / Subcategory') + 1
ref_col = headers.index('Referral Required (Ref)') + 1

updated_rows = 0
updated_refs = 0

for r in range(2, ws.max_row + 1):
    did = str(ws.cell(r, 1).value or '').strip()
    dname = str(ws.cell(r, 2).value or '').strip()
    curr_row = str(ws.cell(r, mrow_col).value or '').strip()
    
    # Fix Schedule Row & Category
    new_row, new_cat, new_set = get_accurate_market_row(did, dname, curr_row)
    if new_row and new_row != curr_row:
        ws.cell(r, mrow_col, new_row)
        if new_cat: ws.cell(r, mcat_col, new_cat)
        if new_set: ws.cell(r, mset_col, new_set)
        updated_rows += 1
        
    # Fix Referral Required (Ref)
    is_ref_req = 'Yes' if did in hmo_referral_dids else 'No'
    curr_ref = ws.cell(r, ref_col).value
    if curr_ref != is_ref_req:
        ws.cell(r, ref_col, is_ref_req)
        updated_refs += 1

wb_map.save(MAPPING_FILE)
print(f"[Success] Updated {updated_rows} determinant row mappings in: {MAPPING_FILE}")
print(f"[Success] Updated {updated_refs} referral indicators in Column 13 (Referral Required).")
