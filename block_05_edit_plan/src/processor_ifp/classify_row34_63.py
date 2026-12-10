import openpyxl

wb = openpyxl.load_workbook('data/outputs/harbor_health/Harbor_Health_Universal_Determinant_to_Service_Mapping.xlsx', data_only=True)
ws = wb['Unique Determinants Mapping']

dids = []
for r in range(2, ws.max_row + 1):
    did = ws.cell(r, 1).value
    mrow = ws.cell(r, 5).value
    if mrow and '34 / 63' in str(mrow):
        dname = ws.cell(r, 2).value
        dids.append((did, dname))

print(f'Total Row 34 / 63 determinants: {len(dids)}')

# Let us classify each of them
def classify_did(did, dname):
    s = (did + ' ' + (dname or '')).upper()
    # Advanced Imaging
    if any(x in s for x in ['CT_SCAN', 'MRI_', 'MRA_', 'PET_SCAN', 'NUCLEAR_MED', 'ANGIOGRAM']):
        if any(x in s for x in ['OPH', 'HOSP', 'FACILITY']): return 'Row 30', 'Advanced Imaging - OPH'
        return 'Row 29', 'Advanced Imaging - Freestanding'
    # X-ray and Ultrasound
    if any(x in s for x in ['X_RAY', 'ULTRASOUND', 'RADIOLOGY_MOD_26', 'RADIOLOGY_PHYS', 'RADIOLOGY_OPH', 'RADIOLOGY_ADD']):
        if any(x in s for x in ['OPH', 'HOSP', 'FACILITY']): return 'Row 38', 'X-ray & Ultrasound - OPH'
        return 'Row 37', 'X-ray & Ultrasound - Freestanding'
    # Surgery
    if any(x in s for x in ['SURGERY_OPH', 'SPEC_SURG_SVCS', 'BARIATRIC_SURGERY']):
        return 'Row 27', 'Outpatient Surgery - OPH'
    if any(x in s for x in ['SURGERY_ASC']):
        return 'Row 26', 'Outpatient Surgery - ASC'
    # Other Diagnostic Testing
    if any(x in s for x in ['DIAG_PROC_TEST', 'SLEEP_STUDY']):
        if any(x in s for x in ['OPH', 'HOSP', 'FACILITY']): return 'Row 36', 'Diagnostic Testing - OPH'
        return 'Row 35', 'Diagnostic Testing - Freestanding'
    # DME & Medical Supplies
    if any(x in s for x in ['DURABLE_MEDICAL', 'DME', 'DIABETIC_EQUIP', 'DIABETIC_SUPP', 'GLUCOMETER']):
        return 'Row 47', 'DME & Medical Supplies'
    # Diabetic shoes / inserts
    if any(x in s for x in ['DIABETIC_SHOES', 'DIABETIC_INSERTS']):
        return 'Row 46', 'Diabetic Management'
    # Orthotics / Prosthetics
    if any(x in s for x in ['PROS_MED', 'PROSTHETIC']):
        return 'Row 59', 'Prosthetic Devices'
    if any(x in s for x in ['ORTHOTIC']):
        return 'Row 57', 'Orthotics'
    # Clinical Trials
    if 'CLINICAL_TRIAL' in s:
        return 'Row 44', 'Clinical Trials'
    # Dental Anesthesia
    if 'DENTAL_ANESTHESIA' in s:
        return 'Row 45', 'Dental Services'
    # Fertility
    if any(x in s for x in ['FERTILIZATION', 'INFERT']):
        return 'Row 49', 'Fertility Preservation'
    # Enteral
    if any(x in s for x in ['ENTERNAL', 'ENTERAL', 'PARENTERAL']):
        return 'Row 48', 'Enteral Nutrition'
    # Therapeutic Treatments (Chemo, Dialysis, Radiation, Blood, Infusion, Injections)
    if any(x in s for x in ['CHEMO', 'DIALYSIS', 'RADIATION_THERAPY', 'BLOOD_SVCS', 'INFUSION', 'INJ_ADMIN', 'INJECTABLE_DRUGS', 'RADIOPHARMCEU']):
        return 'Row 63', 'Therapeutic Treatments'
    # Lab
    if any(x in s for x in ['CLINICAL_LABS', 'LABS_']):
        if any(x in s for x in ['OPH', 'HOSP', 'CAH']): return 'Row 34', 'Network Lab (OPH/CAH)'
        return 'Row 33', 'Preferred Lab'
    # Specialist / Chronic care / Anesthesia
    if any(x in s for x in ['CHRONIC_CARE_MGMT_SPEC', 'EVAL_MGMNT_VISITS', 'OPH_CLINIC_VISITS']):
        return 'Row 18', 'Specialist In-Person/Telemedicine'
    if any(x in s for x in ['ANES_IN_FACILITY', 'ANES_PHYS', 'ANES_VISION']):
        return 'Row 27', 'Anesthesia for Outpatient Surgery'
    if any(x in s for x in ['APPLIED_BEHAVIOR_ANALYSIS', 'PARTIAL_HOSP_OPH', 'MENTAL_HEALTH_OPH', 'SUBSTANCE_ABUSE']):
        return 'Row 54', 'Outpatient Mental Health'
    return 'Row 63', 'Therapeutic Treatments / Major Medical'

classified = [(did, dname, *classify_did(did, dname)) for did, dname in dids]

from collections import Counter
counts = Counter(c[2] for c in classified)
print('\nClassification Breakdown:')
for r_k, cnt in counts.most_common():
    print(f'  {r_k:15s}: {cnt}')

print('\nDetailed assignments:')
for did, dname, r_row, r_desc in sorted(classified, key=lambda x: x[2]):
    print(f"  {did:35s} -> {r_row:8s} | {r_desc}")
