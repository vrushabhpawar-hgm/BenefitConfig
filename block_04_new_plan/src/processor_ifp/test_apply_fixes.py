import openpyxl

wb_g = openpyxl.load_workbook(r'C:\Users\HP\Downloads\Harbor_Health_Silver_5AS_2027_Grid.xlsx')
wb_j = openpyxl.load_workbook(r'C:\Users\HP\Downloads\Harbor_Health_Silver_5AS_Grid_JenCreated.xlsx', data_only=True)

sheets = ['HHIFPTX_PAR', 'HHTX_NONPAR', 'HHIFPFHTX_PAR']

# Check what fixes align with Jen
for s in sheets:
    ws_g = wb_g[s]
    ws_j = wb_j[s]
    
    # 1. Deductible and MOOP in rows 6 and 7
    ws_g.cell(6, 2).value = 800
    ws_g.cell(6, 3).value = 1600
    ws_g.cell(7, 2).value = 3600
    ws_g.cell(7, 3).value = 7200
    
    # 2. Row 1 title
    ws_g.cell(1, 1).value = 'Silver 5AS- Harbor Health Silver 5AS'
    
    for r in range(11, ws_g.max_row + 1):
        did = ws_g.cell(r, 1).value
        
        # ACA Preventive
        is_prev = any(did.startswith(p) for p in ['PREV_SVCS_', 'CONTRACEPTION_', 'IMMUN_', 'PKU_', 'PREP_']) or did in ['OB_GYN_ROUTINE_COM', 'DIAG_MAMMO_OPH_1']
        if is_prev:
            ws_g.cell(r, 21).value = None # Share Type
            ws_g.cell(r, 28).value = 0    # Amount
            ws_g.cell(r, 3).value = None  # Deductible
            ws_g.cell(r, 22).value = None # Stacking
            ws_g.cell(r, 23).value = None
            
        # Admin Deny / Tracking codes
        if did in ['CAT_II_CODES', 'CHIRO_NON_COVERED', 'COMMERCIAL_NON_COVERED', 'CPT_POS_COMBO_INVALID_DENY', 'DIABETIC_SHOES_INSERTS_SUPPLIES_INVALID_DX', 'QUALITY_MEASURES']:
            ws_g.cell(r, 34).value = 'No' # Member Responsible
            
        # Cardiac & Pulmonary Rehab -> $20 copay
        if did in ['CARDIAC_REHAB_OFF_1', 'CARDIAC_REHAB_OPH_1', 'INTENSIVE_CARDIAC_REHAB_OFF_1', 'INTENSIVE_CARDIAC_REHAB_OPH_1', 'POST_COCHLEAR_IMPLANT_AURAL_THERAPY', 'PULMONARY_REHAB_OFF_1', 'PULMONARY_REHAB_OPH_1', 'SUPERVISED_EXERCISE_THERAPY_1']:
            ws_g.cell(r, 21).value = 'Co-payment'
            ws_g.cell(r, 28).value = 20
            
        # Inpatient / Surgery / Anesthesia / Diagnostic / Imaging -> 30% coinsurance after deductible
        PROC_DIDS = [
            'ALLERGY_TEST_SPEC_COM', 'ANES_IN_FACILITY_SVCS', 'ANES_PHYS_SVCS', 'ANGIOGRAMS_OPH_1',
            'ANGIOGRAMS_PHYS_SVCS_1', 'BLOOD_SVCS_1', 'CHRONIC_CARE_MGMT_SPEC', 'DENTAL_ANESTHESIA_CHILD_UNDER_13',
            'DIABETIC_EQUIP_SUPP_COM', 'DIABETIC_ORTHOTICS_COM'
        ]
        if did in PROC_DIDS:
            ws_g.cell(r, 21).value = 'Co-insurance'
            ws_g.cell(r, 28).value = 30
            ws_g.cell(r, 3).value = 'Yes'
            ws_g.cell(r, 22).value = 'Yes'
            ws_g.cell(r, 23).value = 'Yes'
            
        # Quantity basis
        QB_DIDS = [
            'DIAG_PROC_TEST_PHY_SVCS_1_PCP', 'GENETIC_TEST_LABS_PCP_NO_PA', 'GENETIC_TEST_LABS_PCP_PA',
            'GENETIC_TEST_LABS_SPEC_NO_PA', 'GENETIC_TEST_LABS_SPEC_PA', 'GENETIC_TEST_LABS_TIER',
            'GENETIC_TEST_LABS_TIER_NO_PA', 'INJECTABLE_DRUGS_NOAUTH_COM_PCP', 'INJ_ADMIN_FEES_COM_PCP',
            'LABS_INDEPENDENT_1_PA_TIER', 'LABS_INDEPENDENT_1_TIER', 'LABS_INDEPENDENT_1_NO_PA'
        ]
        if did in QB_DIDS:
            ws_g.cell(r, 26).value = 'Per Visit'
            
        # From / To
        if ws_j.cell(r, 12).value == 0 and ws_j.cell(r, 13).value == 999:
            ws_g.cell(r, 12).value = 0
            ws_g.cell(r, 13).value = 999
            
        # Hearing aid fitting limit cleared
        if did == 'HEARING_AID_FITTING_1':
            ws_g.cell(r, 38).value = None
            ws_g.cell(r, 39).value = None
            ws_g.cell(r, 40).value = None
            ws_g.cell(r, 41).value = None
            
        # Vision limits
        if did in ['VISION_EYEWEAR_POST_CATARACT_SURG', 'VISION_REFRACTION_OPTOMETRY_1_PEDS']:
            ws_g.cell(r, 38).value = 1
            ws_g.cell(r, 39).value = 'Visits'
            ws_g.cell(r, 40).value = 1
            ws_g.cell(r, 41).value = 'Calendar Year'

test_out = r'C:\Users\HP\Downloads\Harbor_Health_Silver_5AS_TestFixed.xlsx'
wb_g.save(test_out)
print("Saved test fixed workbook to:", test_out)
