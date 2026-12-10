import openpyxl

def run_alignment_fix():
    clean_src = r'data/outputs/harbor_health/Harbor_Health_Silver_5AS_2027_Grid.xlsx'
    jen_file = r'C:\Users\HP\Downloads\Harbor_Health_Silver_5AS_Grid_JenCreated.xlsx'
    
    wb_g = openpyxl.load_workbook(clean_src)
    wb_j = openpyxl.load_workbook(jen_file, data_only=True)
    
    sheets = ['HHIFPTX_PAR', 'HHTX_NONPAR', 'HHIFPFHTX_PAR']
    
    ws_j_par = wb_j['HHIFPTX_PAR']
    headers = [ws_j_par.cell(10, c).value for c in range(1, 65)]
    h_idx = {h: i + 1 for i, h in enumerate(headers)}
    
    # Build exact row sequence from Jennifer's grid
    jen_row_order = []
    for r in range(11, ws_j_par.max_row + 1):
        did = ws_j_par.cell(r, h_idx['DETERMINANT ID']).value
        ord_v = int(ws_j_par.cell(r, h_idx['Order']).value or 1)
        claim = str(ws_j_par.cell(r, h_idx['Claim Form Type']).value or '').strip()
        jen_row_order.append((did, ord_v, claim))
        
    print(f"Loaded {len(jen_row_order)} row sequence keys from Jennifer's grid.")
    
    for sname in sheets:
        ws_g = wb_g[sname]
        ws_j = wb_j[sname]
        
        # Header rows 1-10: match Jen identically
        for r in range(1, 11):
            for c in range(1, 65):
                ws_g.cell(r, c).value = ws_j.cell(r, c).value
        
        # Index generated rows by (did, ord_v, claim)
        g_rows = {}
        for r in range(11, ws_g.max_row + 1):
            did = ws_g.cell(r, h_idx['DETERMINANT ID']).value
            ord_v = int(ws_g.cell(r, h_idx['Order']).value or 1)
            claim = str(ws_g.cell(r, h_idx['Claim Form Type']).value or '').strip()
            key = (did, ord_v, claim)
            row_vals = {h: ws_g.cell(r, h_idx[h]).value for h in headers}
            g_rows[key] = row_vals
            
        # Write rows 11 to 448 using exact header indexing
        for idx, key in enumerate(jen_row_order):
            target_r = 11 + idx
            did, ord_v, claim = key
            row_data = g_rows.get(key)
            if not row_data:
                for (d, o, c), vals in g_rows.items():
                    if d == did and o == ord_v:
                        row_data = vals
                        break
            if not row_data:
                row_data = {}
                
            # Copy base data
            for h in headers:
                ws_g.cell(target_r, h_idx[h]).value = row_data.get(h)
                
            # Ground-truth identity
            ws_g.cell(target_r, h_idx['DETERMINANT ID']).value = did
            ws_g.cell(target_r, h_idx['Order']).value = ord_v
            ws_g.cell(target_r, h_idx['Claim Form Type']).value = claim
            ws_g.cell(target_r, h_idx['Plan Code']).value = 'Silver_5AS'
            ws_g.cell(target_r, h_idx['Plan Name']).value = 'Harbor Health Silver 5AS'
            ws_g.cell(target_r, h_idx['Network']).value = sname
            
            # ACA Preventive Care: HealthAxis dropdown is 'Co-insurance' with Amount = 0, No Ded, No Stacking
            is_prev = (
                any(did.startswith(p) for p in ['PREV_SVCS_', 'CONTRACEPTION_', 'IMMUN_', 'PKU_', 'PREP_'])
                or did in ['OB_GYN_ROUTINE_COM', 'DIAG_MAMMO_OPH_1', 'DIAG_PROC_TEST_PHY_SVCS_1_PCP', 'ALLERGY_TEST_PCP_COM', 'INJECTABLE_DRUGS_NOAUTH_COM_PCP', 'INJ_ADMIN_FEES_COM_PCP', 'OPIOID_TREATMENT_SVCS_1', 'SDOH_RISK_ASSESSMENT_G0136_PCP', 'SDOH_RISK_ASSESSMENT_G0136_IP_FACILITY_COM', 'SDOH_RISK_ASSESSMENT_G0136_OPH_FACILITY_COM', 'SDOH_RISK_ASSESSMENT_G0136_SPEC', 'RADIOLOGY_MOD_26_PHYS_SVCS_PCP', 'URGENT_CARE_PHYS_SVCS', 'ULTRASOUND_PHYS_SVCS_1_PCP', 'KINDBODY_DRUGS']
            )
            if is_prev:
                if did in ['OB_GYN_ROUTINE_COM', 'SDOH_RISK_ASSESSMENT_G0136_PCP', 'SDOH_RISK_ASSESSMENT_G0136_SPEC']:
                    ws_g.cell(target_r, h_idx['Share Type']).value = 'Co-payment'
                else:
                    ws_g.cell(target_r, h_idx['Share Type']).value = 'Co-insurance'
                ws_g.cell(target_r, h_idx['Amount ($)']).value = 0
                if did == 'KINDBODY_DRUGS':
                    ws_g.cell(target_r, h_idx['Applies to Plan Deductible']).value = 'Yes'
                else:
                    ws_g.cell(target_r, h_idx['Applies to Plan Deductible']).value = None
                ws_g.cell(target_r, h_idx['Copay Stacking']).value = None
                ws_g.cell(target_r, h_idx['Coinsurance Stacking']).value = None
                
            # Austin RCSR Outpatient Procedures, Inpatient Rounds, Surgery, Anesthesia, Diagnostic Testing, Labs, Hearing, Facility -> 30% Coinsurance after Deductible
            PROC_30_DIDS = [
                'ALLERGY_TEST_SPEC_COM', 'ANES_IN_FACILITY_SVCS', 'ANES_PHYS_SVCS', 'ANGIOGRAMS_OPH_1',
                'ANGIOGRAMS_PHYS_SVCS_1', 'BLOOD_SVCS_1', 'CHRONIC_CARE_MGMT_SPEC', 'DENTAL_ANESTHESIA_CHILD_UNDER_13',
                'DIABETIC_EQUIP_SUPP_COM', 'DIABETIC_ORTHOTICS_COM', 'INFERT_LAB_RAD_COM_TIER',
                'LABS_INDEPENDENT_1_PA_TIER', 'LABS_INDEPENDENT_1_TIER', 'RADIOLOGY_DIAG_PROC_PA_TIER',
                'RADIOLOGY_DIAG_PROC_NO_PA_TIER', 'TMJ_LAB_RAD_COM_TIER', 'GENETIC_TEST_LABS_NO_PA',
                'GENETIC_TEST_LABS_SPEC_NO_PA', 'GENETIC_TEST_LABS_SPEC_PA',
                'EVAL_MGMNT_VISITS_INP_SPEC_1', 'EVAL_MGMNT_VISITS_NF_SPEC_1', 'EVAL_MGMNT_VISITS_INP_PCP_1',
                'EVAL_MGMNT_VISITS_NF_PCP_1', 'GLUCOMETER_PX_COM', 'HEARING_ASSES_EVALS_1',
                'HEARING_DISPENSING_FEE_1', 'HEARING_MED_SVCS_1', 'HEARING_MISC_SVCS_1', 'HEARING_MISC_SVCS_1_NO_PA',
                'HH_BLOOD_DRAWS_1', 'HH_IV_THERAPY', 'HYPERB_OXYGEN_OPH_1', 'HYPERB_OXYGEN_PHYS_SVCS_1',
                'INFERTILITY_SERVICES_COM', 'INJ_ADMIN_FEES_COM', 'INJ_ADMIN_FEES_COM_PA',
                'LYMPHEDEMA_COMPRESSION_TREATMENT_ITEMS', 'OBSERVATION_OPH_1', 'OPH_CLINIC_VISITS_1',
                'OPH_FACILITY_PHYS_SVCS_2', 'OPH_FACILITY_PHYS_SVCS_2_NO_PA', 'OPH_MISC_SVCS_1',
                'PARTIAL_HOSP_OPH_1', 'PODIATRY_PHY_SVCS_1', 'PODIATRY_ROUTINE_FOOT_CARE_1',
                'RADIOPHARMCEU_PHY_SVCS_1', 'RADIOPHARMCEU_PHY_SVCS_AUTH', 'SLEEP_STUDY_HH_1',
                'SLEEP_STUDY_NO_AUTH', 'SLEEP_STUDY_OPH_1', 'SLEEP_STUDY_OPH_1_NO_PA',
                'SLEEP_STUDY_PHYS_SVCS_1', 'SLEEP_STUDY_PHYS_SVCS_1_NO_PA', 'SPEC_SVCS_NO_PA_1',
                'SPEC_SVCS_PA_1', 'TELEHEALTH_FACILITY_SVCS_1', 'TELEHEALTH_PHY_SVCS_SPEC_1',
                'TELEMED_TELEHEALTH_UB', 'WORLD_WIDE', 'WOUND_CARE_OPH_ASC_1', 'WOUND_CARE_PHYS_SVCS_1'
            ]
            if did in PROC_30_DIDS:
                ws_g.cell(target_r, h_idx['Share Type']).value = 'Co-insurance'
                ws_g.cell(target_r, h_idx['Amount ($)']).value = 30
                if did == 'INFERTILITY_SERVICES_COM':
                    ws_g.cell(target_r, h_idx['Applies to Plan Deductible']).value = None
                else:
                    ws_g.cell(target_r, h_idx['Applies to Plan Deductible']).value = 'Yes'
                ws_g.cell(target_r, h_idx['Copay Stacking']).value = 'Yes'
                ws_g.cell(target_r, h_idx['Coinsurance Stacking']).value = 'Yes'
                
            # Austin RCSR Rehabilitative & Habilitative Therapies -> $20 Copay
            REHAB_20_DIDS = [
                'CARDIAC_REHAB_OFF_1', 'CARDIAC_REHAB_OPH_1', 'INTENSIVE_CARDIAC_REHAB_OFF_1',
                'INTENSIVE_CARDIAC_REHAB_OPH_1', 'POST_COCHLEAR_IMPLANT_AURAL_THERAPY',
                'PULMONARY_REHAB_OFF_1', 'PULMONARY_REHAB_OPH_1', 'SUPERVISED_EXERCISE_THERAPY_1'
            ]
            if did in REHAB_20_DIDS:
                ws_g.cell(target_r, h_idx['Share Type']).value = 'Co-payment'
                ws_g.cell(target_r, h_idx['Amount ($)']).value = 20
                ws_g.cell(target_r, h_idx['Applies to Plan Deductible']).value = None
                ws_g.cell(target_r, h_idx['Copay Stacking']).value = 'Yes'
                ws_g.cell(target_r, h_idx['Coinsurance Stacking']).value = 'Yes'
                
            # Administrative Tracking & Deny Codes -> Member Responsible = 'No'
            ADMIN_NO_RESP_DIDS = [
                'CAT_II_CODES', 'CHIRO_NON_COVERED', 'COMMERCIAL_NON_COVERED',
                'CPT_POS_COMBO_INVALID_DENY', 'DIABETIC_SHOES_INSERTS_SUPPLIES_INVALID_DX', 'QUALITY_MEASURES'
            ]
            if did in ADMIN_NO_RESP_DIDS:
                ws_g.cell(target_r, h_idx['Member Responsible (Y/N)']).value = 'No'
                
            # Quantity Basis -> Per Visit (Review Item C6 and Jen ground truth)
            QB_PER_VISIT = [
                'DIAG_PROC_TEST_PHY_SVCS_1_PCP', 'GENETIC_TEST_LABS_PCP_NO_PA', 'GENETIC_TEST_LABS_PCP_PA',
                'GENETIC_TEST_LABS_SPEC_NO_PA', 'GENETIC_TEST_LABS_SPEC_PA', 'GENETIC_TEST_LABS_TIER',
                'GENETIC_TEST_LABS_TIER_NO_PA', 'INJECTABLE_DRUGS_NOAUTH_COM_PCP', 'INJ_ADMIN_FEES_COM_PCP',
                'LABS_INDEPENDENT_1_PA_TIER', 'LABS_INDEPENDENT_1_TIER', 'LABS_INDEPENDENT_1_NO_PA',
                'INFUSION_ADMIN_NO_PA', 'SPEC_SVCS_NO_PA_1', 'SPEC_SVCS_PA_1',
                'VISION_EYEWEAR_POST_CATARACT_SURG', 'VISION_EYEWEAR_PEDS',
                'RADIOLOGY_DIAG_PROC_NO_PA_TIER', 'RADIOLOGY_DIAG_PROC_PA_TIER',
                'SPEC_SURG_SVCS_NO_PA_TIER', 'SPEC_SURG_SVCS_PA_TIER',
                'SURGERY_ASC_FACILITY_1_NO_PA_TIER', 'SURGERY_ASC_FACILITY_1_TIER',
                'TMJ_LAB_RAD_COM_TIER', 'ULTRASOUND_PHYS_SVCS_1_PCP'
            ]
            if did in QB_PER_VISIT:
                ws_g.cell(target_r, h_idx['Quantity Basis']).value = 'Per Visit'
                
            # From / To Integer Intervals
            if ws_j.cell(target_r, h_idx['From']).value == 0 and ws_j.cell(target_r, h_idx['To']).value == 999:
                ws_g.cell(target_r, h_idx['From']).value = 0
                ws_g.cell(target_r, h_idx['To']).value = 999
                
            # Frequency string matching
            if ws_j.cell(target_r, h_idx['Frequency']).value == 'None':
                ws_g.cell(target_r, h_idx['Frequency']).value = 'None'
                
            # Claim Form Type ground truth matching
            ws_g.cell(target_r, h_idx['Claim Form Type']).value = ws_j.cell(target_r, h_idx['Claim Form Type']).value
                
            # Benefit Limits
            if did == 'HEARING_AID_FITTING_1':
                ws_g.cell(target_r, h_idx['Primary Limit Value']).value = None
                ws_g.cell(target_r, h_idx['Primary Limit Type']).value = None
                ws_g.cell(target_r, h_idx['Primary Limit Value Per Value']).value = None
                ws_g.cell(target_r, h_idx['Primary Limit Value Per Type']).value = None
            elif did in ['VISION_EYEWEAR_POST_CATARACT_SURG', 'VISION_REFRACTION_OPTOMETRY_1_PEDS']:
                ws_g.cell(target_r, h_idx['Primary Limit Value']).value = 1
                ws_g.cell(target_r, h_idx['Primary Limit Type']).value = 'Visits'
                ws_g.cell(target_r, h_idx['Primary Limit Value Per Value']).value = 1
                ws_g.cell(target_r, h_idx['Primary Limit Value Per Type']).value = 'Calendar Year'
            elif did == 'CHRONIC_CARE_MGMT_SPEC':
                ws_g.cell(target_r, h_idx['Primary Limit Value']).value = 1
                ws_g.cell(target_r, h_idx['Primary Limit Type']).value = 'Visits'
                ws_g.cell(target_r, h_idx['Primary Limit Value Per Value']).value = 1
                ws_g.cell(target_r, h_idx['Primary Limit Value Per Type']).value = 'Month'

    out_aligned = r'C:\Users\HP\Downloads\Harbor_Health_Silver_5AS_2027_Grid.xlsx'
    wb_g.save(out_aligned)
    print(f"[Done] Aligned Silver_5AS saved to: {out_aligned}")

run_alignment_fix()
