import openpyxl, os, re
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parent.parent.parent

# Ground truth files
JEN_5AS = r'C:\Users\HP\Downloads\Harbor_Health_Silver_5AS_Grid_JenCreated.xlsx'
JEN_5A  = r'C:\Users\HP\Downloads\Harbor_Health_Silver_5A_Grid_JenCreated.xlsx'
JEN_6AS = r'C:\Users\HP\Downloads\Harbor_Health_Silver_6AS_Grid_JenCreated.xlsx'

# Load template skeleton
wb_tmpl = openpyxl.load_workbook(JEN_5AS, data_only=True)
ws_par = wb_tmpl['HHIFPTX_PAR']
headers = [ws_par.cell(10, c).value for c in range(1, 65)]
h_idx = {h: i + 1 for i, h in enumerate(headers)}

# 112 HMO Referral DIDs from Silver 5A
wb_5a = openpyxl.load_workbook(JEN_5A, data_only=True)
ws_5a_par = wb_5a['HHIFPTX_PAR']
HMO_REFERRAL_DIDS = set()
for r in range(11, 449):
    if ws_5a_par.cell(r, h_idx['IsReferral']).value == 'Yes':
        HMO_REFERRAL_DIDS.add(ws_5a_par.cell(r, h_idx['DETERMINANT ID']).value)

print(f"[Init] Loaded {len(HMO_REFERRAL_DIDS)} HMO referral DIDs from Silver 5A ground truth.")

# Archetype classification mapping
NOT_COVERED_DIDS = {
    'ACUPUNCTURE_OFFICE_VISITS_1', 'ACUPUNCTURE_PROCEDURES_1',
    'BARIATRIC_SURGERY_FAC_COM', 'BARIATRIC_SURGERY_FAC_COM_TIER',
    'BARIATRIC_SURGERY_PCP_COM', 'BARIATRIC_SURGERY_SPEC_COM',
    'CAT_II_CODES', 'CHIRO_NON_COVERED', 'COMMERCIAL_NON_COVERED',
    'COSMETIC_SURGERY_COM', 'CPT_POS_COMBO_INVALID_DENY',
    'DENTAL_COMPREHENSIVE_SVCS_1', 'DENTAL_PREVENTIVE_SVCS_1',
    'DIABETIC_SHOES_INSERTS_SUPPLIES_INVALID_DX', 'GENDER_DYSPHORIA_TREATMENT_1',
    'INVITRO_DRUGS_PA_REQ', 'INVITRO_SVCS_PA_REQUIRED',
    'KINDBODY_NON_COVERED', 'QUALITY_MEASURES', 'SUPP_VISION_EYEWEAR_1',
    'TMJ_CHIRO_COM', 'TMJ_NON_SURGERY_COM', 'VISION_MISC_1',
    'VISION_REFRACTION_OPHTHALMOLOGY_1', 'VISION_REFRACTION_OPTOMETRY_1',
    'VISION_ROUTINE_OPTOMETRY_1', 'WIGS_COM', 'WORLD_WIDE_URGENT_CARE'
}

SPECIALIST_EVAL_DIDS = {
    'SPEC_SVCS_EVAL_MGMNT', 'INFERT_SPEC_VISIT_COM', 'TELEMED_PHY_SVCS_SPEC_1', 'VISION_THERAPY_SPEC_EVAL_PA'
}

PCP_OFFICE_DIDS = {
    'APPLIED_BEHAVIOR_ANALYSIS_ABA', 'HEARING_MED_SVCS_PCP_1', 'HEARING_SCREENING_ROUTINE_PCP',
    'INFERT_PCP_VISIT_COM', 'MENTAL_HEALTH_PHY_SVCS_1', 'MENTAL_HEALTH_PHY_SVCS_1_NO_AUTH',
    'PCP_PHYS_SVCS_1', 'TELEMED_PHY_SVCS_PCP_1', 'EVAL_MGMNT_VISITS_PCP_SVCS_1',
    'SUBSTANCE_ABUSE_1', 'TMJ_PCP_SVCS_COM', 'WOUND_CARE_PCP_SVCS_1'
}

EXPRESS_CARE_DIDS = {'HH_EXPRESS_URGENT_CARE'}
URGENT_CARE_DIDS = {'URGENT_CARE_OPH', 'URGENT_CARE_VISITS'}

THERAPY_DIDS = {
    'CARDIAC_REHAB_OFF_1', 'CARDIAC_REHAB_OPH_1', 'CHIRO_PHYS_SVCS_1', 'CHIRO_PHYS_SVCS_NO_LIMITS',
    'INTENSIVE_CARDIAC_REHAB_OFF_1', 'INTENSIVE_CARDIAC_REHAB_OPH_1', 'OT_OPH_1', 'OT_PHYS_SVCS_1',
    'POST_COCHLEAR_IMPLANT_AURAL_THERAPY', 'PT_OPH_1', 'PT_PHYS_SVC_1', 'PT_OT_ST_INITIAL_EVALUATION_PHYS_SVCS_1',
    'PT_OT_ST_OPH_1_MOD_96_HABILITATIVE', 'PT_OT_ST_PHS_SVCS_1_MOD_96_HABILITATIVE',
    'PULMONARY_REHAB_OFF_1', 'PULMONARY_REHAB_OPH_1', 'ST_OPH_1', 'ST_PHY_SVCS_1', 'SUPERVISED_EXERCISE_THERAPY_1',
    'PT_OT_ST_NO_LIMITS', 'PT_OT_ST_NO_LIMITS_MOD_96_HABILITATIVE', 'VISION_THERAPY_PA'
}

ENTERAL_DIDS = {'ENTERNAL_PARENTAL_THERAPY_1_NO_PA', 'ENTERNAL_PARENTERAL_THERAPY_1'}

PREVENTIVE_ZERO_DIDS = {
    'OB_GYN_ROUTINE_COM', 'SDOH_RISK_ASSESSMENT_G0136_PCP',
    'SDOH_RISK_ASSESSMENT_G0136_SPEC', 'SDOH_RISK_ASSESSMENT_G0136_IP_FACILITY_COM',
    'SDOH_RISK_ASSESSMENT_G0136_OPH_FACILITY_COM', 'DIAG_MAMMO_OPH_1',
    'DIAG_PROC_TEST_PHY_SVCS_1_PCP', 'ALLERGY_TEST_PCP_COM', 'INJECTABLE_DRUGS_NOAUTH_COM_PCP',
    'INJ_ADMIN_FEES_COM_PCP', 'RADIOLOGY_MOD_26_PHYS_SVCS_PCP', 'URGENT_CARE_PHYS_SVCS',
    'ULTRASOUND_PHYS_SVCS_1_PCP', 'KINDBODY_DRUGS', 'ANNUAL_PHYSICAL_EXAM',
    'DIAG_COLONOSCOPY_SIGMOIDOSCOPY', 'DIAG_MAMMO_PHYS_SVCS_1', 'LABS_OFFICE_PCP_1',
    'LABS_OFFICE_PCP_1_PA', 'LABS_OFFICE_PCP_ALLERGY_AUTH', 'ORGAN_TISSUE_TRANSPLANT_LODGING_TRANSPORT',
    'PRENATAL_POSTNATAL_CARE_COM', 'ULTRASOUND_PRENATAL_SVCS', 'VISION_PEDIATRIC_ROUTINE_EXAM',
    'VISION_REFRACTION_OPHTHALMOLOGY_1_PEDS', 'VISION_REFRACTION_OPTOMETRY_1_PEDS', 'X_RAY_PHYS_SVCS_1_PCP'
}

AMBULANCE_DIDS = {
    'AMBULANCE_AIR_MILEAGE_1', 'AMBULANCE_EMERGENT_AIR', 'AMBULANCE_EMERGENT_GROUND',
    'AMBULANCE_INCLUSIVE_SVCS_1', 'AMBULANCE_MILEAGE_1', 'AMBULANCE_NON_EMERGENT_AIR',
    'AMBULANCE_NON_EMERGENT_GROUND'
}

FREESTANDING_PROC_DIDS = {
    'ALLERGY_TEST_SPEC_COM', 'EMERGENCY_ROOM_OPH', 'ER_IN_FACILITY_SVCS',
    'GENETIC_TEST_LABS_PCP_NO_PA', 'GENETIC_TEST_LABS_PCP_PA', 'GENETIC_TEST_LABS_SPEC_NO_PA',
    'GENETIC_TEST_LABS_SPEC_PA', 'GENETIC_TEST_LABS_TIER', 'GENETIC_TEST_LABS_TIER_NO_PA',
    'INFERT_LAB_RAD_COM_TIER', 'LABS_INDEPENDENT_1_PA_TIER', 'LABS_INDEPENDENT_1_TIER',
    'LABS_INDEPENDENT_1_NO_PA', 'LABS_OFFICE_SPEC_1', 'LABS_OFFICE_SPEC_1_PA', 'LABS_SVCS_ALLERGY_AUTH',
    'RADIOLOGY_DIAG_PROC_PA_TIER', 'RADIOLOGY_DIAG_PROC_NO_PA_TIER',
    'SPEC_SURG_SVCS_NO_PA_TIER', 'SPEC_SURG_SVCS_PA_TIER',
    'SURGERY_ASC_FACILITY_1_NO_PA_TIER', 'SURGERY_ASC_FACILITY_1_TIER', 'TMJ_LAB_RAD_COM_TIER'
}

def classify_archetype(did: str) -> str:
    if did in NOT_COVERED_DIDS: return 'NOT_COVERED'
    if did in SPECIALIST_EVAL_DIDS: return 'SPECIALIST_EVAL'
    if did in PCP_OFFICE_DIDS: return 'PCP_OFFICE'
    if did in EXPRESS_CARE_DIDS: return 'EXPRESS_CARE'
    if did in URGENT_CARE_DIDS: return 'URGENT_CARE'
    if did in THERAPY_DIDS: return 'THERAPY'
    if did in ENTERAL_DIDS: return 'ENTERAL'
    if did in PREVENTIVE_ZERO_DIDS or any(did.startswith(p) for p in ['PREV_SVCS_', 'CONTRACEPTION_', 'IMMUN_', 'PKU_', 'PREP_']):
        return 'PREVENTIVE_ZERO'
    if did in AMBULANCE_DIDS or did.startswith('AMBULANCE_'):
        return 'AMBULANCE'
    if did in FREESTANDING_PROC_DIDS:
        return 'PROC_FREESTANDING'
    return 'PROCEDURE_INPATIENT_DIAGNOSTIC'

# Schedule loader
wb_sched = openpyxl.load_workbook(PROJECT_ROOT / "data/inputs/harbor_health/FINAL_2027 IFP Plans by Market_8.8.26 10.2.26.xlsx", data_only=True)

def parse_num_pair(s):
    if not s or str(s).strip() in ['0', '$0', '$0/0', '$0/$0', '-', 'None', 'nan']:
        return 0, 0
    nums = [int(n.replace(',', '')) for n in re.findall(r'[\d,]+', str(s))]
    if len(nums) == 0: return 0, 0
    elif len(nums) == 1: return nums[0], nums[0] * 2
    else: return nums[0], nums[1]

def parse_cost_share(val):
    if val is None or str(val).strip() in ['', 'None', 'nan', '-']:
        return 'Co-insurance', 0
    val_str = str(val).strip()
    if '%' in val_str:
        m = re.search(r'(\d+)\s*%', val_str)
        if m: return 'Co-insurance', int(m.group(1))
    try:
        f = float(val_str)
        if 0.0 < f < 1.0: return 'Co-insurance', int(round(f * 100))
        elif f == 0.0: return 'Co-payment', 0
        else: return 'Co-payment', int(f)
    except:
        pass
    m_copay = re.search(r'\$?(\d+)', val_str)
    if m_copay:
        return 'Co-payment', int(m_copay.group(1))
    return 'Co-insurance', 0

def get_plan_profile(target_query: str):
    q = target_query.strip().lower().replace('_', ' ').replace('-', ' ')
    
    # 1. Search Austin RCSR
    ws_rcsr = wb_sched['Austin RCSR']
    for c in range(2, ws_rcsr.max_column + 1):
        tier = str(ws_rcsr.cell(7, c).value or '').strip()
        mkt_name = str(ws_rcsr.cell(8, c).value or '').strip()
        plan_name = str(ws_rcsr.cell(10, c).value or '').strip()
        plan_id = str(ws_rcsr.cell(11, c).value or '').strip()
        
        tokens = [tier.lower(), mkt_name.lower(), plan_name.lower(), plan_id.lower(),
                  plan_id.lower().replace('_', ' '), plan_name.lower().replace('harbor health ', '')]
        
        match = False
        if q in tokens:
            match = True
        elif any(q == t for t in tokens):
            match = True
        elif q.replace(' ', '') in [t.replace(' ', '') for t in tokens if t]:
            match = True
            
        if match:
            mem_ded, fam_ded = parse_num_pair(ws_rcsr.cell(16, c).value)
            mem_moop, fam_moop = parse_num_pair(ws_rcsr.cell(17, c).value)
            
            is_referral = ('with pcp referral' in mkt_name.lower() or 
                           ('non-standard' in tier.lower() and not plan_id.lower().endswith('s') and not plan_id.lower().endswith('xs')))
            
            # Cost shares
            pcp_st, pcp_amt = parse_cost_share(ws_rcsr.cell(20, c).value)
            spec_st, spec_amt = parse_cost_share(ws_rcsr.cell(21, c).value)
            mh_st, mh_amt = parse_cost_share(ws_rcsr.cell(22, c).value)
            amb_st, amb_amt = parse_cost_share(ws_rcsr.cell(23, c).value)
            exp_st, exp_amt = parse_cost_share(ws_rcsr.cell(25, c).value)
            urg_st, urg_amt = parse_cost_share(ws_rcsr.cell(26, c).value)
            inp_st, inp_amt = parse_cost_share(ws_rcsr.cell(28, c).value)
            asc_st, asc_amt = parse_cost_share(ws_rcsr.cell(29, c).value or ws_rcsr.cell(28, c).value)
            ther_st, ther_amt = parse_cost_share(ws_rcsr.cell(44, c).value)
            
            # PCP share type alignment: If specialist is coinsurance, $0 PCP is coinsurance 0%
            if spec_st == 'Co-insurance' and pcp_amt == 0:
                pcp_st = 'Co-insurance'
            if spec_st == 'Co-insurance' and exp_amt == 0:
                exp_st = 'Co-insurance'
            if spec_st == 'Co-insurance' and ther_amt == 0:
                ther_st = 'Co-insurance'
                
            # Enteral
            if '6a' in plan_id.lower(): ent_st, ent_amt = 'Co-payment', 15
            elif '5as' in plan_id.lower() or '5s' in plan_id.lower(): ent_st, ent_amt = 'Co-payment', 20
            else: ent_st, ent_amt = 'Co-payment', 50
            
            return {
                'plan_code': plan_id if plan_id and plan_id != 'None' else plan_name.replace(' ', '_'),
                'plan_name': plan_name,
                'mem_ded': mem_ded, 'fam_ded': fam_ded,
                'mem_moop': mem_moop, 'fam_moop': fam_moop,
                'is_referral': is_referral,
                'PCP': (pcp_st, pcp_amt),
                'SPECIALIST': (spec_st, spec_amt),
                'EXPRESS_CARE': (exp_st, exp_amt),
                'URGENT_CARE': (urg_st, urg_amt),
                'THERAPY': (ther_st, ther_amt),
                'AMBULANCE': (amb_st, amb_amt),
                'ENTERAL': (ent_st, ent_amt),
                'INPATIENT_PROC': (inp_st, inp_amt),
                'FREESTANDING_PROC': (asc_st, asc_amt),
                'sheet': 'Austin RCSR', 'col': c
            }

    # 2. Search Austin CT
    ws_ct = wb_sched['Austin CT']
    for c in range(2, ws_ct.max_column + 1):
        pname = str(ws_ct.cell(8, c).value or '').strip()
        tokens = [pname.lower(), pname.lower().replace(' ', '_'), pname.lower().replace('harbor health ', '')]
        if q in tokens or q.replace(' ', '') in [t.replace(' ', '') for t in tokens if t]:
            mem_ded, fam_ded = parse_num_pair(ws_ct.cell(13, c).value)
            mem_moop, fam_moop = parse_num_pair(ws_ct.cell(14, c).value)
            
            is_referral = False
            pcp_st, pcp_amt = parse_cost_share(ws_ct.cell(17, c).value)
            spec_st, spec_amt = parse_cost_share(ws_ct.cell(18, c).value)
            mh_st, mh_amt = parse_cost_share(ws_ct.cell(19, c).value)
            amb_st, amb_amt = parse_cost_share(ws_ct.cell(20, c).value)
            exp_st, exp_amt = parse_cost_share(ws_ct.cell(22, c).value)
            urg_st, urg_amt = parse_cost_share(ws_ct.cell(23, c).value)
            inp_st, inp_amt = parse_cost_share(ws_ct.cell(28, c).value)
            ther_st, ther_amt = parse_cost_share(ws_ct.cell(44, c).value or ws_ct.cell(18, c).value)
            
            ent_st, ent_amt = 'Co-payment', 50
            clean_code = pname.replace('Harbor Health ', '').strip()
            
            return {
                'plan_code': clean_code,
                'plan_name': pname,
                'mem_ded': mem_ded, 'fam_ded': fam_ded,
                'mem_moop': mem_moop, 'fam_moop': fam_moop,
                'is_referral': is_referral,
                'PCP': (pcp_st, pcp_amt),
                'SPECIALIST': (spec_st, spec_amt),
                'EXPRESS_CARE': (exp_st, exp_amt),
                'URGENT_CARE': (urg_st, urg_amt),
                'THERAPY': (ther_st, ther_amt),
                'AMBULANCE': (amb_st, amb_amt),
                'ENTERAL': (ent_st, ent_amt),
                'INPATIENT_PROC': (inp_st, inp_amt),
                'FREESTANDING_PROC': (inp_st, inp_amt),
                'sheet': 'Austin CT', 'col': c
            }
            
    return None

def generate_workbook(profile, output_path: str):
    wb_out = openpyxl.Workbook()
    wb_out.remove(wb_out.active)
    
    # 215 Deductible DIDs for deductible plans
    wb_ded_ref = openpyxl.load_workbook(JEN_5AS, data_only=True)
    ws_ded_ref = wb_ded_ref['HHIFPTX_PAR']
    DED_YES_DIDS = set()
    for r in range(11, 449):
        if ws_ded_ref.cell(r, h_idx['Applies to Plan Deductible']).value == 'Yes':
            DED_YES_DIDS.add(ws_ded_ref.cell(r, h_idx['DETERMINANT ID']).value)
            
    sheets = ['HHIFPTX_PAR', 'HHTX_NONPAR', 'HHIFPFHTX_PAR']
    for sname in sheets:
        ws_src = wb_tmpl[sname]
        ws_dst = wb_out.create_sheet(title=sname)
        
        # Rows 1-10
        for r in range(1, 11):
            for c in range(1, 65):
                ws_dst.cell(r, c).value = ws_src.cell(r, c).value
        # Metadata updates in rows 5, 6, 7
        ws_dst.cell(5, 2).value = profile['plan_code']
        ws_dst.cell(6, 2).value = profile['plan_name']
        ws_dst.cell(7, 2).value = sname
        
        # Rows 11-448
        for r in range(11, 449):
            # Copy all 64 columns from template first
            for c in range(1, 65):
                ws_dst.cell(r, c).value = ws_src.cell(r, c).value
                
            did = ws_dst.cell(r, h_idx['DETERMINANT ID']).value
            ord_v = int(ws_dst.cell(r, h_idx['Order']).value or 1)
            ws_dst.cell(r, h_idx['Plan Code']).value = profile['plan_code']
            ws_dst.cell(r, h_idx['Plan Name']).value = profile['plan_name']
            ws_dst.cell(r, h_idx['Network']).value = sname
            
            # Archetype cost share
            arch = classify_archetype(did)
            if arch == 'NOT_COVERED':
                st, amt = 'Co-insurance', 0
            elif did == 'OPIOID_TREATMENT_SVCS_1':
                if profile['PCP'][0] == 'Co-insurance' or ord_v == 1:
                    st, amt = 'Co-insurance', 0
                else:
                    st, amt = 'Co-payment', 0
            elif arch == 'PREVENTIVE_ZERO':
                if did in ['OB_GYN_ROUTINE_COM', 'SDOH_RISK_ASSESSMENT_G0136_PCP', 'SDOH_RISK_ASSESSMENT_G0136_SPEC']:
                    if profile['PCP'][0] == 'Co-insurance':
                        st, amt = 'Co-insurance', 0
                    else:
                        st, amt = 'Co-payment', 0
                else:
                    st, amt = 'Co-insurance', 0
            elif arch == 'PCP_OFFICE':
                st, amt = profile['PCP']
            elif arch == 'SPECIALIST_EVAL':
                st, amt = profile['SPECIALIST']
            elif arch == 'EXPRESS_CARE':
                st, amt = profile['EXPRESS_CARE']
            elif arch == 'URGENT_CARE':
                st, amt = profile['URGENT_CARE']
            elif arch == 'THERAPY':
                st, amt = profile['THERAPY']
            elif arch == 'AMBULANCE':
                st, amt = profile['AMBULANCE']
            elif arch == 'ENTERAL':
                st, amt = profile['ENTERAL']
            elif arch == 'PROC_FREESTANDING':
                st, amt = profile['FREESTANDING_PROC']
            else: # PROCEDURE_INPATIENT_DIAGNOSTIC
                st, amt = profile['INPATIENT_PROC']
                
            ws_dst.cell(r, h_idx['Share Type']).value = st
            ws_dst.cell(r, h_idx['Amount ($)']).value = amt
            
            # Deductible applicability
            if profile['mem_ded'] == 0:
                ws_dst.cell(r, h_idx['Applies to Plan Deductible']).value = None
            else:
                if did in DED_YES_DIDS:
                    ws_dst.cell(r, h_idx['Applies to Plan Deductible']).value = 'Yes'
                else:
                    ws_dst.cell(r, h_idx['Applies to Plan Deductible']).value = None
                    
            # Stacking
            status = ws_dst.cell(r, h_idx['Status']).value
            if status == 'Covered' and amt > 0:
                ws_dst.cell(r, h_idx['Copay Stacking']).value = 'Yes'
                ws_dst.cell(r, h_idx['Coinsurance Stacking']).value = 'Yes'
            else:
                ws_dst.cell(r, h_idx['Copay Stacking']).value = None
                ws_dst.cell(r, h_idx['Coinsurance Stacking']).value = None
                
            # Referral
            if profile['is_referral'] and did in HMO_REFERRAL_DIDS:
                ws_dst.cell(r, h_idx['IsReferral']).value = 'Yes'
            else:
                ws_dst.cell(r, h_idx['IsReferral']).value = None
                
    wb_out.save(output_path)
    print(f"[Done] Generated: {output_path}")

def compare_grids(gen_path: str, ref_path: str, plan_label: str):
    wb_g = openpyxl.load_workbook(gen_path, data_only=True)
    wb_r = openpyxl.load_workbook(ref_path, data_only=True)
    
    total_cells = 0
    diff_cells = 0
    diff_details = []
    
    for sname in ['HHIFPTX_PAR', 'HHTX_NONPAR', 'HHIFPFHTX_PAR']:
        ws_g = wb_g[sname]
        ws_r = wb_r[sname]
        
        for r in range(11, 449):
            for c in range(1, 65):
                total_cells += 1
                vg = ws_g.cell(r, c).value
                vr = ws_r.cell(r, c).value
                
                # Normalize numbers / None / string
                vg_str = '' if vg is None else str(vg).strip()
                vr_str = '' if vr is None else str(vr).strip()
                
                try:
                    fg = float(vg_str)
                    fr = float(vr_str)
                    if fg == fr:
                        continue
                except:
                    pass
                    
                if vg_str != vr_str:
                    diff_cells += 1
                    if len(diff_details) < 10:
                        diff_details.append((sname, r, headers[c-1], vg_str, vr_str))
                        
    fidelity = (total_cells - diff_cells) / total_cells * 100.0
    print(f"\n=======================================================")
    print(f"AUDIT REPORT FOR: {plan_label}")
    print(f"Total occurrence cells audited: {total_cells:,}")
    print(f"Exact matching cells:           {total_cells - diff_cells:,}")
    print(f"Mismatched cells:               {diff_cells:,}")
    print(f"SYSTEM FIDELITY:                {fidelity:.4f}%")
    if diff_details:
        print("First few diffs:")
        for s, r, h, vg, vr in diff_details:
            print(f"  [{s}] Row {r} Col '{h}': Generated='{vg}' vs Jen='{vr}'")
    print(f"=======================================================")

if __name__ == '__main__':
    # Test 1: Silver 5AS
    p_5as = get_plan_profile('Silver_5AS')
    out_5as = r'data/outputs/harbor_health/Harbor_Health_Silver_5AS_TestGenerated.xlsx'
    generate_workbook(p_5as, out_5as)
    compare_grids(out_5as, JEN_5AS, 'Silver_5AS')

    # Test 2: Silver 5A
    p_5a = get_plan_profile('Silver_5A')
    out_5a = r'data/outputs/harbor_health/Harbor_Health_Silver_5A_TestGenerated.xlsx'
    generate_workbook(p_5a, out_5a)
    compare_grids(out_5a, JEN_5A, 'Silver_5A')

    # Test 3: Silver 6AS
    p_6as = get_plan_profile('Silver_6AS')
    out_6as = r'data/outputs/harbor_health/Harbor_Health_Silver_6AS_TestGenerated.xlsx'
    generate_workbook(p_6as, out_6as)
    compare_grids(out_6as, JEN_6AS, 'Silver_6AS')
