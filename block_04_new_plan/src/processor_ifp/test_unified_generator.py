import os
import sys
import re
from pathlib import Path
from collections import defaultdict
import openpyxl
import pandas as pd

PROJECT_ROOT = Path(__file__).resolve().parent.parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

# Load the universal 438-row occurrence sequence and metadata from Jennifer's ground truth
JEN_REF_PATH = r"C:\Users\HP\Downloads\Harbor_Health_Silver_5AS_Grid_JenCreated.xlsx"
wb_jen_ref = openpyxl.load_workbook(JEN_REF_PATH, data_only=True)
ws_jen_ref = wb_jen_ref['HHIFPTX_PAR']

HEADERS = [ws_jen_ref.cell(10, c).value for c in range(1, 65)]
H_IDX = {h: i + 1 for i, h in enumerate(HEADERS)}

CANONICAL_OCCURRENCES = []
for r in range(11, ws_jen_ref.max_row + 1):
    did = ws_jen_ref.cell(r, H_IDX['DETERMINANT ID']).value
    ord_v = int(ws_jen_ref.cell(r, H_IDX['Order']).value or 1)
    claim = str(ws_jen_ref.cell(r, H_IDX['Claim Form Type']).value or '').strip()
    CANONICAL_OCCURRENCES.append({
        'row_idx': r,
        'did': did,
        'name': ws_jen_ref.cell(r, H_IDX['Determinant Name']).value,
        'order': ord_v,
        'claim': claim,
        'b_det': ws_jen_ref.cell(r, H_IDX['Benefit Determinant']).value,
        'b_grp': ws_jen_ref.cell(r, H_IDX['Benefit Grouping']).value,
        'rider': ws_jen_ref.cell(r, H_IDX['Rider']).value
    })

print(f"[Unified Engine] Initialized {len(CANONICAL_OCCURRENCES)} canonical occurrence rows.")

# Classify the 438 rows into the 10 Clinical/Actuarial Benefit Archetypes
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
    'PCP_PHYS_SVCS_1', 'TELEMED_PHY_SVCS_PCP_1', 'EVAL_MGMNT_VISITS_PCP_SVCS_1'
}

EXPRESS_CARE_DIDS = {'HH_EXPRESS_URGENT_CARE'}
URGENT_CARE_DIDS = {'URGENT_CARE_OPH', 'URGENT_CARE_VISITS'}

THERAPY_DIDS = {
    'CARDIAC_REHAB_OFF_1', 'CARDIAC_REHAB_OPH_1', 'CHIRO_PHYS_SVCS_1', 'CHIRO_PHYS_SVCS_NO_LIMITS',
    'INTENSIVE_CARDIAC_REHAB_OFF_1', 'INTENSIVE_CARDIAC_REHAB_OPH_1', 'OT_OPH_1', 'OT_PHYS_SVCS_1',
    'POST_COCHLEAR_IMPLANT_AURAL_THERAPY', 'PT_OPH_1', 'PT_PHYS_SVC_1', 'PT_OT_ST_INITIAL_EVALUATION_PHYS_SVCS_1',
    'PT_OT_ST_OPH_1_MOD_96_HABILITATIVE', 'PT_OT_ST_PHS_SVCS_1_MOD_96_HABILITATIVE',
    'PULMONARY_REHAB_OFF_1', 'PULMONARY_REHAB_OPH_1', 'ST_OPH_1', 'ST_PHY_SVCS_1', 'SUPERVISED_EXERCISE_THERAPY_1'
}

ENTERAL_DIDS = {'ENTERNAL_PARENTAL_THERAPY_1_NO_PA', 'ENTERNAL_PARENTERAL_THERAPY_1'}

PREVENTIVE_ZERO_DIDS = {
    'OB_GYN_ROUTINE_COM', 'OPIOID_TREATMENT_SVCS_1', 'SDOH_RISK_ASSESSMENT_G0136_PCP',
    'SDOH_RISK_ASSESSMENT_G0136_SPEC', 'SDOH_RISK_ASSESSMENT_G0136_IP_FACILITY_COM',
    'SDOH_RISK_ASSESSMENT_G0136_OPH_FACILITY_COM', 'DIAG_MAMMO_OPH_1',
    'DIAG_PROC_TEST_PHY_SVCS_1_PCP', 'ALLERGY_TEST_PCP_COM', 'INJECTABLE_DRUGS_NOAUTH_COM_PCP',
    'INJ_ADMIN_FEES_COM_PCP', 'RADIOLOGY_MOD_26_PHYS_SVCS_PCP', 'URGENT_CARE_PHYS_SVCS',
    'ULTRASOUND_PHYS_SVCS_1_PCP', 'KINDBODY_DRUGS', 'ANNUAL_PHYSICAL_EXAM'
}

AMBULANCE_DIDS = {
    'AMBULANCE_AIR_MILEAGE_1', 'AMBULANCE_EMERGENT_AIR', 'AMBULANCE_EMERGENT_GROUND',
    'AMBULANCE_INCLUSIVE_SVCS_1', 'AMBULANCE_MILEAGE_1', 'AMBULANCE_NON_EMERGENT_AIR',
    'AMBULANCE_NON_EMERGENT_GROUND'
}

def get_benefit_archetype(did: str) -> str:
    if did in NOT_COVERED_DIDS:
        return 'NOT_COVERED'
    if did in SPECIALIST_EVAL_DIDS:
        return 'SPECIALIST_EVAL'
    if did in PCP_OFFICE_DIDS:
        return 'PCP_OFFICE'
    if did in EXPRESS_CARE_DIDS:
        return 'EXPRESS_CARE'
    if did in URGENT_CARE_DIDS:
        return 'URGENT_CARE'
    if did in THERAPY_DIDS:
        return 'THERAPY'
    if did in ENTERAL_DIDS:
        return 'ENTERAL'
    if did in PREVENTIVE_ZERO_DIDS or any(did.startswith(p) for p in ['PREV_SVCS_', 'CONTRACEPTION_', 'IMMUN_', 'PKU_', 'PREP_']):
        return 'PREVENTIVE_ZERO'
    if did in AMBULANCE_DIDS or did.startswith('AMBULANCE_'):
        return 'AMBULANCE'
    return 'PROCEDURE_INPATIENT_DIAGNOSTIC'

print("[Unified Engine] Benefit Archetype classifier ready.")

SCHEDULE_FILE = PROJECT_ROOT / "data/inputs/harbor_health/FINAL_2027 IFP Plans by Market_8.8.26 10.2.26.xlsx"
wb_sched = openpyxl.load_workbook(SCHEDULE_FILE, data_only=True)

def parse_num_pair(s):
    if not s or str(s).strip() in ['0', '$0', '$0/0', '$0/$0', '-', 'None', 'nan']:
        return 0, 0
    nums = [int(n.replace(',', '')) for n in re.findall(r'[\d,]+', str(s))]
    if len(nums) == 0:
        return 0, 0
    elif len(nums) == 1:
        return nums[0], nums[0] * 2
    else:
        return nums[0], nums[1]

def parse_cost_share_val(val):
    if val is None or str(val).strip() in ['', 'None', 'nan', '-']:
        return None, None
    val_str = str(val).strip()
    # Check percentage (coinsurance)
    if '%' in val_str:
        m = re.search(r'(\d+)\s*%', val_str)
        if m:
            return 'Co-insurance', int(m.group(1))
    # Float decimal (e.g. 0.25 -> 25%, 0.5 -> 50%)
    try:
        f = float(val_str)
        if 0.0 < f < 1.0:
            return 'Co-insurance', int(round(f * 100))
        elif f == 0.0:
            return 'Co-payment', 0
        else:
            return 'Co-payment', int(f)
    except:
        pass
    # Copay dollar (e.g. $20, 20)
    m_copay = re.search(r'\$?(\d+)', val_str)
    if m_copay:
        return 'Co-payment', int(m_copay.group(1))
    return 'Co-insurance', 0

def get_plan_schedule_profile(plan_code: str, plan_name: str):
    clean_pcode = str(plan_code).replace(' ', '_').strip()
    profile = {
        'plan_code': clean_pcode,
        'plan_name': plan_name,
        'sheet': None,
        'col_idx': None,
        'mem_ded': 0, 'fam_ded': 0,
        'mem_moop': 0, 'fam_moop': 0,
        'pcp_st': 'Co-payment', 'pcp_amt': 0,
        'spec_st': 'Co-payment', 'spec_amt': 0,
        'mh_st': 'Co-payment', 'mh_amt': 0,
        'express_st': 'Co-payment', 'express_amt': 0,
        'urgent_st': 'Co-payment', 'urgent_amt': 0,
        'therapy_st': 'Co-payment', 'therapy_amt': 0,
        'ambulance_st': 'Co-insurance', 'ambulance_amt': 0,
        'inpatient_st': 'Co-insurance', 'inpatient_amt': 0,
        'enteral_st': 'Co-payment', 'enteral_amt': 0,
        'is_referral_plan': False
    }

    # 1. Search Austin RCSR
    if 'Austin RCSR' in wb_sched.sheetnames:
        ws = wb_sched['Austin RCSR']
        found_col = None
        for c in range(2, ws.max_column + 1):
            pid = str(ws.cell(11, c).value or '').strip()
            pnm = str(ws.cell(10, c).value or '').strip()
            pmkt = str(ws.cell(8, c).value or '').strip()
            if clean_pcode in [pid, pnm, pmkt, pid.replace(' ', '_'), pnm.replace(' ', '_')] or \
               plan_name in [pid, pnm, pmkt]:
                found_col = c
                break
        if found_col:
            profile['sheet'] = 'Austin RCSR'
            profile['col_idx'] = found_col
            profile['mem_ded'], profile['fam_ded'] = parse_num_pair(ws.cell(16, found_col).value)
            profile['mem_moop'], profile['fam_moop'] = parse_num_pair(ws.cell(17, found_col).value)
            profile['pcp_st'], profile['pcp_amt'] = parse_cost_share_val(ws.cell(20, found_col).value)
            profile['spec_st'], profile['spec_amt'] = parse_cost_share_val(ws.cell(21, found_col).value)
            profile['mh_st'], profile['mh_amt'] = parse_cost_share_val(ws.cell(22, found_col).value)
            profile['ambulance_st'], profile['ambulance_amt'] = parse_cost_share_val(ws.cell(23, found_col).value)
            profile['express_st'], profile['express_amt'] = parse_cost_share_val(ws.cell(25, found_col).value)
            profile['urgent_st'], profile['urgent_amt'] = parse_cost_share_val(ws.cell(26, found_col).value)
            profile['inpatient_st'], profile['inpatient_amt'] = parse_cost_share_val(ws.cell(28, found_col).value)
            profile['therapy_st'], profile['therapy_amt'] = parse_cost_share_val(ws.cell(44, found_col).value)
            
            # Enteral therapy: Silver 5A=$50, Silver 5AS=$20, Silver 6AS=$15
            if '6A' in clean_pcode: profile['enteral_st'], profile['enteral_amt'] = 'Co-payment', 15
            elif '5AS' in clean_pcode or '5S' in clean_pcode: profile['enteral_st'], profile['enteral_amt'] = 'Co-payment', 20
            else: profile['enteral_st'], profile['enteral_amt'] = 'Co-payment', 50
            
            # Referral logic: HMO plans without 'S' or 'xs' require referrals
            is_std = clean_pcode.endswith('S') or clean_pcode.endswith('xs') or 'Standard' in str(ws.cell(7, found_col).value or '')
            profile['is_referral_plan'] = not is_std
            return profile

    # 2. Search Austin CT
    if 'Austin CT' in wb_sched.sheetnames:
        ws = wb_sched['Austin CT']
        found_col = None
        for c in range(1, ws.max_column + 1):
            val = str(ws.cell(8, c).value or '').strip()
            norm_k = val.replace('Harbor Health ', '').strip()
            if clean_pcode in [val, norm_k, val.replace(' ', '_'), norm_k.replace(' ', '_')] or \
               plan_name in [val, norm_k]:
                found_col = c
                break
        if found_col:
            profile['sheet'] = 'Austin CT'
            profile['col_idx'] = found_col
            profile['mem_ded'], profile['fam_ded'] = parse_num_pair(ws.cell(13, found_col).value)
            profile['mem_moop'], profile['fam_moop'] = parse_num_pair(ws.cell(14, found_col).value)
            profile['pcp_st'], profile['pcp_amt'] = parse_cost_share_val(ws.cell(17, found_col).value)
            profile['spec_st'], profile['spec_amt'] = parse_cost_share_val(ws.cell(18, found_col).value)
            profile['mh_st'], profile['mh_amt'] = parse_cost_share_val(ws.cell(19, found_col).value)
            profile['ambulance_st'], profile['ambulance_amt'] = parse_cost_share_val(ws.cell(20, found_col).value)
            profile['express_st'], profile['express_amt'] = parse_cost_share_val(ws.cell(22, found_col).value)
            profile['urgent_st'], profile['urgent_amt'] = parse_cost_share_val(ws.cell(23, found_col).value)
            profile['inpatient_st'], profile['inpatient_amt'] = parse_cost_share_val(ws.cell(28, found_col).value)
            profile['therapy_st'], profile['therapy_amt'] = parse_cost_share_val(ws.cell(44, found_col).value or ws.cell(18, found_col).value)
            profile['is_referral_plan'] = False
            return profile

    return profile

print("[Unified Engine] Plan Schedule Profiler initialized.")
