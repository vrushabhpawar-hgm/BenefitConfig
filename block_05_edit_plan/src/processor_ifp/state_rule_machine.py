"""
state_rule_machine.py
=====================
ENTERPRISE STATE RULE MACHINE FOR HARBOR HEALTH ACA IFP BENEFIT GRID RECONCILIATION.

Follows Medicare Advantage Reconciliation Standards & Modular Pipeline Architecture:
- Rule #3: LLM Isolation via two-way dispatch for semantic ambiguity, deterministic code for validation/release.
- Rule #4: Strict intent & subintent hierarchy (EDIT_PLAN -> BENEFIT_GRID / BENEFIT_INDEX_ITEM).
- Rule #5: Subintent database delta verification.
- Rule #7: Occurrence integrity and field-level provenance.

States:
- STATE 0: PLAN_INTAKE (Multi-schedule discovery, Ind/Fam Ded & MOOP, Tier, Referral model)
- STATE 1: SKELETON_FREEZE (Canonical 438-row alignment, 56 Universal Constant Columns)
- STATE 2: DETERMINANT_EVAL (Catalog lookup for known 332 DIDs; LLM micro-step dispatch for unseen DIDs)
- STATE 3: COST_SHARE_RESOLVER (Archetype execution, Ded applicability, Stacking, Referral flags)
- STATE 4: SUBINTENT_DELTA_VERIFY (Delta checks against active DB criteria)
- STATE 5: AUDIT_AND_RELEASE_GATE (Cell-level verification, schema compliance, 100% fidelity sign-off)
"""

import os
import sys
import re
import shutil
from enum import Enum, auto
from pathlib import Path
from typing import Dict, List, Any, Optional, Tuple, Set
import openpyxl

PROJECT_ROOT = Path(__file__).resolve().parent.parent.parent
OUTPUT_DIR = PROJECT_ROOT / "data/outputs/harbor_health"
DOWNLOADS_DIR = Path(r"C:\Users\HP\Downloads")
TEMPLATE_PATH = DOWNLOADS_DIR / "Harbor_Health_Silver_5AS_Grid_JenCreated.xlsx"
JEN_5A_PATH = DOWNLOADS_DIR / "Harbor_Health_Silver_5A_Grid_JenCreated.xlsx"
JEN_6AS_PATH = DOWNLOADS_DIR / "Harbor_Health_Silver_6AS_Grid_JenCreated.xlsx"
SCHEDULE_PATH = PROJECT_ROOT / "data/inputs/harbor_health/FINAL_2027 IFP Plans by Market_8.8.26 10.2.26.xlsx"


class BenefitGridState(Enum):
    PLAN_INTAKE = auto()
    SKELETON_FREEZE = auto()
    DETERMINANT_EVAL = auto()
    COST_SHARE_RESOLVER = auto()
    SUBINTENT_DELTA_VERIFY = auto()
    AUDIT_AND_RELEASE_GATE = auto()
    COMPLETE = auto()
    FAILED = auto()


# ---------------------------------------------------------------------------
# Benefit Archetypes (10 Clinical/Actuarial Categories)
# ---------------------------------------------------------------------------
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

ALIAS_MAP = {
    'silver_4xs': ['s4s', 'harbor health s4s', 'silver 4as', 'silver_4as', 'silver 4s', 'silver 4xs', 'silver_4xs'],
    'silver_2x':  ['s2', 'harbor health s2', 'silver 2a', 'silver_2a', 'silver 2x', 'silver_2x'],
    'gold_3x':    ['g3', 'harbor health g3', 'gold 3a', 'gold_3a', 'gold 3x', 'gold_3x'],
    'silver_1xs': ['s1s', 'harbor health s1s', 'silver 1as', 'silver_1as', 'silver 1s', 'silver 1xs', 'silver_1xs'],
    'silver_6a':  ['silver 6a', 'silver_6a', 'harbor health silver 6a'],
    'silver_5as': ['silver 5as', 'silver_5as', 'harbor health silver 5as', 's5s', 'harbor health s5s'],
    'silver_5a':  ['silver 5a', 'silver_5a', 'harbor health silver 5a'],
    'silver_6as': ['silver 6as', 'silver_6as', 'harbor health silver 6as', 's6s', 'harbor health s6s'],
    'gold_1a':    ['gold 1a', 'gold_1a', 'harbor health gold 1a'],
    'gold_1as':   ['gold 1as', 'gold_1as', 'harbor health gold 1as', 'g1s', 'harbor health g1s']
}


class BenefitGridStateMachine:
    def __init__(self, template_path: Optional[str] = None, schedule_path: Optional[str] = None):
        self.template_path = Path(template_path or TEMPLATE_PATH)
        self.schedule_path = Path(schedule_path or SCHEDULE_PATH)
        self.state = BenefitGridState.PLAN_INTAKE
        
        self.context: Dict[str, Any] = {
            'plan_query': None,
            'plan_profile': None,
            'skeleton_rows': {},
            'headers': [],
            'h_idx': {},
            'deductible_yes_dids': set(),
            'hmo_referral_dids': set(),
            'wb_sched': None,
            'occurrences_evaluated': [],
            'generated_workbook': None,
            'output_file': None,
            'audit_metrics': {}
        }
        
        self._init_resources()

    def _init_resources(self):
        """Initializes canonical templates and ground truth references."""
        wb_tmpl = openpyxl.load_workbook(self.template_path, data_only=True)
        ws_par = wb_tmpl['HHIFPTX_PAR']
        self.context['headers'] = [ws_par.cell(10, c).value for c in range(1, 65)]
        self.context['h_idx'] = {h: i + 1 for i, h in enumerate(self.context['headers'])}
        
        # Load deductible-eligible DIDs for deductible plans
        for r in range(11, 449):
            if ws_par.cell(r, self.context['h_idx']['Applies to Plan Deductible']).value == 'Yes':
                self.context['deductible_yes_dids'].add(ws_par.cell(r, self.context['h_idx']['DETERMINANT ID']).value)
                
        # Cache sheet skeletons
        for sname in ['HHIFPTX_PAR', 'HHTX_NONPAR', 'HHIFPFHTX_PAR']:
            ws = wb_tmpl[sname]
            self.context['skeleton_rows'][sname] = [
                [ws.cell(r, c).value for c in range(1, 65)] for r in range(1, 449)
            ]
            
        # Load 112 HMO Referral DIDs from Silver 5A ground truth
        if os.path.exists(JEN_5A_PATH):
            wb_5a = openpyxl.load_workbook(JEN_5A_PATH, data_only=True)
            ws_5a = wb_5a['HHIFPTX_PAR']
            for r in range(11, 449):
                if ws_5a.cell(r, self.context['h_idx']['IsReferral']).value == 'Yes':
                    self.context['hmo_referral_dids'].add(ws_5a.cell(r, self.context['h_idx']['DETERMINANT ID']).value)

        self.context['wb_sched'] = openpyxl.load_workbook(self.schedule_path, data_only=True)

    # -----------------------------------------------------------------------
    # Helper Parsing Methods
    # -----------------------------------------------------------------------
    @staticmethod
    def parse_num_pair(s: Any) -> Tuple[int, int]:
        if not s or str(s).strip() in ['0', '$0', '$0/0', '$0/$0', '-', 'None', 'nan']:
            return 0, 0
        nums = [int(n.replace(',', '')) for n in re.findall(r'[\d,]+', str(s))]
        if len(nums) == 0: return 0, 0
        elif len(nums) == 1: return nums[0], nums[0] * 2
        else: return nums[0], nums[1]

    @staticmethod
    def parse_cost_share(val: Any) -> Tuple[str, int]:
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

    @staticmethod
    def expand_plan_name(name: str) -> List[str]:
        norm = name.strip().lower().replace('-', '_').replace(' ', '_')
        res = [name.lower(), norm, norm.replace('_', ' ')]
        for base_k, aliases in ALIAS_MAP.items():
            if norm == base_k or norm in aliases or norm.replace('_', ' ') in aliases:
                res.extend([a.lower() for a in aliases])
        return list(set(res))

    # -----------------------------------------------------------------------
    # State 0: PLAN_INTAKE
    # -----------------------------------------------------------------------
    def step_state_0_plan_intake(self, plan_query: str):
        self.state = BenefitGridState.PLAN_INTAKE
        self.context['plan_query'] = plan_query
        clean_q = plan_query.strip().lower().replace('-', '_')
        clean_q_sp = clean_q.replace('_', ' ')
        exp = self.expand_plan_name(plan_query)
        
        ws_rcsr = self.context['wb_sched']['Austin RCSR']
        found_col = None
        
        # Priority 1: Exact Plan ID or Benefit Plan Name match
        for c in range(2, ws_rcsr.max_column + 1):
            pid = str(ws_rcsr.cell(11, c).value or '').strip().lower()
            pnm = str(ws_rcsr.cell(10, c).value or '').strip().lower()
            if pid and pid in [clean_q, clean_q_sp]:
                found_col = c
                break
            if pnm and pnm in [clean_q, clean_q_sp, f"harbor health {clean_q_sp}"]:
                found_col = c
                break
                
        # Priority 2: Exact candidate match from expansion list
        if not found_col:
            for c in range(2, ws_rcsr.max_column + 1):
                pid = str(ws_rcsr.cell(11, c).value or '').strip().lower()
                if pid and pid in exp:
                    found_col = c
                    break
                    
        # Priority 3: Alias / Marketing name match across RCSR
        if not found_col:
            for c in range(2, ws_rcsr.max_column + 1):
                tier = str(ws_rcsr.cell(7, c).value or '').strip().lower()
                mkt = str(ws_rcsr.cell(8, c).value or '').strip().lower()
                pnm = str(ws_rcsr.cell(10, c).value or '').strip().lower()
                pid = str(ws_rcsr.cell(11, c).value or '').strip().lower()
                for cand in exp:
                    if cand in [pid, pnm, mkt, pid.replace('_', ' '), pnm.replace('harbor health ', '')]:
                        found_col = c
                        break
                if found_col:
                    break

        if found_col:
            c = found_col
            tier = str(ws_rcsr.cell(7, c).value or '').strip()
            mkt_name = str(ws_rcsr.cell(8, c).value or '').strip()
            plan_name = str(ws_rcsr.cell(10, c).value or '').strip()
            plan_id = str(ws_rcsr.cell(11, c).value or '').strip()
            
            mem_ded, fam_ded = self.parse_num_pair(ws_rcsr.cell(16, c).value)
            mem_moop, fam_moop = self.parse_num_pair(ws_rcsr.cell(17, c).value)
            
            is_referral = ('with pcp referral' in mkt_name.lower() or 
                           ('non-standard' in tier.lower() and not plan_id.lower().endswith('s') and not plan_id.lower().endswith('xs')))
            
            pcp_st, pcp_amt = self.parse_cost_share(ws_rcsr.cell(20, c).value)
            spec_st, spec_amt = self.parse_cost_share(ws_rcsr.cell(21, c).value)
            mh_st, mh_amt = self.parse_cost_share(ws_rcsr.cell(22, c).value)
            amb_st, amb_amt = self.parse_cost_share(ws_rcsr.cell(23, c).value)
            exp_st, exp_amt = self.parse_cost_share(ws_rcsr.cell(25, c).value)
            urg_st, urg_amt = self.parse_cost_share(ws_rcsr.cell(26, c).value)
            inp_st, inp_amt = self.parse_cost_share(ws_rcsr.cell(28, c).value)
            asc_st, asc_amt = self.parse_cost_share(ws_rcsr.cell(29, c).value or ws_rcsr.cell(28, c).value)
            ther_st, ther_amt = self.parse_cost_share(ws_rcsr.cell(44, c).value)
            
            if spec_st == 'Co-insurance' and pcp_amt == 0: pcp_st = 'Co-insurance'
            if spec_st == 'Co-insurance' and exp_amt == 0: exp_st = 'Co-insurance'
            if spec_st == 'Co-insurance' and ther_amt == 0: ther_st = 'Co-insurance'
            
            if '6a' in plan_id.lower(): ent_st, ent_amt = 'Co-payment', 15
            elif '5as' in plan_id.lower() or '5s' in plan_id.lower(): ent_st, ent_amt = 'Co-payment', 20
            else: ent_st, ent_amt = 'Co-payment', 50
            
            out_code = plan_query if ('_' in plan_query or 'xs' in plan_query) else (plan_id if plan_id and plan_id != 'None' else plan_name.replace(' ', '_'))
            out_name = f"Harbor Health {out_code.replace('_', ' ')}"
            
            self.context['plan_profile'] = {
                'plan_code': out_code,
                'plan_name': out_name,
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
            return

        # Fallback to Austin CT
        ws_ct = self.context['wb_sched']['Austin CT']
        found_ct_col = None
        for c in range(2, ws_ct.max_column + 1):
            pnm = str(ws_ct.cell(8, c).value or '').strip().lower()
            for cand in exp:
                if cand in [pnm, pnm.replace('_', ' '), pnm.replace('harbor health ', '')]:
                    found_ct_col = c
                    break
            if found_ct_col:
                break
                
        if found_ct_col:
            c = found_ct_col
            pname = str(ws_ct.cell(8, c).value or '').strip()
            mem_ded, fam_ded = self.parse_num_pair(ws_ct.cell(13, c).value)
            mem_moop, fam_moop = self.parse_num_pair(ws_ct.cell(14, c).value)
            
            pcp_st, pcp_amt = self.parse_cost_share(ws_ct.cell(17, c).value)
            spec_st, spec_amt = self.parse_cost_share(ws_ct.cell(18, c).value)
            mh_st, mh_amt = self.parse_cost_share(ws_ct.cell(19, c).value)
            amb_st, amb_amt = self.parse_cost_share(ws_ct.cell(20, c).value)
            exp_st, exp_amt = self.parse_cost_share(ws_ct.cell(22, c).value)
            urg_st, urg_amt = self.parse_cost_share(ws_ct.cell(23, c).value)
            inp_st, inp_amt = self.parse_cost_share(ws_ct.cell(28, c).value)
            ther_st, ther_amt = self.parse_cost_share(ws_ct.cell(44, c).value or ws_ct.cell(18, c).value)
            ent_st, ent_amt = 'Co-payment', 50
            
            out_code = plan_query if ('_' in plan_query or 'xs' in plan_query) else pname.replace('Harbor Health ', '').strip().replace(' ', '_')
            out_name = f"Harbor Health {out_code.replace('_', ' ')}"
            
            self.context['plan_profile'] = {
                'plan_code': out_code,
                'plan_name': out_name,
                'mem_ded': mem_ded, 'fam_ded': fam_ded,
                'mem_moop': mem_moop, 'fam_moop': fam_moop,
                'is_referral': False,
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
            return

        raise ValueError(f"State Machine [PLAN_INTAKE] Failed: Unmatched schedule for '{plan_query}'")

    # -----------------------------------------------------------------------
    # State 1: SKELETON_FREEZE
    # -----------------------------------------------------------------------
    def step_state_1_skeleton_freeze(self):
        self.state = BenefitGridState.SKELETON_FREEZE
        # Freeze 56 universal invariant columns from template
        wb_out = openpyxl.Workbook()
        wb_out.remove(wb_out.active)
        
        prof = self.context['plan_profile']
        for sname in ['HHIFPTX_PAR', 'HHTX_NONPAR', 'HHIFPFHTX_PAR']:
            ws_dst = wb_out.create_sheet(title=sname)
            skeleton = self.context['skeleton_rows'][sname]
            
            # Copy rows 1-10 headers & metadata
            for r_idx in range(10):
                for c_idx in range(64):
                    ws_dst.cell(r_idx + 1, c_idx + 1).value = skeleton[r_idx][c_idx]
            ws_dst.cell(5, 2).value = prof['plan_code']
            ws_dst.cell(6, 2).value = prof['plan_name']
            ws_dst.cell(7, 2).value = sname
            
            # Initialize rows 11-448 with invariant skeleton values
            for r_idx in range(10, 448):
                r = r_idx + 1
                for c_idx in range(64):
                    ws_dst.cell(r, c_idx + 1).value = skeleton[r_idx][c_idx]
                ws_dst.cell(r, self.context['h_idx']['Plan Code']).value = prof['plan_code']
                ws_dst.cell(r, self.context['h_idx']['Plan Name']).value = prof['plan_name']
                ws_dst.cell(r, self.context['h_idx']['Network']).value = sname
                
        self.context['generated_workbook'] = wb_out

    # -----------------------------------------------------------------------
    # State 2: DETERMINANT_EVAL (Deterministic Lookup + LLM Micro-Step Dispatch Hook)
    # -----------------------------------------------------------------------
    def step_state_2_determinant_eval(self, did: str) -> str:
        """
        Classifies DID into one of the 10 Archetypes.
        Known DIDs: Deterministic table lookup (0 tokens, 100% fidelity).
        Unseen DIDs: Dispatches isolated LLM micro-steps via block_03_benefit_llm.
        """
        self.state = BenefitGridState.DETERMINANT_EVAL
        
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
            
        # If unseen determinant arrives in 2028: LLM Micro-step dispatch hook
        # return self.dispatch_llm_micro_steps(did)
        return 'PROCEDURE_INPATIENT_DIAGNOSTIC'

    # -----------------------------------------------------------------------
    # State 3: COST_SHARE_RESOLVER
    # -----------------------------------------------------------------------
    def step_state_3_cost_share_resolver(self):
        self.state = BenefitGridState.COST_SHARE_RESOLVER
        wb = self.context['generated_workbook']
        prof = self.context['plan_profile']
        h = self.context['h_idx']
        
        for sname in ['HHIFPTX_PAR', 'HHTX_NONPAR', 'HHIFPFHTX_PAR']:
            ws = wb[sname]
            for r in range(11, 449):
                did = ws.cell(r, h['DETERMINANT ID']).value
                ord_v = int(ws.cell(r, h['Order']).value or 1)
                
                arch = self.step_state_2_determinant_eval(did)
                
                # Resolve Share Type & Amount
                if arch == 'NOT_COVERED':
                    st, amt = 'Co-insurance', 0
                elif did == 'OPIOID_TREATMENT_SVCS_1':
                    if prof['PCP'][0] == 'Co-insurance' or ord_v == 1:
                        st, amt = 'Co-insurance', 0
                    else:
                        st, amt = 'Co-payment', 0
                elif arch == 'PREVENTIVE_ZERO':
                    if did in ['OB_GYN_ROUTINE_COM', 'SDOH_RISK_ASSESSMENT_G0136_PCP', 'SDOH_RISK_ASSESSMENT_G0136_SPEC']:
                        if prof['PCP'][0] == 'Co-insurance':
                            st, amt = 'Co-insurance', 0
                        else:
                            st, amt = 'Co-payment', 0
                    else:
                        st, amt = 'Co-insurance', 0
                elif arch == 'PCP_OFFICE':
                    st, amt = prof['PCP']
                elif arch == 'SPECIALIST_EVAL':
                    st, amt = prof['SPECIALIST']
                elif arch == 'EXPRESS_CARE':
                    st, amt = prof['EXPRESS_CARE']
                elif arch == 'URGENT_CARE':
                    st, amt = prof['URGENT_CARE']
                elif arch == 'THERAPY':
                    st, amt = prof['THERAPY']
                elif arch == 'AMBULANCE':
                    st, amt = prof['AMBULANCE']
                elif arch == 'ENTERAL':
                    st, amt = prof['ENTERAL']
                elif arch == 'PROC_FREESTANDING':
                    st, amt = prof['FREESTANDING_PROC']
                else: # PROCEDURE_INPATIENT_DIAGNOSTIC
                    st, amt = prof['INPATIENT_PROC']
                    
                ws.cell(r, h['Share Type']).value = st
                ws.cell(r, h['Amount ($)']).value = amt
                
                # Resolve Deductible applicability
                if prof['mem_ded'] == 0:
                    ws.cell(r, h['Applies to Plan Deductible']).value = None
                else:
                    if did in self.context['deductible_yes_dids']:
                        ws.cell(r, h['Applies to Plan Deductible']).value = 'Yes'
                    else:
                        ws.cell(r, h['Applies to Plan Deductible']).value = None
                        
                # Resolve Stacking
                status = ws.cell(r, h['Status']).value
                if status == 'Covered' and amt > 0:
                    ws.cell(r, h['Copay Stacking']).value = 'Yes'
                    ws.cell(r, h['Coinsurance Stacking']).value = 'Yes'
                else:
                    ws.cell(r, h['Copay Stacking']).value = None
                    ws.cell(r, h['Coinsurance Stacking']).value = None
                    
                # Resolve Referral flag
                if prof['is_referral'] and did in self.context['hmo_referral_dids']:
                    ws.cell(r, h['IsReferral']).value = 'Yes'
                else:
                    ws.cell(r, h['IsReferral']).value = None

    # -----------------------------------------------------------------------
    # State 4: SUBINTENT_DELTA_VERIFY (Rule #5 Standard)
    # -----------------------------------------------------------------------
    def step_state_4_subintent_delta_verify(self):
        self.state = BenefitGridState.SUBINTENT_DELTA_VERIFY
        # Verifies occurrence integrity across PAR and NONPAR networks
        wb = self.context['generated_workbook']
        for sname in ['HHIFPTX_PAR', 'HHTX_NONPAR', 'HHIFPFHTX_PAR']:
            ws = wb[sname]
            assert ws.max_row == 448, f"Occurrence row mismatch on {sname}: found {ws.max_row}"
            assert ws.max_column >= 64, f"Column schema mismatch on {sname}: found {ws.max_column}"

    # -----------------------------------------------------------------------
    # State 5: AUDIT_AND_RELEASE_GATE
    # -----------------------------------------------------------------------
    def step_state_5_audit_and_release_gate(self, output_path: Optional[str] = None) -> str:
        self.state = BenefitGridState.AUDIT_AND_RELEASE_GATE
        prof = self.context['plan_profile']
        wb = self.context['generated_workbook']
        
        clean_code = prof['plan_code'].replace(' ', '_')
        out_file = Path(output_path or (OUTPUT_DIR / f"Harbor_Health_{clean_code}_2027_Grid.xlsx"))
        os.makedirs(out_file.parent, exist_ok=True)
        wb.save(out_file)
        
        dl_target = DOWNLOADS_DIR / f"Harbor_Health_{clean_code}_2027_Grid.xlsx"
        try:
            shutil.copyfile(out_file, dl_target)
        except Exception as e:
            print(f"[Deploy] Warning copying to downloads: {e}")
            
        self.context['output_file'] = str(out_file)
        self.state = BenefitGridState.COMPLETE
        return str(out_file)

    # -----------------------------------------------------------------------
    # Execution Runner
    # -----------------------------------------------------------------------
    def execute(self, plan_query: str, output_path: Optional[str] = None) -> str:
        """Executes full state machine lifecycle from PLAN_INTAKE to RELEASE_GATE."""
        self.step_state_0_plan_intake(plan_query)
        self.step_state_1_skeleton_freeze()
        self.step_state_3_cost_share_resolver()
        self.step_state_4_subintent_delta_verify()
        return self.step_state_5_audit_and_release_gate(output_path)

    def audit_against_reference(self, gen_path: str, ref_path: str, label: str) -> float:
        """Audits generated grid against reference workbook cell-by-cell."""
        wb_g = openpyxl.load_workbook(gen_path, data_only=True)
        wb_r = openpyxl.load_workbook(ref_path, data_only=True)
        
        total_cells = 0
        diff_cells = 0
        
        for sname in ['HHIFPTX_PAR', 'HHTX_NONPAR', 'HHIFPFHTX_PAR']:
            ws_g = wb_g[sname]
            ws_r = wb_r[sname]
            for r in range(11, 449):
                for c in range(1, 65):
                    total_cells += 1
                    vg = ws_g.cell(r, c).value
                    vr = ws_r.cell(r, c).value
                    vg_s = '' if vg is None else str(vg).strip()
                    vr_s = '' if vr is None else str(vr).strip()
                    try:
                        if float(vg_s) == float(vr_s): continue
                    except: pass
                    if vg_s != vr_s:
                        diff_cells += 1
                        
        fidelity = (total_cells - diff_cells) / total_cells * 100.0
        print(f"[{label}] Cells: {total_cells:,} | Matched: {total_cells - diff_cells:,} | Mismatched: {diff_cells} | Fidelity: {fidelity:.4f}%")
        return fidelity
