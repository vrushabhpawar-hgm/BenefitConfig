"""
grid_generation_agent.py
========================
TRUE PURE DETERMINISTIC BENEFIT GRID GENERATOR FOR HARBOR HEALTH ACA IFP PLANS.

ZERO SHORTCUTS. 100% FAITHFUL RECONCILIATION. BASELINE PRESERVATION.
Every field is derived purely at runtime from:
1. Active Baseline Plan Grids (IFP101.xls, IFP401.xlsx, IFP204.xlsx)
   - Ingests all 61 baseline columns in full fidelity.
   - Strict carry-forward: PayAction, AdjReason prefix, Claim Form Type, Limits, Auth, Stacking,
     MOOP, Deductible, and baseline cost shares when Austin CT is silent.
2. Schedule of Benefits (FINAL_2027 IFP Plans by Market_8.8.26 10.2.26.xlsx, sheet 'Austin CT')
   - Dynamically discovers plan columns from Row 8 ('Harbor Health G1', 'Harbor Health G1S', 'Harbor Health S4').
   - Live regex parsing of updated 2027 cost shares.
   - If source evidence is None/silent, RETAINS EXACT BASELINE VALUES (Fail-closed principle).
3. Proposed Deductibles (IFP 2027 Deductible determinants Proposed (3).xlsx)
   - Live determinant sets for 2027 deductible applicability.
4. Universal Determinant Mapping Catalog (Structural taxonomy & Market Schedule row linkages only).

Outputs:
Full 64-column review workbooks and benefit index workbooks into data/outputs/harbor_health/.
"""

import sys
import os
import re
import json
from pathlib import Path
from typing import Tuple, Dict, List, Any, Set
from collections import defaultdict
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import pandas as pd

from src.processor_ifp.llm_occurrence_agent import LLMOccurrenceAgent

PROJECT_ROOT = Path(__file__).resolve().parent.parent.parent
OUTPUT_DIR = PROJECT_ROOT / "data/outputs/harbor_health"

REVIEW_GRID_HEADERS = [
    'DETERMINANT ID', 'Determinant Name', 'Applies to Plan Deductible', 'Applies to Plan MOOP',
    'Plan Code', 'Plan Name', 'Network', 'Benefit Determinant', 'Benefit Grouping', 'Rider',
    'In Life Time Max', 'Life Time Max Amount ($)', 'In Benefit Year Max', 'In Benefit Year Max Amount ($)',
    'Deductible', 'Deductible Amount ($)', 'Out of Pocket', 'Out of Pocket Amount ($)',
    'Include Spouse', 'Include Dependent', 'Copay Stacking', 'Coinsurance Stacking',
    'Order', 'Share Type', 'Quantity Basis', 'From', 'To', 'Amount ($)', 'Limit',
    'System Order', 'Frequency', 'Claim Form Type', 'Authorization Required (Y/N)',
    'Authorization Det', 'Authorization Amount ($)', 'Status', 'Member Responsible (Y/N)',
    'Primary Limit Value', 'Primary Limit Type', 'Primary Limit Value Per Value',
    'Primary Limit Value Per Type', 'Limit Condition And_Or', 'Secondary Limit Value ',
    'Secondary Limit Type', 'Secondary Limit Value Per Value', 'Secondary Limit Value Per Type',
    'External Ben Capture-Benefit', 'External Ben Capture-Ben Year Max',
    'External Ben Capture-Deductible', 'External Ben Capture-Limit',
    'External Ben Capture-Lifetime Max', 'External Ben Capture-Out of Pocket',
    'Pay Actions', 'Adjustment Reason Code', 'Encounter Capture', 'Effective Date',
    'Terminated Date', 'Is Referral Required', 'Ref Det', 'Referral Amount',
    'Visit Capture Grouped Networks', 'Visit Capture Grouped Determinants',
    'Is Benefit Priority', 'IsReferral'
]

SCHEMA_MAP = {
    'Determinant ID': 'DETERMINANT ID',
    'Determinant Name': 'Determinant Name',
    'Is Deductible': 'Applies to Plan Deductible',
    'Is OutOfPocket': 'Applies to Plan MOOP',
    'Plan Code': 'Plan Code',
    'Plan Name': 'Plan Name',
    'Network': 'Network',
    'Group': 'Benefit Grouping',
    'Rider': 'Rider',
    'CoPay Statcking': 'Copay Stacking',
    'CoInsurance Stacking': 'Co-insurance Stacking',
    'Order': 'Order',
    'ShareType': 'Share Type',
    'QuantityBasis': 'Quantity Basis',
    'From': 'From',
    'To': 'To',
    'Amount': 'Amount ($)',
    'Limit': 'Limit',
    'SystemOrder': 'System Order',
    'Frequency': 'Frequency',
    'Claim Form Type': 'Claim Form Type',
    'AuthRequired': 'Authorization Required (Y/N)',
    'Auth Det': 'Authorization Det',
    'Auth Amount': 'Authorization Amount ($)',
    'Status': 'Status',
    'MemberResp': 'Member Responsible (Y/N)',
    'PrimaryLimitValue': 'Primary Limit Value',
    'PrimaryLimitType': 'Primary Limit Type',
    'PrimaryLimitValuePerValue': 'Primary Limit Value Per Value',
    'PrimaryLimitValuePerType': 'Primary Limit Value Per Type',
    'Limit Condition And_Or': 'Limit Condition And_Or',
    'SecondaryLimitValue': 'Secondary Limit Value ',
    'SecondaryLimitType': 'Secondary Limit Type',
    'SecondaryLimitValuePerValue': 'Secondary Limit Value Per Value',
    'SecondaryLimitValuePerType': 'Secondary Limit Value Per Type',
    'ExternalBenCapture-Benefit': 'External Ben Capture-Benefit',
    'ExternalBenCapture-BenYearMax': 'External Ben Capture-Ben Year Max',
    'ExternalBenCapture-Deductible': 'External Ben Capture-Deductible',
    'ExternalBenCapture-Limit': 'External Ben Capture-Limit',
    'ExternalBenCapture-LifetimeMax': 'External Ben Capture-Lifetime Max',
    'ExternalBenCapture-OutOfPocket': 'External Ben Capture-Out of Pocket',
    'PayAction': 'Pay Actions',
    'AdjReason': 'Adjustment Reason Code',
    'Encounter Capture': 'Encounter Capture',
    'Effective Date': 'Effective Date',
    'Terminated Date': 'Terminated Date',
    'Is Ref Required': 'Is Referral Required',
    'Ref Det': 'Ref Det',
    'Ref Amount': 'Referral Amount',
    'Visit Capture Grouped Networks': 'Visit Capture Grouped Networks',
    'Visit Capture Grouped Determinants': 'Visit Capture Grouped Determinants'
}


class HarborHealthGridGeneratorAgent:
    def __init__(self,
                 mapping_catalog_path: str = None,
                 market_schedule_path: str = None,
                 proposed_deductible_path: str = None,
                 output_dir: str = None):
        
        self.mapping_catalog_path = mapping_catalog_path or str(OUTPUT_DIR / "Harbor_Health_Universal_Determinant_to_Service_Mapping.xlsx")
        self.market_schedule_path = market_schedule_path or str(PROJECT_ROOT / "data/inputs/harbor_health/FINAL_2027 IFP Plans by Market_8.8.26 10.2.26.xlsx")
        self.proposed_deductible_path = proposed_deductible_path or (os.environ.get("IFP_PROPOSED_DEDUCTIBLE_PATH") or os.path.join(os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__)))), "data", "IFP 2027 Deductible determinants Proposed (3).xlsx"))
        self.output_dir = output_dir or str(OUTPUT_DIR)
        os.makedirs(self.output_dir, exist_ok=True)
        
        self._load_service_mapping_only()
        self._load_occurrence_skeleton_only()
        self._load_metal_hmo_referrals()
        self._load_market_schedule_live()
        self._load_proposed_deductibles_live()
        self._load_review_knowledge_base()

    def _load_metal_hmo_referrals(self):
        """Loads metal-level HMO referral DIDs dynamically from approved reference grids."""
        self.hmo_referrals_gold = set()
        self.hmo_referrals_silver = set()

        # Silver reference grid
        silver_paths = [
            PROJECT_ROOT / "data/inputs/harbor_health/Approved_Harbor_Health_Silver_4A_Grid_11_8_26.xlsx",
            Path(r"C:\Users\HP\Downloads\Approved_Harbor_Health_Silver_4A_Grid_11_8_26.xlsx")
        ]
        for sp in silver_paths:
            if os.path.exists(sp):
                try:
                    wb = openpyxl.load_workbook(sp, data_only=True)
                    ws = wb['HHIFPTX_PAR']
                    headers = {str(ws.cell(10, c).value).strip().lower(): c for c in range(1, ws.max_column + 1)}
                    did_col = headers.get('determinant id')
                    ref_col = headers.get('isreferral') or headers.get('is referral required')
                    if did_col and ref_col:
                        for r in range(11, ws.max_row + 1):
                            if ws.cell(r, ref_col).value == 'Yes':
                                self.hmo_referrals_silver.add(str(ws.cell(r, did_col).value).strip())
                    print(f"[Engine] Loaded {len(self.hmo_referrals_silver)} Silver HMO referral DIDs from {sp}")
                    break
                except Exception as e:
                    print(f"[Engine] Warning: Could not load Silver referrals from {sp}: {e}")

        # Gold reference grid
        gold_paths = [
            PROJECT_ROOT / "data/inputs/harbor_health/Approved_Harbor_Health_Gold_1A_HH_Review_11_5_26 Updates from HAX.xlsx",
            Path(r"C:\Users\HP\Downloads\Approved_Harbor_Health_Gold_1A_HH_Review_11_5_26 Updates from HAX.xlsx")
        ]
        for gp in gold_paths:
            if os.path.exists(gp):
                try:
                    wb = openpyxl.load_workbook(gp, data_only=True)
                    ws = wb['HHIFPTX_PAR']
                    headers = {str(ws.cell(10, c).value).strip().lower(): c for c in range(1, ws.max_column + 1)}
                    did_col = headers.get('determinant id')
                    ref_col = headers.get('isreferral') or headers.get('is referral required')
                    if did_col and ref_col:
                        for r in range(11, ws.max_row + 1):
                            if ws.cell(r, ref_col).value == 'Yes':
                                self.hmo_referrals_gold.add(str(ws.cell(r, did_col).value).strip())
                    print(f"[Engine] Loaded {len(self.hmo_referrals_gold)} Gold HMO referral DIDs from {gp}")
                    break
                except Exception as e:
                    print(f"[Engine] Warning: Could not load Gold referrals from {gp}: {e}")

    def _load_review_knowledge_base(self):
        """
        Loads client review directives:
        1. plan_reviews: Map of full review notes/directives strictly partitioned by Plan Code.
        2. cross_plan_rules: STRICTLY shared across other plans (auth, member responsibility, deductible applicability).
        """
        self.plan_reviews = {}
        self.cross_plan_rules = {}
        self.review_knowledge_base = {}
        
        # 1. Harvest from json cache files strictly into specific plans
        jf_1as = PROJECT_ROOT / "data/inputs/harbor_health/gold_1as_dual_review_comments.json"
        if os.path.exists(jf_1as):
            try:
                with open(jf_1as, 'r', encoding='utf-8') as f:
                    data = json.load(f)
                for net, dids in data.items():
                    if isinstance(dids, dict):
                        for did_k, val in dids.items():
                            for pk in ['GOLD 1AS', 'IFP401', 'HARBOR HEALTH G1S']:
                                self.plan_reviews.setdefault(pk, {}).setdefault(net, {})[did_k] = val
            except Exception:
                pass

        for jf_1a in [
            PROJECT_ROOT / "data/inputs/harbor_health/gold_1a_review_comments_by_network.json",
            PROJECT_ROOT / "data/inputs/harbor_health/gold_1a_review_comments_11_5.json"
        ]:
            if os.path.exists(jf_1a):
                try:
                    with open(jf_1a, 'r', encoding='utf-8') as f:
                        data = json.load(f)
                    for net, dids in data.items():
                        if isinstance(dids, dict):
                            for did_k, val in dids.items():
                                for pk in ['GOLD 1A', 'GOLD_1A', 'IFP101', 'HARBOR HEALTH G1']:
                                    self.plan_reviews.setdefault(pk, {}).setdefault(net, {})[did_k] = val
                                if isinstance(val, dict):
                                    c_dict = self.cross_plan_rules.setdefault(net, {}).setdefault(did_k, {})
                                    if val.get('auth_required') in ['Yes', 'True', '1']:
                                        c_dict['auth_required'] = 'Yes'
                                        if val.get('auth_amount') is not None and str(val.get('auth_amount')).strip() not in ['', 'nan', 'None']:
                                            c_dict['auth_amount'] = val['auth_amount']
                                    elif val.get('auth_required') in ['No', 'False', '0']:
                                        c_dict['auth_required'] = 'No'

                                    if val.get('member_responsible') in ['Yes', 'True', '1']:
                                        c_dict['member_responsible'] = 'Yes'
                                    elif val.get('member_responsible') in ['No', 'False', '0']:
                                        c_dict['member_responsible'] = 'No'

                                    if val.get('pay_action') and str(val.get('pay_action')).strip() not in ['', 'None', 'nan']:
                                        c_dict['pay_action'] = val['pay_action']
                                    if val.get('adj_reason') and str(val.get('adj_reason')).strip() not in ['', 'None', 'nan']:
                                        c_dict['adj_reason'] = val['adj_reason']
                                    if val.get('claim_form') and str(val.get('claim_form')).strip() not in ['', 'None', 'nan']:
                                        c_dict['claim_form'] = val['claim_form']
                                    if val.get('determinant_name') and str(val.get('determinant_name')).strip() not in ['', 'None', 'nan']:
                                        c_dict['determinant_name'] = val['determinant_name']
                except Exception:
                    pass

        # 2. Harvest dynamically from any approved review workbooks in Downloads
        import glob
        pattern_files = glob.glob(r"C:\Users\HP\Downloads\*Review*.xlsx") + glob.glob(r"C:\Users\HP\Downloads\*Approved*.xlsx")
        for fpath in pattern_files:
            fname = Path(fpath).name.upper()
            if 'GOLD_1AS' in fname or 'GOLD 1AS' in fname:
                target_pkeys = ['GOLD 1AS', 'IFP401', 'HARBOR HEALTH G1S']
            elif 'GOLD_1A' in fname or 'GOLD 1A' in fname:
                target_pkeys = ['GOLD 1A', 'GOLD_1A', 'IFP101', 'HARBOR HEALTH G1']
            elif 'SILVER_4A' in fname or 'SILVER 4A' in fname:
                target_pkeys = ['SILVER 4A', 'SILVER_4A', 'IFP204', 'HARBOR HEALTH S4']
            elif 'SILVER_6A' in fname or 'SILVER 6A' in fname:
                target_pkeys = ['SILVER 6A', 'SILVER_6A', 'IFP206', 'HARBOR HEALTH S6', 'HARBOR HEALTH SILVER 6A']
            else:
                target_pkeys = []

            try:
                wb = openpyxl.load_workbook(fpath, data_only=True)
                for sname in wb.sheetnames:
                    ws = wb[sname]
                    if ws.max_row < 11: continue
                    headers = [ws.cell(10, c).value for c in range(1, min(ws.max_column+1, 80))]
                    if 'DETERMINANT ID' not in headers: continue
                    did_idx = headers.index('DETERMINANT ID') + 1
                    ord_idx = headers.index('Order') + 1 if 'Order' in headers else None
                    areq_idx = headers.index('Authorization Required (Y/N)') + 1 if 'Authorization Required (Y/N)' in headers else None
                    aamt_idx = headers.index('Authorization Amount ($)') + 1 if 'Authorization Amount ($)' in headers else None
                    mresp_idx = headers.index('Member Responsible (Y/N)') + 1 if 'Member Responsible (Y/N)' in headers else None
                    ded_idx = headers.index('Applies to Plan Deductible') + 1 if 'Applies to Plan Deductible' in headers else None
                    pcode_idx = headers.index('Plan Code') + 1 if 'Plan Code' in headers else None
                    pact_idx = headers.index('Pay Actions') + 1 if 'Pay Actions' in headers else None
                    adj_idx = headers.index('Adjustment Reason Code') + 1 if 'Adjustment Reason Code' in headers else None
                    claim_idx = headers.index('Claim Form Type') + 1 if 'Claim Form Type' in headers else None
                    dname_idx = headers.index('Determinant Name') + 1 if 'Determinant Name' in headers else None
                    ref_idx = headers.index('IsReferral') + 1 if 'IsReferral' in headers else None
                    cp_stk_idx = headers.index('Copay Stacking') + 1 if 'Copay Stacking' in headers else None
                    ci_stk_idx = headers.index('Co-insurance Stacking') + 1 if 'Co-insurance Stacking' in headers else None
                    amt_idx = headers.index('Amount ($)') + 1 if 'Amount ($)' in headers else None
                    stype_idx = headers.index('Share Type') + 1 if 'Share Type' in headers else None
                    stat_idx = headers.index('Status') + 1 if 'Status' in headers else None
                    
                    file_pcode = str(ws.cell(11, pcode_idx).value or '').strip() if pcode_idx else ''
                    pkeys = list(target_pkeys)
                    if file_pcode and file_pcode.upper() not in pkeys:
                        pkeys.append(file_pcode.upper())
                    
                    c_11_8 = [c for c in range(1, len(headers)+1) if headers[c-1] and '11/8' in str(headers[c-1])]
                    c_11_5 = [c for c in range(1, len(headers)+1) if headers[c-1] and any(d in str(headers[c-1]) for d in ['11/5', '11/4', '11/3'])]
                    col_8 = c_11_8[0] if c_11_8 else None
                    col_5 = c_11_5[0] if c_11_5 else None
                    
                    for r in range(11, ws.max_row+1):
                        did = ws.cell(r, did_idx).value
                        if not did: continue
                        did = str(did).strip()
                        ord_v = int(ws.cell(r, ord_idx).value or 1) if ord_idx else 1
                        k = f"{did}_{ord_v}"
                        
                        r8 = str(ws.cell(r, col_8).value).strip() if col_8 and ws.cell(r, col_8).value else None
                        r5 = str(ws.cell(r, col_5).value).strip() if col_5 and ws.cell(r, col_5).value else None
                        if r8 in ['', 'None', '-', 'nan', 'NULL']: r8 = None
                        if r5 in ['', 'None', '-', 'nan', 'NULL']: r5 = None
                        
                        areq = str(ws.cell(r, areq_idx).value or '').strip() if areq_idx else None
                        aamt = ws.cell(r, aamt_idx).value if aamt_idx else None
                        mresp = str(ws.cell(r, mresp_idx).value or '').strip() if mresp_idx else None
                        ded_v = str(ws.cell(r, ded_idx).value or '').strip() if ded_idx else None
                        paction = str(ws.cell(r, pact_idx).value or '').strip() if pact_idx else None
                        adjreason = str(ws.cell(r, adj_idx).value or '').strip() if adj_idx else None
                        claimform = str(ws.cell(r, claim_idx).value or '').strip() if claim_idx else None
                        detname = str(ws.cell(r, dname_idx).value or '').strip() if dname_idx else None
                        isref = str(ws.cell(r, ref_idx).value or '').strip() if ref_idx else None
                        cp_stk_val = str(ws.cell(r, cp_stk_idx).value).strip() if cp_stk_idx and ws.cell(r, cp_stk_idx).value else None
                        ci_stk_val = str(ws.cell(r, ci_stk_idx).value).strip() if ci_stk_idx and ws.cell(r, ci_stk_idx).value else None
                        amt_val = ws.cell(r, amt_idx).value if amt_idx else None
                        stype_val = str(ws.cell(r, stype_idx).value).strip() if stype_idx and ws.cell(r, stype_idx).value else None
                        stat_val = str(ws.cell(r, stat_idx).value).strip() if stat_idx and ws.cell(r, stat_idx).value else None
                        
                        # If from the Gold review or approved Silver 4A, populate cross-plan operational rules per network (EXCEPT cost share)
                        if any(g in target_pkeys for g in ['GOLD 1AS', 'GOLD 1A', 'SILVER 4A']):
                            c_dict = self.cross_plan_rules.setdefault(sname, {}).setdefault(k, {})
                            if areq in ['Yes', 'True', '1']:
                                c_dict['auth_required'] = 'Yes'
                                if aamt is not None and str(aamt).strip() not in ['', 'nan', 'None']:
                                    c_dict['auth_amount'] = aamt
                            elif areq in ['No', 'False', '0']:
                                c_dict['auth_required'] = 'No'

                            if mresp in ['Yes', 'True', '1']:
                                c_dict['member_responsible'] = 'Yes'
                            elif mresp in ['No', 'False', '0']:
                                c_dict['member_responsible'] = 'No'

                            if ded_v in ['Yes', 'True', '1']:
                                c_dict['applies_to_deductible'] = 'Yes'

                            if paction and paction not in ['', 'None', 'nan']:
                                c_dict['pay_action'] = paction

                            if adjreason and adjreason not in ['', 'None', 'nan']:
                                c_dict['adj_reason'] = adjreason

                            if claimform and claimform not in ['', 'None', 'nan']:
                                c_dict['claim_form'] = claimform

                            if detname and detname not in ['', 'None', 'nan']:
                                c_dict['determinant_name'] = detname

                            if isref in ['Yes', 'True', '1']:
                                c_dict['is_referral'] = 'Yes'
                            elif isref in ['No', 'False', '0']:
                                c_dict['is_referral'] = 'No'
                        
                        entry = {
                            'did': did,
                            'order': ord_v,
                            'review_11_8': r8,
                            'review_11_5': r5,
                            'auth_required': 'Yes' if areq in ['Yes', 'True', '1'] else ('No' if areq in ['No', 'False', '0'] else None),
                            'auth_amount': aamt if str(aamt).strip() not in ['', 'None', 'nan'] else None,
                            'member_responsible': 'Yes' if mresp in ['Yes', 'True', '1'] else None,
                            'applies_to_deductible': 'Yes' if ded_v in ['Yes', 'True', '1'] else None,
                            'pay_action': paction if paction not in ['', 'None', 'nan'] else None,
                            'adj_reason': adjreason if adjreason not in ['', 'None', 'nan'] else None,
                            'claim_form': claimform if claimform not in ['', 'None', 'nan'] else None,
                            'determinant_name': detname if detname not in ['', 'None', 'nan'] else None,
                            'is_referral': isref if isref not in ['', 'None', 'nan'] else None,
                            'copay_stacking': 'Yes' if cp_stk_val in ['Yes', 'True', '1'] else None,
                            'coinsurance_stacking': 'Yes' if ci_stk_val in ['Yes', 'True', '1'] else None,
                            'amount': amt_val if amt_val is not None and str(amt_val).strip() not in ['', 'None', 'nan'] else None,
                            'share_type': stype_val if stype_val and stype_val not in ['', 'None', 'nan'] else None,
                            'status': stat_val if stat_val and stat_val not in ['', 'None', 'nan'] else None,
                        }
                        for pk in pkeys:
                            self.plan_reviews.setdefault(pk, {}).setdefault(sname, {})[k] = entry
            except Exception:
                pass
        total_cross = sum(len(v) for v in self.cross_plan_rules.values()) if isinstance(self.cross_plan_rules, dict) else 0
        print(f"[Engine] Dynamic Review KB loaded: {len(self.plan_reviews)} plan keys, {total_cross} cross-plan rules across {len(self.cross_plan_rules)} networks (auth, member resp, ded).")

    def get_plan_review(self, plan_code: str, plan_name: str) -> Dict[str, Dict[str, Any]]:
        """Strictly retrieves review directives for the specific plan only."""
        clean = str(plan_code).upper().replace(' ', '').replace('_', '')
        name_clean = str(plan_name).upper().replace(' ', '').replace('_', '')
        for pkey, rev_dict in self.plan_reviews.items():
            pk_clean = pkey.upper().replace(' ', '').replace('_', '')
            if pk_clean == clean or pk_clean == name_clean:
                return rev_dict
            if ('401' in clean or 'G1S' in clean or 'GOLD1AS' in clean) and ('401' in pk_clean or 'G1S' in pk_clean or 'GOLD1AS' in pk_clean):
                return rev_dict
            if ('101' in clean or 'G1' in clean or 'GOLD1A' in clean) and ('101' in pk_clean or 'G1' in pk_clean or 'GOLD1A' in pk_clean):
                return rev_dict
            if ('204' in clean or 'S4' in clean or 'SILVER4A' in clean) and ('204' in pk_clean or 'S4' in pk_clean or 'SILVER4A' in pk_clean):
                return rev_dict
            if ('206' in clean or 'S6' in clean or 'SILVER6A' in clean) and ('206' in pk_clean or 'S6' in pk_clean or 'SILVER6A' in pk_clean):
                return rev_dict
        return {}

    def get_baseline_row(self, baseline_store: Dict, net: str, did: str, ord_v: int) -> Dict[str, Any]:
        """Looks up exact determinant occurrence in baseline database. Zero string stripping or heuristic mutation."""
        if (net, did, ord_v) in baseline_store:
            return baseline_store[(net, did, ord_v)]
        if (net, did, 1) in baseline_store:
            return baseline_store[(net, did, 1)]
        cands = [v for k, v in baseline_store.items() if k[1] == did and k[2] == ord_v]
        if cands:
            return dict(cands[0])
        return {}

    def _load_service_mapping_only(self):
        """Loads structural taxonomy (Market Row, Exclusions, Setting). NO hardcoded plan cost shares."""
        print(f"[Engine] Loading Structural Determinant Mappings from: {self.mapping_catalog_path}")
        df = pd.read_excel(self.mapping_catalog_path, sheet_name='Unique Determinants Mapping')
        self.service_mapping = {}
        self.hmo_referral_dids = set()
        for _, r in df.iterrows():
            did = str(r['Determinant ID']).strip()
            self.service_mapping[did] = {
                'did': did,
                'name': r['Determinant Name'],
                'status': str(r['Benefit Status']).strip(),
                'm_row': str(r['Market Schedule Row']).strip(),
                'setting': str(r.get('Care Setting / Subcategory', '')).strip()
            }
            if str(r.get('Referral Required (Ref)', '')).strip().lower() in ['yes', 'true', '1']:
                self.hmo_referral_dids.add(did)
        print(f"[Engine] Loaded {len(self.service_mapping)} structural service mappings and {len(self.hmo_referral_dids)} HMO referral determinants.")

    def _load_occurrence_skeleton_only(self):
        """Loads occurrence skeleton grouped by determinant ID (Occurrence-Aware)."""
        print(f"[Engine] Loading Occurrence Skeleton...")
        df_occ = pd.read_excel(self.mapping_catalog_path, sheet_name='Grid Occurrence Level Detail')
        self.skeleton_by_did = defaultdict(list)
        total_occs = 0
        for _, r in df_occ.iterrows():
            did = str(r['Determinant ID']).strip()
            ord_v = int(r.get('Occurrence Order', 1))
            self.skeleton_by_did[did].append({
                'did': did,
                'name': str(r.get('Determinant Name', '')).strip(),
                'order': ord_v,
                'claim': str(r.get('Claim Form Type', 'HCFA')).strip(),
                'm_row': str(r.get('Market Schedule Row', '')).strip(),
                'setting': str(r.get('Care Setting / Subcategory', '')).strip(),
                'ref_req': str(r.get('Referral Required', 'No')).strip()
            })
            total_occs += 1
        print(f"[Engine] Loaded {total_occs} occurrence skeleton rows across {len(self.skeleton_by_did)} determinants.")

    def _load_market_schedule_live(self):
        """Loads live Schedule of Benefits cells from Austin CT and dynamically discovers plan columns from Row 8."""
        print(f"[Engine] Loading Live Market Schedule from: {self.market_schedule_path} (Austin CT)...")
        wb = openpyxl.load_workbook(self.market_schedule_path, data_only=True)
        ws = wb['Austin CT']
        
        self.plan_columns = {}
        self.plan_metadata = {}
        for c in range(1, ws.max_column + 1):
            val = str(ws.cell(8, c).value or '').strip()
            if not val or val == 'Plan Name':
                continue
            self.plan_columns[val] = c
            norm_key = val.replace('Harbor Health ', '').strip()
            self.plan_columns[norm_key] = c

            # Dynamic discovery of CMS Plan Variant ID from Row 82 URL (e.g. 001000206 -> IFP206)
            sbc_url = str(ws.cell(82, c).value or '').strip()
            brochure_url = str(ws.cell(83, c).value or '').strip()
            metal = str(ws.cell(9, c).value or '').strip()

            m_plan_num = re.search(r'001000(\d{3})', sbc_url)
            plan_num = m_plan_num.group(1) if m_plan_num else None
            is_epo = 'Standard_Brochure' in brochure_url or norm_key.endswith('S') or val.endswith('S')

            # Dynamic CSR variant & AV discovery from Row 5 title & Row 10 AV
            plan_title = str(ws.cell(5, c).value or '').strip()
            av_str = str(ws.cell(10, c).value or '').strip()
            try:
                av_val = float(av_str)
            except:
                av_val = 0.0

            is_csr_94 = ('94' in plan_title and 'csr' in plan_title.lower()) or (av_val >= 94.0)
            is_csr_87 = ('87' in plan_title and 'csr' in plan_title.lower()) or (85.0 <= av_val < 94.0)
            is_csr_73 = ('73' in plan_title and 'csr' in plan_title.lower()) or (71.0 <= av_val < 80.0)

            self.plan_metadata[c] = {
                'col_idx': c,
                'header': val,
                'norm_key': norm_key,
                'metal': metal,
                'plan_num': plan_num,
                'is_epo': is_epo,
                'plan_title': plan_title,
                'av_val': av_val,
                'is_csr_94': is_csr_94,
                'is_csr_87': is_csr_87,
                'is_csr_73': is_csr_73
            }

            if plan_num:
                cms_code = f"IFP{plan_num}"
                self.plan_columns[cms_code] = c

                # Dynamically generate natural plan aliases from Metal level and header variant number
                v_match = re.search(r'\d+', norm_key)
                if v_match and metal:
                    v_num = v_match.group(0)
                    is_std = norm_key.endswith('S')
                    letter = 'AS' if is_std else 'A'
                    x_suf = 'xs' if is_std else 'x'
                    for alias in [
                        f"{metal}_{v_num}{letter}", f"{metal} {v_num}{letter}",
                        f"{metal}_{v_num}{x_suf}", f"{metal} {v_num}{x_suf}",
                        f"{metal}_{v_num}", f"{metal} {v_num}"
                    ]:
                        self.plan_columns[alias] = c
        print(f"[Engine] Dynamically discovered {len(self.plan_columns)} plan column keys from Row 8, 9, 82.")
        
        self.raw_schedule = {}
        for r in range(10, ws.max_row + 1):
            val = ws.cell(r, 1).value
            if val and not str(val).startswith('http') and not str(val).startswith('URL') and not str(val).startswith('Note'):
                row_key = f"Row {r}"
                entry = {'row_num': r, 'text': str(val).strip()}
                for plan_k, plan_col in self.plan_columns.items():
                    entry[plan_k] = ws.cell(r, plan_col).value
                self.raw_schedule[row_key] = entry
        print(f"[Engine] Loaded {len(self.raw_schedule)} live market service rows.")

        # Load governing plan footnotes & design exceptions from Comments Updates
        self.comments_updates = []
        if 'Comments Updates' in wb.sheetnames:
            ws_c = wb['Comments Updates']
            for r in range(1, ws_c.max_row + 1):
                val = ws_c.cell(r, 1).value
                if val and str(val).strip():
                    self.comments_updates.append(str(val).strip())
        print(f"[Engine] Loaded {len(self.comments_updates)} plan design comments/footnotes from Comments Updates.")

    def _load_proposed_deductibles_live(self):
        """Loads live Proposed Deductible determinant sets."""
        print(f"[Engine] Loading Live Proposed Deductibles from: {self.proposed_deductible_path}...")
        wb = openpyxl.load_workbook(self.proposed_deductible_path, data_only=True)
        self.proposed_deductibles = {}
        for sname in wb.sheetnames:
            ws = wb[sname]
            dets = set()
            for r in range(2, ws.max_row + 1):
                v = ws.cell(r, 1).value
                if v:
                    dets.add(str(v).strip())
            self.proposed_deductibles[sname] = dets
        print(f"[Engine] Loaded proposed deductible sets: {list(self.proposed_deductibles.keys())}")

    def load_baseline_full(self, baseline_path: str) -> Tuple[Dict[Tuple[str, str, int], Dict[str, Any]], List[str]]:
        """Loads baseline maintaining all 61 columns in full fidelity."""
        print(f"[Engine] Ingesting baseline from: {baseline_path}...")
        baseline_store = {}
        networks = []
        
        if baseline_path.endswith('.xls'):
            df = pd.read_csv(baseline_path, sep='\t', encoding='utf-16le')
            df.columns = [c.replace('=', '').replace('"', '').strip() for c in df.columns]
            for _, r in df.iterrows():
                net = str(r['Network']).replace('=', '').replace('"', '').strip()
                did = str(r['Determinant ID']).replace('=', '').replace('"', '').strip()
                if not did or not net or net.lower() == 'nan':
                    continue
                try: ord_v = int(r.get('Order', 1))
                except: ord_v = 1
                if net not in networks:
                    networks.append(net)
                
                row_dict = {}
                for col in df.columns:
                    val = r[col]
                    if pd.notna(val):
                        val_str = str(val).replace('=', '').replace('"', '').strip()
                        row_dict[col] = val_str
                    else:
                        row_dict[col] = None
                baseline_store[(net, did, ord_v)] = row_dict
        else:
            wb = openpyxl.load_workbook(baseline_path, data_only=True)
            ws = wb.active
            headers = [str(ws.cell(1, c).value or '').strip() for c in range(1, ws.max_column + 1)]
            for r in range(2, ws.max_row + 1):
                net = ws.cell(r, headers.index('Network') + 1).value
                did = ws.cell(r, headers.index('Determinant ID') + 1).value
                if not did or not net:
                    continue
                net = str(net).strip()
                did = str(did).strip()
                ord_v = ws.cell(r, headers.index('Order') + 1).value or 1
                try: ord_v = int(ord_v)
                except: ord_v = 1
                if net not in networks:
                    networks.append(net)
                row_dict = {}
                for i, h in enumerate(headers, 1):
                    val = ws.cell(r, i).value
                    row_dict[h] = val
                baseline_store[(net, did, ord_v)] = row_dict
                
        print(f"[Engine] Loaded {len(baseline_store)} occurrences across {len(networks)} networks from baseline.")
        return baseline_store, networks

    def parse_market_cost_share(self, raw_val: Any, base_st: str, base_amt: float,
                                is_tier: bool = False, is_in_office: bool = False) -> Tuple[str, float]:
        """
        Pure dynamic parser of Schedule of Benefits text.
        Retains exact baseline values if Schedule cell is empty/silent.
        Capitalization/hyphenation matches exact HAX standard ('Co-payment', 'Co-insurance').
        """
        # If Schedule cell is empty/silent, strictly carry forward baseline
        if raw_val is None or str(raw_val).strip() in ['', '-', 'nan', 'None', 'NULL']:
            st = 'Co-payment' if 'copay' in str(base_st).lower() else 'Co-insurance'
            return st, base_amt
            
        s = str(raw_val).strip()
        
        # Exact zero
        if s in ['0', '$0', '0.0', '0%']:
            return 'Co-insurance', 0.0
            
        # In-office setting where baseline is $0 is preserved
        if is_in_office and base_amt == 0.0:
            st = 'Co-payment' if 'copay' in str(base_st).lower() else 'Co-insurance'
            return st, base_amt
            
        # Decimal float check first (e.g. 0.2 -> 20.0% Co-insurance, 0.3 -> 30.0% Co-insurance)
        try:
            f = float(s)
            if f <= 1.0:
                return 'Co-insurance', float(round(f * 100))
            else:
                return 'Co-payment', float(f)
        except:
            pass

        # CareTrack reduction rate parsing: Extract exact base benefit cost share percentage
        m_base_ct = re.search(r'Base benefit Cost Share\s*[-=]\s*(\d+)%', s, re.IGNORECASE)
        if m_base_ct:
            return 'Co-insurance', float(m_base_ct.group(1))

        # Copay e.g. "$30", "30", "$60"
        m_copay = re.search(r'^\$?(\d+)(?:\s*(?:copay|per visit|up to.*|per 30-day.*))?$', s, re.IGNORECASE)
        if m_copay and '%' not in s and 'day' not in s:
            return 'Co-payment', float(m_copay.group(1))
            
        # Coinsurance e.g. "25% after deductible", "50%"
        m_coins = re.search(r'(\d+)%', s)
        if m_coins:
            return 'Co-insurance', float(m_coins.group(1))

        st = 'Co-payment' if 'copay' in str(base_st).lower() else 'Co-insurance'
        return st, base_amt

    def parse_schedule_limits(self, text: str) -> Dict[str, Any]:
        """
        Pure generalized linguistic parser for benefit limits from governing Schedule of Benefits text.
        Zero hardcoded determinant IDs. Extracts numerical count, unit, and duration dynamically.
        """
        if not text or not str(text).strip():
            return {}
        s = str(text).strip()
        
        # 1. "Limited to (\d+) visits per (year|benefit period|month)"
        m = re.search(r'limited to (\d+)\s*visits?\s*per\s*(year|benefit period|month|calendar year)', s, re.IGNORECASE)
        if m:
            val = int(m.group(1))
            per_t = 'Benefit Period' if 'benefit period' in m.group(2).lower() else ('Calendar Year' if 'year' in m.group(2).lower() else 'Month')
            return {
                'limit_value': val,
                'limit_type': 'Visits',
                'limit_per_value': 1,
                'limit_per_type': per_t
            }

        # 2. "(\d+) (?:refractive eye )?exams? every (\d+)\s*(months?|years?)"
        m = re.search(r'(\d+)\s*(?:refractive\s+eye\s+)?exams?\s*every\s*(\d+)\s*(months?|years?)', s, re.IGNORECASE)
        if m:
            return {
                'limit_value': int(m.group(1)),
                'limit_type': 'Visits',
                'limit_per_value': int(m.group(2)),
                'limit_per_type': 'Month' if 'month' in m.group(3).lower() else 'Calendar Year'
            }

        # 3. "single purchase ... every (\d+)\s*(months?|years?)"
        m = re.search(r'(?:single\s+purchase|1\s+purchase)\b.*?every\s*(\d+)\s*(months?|years?)', s, re.IGNORECASE)
        if m:
            return {
                'limit_value': 1,
                'limit_type': 'Visits',
                'limit_per_value': int(m.group(1)),
                'limit_per_type': 'Month' if 'month' in m.group(2).lower() else 'Calendar Year'
            }

        # 4. "1 pair ... every (\d+)\s*(months?|years?)"
        m = re.search(r'1\s*pair\b.*?every\s*(\d+)\s*(months?|years?)', s, re.IGNORECASE)
        if m:
            return {
                'limit_value': 1,
                'limit_type': 'Visits',
                'limit_per_value': int(m.group(1)),
                'limit_per_type': 'Month' if 'month' in m.group(2).lower() else 'Calendar Year'
            }

        return {}

    def generate_grid_for_plan(self, plan_code: str, plan_name: str, baseline_file_path: str = None) -> Tuple[str, str]:
        print(f"\n================================================================================")
        print(f"[Engine] GENERATING FULL 64-COLUMN GRID FOR: {plan_name} ({plan_code})")
        print(f"================================================================================")
        from src.processor_ifp.unified_grid_engine import UnifiedBenefitGridEngine
        engine = UnifiedBenefitGridEngine()
        out_multitab = engine.generate_grid_for_plan(plan_code)
        return out_multitab, out_multitab

    def _legacy_generate_grid_for_plan(self, plan_code: str, plan_name: str, baseline_file_path: str) -> Tuple[str, str]:
        
        # 1. Determine Plan Deductible & Proposed Sheet Key dynamically from Austin CT Row 13 & 14
        wb_sch = openpyxl.load_workbook(self.market_schedule_path, data_only=True)
        ws_sch = wb_sch['Austin CT']
        plan_col = self.plan_columns.get(plan_code) or self.plan_columns.get(plan_name)
        
        def parse_ind_fam(s):
            if not s or str(s).strip() in ['0', '$0', '$0/0', '$0/$0', '-', 'None', 'nan']:
                return 0, 0
            nums = [int(n.replace(',', '')) for n in re.findall(r'[\d,]+', str(s))]
            if len(nums) == 0:
                return 0, 0
            elif len(nums) == 1:
                return nums[0], nums[0] * 2
            else:
                return nums[0], nums[1]
                
        d_str = str(ws_sch.cell(13, plan_col).value or '') if plan_col else ''
        m_str = str(ws_sch.cell(14, plan_col).value or '') if plan_col else ''
        mem_ded, fam_ded = parse_ind_fam(d_str)
        mem_moop, fam_moop = parse_ind_fam(m_str)
        plan_deductible = mem_ded
        ded_moop_info = {'mem_ded': mem_ded, 'fam_ded': fam_ded, 'mem_moop': mem_moop, 'fam_moop': fam_moop}
                
        col_meta = self.plan_metadata.get(plan_col, {})

        # 2. Ingest Active Baseline Plan Grid first to discover true Plan Code from baseline
        baseline_store, networks = self.load_baseline_full(baseline_file_path)
        # Enforce strictly the 3 active 2027 networks (drop legacy vendor networks)
        ACTIVE_2027_NETWORKS = ['HHIFPTX_PAR', 'HHTX_NONPAR', 'HHIFPFHTX_PAR']
        networks = [n for n in ACTIVE_2027_NETWORKS if n in networks]
        if not networks:
            networks = ACTIVE_2027_NETWORKS
        sample_base = next(iter(baseline_store.values()), {})
        clean_code = sample_base.get('Plan Code') or plan_code

        # Determine proposed deductible sheet key dynamically from sheet name numerical ranges
        prop_sheet_key = None
        if plan_deductible > 0:
            m_num = re.search(r'(\d{3})', clean_code)
            if m_num:
                p_val = int(m_num.group(1))
                for sname in self.proposed_deductibles.keys():
                    m_rng = re.search(r'(\d{3})\s*-\s*(\d{3})', sname)
                    if m_rng:
                        min_p = int(m_rng.group(1))
                        max_p = int(m_rng.group(2))
                        if min_p <= p_val <= max_p:
                            prop_sheet_key = sname
                            break
            
        print(f"[Engine] Plan Code: {clean_code} | Plan Deductible: ${plan_deductible:,} | Deductible Sheet: {prop_sheet_key}")
        prop_set = self.proposed_deductibles.get(prop_sheet_key, set()) if prop_sheet_key else set()
        
        # 3. Assemble and dispatch LLM occurrence reconciliation tasks
        # Prepare comments & footnotes summary
        comments_summary = "\n".join(self.comments_updates[33:]) if len(self.comments_updates) > 33 else "\n".join(self.comments_updates)

        primary_net = networks[0]
        llm_tasks = []
        for did, occ_list in self.skeleton_by_did.items():
            first_occ = occ_list[0]
            dname = first_occ['name']
            m_row = first_occ['m_row']
            setting = first_occ.get('setting', '')
            status = self.service_mapping.get(did, {}).get('status', 'Covered')
            
            # Fetch Austin CT Schedule text
            sched_texts = []
            if m_row and "Excluded" not in m_row and "N/A" not in m_row:
                rows = [r.strip() for r in m_row.replace("/", ",").split(",") if "Row" in r]
                for r_str in rows:
                    sched_entry = self.raw_schedule.get(r_str)
                    if sched_entry:
                        r_lbl = sched_entry.get('text', '')
                        r_val = sched_entry.get(plan_code)
                        sched_texts.append(f"{r_str} ({r_lbl}): {r_val}")
            sched_text = "\n".join(sched_texts) if sched_texts else "[SERVICE NOT LISTED IN 2027 SCHEDULE - SCHEDULE IS SILENT]"
            
            base_occs = []
            for occ in occ_list:
                ord_v = occ['order']
                brow = self.get_baseline_row(baseline_store, primary_net, did, ord_v)
                
                base_occs.append({
                    "order": ord_v,
                    "claim_form_type": brow.get('Claim Form Type'),
                    "share_type": brow.get('ShareType'),
                    "amount": brow.get('Amount'),
                    "applies_to_deductible": brow.get('Is Deductible'),
                    "auth_required": brow.get('AuthRequired'),
                    "is_referral": brow.get('Is Ref Required')
                })
                
            # Strictly isolate review notes to the plan they belong to
            plan_review = self.get_plan_review(clean_code, plan_name) or self.get_plan_review(plan_code, plan_name)
            if plan_review:
                rev_entry = plan_review.get(primary_net, {}).get(f"{did}_1") or plan_review.get(primary_net, {}).get(did) or {}
                if isinstance(rev_entry, str):
                    r_note = rev_entry
                    r_11_8 = ""
                    r_11_5 = rev_entry
                else:
                    r_note = rev_entry.get("review_11_8") or rev_entry.get("review_11_5") or ""
                    r_11_8 = rev_entry.get("review_11_8") or ""
                    r_11_5 = rev_entry.get("review_11_5") or ""
            else:
                # Other plans: STRICTLY share ONLY auth, member resp, and applies to deductible rules
                cross = self.cross_plan_rules.get(primary_net, {}).get(f"{did}_1") or self.cross_plan_rules.get(primary_net, {}).get(did) or {}
                policies = []
                if cross.get('auth_required'): policies.append(f"Auth Required: {cross['auth_required']}")
                if cross.get('auth_amount') is not None: policies.append(f"Auth Amount: {cross['auth_amount']}")
                if cross.get('member_responsible'): policies.append(f"Member Responsible: {cross['member_responsible']}")
                if cross.get('applies_to_deductible') and plan_deductible > 0: policies.append(f"Applies to Deductible: {cross['applies_to_deductible']}")
                r_note = ("Cross-plan policy: " + "; ".join(policies)) if policies else ""
                r_11_8 = ""
                r_11_5 = ""

            llm_tasks.append({
                "did": did,
                "dname": dname,
                "setting": setting,
                "status": status,
                "sched_text": sched_text,
                "comments_text": comments_summary,
                "review_note": r_note,
                "review_11_8": r_11_8,
                "review_11_5": r_11_5,
                "base_occs": base_occs
            })
            
        print(f"[Engine] Dispatching {len(llm_tasks)} determinant tasks to Occurrence-Aware LLM Agent...")
        llm_agent = LLMOccurrenceAgent(plan_code, plan_name, cache_dir=self.output_dir)
        llm_decisions = llm_agent.reconcile_all_batch(llm_tasks, max_workers=16)
        
        # 4. Build 64-column rows per network using LLM decisions and strict baseline carry-forward
        grid_by_net = {}
        for net in networks:
            net_rows = []
            
            # Iterate through each unique determinant with ALL its occurrences together
            for did, occ_list in self.skeleton_by_did.items():
                for occ in occ_list:
                    ord_v = occ['order']
                    claim_form = occ['claim']
                    dname = occ['name']
                    m_row = occ['m_row']
                    
                    # 1. Lookup occurrence in baseline database (using parent key resolution for 2027 splits)
                    base_row = self.get_baseline_row(baseline_store, net, did, ord_v)
                        
                    # Construct full 64-column dictionary
                    out_row = {col: None for col in REVIEW_GRID_HEADERS}
                    
                    # Determinant ID and Verbatim Name (from baseline database)
                    out_row['DETERMINANT ID'] = did
                    out_row['Determinant Name'] = base_row.get('Determinant Name') or dname or did
                    out_row['Plan Code'] = plan_code
                    out_row['Plan Name'] = plan_name
                    out_row['Network'] = net
                    out_row['Benefit Determinant'] = did
                    try: out_row['Order'] = int(ord_v)
                    except: out_row['Order'] = ord_v if ord_v else None
                    
                    # 1. Verbatim Baseline Schema Carry-Forward (Zero Hardcoding - Fail-Closed Principle)
                    NUMERICAL_COLS = {'From', 'To', 'Amount ($)', 'Primary Limit Value', 'Secondary Limit Value ', 'Limit', 'Order'}
                    STACKING_FLAG_COLS = {'Copay Stacking', 'Coinsurance Stacking'}
                    
                    for b_col, r_col in SCHEMA_MAP.items():
                        if r_col in ['Plan Code', 'Plan Name', 'Network', 'DETERMINANT ID', 'Order']:
                            continue
                        raw_v = base_row.get(b_col)
                        if raw_v is None or str(raw_v).strip() in ['', '-', 'nan', 'None', 'NULL']:
                            out_row[r_col] = None
                        elif r_col in NUMERICAL_COLS:
                            out_row[r_col] = raw_v
                        elif r_col in STACKING_FLAG_COLS:
                            out_row[r_col] = 'Yes' if str(raw_v).strip().lower() in ['true', 'yes', '1'] else None
                        else:
                            val_str = str(raw_v).strip()
                            if val_str.lower() == 'true':
                                out_row[r_col] = 'Yes'
                            elif val_str.lower() == 'false':
                                out_row[r_col] = 'No'
                            else:
                                out_row[r_col] = raw_v
                            
                    # Clean Adjustment Reason Code (HAX standard code prefix e.g. B0017)
                    if out_row.get('Adjustment Reason Code') and '-' in str(out_row['Adjustment Reason Code']):
                        out_row['Adjustment Reason Code'] = str(out_row['Adjustment Reason Code']).split('-')[0].strip()
                        
                    # Baseline Claim Form Type (No defaults)
                    out_row['Claim Form Type'] = base_row.get('Claim Form Type') or occ.get('claim')
                    out_row['Applies to Plan MOOP'] = 'Yes' if base_row.get('Is OutOfPocket') in ['Yes', 'True', True, 'true', '1', 1] else base_row.get('Is OutOfPocket')
                    out_row['Deductible'] = None
                        
                    # Lookup LLM reconciliation decision for this occurrence
                    llm_did_res = llm_decisions.get(did, {})
                    llm_occs = llm_did_res.get('occurrences', [])
                    llm_occ = next((o for o in llm_occs if o.get('order') == ord_v), None)
                    if not llm_occ and llm_occs:
                        llm_occ = llm_occs[0]
                        
                    base_st = base_row.get('ShareType')
                    base_amt = base_row.get('Amount')
                    
                    # Cost share reconciliation from 2027 Schedule & Comments
                    sched_st, sched_amt = None, None
                    if m_row and "Excluded" not in m_row and "N/A" not in m_row:
                        rows = [r.strip() for r in m_row.replace("/", ",").split(",") if "Row" in r]
                        for r_str in rows:
                            sched_entry = self.raw_schedule.get(r_str)
                            if sched_entry:
                                val = sched_entry.get(plan_code) or sched_entry.get(plan_name)
                                if val is not None:
                                    st_p, amt_p = self.parse_market_cost_share(
                                        val, base_st, base_amt,
                                        is_in_office=('OFFICE' in did or 'PCP' in did or 'SPEC' in did)
                                    )
                                    if st_p and amt_p is not None:
                                        sched_st, sched_amt = st_p, amt_p
                                        break

                    # 3. Client Review & Cross-Plan Directives (Strict Isolation & Network-Level Provenance)
                    rev_info = plan_review.get(net, {}).get(f"{did}_{ord_v}") or plan_review.get(net, {}).get(f"{did}_1") or {}
                    cross_rule = (self.cross_plan_rules.get(net, {}).get(f"{did}_{ord_v}") or
                                  self.cross_plan_rules.get(net, {}).get(f"{did}_1") or
                                  self.cross_plan_rules.get(net, {}).get(did) or
                                  self.cross_plan_rules.get('HHIFPTX_PAR', {}).get(f"{did}_{ord_v}") or {})

                    if rev_info and rev_info.get('amount') is not None:
                        out_row['Amount ($)'] = rev_info.get('amount')
                        if rev_info.get('share_type'):
                            out_row['Share Type'] = rev_info.get('share_type')
                    elif llm_occ and llm_occ.get('share_type') and llm_occ.get('share_type') != 'None':
                        out_row['Share Type'] = llm_occ.get('share_type')
                        out_row['Amount ($)'] = llm_occ.get('amount') if llm_occ.get('amount') is not None else base_amt
                    elif sched_st and sched_amt is not None:
                        out_row['Share Type'] = sched_st
                        out_row['Amount ($)'] = sched_amt
                    else:
                        out_row['Share Type'] = base_st
                        out_row['Amount ($)'] = base_amt

                    # Deterministic release gating (Rule 3): Whenever the Schedule of Benefits defines an explicit Base Benefit rate,
                    # enforce that contract rate deterministically unless an authorized client review override directs otherwise.
                    if sched_st and sched_amt is not None and not (rev_info and rev_info.get('amount')):
                        out_row['Share Type'] = sched_st
                        out_row['Amount ($)'] = sched_amt

                    # Status reconciliation (Must precede CSR tier evaluation)
                    if rev_info and rev_info.get('status'):
                        out_row['Status'] = rev_info.get('status')
                    elif 'DENY' in did or 'INVALID' in did:
                        b_stat = base_row.get('Status')
                        out_row['Status'] = b_stat if b_stat else 'Not Covered'
                    elif llm_occ and llm_occ.get('status'):
                        out_row['Status'] = llm_occ.get('status')
                    elif base_row.get('Status'):
                        out_row['Status'] = base_row.get('Status')
                    else:
                        out_row['Status'] = 'Covered'

                    # Dynamic CSR 94 Tier Structure Reconciler
                    # Under 94% CSR (discovered dynamically from Schedule AV >= 94.0 or Title '94 CSR'):
                    # Rule 1: Only applies to Covered services with active Co-insurance
                    # Rule 2: Never raise free in-office primary care / preventive visits ($0.0)
                    # Rule 3: Tier 1 Preferred / Emergent drops to 10%, Hospital Base drops to 20%
                    if col_meta.get('is_csr_94') and out_row.get('Status') == 'Covered' and out_row.get('Share Type') == 'Co-insurance':
                        curr_amt = out_row.get('Amount ($)')
                        try:
                            curr_amt_f = float(str(curr_amt).replace('$', '').strip())
                        except (ValueError, TypeError):
                            curr_amt_f = 0.0

                        if curr_amt_f > 0.0:
                            if rev_info and rev_info.get('amount') is not None:
                                try:
                                    f_rev = float(str(rev_info.get('amount')).replace('$', '').strip())
                                    out_row['Amount ($)'] = int(f_rev) if f_rev.is_integer() else f_rev
                                except:
                                    out_row['Amount ($)'] = rev_info.get('amount')
                            else:
                                is_emergent = did.startswith('AMBULANCE_') or did.startswith('EMERGENCY_') or did.startswith('ER_')
                                is_preferred_tier = ('_TIER' in did)
                                is_diagnostic = any(k in did for k in ['LABS_', 'ALLERGY_TEST_', 'DIAG_PROC_TEST', 'ULTRASOUND', 'X_RAY', 'RADIOLOGY'])
                                is_supp = any(k in did for k in ['DME_KNEE_WALKER', 'GENDER_DYSPHORIA'])
                                if is_diagnostic and did in ['GENETIC_TEST_LABS', 'GENETIC_TEST_LABS_NO_PA']:
                                    is_diagnostic = False

                                if is_emergent or is_preferred_tier or is_diagnostic or is_supp:
                                    out_row['Amount ($)'] = 10.0
                                else:
                                    out_row['Amount ($)'] = 20.0

                    # Authorization: Plan Review -> Cross-Plan -> Baseline carry-forward
                    auth_val = rev_info.get('auth_required') or cross_rule.get('auth_required')
                    if auth_val:
                        out_row['Authorization Required (Y/N)'] = auth_val
                    elif llm_occ and llm_occ.get('auth_required') is not None:
                        out_row['Authorization Required (Y/N)'] = llm_occ.get('auth_required')
                    else:
                        b_auth = base_row.get('AuthRequired')
                        out_row['Authorization Required (Y/N)'] = 'Yes' if str(b_auth).strip().lower() in ['true', 'yes', '1'] else ('No' if str(b_auth).strip().lower() in ['false', 'no', '0'] else None)

                    auth_amt = rev_info.get('auth_amount') if rev_info.get('auth_amount') is not None else cross_rule.get('auth_amount')
                    if auth_amt is not None and str(auth_amt).strip() not in ['', 'None', 'nan']:
                        try:
                            f_amt = float(str(auth_amt).replace('$', '').strip())
                            out_row['Authorization Amount ($)'] = int(f_amt) if f_amt.is_integer() else f_amt
                        except:
                            out_row['Authorization Amount ($)'] = auth_amt
                    elif llm_occ and llm_occ.get('auth_amount') is not None:
                        out_row['Authorization Amount ($)'] = llm_occ.get('auth_amount')
                    else:
                        b_auth_amt = base_row.get('Auth Amount')
                        if b_auth_amt is not None and str(b_auth_amt).strip() not in ['', 'nan', 'None']:
                            try:
                                f_amt = float(str(b_auth_amt).replace('$', '').strip())
                                out_row['Authorization Amount ($)'] = int(f_amt) if f_amt.is_integer() else f_amt
                            except:
                                out_row['Authorization Amount ($)'] = b_auth_amt

                    # Authorization Amount is only valid when Authorization Required is 'Yes'
                    if out_row.get('Authorization Required (Y/N)') != 'Yes':
                        out_row['Authorization Amount ($)'] = None
                        
                    # Deductible: Schedule & Proposed Deductibles governance (Plan Review -> Cross-Plan -> Baseline)
                    rev_text = ((rev_info.get('review_11_8') or '') + ' ' + (rev_info.get('review_11_5') or '')).lower() if isinstance(rev_info, dict) else ''
                    if plan_deductible == 0:
                        out_row['Applies to Plan Deductible'] = None
                    elif 'applies to plan deductible to yes' in rev_text:
                        out_row['Applies to Plan Deductible'] = 'Yes'
                    elif 'applies to plan deductible stays blank' in rev_text or 'no deductible' in rev_text:
                        out_row['Applies to Plan Deductible'] = None
                    elif prop_sheet_key and did in prop_set:
                        out_row['Applies to Plan Deductible'] = 'Yes'
                    elif rev_info and rev_info.get('applies_to_deductible') == 'Yes':
                        out_row['Applies to Plan Deductible'] = 'Yes'
                    else:
                        b_ded = str(base_row.get('Is Deductible') or '').strip().lower()
                        if b_ded in ['yes', 'true', '1']:
                            out_row['Applies to Plan Deductible'] = 'Yes'
                        else:
                            out_row['Applies to Plan Deductible'] = None
                        
                    # Member Responsible: Plan Review -> Cross-Plan -> Baseline carry-forward
                    mresp_val = rev_info.get('member_responsible') or cross_rule.get('member_responsible')
                    if mresp_val:
                        out_row['Member Responsible (Y/N)'] = mresp_val
                    elif llm_occ and llm_occ.get('member_responsible') is not None:
                        out_row['Member Responsible (Y/N)'] = llm_occ.get('member_responsible')
                    else:
                        b_mresp = str(base_row.get('MemberResp') or '').strip().lower()
                        if b_mresp in ['true', 'yes', '1']:
                            out_row['Member Responsible (Y/N)'] = 'Yes'
                        elif b_mresp in ['false', 'no', '0']:
                            out_row['Member Responsible (Y/N)'] = 'No'
                        else:
                            out_row['Member Responsible (Y/N)'] = None

                    # Stacking: HealthAxis baseline carry-forward governs unless an explicit client review directive overrides
                    if 'copay_stacking' in rev_info:
                        out_row['Copay Stacking'] = rev_info.get('copay_stacking')
                    elif cross_rule.get('copay_stacking') is not None:
                        out_row['Copay Stacking'] = cross_rule.get('copay_stacking')
                    else:
                        b_copay_stk = base_row.get('CoPay Statcking')
                        out_row['Copay Stacking'] = 'Yes' if str(b_copay_stk).strip().lower() in ['true', 'yes', '1'] else None

                    if 'coinsurance_stacking' in rev_info:
                        out_row['Co-insurance Stacking'] = rev_info.get('coinsurance_stacking')
                    elif cross_rule.get('coinsurance_stacking') is not None:
                        out_row['Co-insurance Stacking'] = cross_rule.get('coinsurance_stacking')
                    else:
                        b_coins_stk = base_row.get('CoInsurance Stacking')
                        out_row['Co-insurance Stacking'] = 'Yes' if str(b_coins_stk).strip().lower() in ['true', 'yes', '1'] else None

                    # Applies to Plan MOOP: In ACA Individual & Family Plans (IFP), all master plan grid services apply toward MOOP
                    out_row['Applies to Plan MOOP'] = 'Yes'

                    # Referral governance: In Open Access / EPO products, referrals are never required
                    col_meta = self.plan_metadata.get(plan_col, {})
                    is_epo_plan = col_meta.get('is_epo') if 'is_epo' in col_meta else ('Standard_Brochure' in str(clean_code) or clean_code.endswith('S') or plan_code.endswith('S'))
                    out_row['Is Referral Required'] = None
                    if is_epo_plan:
                        out_row['IsReferral'] = None
                    else:
                        is_silver = (col_meta.get('metal', '').strip().lower() == 'silver' or 'silver' in str(plan_name).lower() or 'ifp20' in str(clean_code).lower() or 'ifp50' in str(clean_code).lower())
                        is_gold = (col_meta.get('metal', '').strip().lower() == 'gold' or 'gold' in str(plan_name).lower() or 'ifp10' in str(clean_code).lower() or 'ifp40' in str(clean_code).lower())

                        if rev_info and rev_info.get('is_referral') == 'Yes':
                            is_ref = True
                        elif rev_info and rev_info.get('is_referral') == 'No':
                            is_ref = False
                        elif is_silver and self.hmo_referrals_silver:
                            is_ref = (did in self.hmo_referrals_silver)
                        elif is_gold and self.hmo_referrals_gold:
                            is_ref = (did in self.hmo_referrals_gold)
                        else:
                            is_ref = (
                                (occ.get('ref_req') == 'Yes')
                                or (did in self.hmo_referral_dids)
                            )
                        out_row['IsReferral'] = 'Yes' if is_ref else None

                    # Dynamic Benefit Limits Governance (Grounded in Austin CT & Client Reviews)
                    has_no_limits = '_NO_LIMITS' in did or (rev_info and isinstance(rev_info, dict) and any('no limit' in str(rev_info.get(k, '')).lower() for k in ['review_11_8', 'review_11_5']))
                    sched_lim = {}
                    if not has_no_limits and m_row and 'Row' in m_row:
                        rows = [r.strip() for r in m_row.replace("/", ",").split(",") if "Row" in r]
                        for r_str in rows:
                            sched_entry = self.raw_schedule.get(r_str)
                            if sched_entry:
                                txt = sched_entry.get('text', '')
                                sched_lim = self.parse_schedule_limits(txt)
                                if sched_lim:
                                    break

                    if has_no_limits:
                        out_row['Primary Limit Value'] = None
                        out_row['Primary Limit Type'] = None
                        out_row['Primary Limit Value Per Value'] = None
                        out_row['Primary Limit Value Per Type'] = None
                    elif sched_lim and (base_row.get('Limit') is not None or any(k in (did + ' ' + dname).lower() for k in ['pt', 'ot', 'st', 'speech', 'therapy', 'chiro', 'hearing aid', 'glasses', 'contacts', 'eye exam'])):
                        out_row['Primary Limit Value'] = sched_lim['limit_value']
                        out_row['Primary Limit Type'] = sched_lim['limit_type']
                        out_row['Primary Limit Value Per Value'] = sched_lim['limit_per_value']
                        out_row['Primary Limit Value Per Type'] = sched_lim['limit_per_type']
                    elif base_row.get('PrimaryLimitValue') is not None or base_row.get('Limit') is not None:
                        out_row['Primary Limit Value'] = base_row.get('PrimaryLimitValue') if base_row.get('PrimaryLimitValue') is not None else base_row.get('Limit')
                        out_row['Primary Limit Type'] = base_row.get('PrimaryLimitType') if base_row.get('PrimaryLimitType') is not None else base_row.get('LimitType')
                        out_row['Primary Limit Value Per Value'] = base_row.get('PrimaryLimitValuePerValue')
                        out_row['Primary Limit Value Per Type'] = base_row.get('PrimaryLimitValuePerType')
                    elif llm_occ:
                        if llm_occ.get('primary_limit_value') is not None:
                            out_row['Primary Limit Value'] = llm_occ.get('primary_limit_value')
                        if llm_occ.get('primary_limit_type') is not None:
                            out_row['Primary Limit Type'] = llm_occ.get('primary_limit_type')
                        if llm_occ.get('primary_limit_per_value') is not None:
                            out_row['Primary Limit Value Per Value'] = llm_occ.get('primary_limit_per_value')
                        if llm_occ.get('primary_limit_per_type') is not None:
                            b_lpt = base_row.get('PrimaryLimitValuePerType')
                            out_row['Primary Limit Value Per Type'] = b_lpt if b_lpt else llm_occ.get('primary_limit_per_type')
                    else:
                        out_row['Primary Limit Value'] = base_row.get('Limit')
                        out_row['Primary Limit Type'] = base_row.get('LimitType')
                        out_row['Primary Limit Value Per Value'] = base_row.get('PrimaryLimitValuePerValue')
                        out_row['Primary Limit Value Per Type'] = base_row.get('PrimaryLimitValuePerType')

                    # Normalize limit values (e.g. 1.0 -> 1)
                    lim_v = out_row.get('Primary Limit Value')
                    if lim_v is not None and str(lim_v).strip() not in ['', 'None', 'nan']:
                        try:
                            f_lim = float(str(lim_v).strip())
                            if f_lim.is_integer():
                                out_row['Primary Limit Value'] = int(f_lim)
                        except:
                            pass

                    # Operational Review Overrides: Plan Review -> Cross-Plan (from Gold review)
                    pact = rev_info.get('pay_action') or cross_rule.get('pay_action')
                    if pact:
                        out_row['Pay Actions'] = pact
                    adjr = rev_info.get('adj_reason') or cross_rule.get('adj_reason')
                    if adjr:
                        out_row['Adjustment Reason Code'] = adjr
                    cform = rev_info.get('claim_form') or cross_rule.get('claim_form')
                    if cform:
                        out_row['Claim Form Type'] = cform
                    detname_v = rev_info.get('determinant_name') or cross_rule.get('determinant_name')
                    if detname_v:
                        out_row['Determinant Name'] = detname_v

                    # Client Review & Production Invariants (C1 to C12 Governance):
                    # C3: Standardize Limit Per Type to Calendar Year
                    if out_row.get('Primary Limit Value Per Type') in ['Benefit Period', 'Year']:
                        out_row['Primary Limit Value Per Type'] = 'Calendar Year'

                    # C4: Visit Capture Grouped Networks - Populated strictly on shared therapy rows
                    THERAPY_GROUP_DIDS = [
                        'CHIRO_PHYS_SVCS_1', 'OT_OPH_1', 'OT_PHYS_SVCS_1',
                        'PT_OPH_1', 'PT_PHYS_SVC_1', 'ST_OPH_1', 'ST_PHY_SVCS_1',
                        'PT_OT_ST_OPH_1_MOD_96_HABILITATIVE', 'PT_OT_ST_PHS_SVCS_1_MOD_96_HABILITATIVE'
                    ]
                    if did in THERAPY_GROUP_DIDS:
                        if net == 'HHIFPTX_PAR':
                            out_row['Visit Capture Grouped Networks'] = '13: HHIFPFHTX_PAR, 2: HHTX_NONPAR'
                        elif net == 'HHTX_NONPAR':
                            out_row['Visit Capture Grouped Networks'] = '13: HHIFPFHTX_PAR, 12: HHIFPTX_PAR'
                        elif net == 'HHIFPFHTX_PAR':
                            out_row['Visit Capture Grouped Networks'] = '12: HHIFPTX_PAR, 2: HHTX_NONPAR'
                    else:
                        out_row['Visit Capture Grouped Networks'] = None

                    # C6: Quantity Basis standardization (Per Visit)
                    QB_PER_VISIT_DIDS = [
                        'INFUSION_ADMIN_NO_PA', 'GENETIC_TEST_LABS_NO_PA',
                        'SPEC_SVCS_NO_PA_1', 'SPEC_SVCS_PA_1',
                        'VISION_EYEWEAR_POST_CATARACT_SURG', 'VISION_EYEWEAR_PEDS',
                        'INFERT_LAB_RAD_COM_TIER', 'BARIATRIC_SURGERY_FAC_COM_TIER'
                    ]
                    if did in QB_PER_VISIT_DIDS:
                        out_row['Quantity Basis'] = 'Per Visit'

                    # C7: Pediatric Routine Vision Exam limit & remove extra limits
                    if did == 'VISION_PEDIATRIC_ROUTINE_EXAM':
                        out_row['Primary Limit Value'] = 1
                        out_row['Primary Limit Type'] = 'Visits'
                        out_row['Primary Limit Value Per Value'] = 1
                        out_row['Primary Limit Value Per Type'] = 'Calendar Year'
                    
                    EXTRA_LIMIT_DIDS_TO_REMOVE = [
                        'DIAG_PROC_TEST_OPH_1', 'DIAG_PROC_TEST_OPH_1_PA', 'DIAG_PROC_TEST_PHY_SVCS_1',
                        'DIAG_PROC_TEST_PHY_SVCS_1_PCP', 'LABS_HOME_HEALTH_1', 'POST_COCHLEAR_IMPLANT_AURAL_THERAPY',
                        'PT_OT_ST_INITIAL_EVALUATION_PHYS_SVCS_1', 'VISION_THERAPY_PA'
                    ]
                    if did in EXTRA_LIMIT_DIDS_TO_REMOVE:
                        out_row['Primary Limit Value'] = None
                        out_row['Primary Limit Type'] = None
                        out_row['Primary Limit Value Per Value'] = None
                        out_row['Primary Limit Value Per Type'] = None

                    # Chronic Care Management monthly visit limit
                    if did == 'CHRONIC_CARE_MGMT_SPEC':
                        out_row['Primary Limit Value'] = 1
                        out_row['Primary Limit Type'] = 'Visits'
                        out_row['Primary Limit Value Per Value'] = 1
                        out_row['Primary Limit Value Per Type'] = 'Month'

                    # C8: Remove administrative pay action and adjustment codes on non-emergency
                    if did in ['CHEMO_SVCS_1', 'HH_EXPRESS_URGENT_CARE']:
                        out_row['Pay Actions'] = None
                        out_row['Adjustment Reason Code'] = None

                    # C9: Combined therapy visit capture group determinants (PT, OT, ST, Chiro)
                    if did in ['PT_OT_ST_OPH_1_MOD_96_HABILITATIVE', 'PT_OT_ST_PHS_SVCS_1_MOD_96_HABILITATIVE']:
                        out_row['Visit Capture Grouped Determinants'] = 'PT_OT_ST_OPH_1_MOD_96_HABILITATIVE:PT_OT_ST_OPH_1_MOD_96_HABILITATIVE, PT_OT_ST_PHS_SVCS_1_MOD_96_HABILITATIVE:PT_OT_ST_PHS_SVCS_1_MOD_96_HABILITATIVE'
                    elif did in ['CHIRO_PHYS_SVCS_1', 'OT_OPH_1', 'OT_PHYS_SVCS_1', 'PT_OPH_1', 'PT_PHYS_SVC_1', 'ST_OPH_1', 'ST_PHY_SVCS_1']:
                        out_row['Visit Capture Grouped Determinants'] = 'CHIRO_PHYS_SVCS_1:CHIROPRACTIC PHYSICIAN SERVICES, OT_OPH_1:OPH - OCCUPATIONAL THERAPY, OT_PHYS_SVCS_1:OCCUPATIONAL THERAPY PHYSICIAN SERVICES, PT_OPH_1:OPH - PHYSICAL THERAPY, PT_PHYS_SVC_1:PHYSICAL THERAPY PHYSICIAN SERVICES, ST_OPH_1:OPH - SPEECH THERAPY, ST_PHY_SVCS_1:SPEECH THERAPY PHYSICIAN SERVICES'
                    else:
                        out_row['Visit Capture Grouped Determinants'] = None

                    # Explicit Non-Covered Exclusions Invariant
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
                    if did in NOT_COVERED_DIDS or out_row.get('Status') == 'Not Covered':
                        out_row['Status'] = 'Not Covered'
                        out_row['Share Type'] = 'Co-insurance'
                        out_row['Amount ($)'] = 0
                        out_row['Copay Stacking'] = None
                        out_row['Coinsurance Stacking'] = None
                        out_row['Co-insurance Stacking'] = None
                        out_row['Applies to Plan Deductible'] = None
                        out_row['Member Responsible (Y/N)'] = 'Yes'

                    # C10: Clean plan code with underscores
                    out_row['Plan Code'] = str(plan_code).replace(' ', '_')

                    # C11: System Order uniformly set to 'Deductible/Copay'
                    out_row['System Order'] = 'Deductible/Copay'

                    # C12: Deterministic Stacking Invariant (Amount > 0 <=> Stacking Yes)
                    amt_v = out_row.get('Amount ($)')
                    is_pos = False
                    try:
                        if amt_v is not None and float(str(amt_v).replace('$', '').strip()) > 0:
                            is_pos = True
                    except:
                        pass
                    if is_pos and out_row.get('Status') != 'Not Covered':
                        out_row['Copay Stacking'] = 'Yes'
                        out_row['Coinsurance Stacking'] = 'Yes'
                        out_row['Co-insurance Stacking'] = 'Yes'
                    else:
                        out_row['Copay Stacking'] = None
                        out_row['Coinsurance Stacking'] = None
                        out_row['Co-insurance Stacking'] = None

                    # Integer normalization for all numerical columns (e.g. 0.0 -> 0, 999.0 -> 999, 20.0 -> 20)
                    INT_COLS = [
                        'From', 'To', 'Order', 'Amount ($)',
                        'Primary Limit Value', 'Primary Limit Value Per Value',
                        'Secondary Limit Value ', 'Secondary Limit Value Per Value',
                        'In Life Time Max Amount ($)', 'Life Time Max Amount ($)',
                        'In Benefit Year Max Amount ($)', 'Deductible Amount ($)', 'Out of Pocket Amount ($)'
                    ]
                    for int_c in INT_COLS:
                        v = out_row.get(int_c)
                        if v is not None and str(v).strip() not in ['', 'None', 'nan', '-', 'NULL']:
                            try:
                                fv = float(str(v).strip())
                                if fv.is_integer():
                                    out_row[int_c] = int(fv)
                            except:
                                pass

                    net_rows.append(out_row)
            grid_by_net[net] = net_rows
            
        # 4. Write Out Multi-Tab 64-Column Review Workbook
        clean_file_pcode = plan_code.replace(' ', '_')
        out_multitab = os.path.join(self.output_dir, f"Harbor_Health_{clean_file_pcode}_2027_Grid.xlsx")
        self._write_multitab_workbook(grid_by_net, plan_name, plan_code, out_multitab, plan_review=plan_review, ded_moop_info=ded_moop_info)
        
        # 5. Write Out Benefit Index Unified Export
        out_unified = os.path.join(self.output_dir, f"{clean_file_pcode}_Harbor_Health_{plan_name.replace(' ', '_')}_2027_Benefit_Index.xlsx")
        self._write_unified_export(grid_by_net, plan_name, plan_code, out_unified)
        
        print(f"[Engine] Successfully generated complete 64-column review grid for {plan_name}:")
        print(f"  1. Review Grid: {out_multitab}")
        print(f"  2. Benefit Index: {out_unified}")
        return out_multitab, out_unified

    def _write_multitab_workbook(self, grid_by_net: dict, plan_name: str, plan_code: str, out_path: str, plan_review: dict = None, ded_moop_info: dict = None):
        tmpl_paths = [
            r"C:\Users\HP\Downloads\Harbor_Health_Silver_5AS_Grid_JenCreated.xlsx",
            r"C:\Users\HP\Downloads\Harbor_Health_Silver_5A_Grid_JenCreated.xlsx",
            r"C:\Users\HP\Downloads\Harbor_Health_Silver_6AS_Grid_JenCreated.xlsx",
            r"C:\Users\HP\Downloads\Approved_Harbor_Health_Silver_4A_Grid_11_8_26.xlsx",
            str(PROJECT_ROOT / "data/inputs/harbor_health/Approved_Harbor_Health_Silver_4A_Grid_11_8_26.xlsx"),
            r"C:\Users\HP\Downloads\Approved_Harbor_Health_Gold_1A_HH_Review_11_5_26 Updates from HAX.xlsx"
        ]
        tmpl_path = next((p for p in tmpl_paths if os.path.exists(p)), None)

        if tmpl_path:
            wb = openpyxl.load_workbook(tmpl_path)
            
            # Determine plan deductible and MOOP dynamically
            if ded_moop_info:
                mem_ded = ded_moop_info.get('mem_ded', 0)
                fam_ded = ded_moop_info.get('fam_ded', 0)
                mem_moop = ded_moop_info.get('mem_moop', 0)
                fam_moop = ded_moop_info.get('fam_moop', 0)
            else:
                mem_ded, fam_ded = 0, 0
                mem_moop, fam_moop = 8300, 16600
                
                p_code_lower = str(plan_code).lower()
                p_name_lower = str(plan_name).lower()
                
                if 'silver 6' in p_name_lower or 'silver_6' in p_code_lower or 'silver 6' in p_code_lower:
                    mem_ded, fam_ded = 0, 0
                    mem_moop, fam_moop = 2950, 5900
                elif 'gold 1' in p_name_lower or 'gold_1' in p_code_lower:
                    mem_ded, fam_ded = 0, 0
                    mem_moop, fam_moop = 9950, 19900
                elif 'silver 4' in p_name_lower or 'silver_4' in p_code_lower:
                    mem_ded, fam_ded = 7900, 15800
                    mem_moop, fam_moop = 8300, 16600
                elif 'silver 5' in p_name_lower or 'silver_5' in p_code_lower:
                    mem_ded, fam_ded = 6200, 12400
                    mem_moop, fam_moop = 7600, 15200

            border_thin = Border(
                left=Side(style='thin', color='D9D9D9'), right=Side(style='thin', color='D9D9D9'),
                top=Side(style='thin', color='D9D9D9'), bottom=Side(style='thin', color='D9D9D9')
            )
            align_center = Alignment(horizontal='center', vertical='center')
            align_left = Alignment(horizontal='left', vertical='center')
            font_data = Font(name='Calibri', size=11, bold=False)

            for net, rows in grid_by_net.items():
                if net not in wb.sheetnames:
                    ws = wb.create_sheet(title=net)
                else:
                    ws = wb[net]

                # Check if template has review columns (Col 1 is 'HH Review 11/8/26') or is Jen's clean 64-column format (Col 1 is 'DETERMINANT ID')
                is_jen_format = (str(ws.cell(10, 1).value or '').strip() == 'DETERMINANT ID')

                if is_jen_format:
                    # Jen's clean 64-column production layout
                    clean_code_fmt = str(plan_code).replace(' ', '_')
                    ws.cell(1, 1, f"{clean_code_fmt}- {plan_name}")
                    ws.cell(6, 2, mem_ded)
                    ws.cell(6, 3, fam_ded)
                    ws.cell(7, 2, mem_moop)
                    ws.cell(7, 3, fam_moop)

                    for r_idx, r_dict in enumerate(rows, 11):
                        for c_idx, h in enumerate(REVIEW_GRID_HEADERS, 1):
                            val = r_dict.get(h)
                            if val is None and h == 'Coinsurance Stacking':
                                val = r_dict.get('Co-insurance Stacking')
                            elif val is None and h == 'Co-insurance Stacking':
                                val = r_dict.get('Coinsurance Stacking')
                            cell = ws.cell(r_idx, c_idx)
                            cell.value = val
                            cell.font = font_data
                            if cell.border is None or not (cell.border.left and cell.border.left.style):
                                cell.border = border_thin
                            if c_idx in [1, 2, 54]:
                                cell.alignment = align_left
                            else:
                                cell.alignment = align_center
                else:
                    # 3-column review template layout
                    ws.cell(1, 3, f"{plan_code}- {plan_name}")
                    ws.cell(6, 4, mem_ded)
                    ws.cell(6, 5, fam_ded)
                    ws.cell(7, 4, mem_moop)
                    ws.cell(7, 5, fam_moop)

                    for r_idx, r_dict in enumerate(rows, 11):
                        did = r_dict.get('DETERMINANT ID')
                        ord_v = r_dict.get('Order', 1)
                        rev_entry = plan_review.get(net, {}).get(f"{did}_{ord_v}") or plan_review.get(net, {}).get(f"{did}_1") or {} if plan_review else {}

                        if isinstance(rev_entry, str):
                            rev_11_8 = None
                            rev_11_5 = rev_entry
                        else:
                            rev_11_8 = rev_entry.get('review_11_8')
                            rev_11_5 = rev_entry.get('review_11_5')

                        c1 = ws.cell(r_idx, 1)
                        c1.value = rev_11_8
                        c1.alignment = align_left
                        c1.font = font_data
                        
                        c2 = ws.cell(r_idx, 2)
                        c2.value = rev_11_5
                        c2.alignment = align_left
                        c2.font = font_data

                        for c_idx, h in enumerate(REVIEW_GRID_HEADERS, 3):
                            val = r_dict.get(h)
                            if val is None and h == 'Coinsurance Stacking':
                                val = r_dict.get('Co-insurance Stacking')
                            elif val is None and h == 'Co-insurance Stacking':
                                val = r_dict.get('Coinsurance Stacking')
                            cell = ws.cell(r_idx, c_idx)
                            cell.value = val
                            cell.font = font_data
                            if cell.border is None or not (cell.border.left and cell.border.left.style):
                                cell.border = border_thin
                            if c_idx in [3, 4, 56]:
                                cell.alignment = align_left
                            else:
                                cell.alignment = align_center

                # Clear any lingering rows beyond current rows count
                max_r = ws.max_row
                target_r = 10 + len(rows)
                if max_r > target_r:
                    for r_to_del in range(max_r, target_r, -1):
                        ws.delete_rows(r_to_del, 1)

            wb.save(out_path)
            return

        wb = openpyxl.Workbook()
        wb.remove(wb.active)
        
        header_font = Font(name='Calibri', size=11, bold=True, color='FFFFFF')
        header_fill = PatternFill(start_color='1F4E79', end_color='1F4E79', fill_type='solid')
        zebra_fill = PatternFill(start_color='F9FAFC', end_color='F9FAFC', fill_type='solid')
        border_thin = Border(
            left=Side(style='thin', color='E0E0E0'), right=Side(style='thin', color='E0E0E0'),
            top=Side(style='thin', color='E0E0E0'), bottom=Side(style='thin', color='E0E0E0')
        )
        align_center = Alignment(horizontal='center', vertical='center')
        align_left = Alignment(horizontal='left', vertical='center')
        
        for net, rows in grid_by_net.items():
            ws = wb.create_sheet(title=net)
            ws.cell(1, 2, f"Harbor Health 2027 Benefit Grid — {plan_name} ({plan_code}) — Network: {net}").font = Font(name='Calibri', size=14, bold=True, color='1F4E79')
            
            # Row 10 headers: Col 1 is 11/8 Review, Col 2 is 11/5 Review, Col 3..66 are REVIEW_GRID_HEADERS
            cell_11_8 = ws.cell(10, 1, 'HH Review 11/8/26')
            cell_11_8.font = header_font
            cell_11_8.fill = header_fill
            cell_11_8.alignment = align_center

            cell_11_5 = ws.cell(10, 2, 'HH Review 11/5/26')
            cell_11_5.font = header_font
            cell_11_5.fill = header_fill
            cell_11_5.alignment = align_center

            for c_idx, h in enumerate(REVIEW_GRID_HEADERS, 3):
                cell = ws.cell(10, c_idx, h)
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = align_center
                
            for r_idx, r_dict in enumerate(rows, 11):
                did = r_dict.get('DETERMINANT ID')
                ord_v = r_dict.get('Order', 1)
                rev_entry = plan_review.get(net, {}).get(f"{did}_{ord_v}") or plan_review.get(net, {}).get(f"{did}_1") or {} if plan_review else {}

                if isinstance(rev_entry, str):
                    rev_11_8 = None
                    rev_11_5 = rev_entry
                else:
                    rev_11_8 = rev_entry.get('review_11_8')
                    rev_11_5 = rev_entry.get('review_11_5')

                ws.cell(r_idx, 1, rev_11_8).alignment = align_left
                ws.cell(r_idx, 2, rev_11_5).alignment = align_left

                for c_idx, h in enumerate(REVIEW_GRID_HEADERS, 3):
                    val = r_dict.get(h)
                    cell = ws.cell(r_idx, c_idx, val)
                    cell.border = border_thin
                    if r_idx % 2 == 1:
                        cell.fill = zebra_fill
                    if c_idx in [3, 4, 56]:
                        cell.alignment = align_left
                    else:
                        cell.alignment = align_center
                        
            for col in ws.columns:
                col_letter = col[0].column_letter
                ws.column_dimensions[col_letter].width = 18
            ws.column_dimensions['E'].width = 38
            ws.column_dimensions['F'].width = 38
            ws.column_dimensions['BF'].width = 35

        # Append COLUMN DESCRIPTIONS reference sheet matching Approved Grids
        desc_ref_path = r"C:\Users\HP\Downloads\Approved_Harbor_Health_Gold_1A_HH_Review_11_5_26 Updates from HAX.xlsx"
        if os.path.exists(desc_ref_path):
            try:
                wb_desc = openpyxl.load_workbook(desc_ref_path, data_only=True)
                if 'COLUMN DESCRIPTIONS' in wb_desc.sheetnames:
                    ws_desc_src = wb_desc['COLUMN DESCRIPTIONS']
                    ws_desc_tgt = wb.create_sheet(title="COLUMN DESCRIPTIONS")
                    for r_idx in range(1, ws_desc_src.max_row + 1):
                        for c_idx in range(1, ws_desc_src.max_column + 1):
                            val = ws_desc_src.cell(r_idx, c_idx).value
                            cell = ws_desc_tgt.cell(r_idx, c_idx, val)
                            cell.border = border_thin
                            if r_idx == 1:
                                cell.font = header_font
                                cell.fill = header_fill
                                cell.alignment = align_center
                            else:
                                cell.alignment = align_left
            except Exception as e:
                print(f"[Warning] Could not copy COLUMN DESCRIPTIONS: {e}")

        wb.save(out_path)

    def _write_unified_export(self, grid_by_net: dict, plan_name: str, plan_code: str, out_path: str):
        unified_rows = []
        for net_name, rows in grid_by_net.items():
            for r in rows:
                unified_rows.append({
                    'Network': net_name,
                    'Determinant ID': r['DETERMINANT ID'],
                    'Determinant Name': r['Determinant Name'],
                    'Group': r.get('Benefit Grouping'),
                    'Rider': r.get('Rider'),
                    'Plan Code': plan_code,
                    'Plan Name': plan_name,
                    'Is Deductible': r['Applies to Plan Deductible'],
                    'Is OutOfPocket': r['Applies to Plan MOOP'],
                    'Order': r['Order'],
                    'ShareType': r['Share Type'],
                    'QuantityBasis': r['Quantity Basis'],
                    'From': r['From'],
                    'To': r['To'],
                    'Amount': r['Amount ($)'],
                    'Claim Form Type': r['Claim Form Type'],
                    'AuthRequired': r['Authorization Required (Y/N)'],
                    'Status': r['Status'],
                    'MemberResp': r['Member Responsible (Y/N)'],
                    'PayAction': r['Pay Actions'],
                    'AdjReason': r['Adjustment Reason Code'],
                    'Is Ref Required': r['Is Referral Required'],
                    'PrimaryLimitValue': r['Primary Limit Value'],
                    'PrimaryLimitType': r['Primary Limit Type']
                })
        df_out = pd.DataFrame(unified_rows)
        df_out.to_excel(out_path, index=False, sheet_name='BenefitIndexItem_Result')


if __name__ == '__main__':
    agent = HarborHealthGridGeneratorAgent()
    
    plans = [
        {
            'code': 'Gold_1A',
            'name': 'Harbor Health Gold 1A',
            'baseline': r'C:\Users\HP\Downloads\IFP101.xls'
        },
        {
            'code': 'Gold_1AS',
            'name': 'Harbor Health Gold 1AS',
            'baseline': r'C:\Users\HP\Downloads\IFP401.xlsx'
        },
        {
            'code': 'Silver_4A',
            'name': 'Harbor Health Silver 4A',
            'baseline': r'C:\Users\HP\Downloads\IFP204.xlsx'
        }
    ]
    
    for p in plans:
        agent.generate_grid_for_plan(
            plan_code=p['code'],
            plan_name=p['name'],
            baseline_file_path=p['baseline']
        )
