import sys
import openpyxl
import pandas as pd
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parent.parent.parent
sys.path.insert(0, str(PROJECT_ROOT))

from src.processor_ifp.grid_generation_agent import HarborHealthGridGeneratorAgent

TEST_DIDS = [
    'PCP_PHYS_SVCS_1',
    'SURGERY_OPH_1',
    'SURGERY_OPH_1_NO_PA',
    'EMERGENCY_ROOM_OPH',
    'INFERT_SPEC_VISIT_COM',
    'PT_OT_ST_NO_LIMITS'
]

TEST_PLANS = [
    {
        'plan_code': 'Gold 1AS',
        'plan_name': 'Harbor Health Gold 1AS',
        'baseline_file': str(PROJECT_ROOT / 'data/inputs/harbor_health/archive_baselines/BenefitIndexItem_Result11_12_2026 (11).xls'),
        'has_review': True
    },
    {
        'plan_code': 'Gold 1A',
        'plan_name': 'Harbor Health Gold 1A',
        'baseline_file': str(PROJECT_ROOT / 'data/inputs/harbor_health/archive_baselines/BenefitIndexItem_Result11_12_2026 (1).xls'),
        'has_review': True
    },
    {
        'plan_code': 'Silver 6x',
        'plan_name': 'Harbor Health Silver 6x',
        'baseline_file': str(PROJECT_ROOT / 'data/inputs/harbor_health/archive_baselines/BenefitIndexItem_Result11_12_2026 (9).xls'),
        'has_review': False
    }
]

agent = HarborHealthGridGeneratorAgent()

for p in TEST_PLANS:
    print(f"\n{'='*105}")
    print(f"PLAN: {p['plan_name']} ({p['plan_code']}) | Has Dedicated Review File: {p['has_review']}")
    print(f"{'='*105}")
    
    base_store, networks = agent.load_baseline_full(p['baseline_file'])
    plan_review = agent.get_plan_review(p['plan_code'], p['plan_name'])
    
    # Deductible info from Austin CT
    wb_sch = openpyxl.load_workbook(agent.market_schedule_path, data_only=True)
    ws_sch = wb_sch['Austin CT']
    plan_col = agent.plan_columns.get(p['plan_code']) or agent.plan_columns.get(p['plan_name'])
    ded_str = str(ws_sch.cell(13, plan_col).value or '') if plan_col else ''
    is_zero_ded = '$0' in ded_str or ded_str.strip() in ['0', '$0/0', '$0/$0', '']
    print(f"Austin CT Deductible (Row 13): '{ded_str}' | Is Zero Deductible Plan: {is_zero_ded}")
    
    print(f"{'DETERMINANT ID':28s} | {'BASE SHARE':12s} | {'BASE AMT':8s} | {'DED':5s} | {'MOOP':5s} | {'AUTH_REQ':8s} | {'AUTH_AMT':8s} | {'M_RESP':6s} | {'LIMIT':6s}")
    print("-" * 110)
    
    for did in TEST_DIDS:
        brow = agent.get_baseline_row(base_store, 'HHIFPTX_PAR', did, 1)
        r_entry = plan_review.get('HHIFPTX_PAR', {}).get(f"{did}_1", {}) if plan_review else {}
        
        # Deductible applicability
        ded_val = None
        if is_zero_ded:
            ded_val = None
        elif 'applies to plan deductible to yes' in str(r_entry.get('review_11_8', '')).lower():
            ded_val = 'Yes'
        elif 'applies to plan deductible stays blank' in str(r_entry.get('review_11_8', '')).lower() or 'no deductible' in str(r_entry.get('review_11_8', '')).lower():
            ded_val = None
        else:
            prop_key = 'IFP401-403 (162)' if '401' in p['plan_code'] or '1AS' in p['plan_code'] else None
            if prop_key and did in agent.proposed_deductibles.get(prop_key, set()):
                ded_val = 'Yes'
            else:
                b_ded = brow.get('Is Deductible')
                ded_val = 'Yes' if str(b_ded).strip().lower() in ['yes', 'true', '1'] else None
                
        # Auth & Auth Amount (STRICT plan baseline carry-forward)
        areq = r_entry.get('auth_required') or brow.get('AuthRequired')
        aamt = r_entry.get('auth_amount') if r_entry.get('auth_amount') is not None else brow.get('Auth Amount')
        
        if areq != 'Yes':
            aamt = None
        elif aamt is not None and str(aamt).strip() not in ['', 'None', 'nan']:
            try: aamt = int(float(str(aamt).replace('$', '').strip()))
            except: pass
            
        # Member Resp
        mresp = r_entry.get('member_responsible')
        if not mresp:
            b_mresp = str(brow.get('MemberResp') or '').strip().lower()
            if b_mresp in ['true', 'yes', '1']: mresp = 'Yes'
            elif b_mresp in ['false', 'no', '0']: mresp = 'No'
            else: mresp = None
            
        # Limit
        limit = None
        if '_NO_LIMITS' in did or 'no limit' in str(r_entry.get('review_11_8', '')).lower():
            limit = None
        else:
            limit = brow.get('PrimaryLimitValue')
            if limit is not None and str(limit).strip() not in ['', 'None', 'nan']:
                try:
                    f = float(str(limit).strip())
                    if f.is_integer(): limit = int(f)
                except: pass
                
        share_type = brow.get('ShareType')
        amt = brow.get('Amount')
        
        # Schedule of benefits text
        m_row = agent.service_mapping.get(did, {}).get('m_row', '')
        sched_val = None
        if m_row and "Row" in m_row:
            r_str = m_row.split('/')[0].split(',')[0].strip()
            sched_entry = agent.raw_schedule.get(r_str)
            if sched_entry:
                sched_val = sched_entry.get(p['plan_code'])
                
        print(f"{did:28s} | {str(share_type):12s} | {str(amt):8s} | {str(ded_val):5s} | {'Yes':5s} | {str(areq):8s} | {str(aamt):8s} | {str(mresp):6s} | {str(limit):6s}")
        if sched_val:
            print(f"   -> 2027 Schedule ({m_row}): {sched_val}")
        if r_entry.get('review_11_8') or r_entry.get('review_11_5'):
            print(f"   -> Client Review: {r_entry.get('review_11_8') or r_entry.get('review_11_5')}")
