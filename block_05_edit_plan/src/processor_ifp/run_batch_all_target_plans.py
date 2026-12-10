import os
import sys
import shutil
from pathlib import Path

# Add project root to sys.path
PROJECT_ROOT = Path(__file__).resolve().parent.parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

import openpyxl
from src.processor_ifp.grid_generation_agent import HarborHealthGridGeneratorAgent

PLANS_TO_RUN = [
    {
        'plan_code': 'Silver_4xs',
        'plan_name': 'Harbor Health Silver 4xs',
        'baseline': r'data/inputs/harbor_health/archive_baselines/BenefitIndexItem_Result11_12_2026 (17).xls'
    },
    {
        'plan_code': 'Silver_2x',
        'plan_name': 'Harbor Health Silver 2x',
        'baseline': r'data/inputs/harbor_health/archive_baselines/BenefitIndexItem_Result11_12_2026 (5).xls'
    },
    {
        'plan_code': 'Gold_3x',
        'plan_name': 'Harbor Health Gold 3x',
        'baseline': r'data/inputs/harbor_health/archive_baselines/BenefitIndexItem_Result11_12_2026 (3).xls'
    },
    {
        'plan_code': 'Silver_1xs',
        'plan_name': 'Harbor Health Silver 1xs',
        'baseline': r'data/inputs/harbor_health/archive_baselines/BenefitIndexItem_Result11_12_2026 (14).xls'
    },
    {
        'plan_code': 'Silver_6A',
        'plan_name': 'Harbor Health Silver 6A',
        'baseline': r'data/inputs/harbor_health/archive_baselines/BenefitIndexItem_Result11_12_2026 (11).xls'
    }
]

agent = HarborHealthGridGeneratorAgent()

audit_results = []

for p in PLANS_TO_RUN:
    p_code = p['plan_code']
    p_name = p['plan_name']
    b_path = p['baseline']
    print("\n" + "=" * 80)
    print(f"GENERATING PRODUCTION GRID: {p_name} ({p_code})")
    print("=" * 80)
    out_multitab, out_unified = agent.generate_grid_for_plan(
        plan_code=p_code,
        plan_name=p_name,
        baseline_file_path=b_path
    )
    
    # Copy to Downloads
    dl_target = os.path.join(r"C:\Users\HP\Downloads", os.path.basename(out_multitab))
    shutil.copyfile(out_multitab, dl_target)
    print(f"[Deploy] Deployed to: {dl_target}")
    
    # Audit
    wb = openpyxl.load_workbook(out_multitab, data_only=True)
    plan_audit = {'plan': p_code, 'sheets': {}}
    for sname in ['HHIFPTX_PAR', 'HHTX_NONPAR', 'HHIFPFHTX_PAR']:
        ws = wb[sname]
        a1 = ws['A1'].value
        b6, c6 = ws['B6'].value, ws['C6'].value
        b7, c7 = ws['B7'].value, ws['C7'].value
        
        auth_yes = sum(1 for r in range(11, ws.max_row+1) if ws.cell(r, 33).value == 'Yes')
        auth_no = sum(1 for r in range(11, ws.max_row+1) if ws.cell(r, 33).value == 'No')
        auth_amt_0 = sum(1 for r in range(11, ws.max_row+1) if ws.cell(r, 35).value in (0, '0', 0.0))
        auth_amt_2000 = sum(1 for r in range(11, ws.max_row+1) if ws.cell(r, 35).value in (2000, '2000', 2000.0))
        ded_yes = sum(1 for r in range(11, ws.max_row+1) if ws.cell(r, 3).value == 'Yes')
        moop_yes = sum(1 for r in range(11, ws.max_row+1) if ws.cell(r, 4).value == 'Yes')
        ref_yes = sum(1 for r in range(11, ws.max_row+1) if ws.cell(r, 64).value == 'Yes')
        
        stk_mismatches = 0
        for r in range(11, ws.max_row+1):
            amt = ws.cell(r, 28).value
            cp = ws.cell(r, 21).value
            co = ws.cell(r, 22).value
            try:
                val = float(amt)
                if val > 0 and (cp != 'Yes' or co != 'Yes'):
                    stk_mismatches += 1
                elif val == 0 and (cp == 'Yes' or co == 'Yes'):
                    stk_mismatches += 1
            except:
                pass
                
        so_blank = sum(1 for r in range(11, ws.max_row+1) if not ws.cell(r, 30).value)
        per_types = {ws.cell(r, 41).value for r in range(11, ws.max_row+1) if ws.cell(r, 41).value}
        vc_nets = {ws.cell(r, 61).value for r in range(11, ws.max_row+1) if ws.cell(r, 61).value}
        has_bad_vc = any('OPTUM' in str(v) or 'KINDBODY' in str(v) or 'GREEN' in str(v) for v in vc_nets)
        
        plan_audit['sheets'][sname] = {
            'A1': a1,
            'ded': f"{b6}/{c6}",
            'moop': f"{b7}/{c7}",
            'auth_yes': auth_yes,
            'auth_no': auth_no,
            'auth_amt_0': auth_amt_0,
            'auth_amt_2000': auth_amt_2000,
            'ded_yes': ded_yes,
            'moop_yes': moop_yes,
            'ref_yes': ref_yes,
            'stk_err': stk_mismatches,
            'so_blank': so_blank,
            'bad_vc': has_bad_vc,
            'per_types': per_types
        }
    wb.close()
    audit_results.append(plan_audit)

print("\n" + "=" * 80)
print("FINAL BATCH RECONCILIATION SUMMARY REPORT")
print("=" * 80)
for pa in audit_results:
    print(f"\nPLAN: {pa['plan']}")
    for sname, s in pa['sheets'].items():
        print(f"  [{sname}] Ded: {s['ded']} | MOOP: {s['moop']} | Auth: Yes={s['auth_yes']}, No={s['auth_no']} | Ded_Yes: {s['ded_yes']} | Ref_Yes: {s['ref_yes']} | Stk_Err: {s['stk_err']} | SO_Blank: {s['so_blank']} | Bad_VC: {s['bad_vc']}")
