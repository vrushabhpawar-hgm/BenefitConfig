import sys
import os
import time
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parent.parent.parent
sys.path.insert(0, str(PROJECT_ROOT))
sys.path.insert(0, str(PROJECT_ROOT / "src"))

from src.processor_ifp.grid_generation_agent import HarborHealthGridGeneratorAgent
from src.processor_ifp.audit_diff_reporter import (
    generate_difference_audit_workbook,
    generate_baseline_review_workbook
)

SEVEN_PLANS = [
    {
        'plan_code': 'Gold 1AS',
        'plan_name': 'Harbor Health Gold 1AS',
        'display_name': 'Gold 1AS (Harbor Health G1S)',
        'baseline_file': str(PROJECT_ROOT / 'data/inputs/harbor_health/archive_baselines/BenefitIndexItem_Result11_12_2026 (11).xls'),
        'approved_ref': r'C:\Users\HP\Downloads\Approved_Harbor_Health_Gold_1AS_Grid_HH_Review_11_8_26_Corrections needed.xlsx'
    },
    {
        'plan_code': 'Gold_1A',
        'plan_name': 'Harbor Health Gold 1A',
        'display_name': 'Gold 1A (Harbor Health G1)',
        'baseline_file': str(PROJECT_ROOT / 'data/inputs/harbor_health/archive_baselines/BenefitIndexItem_Result11_12_2026 (1).xls'),
        'approved_ref': r'C:\Users\HP\Downloads\Approved_Harbor_Health_Gold_1A_HH_Review_11_5_26 Updates from HAX.xlsx'
    },
    {
        'plan_code': 'Silver_4A',
        'plan_name': 'Harbor Health Silver 4A',
        'display_name': 'Silver 4A (Harbor Health S4)',
        'baseline_file': str(PROJECT_ROOT / 'data/inputs/harbor_health/archive_baselines/BenefitIndexItem_Result11_12_2026 (7).xls'),
        'approved_ref': r'C:\Users\HP\Downloads\Approved_Harbor_Health_Silver_4A_Grid_11_8_26.xlsx'
    },
    {
        'plan_code': 'Silver 6x',
        'plan_name': 'Harbor Health Silver 6x',
        'display_name': 'Silver 6x (Harbor Health S6)',
        'baseline_file': str(PROJECT_ROOT / 'data/inputs/harbor_health/archive_baselines/BenefitIndexItem_Result11_12_2026 (9).xls'),
        'approved_ref': None
    },
    {
        'plan_code': 'Silver 6xs',
        'plan_name': 'Harbor Health Silver 6xs',
        'display_name': 'Silver 6xs (Harbor Health S6S)',
        'baseline_file': str(PROJECT_ROOT / 'data/inputs/harbor_health/archive_baselines/BenefitIndexItem_Result11_12_2026 (19).xls'),
        'approved_ref': None
    },
    {
        'plan_code': 'Silver 5x',
        'plan_name': 'Harbor Health Silver 5x',
        'display_name': 'Silver 5x (Harbor Health S5)',
        'baseline_file': str(PROJECT_ROOT / 'data/inputs/harbor_health/archive_baselines/BenefitIndexItem_Result11_12_2026 (8).xls'),
        'approved_ref': None
    },
    {
        'plan_code': 'Silver 5xs',
        'plan_name': 'Harbor Health Silver 5xs',
        'display_name': 'Silver 5xs (Harbor Health S5S)',
        'baseline_file': str(PROJECT_ROOT / 'data/inputs/harbor_health/archive_baselines/BenefitIndexItem_Result11_12_2026 (18).xls'),
        'approved_ref': None
    }
]

def main():
    agent = HarborHealthGridGeneratorAgent()
    print("================================================================================")
    print("STARTING COMPLETE 7-PLAN BATCH EXECUTION & AUDIT GENERATION")
    print(f"Total Plans in Queue: {len(SEVEN_PLANS)}")
    print("================================================================================")
    
    batch_start = time.time()
    results_summary = []
    
    for idx, p in enumerate(SEVEN_PLANS, 1):
        p_code = p['plan_code']
        p_name = p['plan_name']
        d_name = p['display_name']
        b_file = p['baseline_file']
        app_ref = p.get('approved_ref')
        clean_file_pcode = p_code.replace(' ', '_')
        
        t0 = time.time()
        print(f"\n{'='*80}")
        print(f">>> [{idx}/{len(SEVEN_PLANS)}] COMMENCING GENERATION FOR: {d_name} <<<")
        print(f"    Code: {p_code} | Name: {p_name}")
        print(f"    Baseline Source: {Path(b_file).name}")
        if app_ref:
            print(f"    Approved Reference: {Path(app_ref).name}")
        else:
            print(f"    Approved Reference: None (Fresh Plan - Generating Baseline Review & Change Log)")
        print(f"{'='*80}")
        
        out_multitab, out_unified = agent.generate_grid_for_plan(p_code, p_name, b_file)
        
        elapsed = time.time() - t0
        print(f"\n>>> COMPLETED GENERATION [{idx}/{len(SEVEN_PLANS)}] {d_name} in {elapsed:.1f}s ({elapsed/60:.2f} min)")
        print(f"    1. Multi-Tab Review Grid: {out_multitab}")
        print(f"    2. Benefit Index Export:  {out_unified}")
        
        # Audit & Review Generation
        if app_ref and os.path.exists(app_ref):
            diff_wb_path = os.path.join(agent.output_dir, f"Harbor_Health_{clean_file_pcode}_Difference_Audit_Scorecard.xlsx")
            try:
                diff_path, match_rate, diff_count, base_changes = generate_difference_audit_workbook(
                    out_multitab, app_ref, b_file, p_name, p_code, diff_wb_path
                )
                results_summary.append({
                    'plan': d_name,
                    'code': p_code,
                    'type': 'Approved Reference Comparison',
                    'match_rate': f"{match_rate:.2f}%",
                    'diffs_vs_approved': diff_count,
                    'baseline_changes': base_changes,
                    'review_sheet': diff_path
                })
            except Exception as e:
                print(f"[Audit Error for {d_name}]: {e}")
                import traceback
                traceback.print_exc()
        else:
            rev_wb_path = os.path.join(agent.output_dir, f"Harbor_Health_{clean_file_pcode}_2027_Review_and_Baseline_Changes.xlsx")
            try:
                rev_path, base_changes = generate_baseline_review_workbook(
                    out_multitab, b_file, p_name, p_code, rev_wb_path
                )
                results_summary.append({
                    'plan': d_name,
                    'code': p_code,
                    'type': 'Baseline Review & Change Log',
                    'match_rate': 'N/A (No Approved Ref)',
                    'diffs_vs_approved': 'N/A',
                    'baseline_changes': base_changes,
                    'review_sheet': rev_path
                })
            except Exception as e:
                print(f"[Review Generation Error for {d_name}]: {e}")
                import traceback
                traceback.print_exc()
                
    total_elapsed = time.time() - batch_start
    print(f"\n{'='*80}")
    print(f"ALL {len(SEVEN_PLANS)} PLANS COMPLETED IN {total_elapsed:.1f}s ({total_elapsed/60:.2f} min)")
    print(f"{'='*80}")
    
    print("\n========================= BATCH RUN SUMMARY SCORECARD =========================")
    for res in results_summary:
        print(f"Plan: {res['plan']:30s} | Match Rate: {res['match_rate']:8s} | Diff Count: {str(res['diffs_vs_approved']):4s} | Baseline Changes: {res['baseline_changes']}")
        print(f"  -> Review Sheet: {res['review_sheet']}")
    print("================================================================================")

if __name__ == '__main__':
    main()
