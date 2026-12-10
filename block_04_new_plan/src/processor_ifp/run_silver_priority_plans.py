import sys
import time
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parent.parent.parent
sys.path.insert(0, str(PROJECT_ROOT))
sys.path.insert(0, str(PROJECT_ROOT / "src"))

from src.processor_ifp.grid_generation_agent import HarborHealthGridGeneratorAgent

PRIORITY_PLANS = [
    {
        'plan_code': 'Silver_6A',
        'plan_name': 'Harbor Health S6',
        'baseline_file': str(PROJECT_ROOT / 'data/inputs/harbor_health/archive_baselines/BenefitIndexItem_Result11_12_2026 (9).xls')
    },
    {
        'plan_code': 'Silver_6AS',
        'plan_name': 'Harbor Health S6S',
        'baseline_file': str(PROJECT_ROOT / 'data/inputs/harbor_health/archive_baselines/BenefitIndexItem_Result11_12_2026 (19).xls')
    },
    {
        'plan_code': 'Silver_5A',
        'plan_name': 'Harbor Health S5',
        'baseline_file': str(PROJECT_ROOT / 'data/inputs/harbor_health/archive_baselines/BenefitIndexItem_Result11_12_2026 (8).xls')
    },
    {
        'plan_code': 'Silver_5AS',
        'plan_name': 'Harbor Health S5S',
        'baseline_file': str(PROJECT_ROOT / 'data/inputs/harbor_health/archive_baselines/BenefitIndexItem_Result11_12_2026 (18).xls')
    }
]

def main():
    agent = HarborHealthGridGeneratorAgent()
    print("================================================================================")
    print("STARTING BATCH BENEFIT GRID GENERATION FOR PRIORITIZED SILVER PLANS")
    print(f"Total Plans in Queue: {len(PRIORITY_PLANS)}")
    print("================================================================================")
    
    total_start = time.time()
    for idx, p in enumerate(PRIORITY_PLANS, 1):
        p_code = p['plan_code']
        p_name = p['plan_name']
        b_file = p['baseline_file']
        
        t0 = time.time()
        print(f"\n>>> [{idx}/{len(PRIORITY_PLANS)}] COMMENCING GENERATION FOR: {p_name} ({p_code}) <<<")
        print(f"    Baseline Source: {Path(b_file).name}")
        
        out_multitab, out_unified = agent.generate_grid_for_plan(p_code, p_name, b_file)
        
        elapsed = time.time() - t0
        print(f">>> COMPLETED [{idx}/{len(PRIORITY_PLANS)}] {p_name} in {elapsed:.1f}s ({elapsed/60:.2f} min)")
        print(f"    Generated Workbook: {out_multitab}")
        print(f"    Generated Export:   {out_unified}")

    print("\n================================================================================")
    print(f"ALL {len(PRIORITY_PLANS)} PRIORITIZED PLANS COMPLETED IN {time.time()-total_start:.1f}s")
    print("================================================================================")

if __name__ == '__main__':
    main()
