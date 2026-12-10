import os
import sys
import shutil
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parent.parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from src.processor_ifp.grid_generation_agent import HarborHealthGridGeneratorAgent

agent = HarborHealthGridGeneratorAgent()

print("=" * 80)
print("GENERATING PRODUCTION GRID: Harbor Health Silver 5AS (Silver_5AS)")
print("=" * 80)

out_multitab, out_unified = agent.generate_grid_for_plan(
    plan_code='Silver_5AS',
    plan_name='Harbor Health Silver 5AS',
    baseline_file_path=r'data/inputs/harbor_health/archive_baselines/BenefitIndexItem_Result11_12_2026 (18).xls'
)

dl_target = os.path.join(r"C:\Users\HP\Downloads", os.path.basename(out_multitab))
shutil.copyfile(out_multitab, dl_target)
print(f"[Deploy] Deployed to: {dl_target}")
