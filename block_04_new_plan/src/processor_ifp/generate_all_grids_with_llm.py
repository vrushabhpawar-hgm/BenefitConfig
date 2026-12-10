import sys
import time
from pathlib import Path

PROJECT_ROOT = Path(r"C:\Users\HP\Downloads\modular_pipeline\modular_pipeline")
sys.path.insert(0, str(PROJECT_ROOT))
sys.path.insert(0, str(PROJECT_ROOT / "src"))

from src.processor_ifp.grid_generation_agent import HarborHealthGridGeneratorAgent
from src.processor_ifp.discrepancy_auditor import run_audit

print("=" * 80)
print("STARTING FULL END-TO-END OCCURRENCE-AWARE LLM GRID GENERATION & AUDIT")
print("=" * 80)

t0_total = time.time()
agent = HarborHealthGridGeneratorAgent()

plans = [
    ('Gold_1A', 'Harbor Health Gold 1A', r'C:\Users\HP\Downloads\IFP101.xls'),
    ('Gold_1AS', 'Harbor Health Gold 1AS', r'C:\Users\HP\Downloads\IFP401.xlsx'),
    ('Silver_4A', 'Harbor Health Silver 4A', r'C:\Users\HP\Downloads\IFP204.xlsx')
]

for code, name, baseline_path in plans:
    t0_plan = time.time()
    print(f"\n>>> Running Occurrence-Aware LLM Agent for {name} ({code})...")
    agent.generate_grid_for_plan(code, name, baseline_path)
    print(f">>> Finished {name} in {time.time()-t0_plan:.1f}s.")

print("\n" + "=" * 80)
print("ALL 3 PLANS GENERATED. RUNNING 64-COLUMN AUDIT AGAINST APPROVED REFERENCE GRIDS...")
print("=" * 80)

run_audit()

print(f"\nALL OPERATIONS COMPLETE IN {time.time()-t0_total:.1f}s.")
