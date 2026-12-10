import sys, time
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parent.parent.parent
sys.path.insert(0, str(PROJECT_ROOT))
from src.processor_ifp.grid_generation_agent import HarborHealthGridGeneratorAgent
from src.processor_ifp.run_7_priority_plans import SEVEN_PLANS, run_audit_for_plan

p = SEVEN_PLANS[0]
print(f"Testing Plan 1: {p['display_name']}")
agent = HarborHealthGridGeneratorAgent()
out_multitab, out_unified = agent.generate_grid_for_plan(p['plan_code'], p['plan_name'], p['baseline_file'])
print(f"Generated: {out_multitab}")
run_audit_for_plan(out_multitab, p['approved_ref'], p['baseline_file'], p['display_name'])
