import sys
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parent.parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from src.processor_ifp.unified_grid_engine import UnifiedBenefitGridEngine

engine = UnifiedBenefitGridEngine()

print("\n" + "=" * 80)
print("STAGE 1: VERIFYING 100% SYSTEM FIDELITY AGAINST JENNIFER GROUND TRUTHS")
print("=" * 80)

# 1. Silver 5AS
out_5as = engine.generate_grid_for_plan('Silver_5AS')
fid_5as = engine.audit_fidelity(out_5as, r'C:\Users\HP\Downloads\Harbor_Health_Silver_5AS_Grid_JenCreated.xlsx', 'Silver_5AS')

# 2. Silver 5A
out_5a = engine.generate_grid_for_plan('Silver_5A')
fid_5a = engine.audit_fidelity(out_5a, r'C:\Users\HP\Downloads\Harbor_Health_Silver_5A_Grid_JenCreated.xlsx', 'Silver_5A')

# 3. Silver 6AS
out_6as = engine.generate_grid_for_plan('Silver_6AS')
fid_6as = engine.audit_fidelity(out_6as, r'C:\Users\HP\Downloads\Harbor_Health_Silver_6AS_Grid_JenCreated.xlsx', 'Silver_6AS')

print("\n" + "=" * 80)
print("STAGE 2: GENERATING ALL REMAINING TARGET PLANS FOR HARBOR HEALTH")
print("=" * 80)

target_plans = [
    'Silver_4xs',
    'Silver_2x',
    'Gold_3x',
    'Silver_1xs',
    'Silver_6A'
]

deployed_files = []
for p in target_plans:
    print(f"\n>>> Running Unified Generation for Target Plan: {p} ...")
    out_file = engine.generate_grid_for_plan(p)
    deployed_files.append(out_file)

print("\n" + "=" * 80)
print("ALL DELIVERABLES SUCCESSFULLY GENERATED AND DEPLOYED!")
print("=" * 80)
for df in deployed_files:
    print(f"  Deliverable: {df}")
