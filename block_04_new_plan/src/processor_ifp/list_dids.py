import pandas as pd
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parent.parent.parent

df = pd.read_csv(str(PROJECT_ROOT / 'data/inputs/harbor_health/archive_baselines/BenefitIndexItem_Result11_12_2026 (11).xls'), sep='\t', encoding='utf-16le')
df.columns = [c.replace('=', '').replace('"', '').strip() for c in df.columns]
dids = [str(d).replace('=', '').replace('"', '').strip() for d in df['Determinant ID'].unique()]

print("PCP determinants:")
for d in [d for d in dids if 'PCP' in d][:8]:
    print("  ", d)

print("\nSurgery determinants:")
for d in [d for d in dids if 'SURG' in d][:8]:
    print("  ", d)

print("\nEmergency determinants:")
for d in [d for d in dids if 'EMERGENCY' in d][:8]:
    print("  ", d)
