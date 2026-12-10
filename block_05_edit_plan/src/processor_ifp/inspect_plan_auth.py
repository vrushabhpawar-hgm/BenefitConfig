import pandas as pd
from pathlib import Path

plans = [
    ('Gold 1AS (IFP401)', 'data/inputs/harbor_health/archive_baselines/BenefitIndexItem_Result11_12_2026 (11).xls'),
    ('Gold 1A (IFP101)', 'data/inputs/harbor_health/archive_baselines/BenefitIndexItem_Result11_12_2026 (1).xls'),
    ('Silver 4A (IFP204)', 'data/inputs/harbor_health/archive_baselines/BenefitIndexItem_Result11_12_2026 (7).xls'),
    ('Silver 6x (IFP206)', 'data/inputs/harbor_health/archive_baselines/BenefitIndexItem_Result11_12_2026 (9).xls'),
    ('Silver 6xs (IFP506)', 'data/inputs/harbor_health/archive_baselines/BenefitIndexItem_Result11_12_2026 (19).xls'),
    ('Silver 5x (IFP205)', 'data/inputs/harbor_health/archive_baselines/BenefitIndexItem_Result11_12_2026 (8).xls'),
    ('Silver 5xs (IFP505)', 'data/inputs/harbor_health/archive_baselines/BenefitIndexItem_Result11_12_2026 (18).xls')
]

for name, path in plans:
    df = pd.read_csv(path, sep='\t', encoding='utf-16le')
    df.columns = [c.replace('=', '').replace('"', '').strip() for c in df.columns]
    req_col = df['AuthRequired'].astype(str).str.replace('=', '').str.replace('"', '').str.strip()
    amt_col = df['Auth Amount'].astype(str).str.replace('=', '').str.replace('"', '').str.strip()
    
    unique_vals = df.groupby([req_col, amt_col]).size().to_dict()
    print(f"\n=== {name} ===")
    for k, v in unique_vals.items():
        print(f"   AuthRequired: {k[0]:5s} | Auth Amount: {k[1]:8s} | count: {v}")
