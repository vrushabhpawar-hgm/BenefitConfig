import pandas as pd
from pathlib import Path
base_dir = Path('data/inputs/harbor_health/archive_baselines')
baselines = [
    ('Gold 1AS', 'BenefitIndexItem_Result11_12_2026 (11).xls'),
    ('Gold_1A', 'BenefitIndexItem_Result11_12_2026 (1).xls'),
    ('Silver_4A', 'BenefitIndexItem_Result11_12_2026 (7).xls'),
    ('Silver 6x', 'BenefitIndexItem_Result11_12_2026 (9).xls'),
    ('Silver 6xs', 'BenefitIndexItem_Result11_12_2026 (19).xls'),
    ('Silver 5x', 'BenefitIndexItem_Result11_12_2026 (8).xls'),
    ('Silver 5xs', 'BenefitIndexItem_Result11_12_2026 (18).xls')
]
for p_lbl, b_name in baselines:
    try:
        df = pd.read_csv(base_dir / b_name, sep='\t', encoding='utf-16le', nrows=5)
        cols = [c.replace('=', '').replace('"', '').strip() for c in df.columns]
        df.columns = cols
        pcode = str(df['Plan Code'].iloc[0]).replace('=', '').replace('"', '').strip()
        pname = str(df['Plan Name'].iloc[0]).replace('=', '').replace('"', '').strip()
        print(f"{p_lbl:12s} -> Baseline Code: {pcode:10s} | Name: {pname}")
    except Exception as e:
        print(f"{p_lbl:12s} -> Error: {e}")
