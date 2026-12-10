import glob, os, pandas as pd
from collections import Counter

files = sorted(glob.glob('data/inputs/harbor_health/archive_baselines/*.xls'))
print(f"Auditing Auth Amount across all {len(files)} baseline index files...\n")

header_line = f"{'Baseline File':<42} | {'Plan Code':<15} | {'Plan Name':<28} | {'Network':<15} | {'Auth Yes':<8} | {'Auth $0':<8} | {'Auth $2k':<8} | {'Other Auth'}"
print(header_line)
print("=" * len(header_line))

for fpath in files:
    fname = os.path.basename(fpath)
    try:
        df = pd.read_csv(fpath, sep='\t', encoding='utf-16-le')
    except Exception as e:
        print(f"Error {fname}: {e}")
        continue
        
    pcode = str(df['Plan Code'].dropna().iloc[0]) if 'Plan Code' in df.columns and len(df['Plan Code'].dropna()) > 0 else 'Unknown'
    pname = str(df['Plan Name'].dropna().iloc[0]) if 'Plan Name' in df.columns and len(df['Plan Name'].dropna()) > 0 else 'Unknown'
    
    # Check by unique network in this baseline file
    networks = df['Network'].dropna().unique()
    for net in sorted(networks):
        net_df = df[df['Network'] == net]
        yes_df = net_df[net_df['AuthRequired'].str.lower() == 'yes']
        
        yes_cnt = len(yes_df)
        zero_cnt = sum(yes_df['Auth Amount'].isin([0, 0.0, '0', '0.0', '0.00']))
        twok_cnt = sum(yes_df['Auth Amount'].isin([2000, 2000.0, '2000', '2000.0', '2000.00']))
        other_cnt = yes_cnt - (zero_cnt + twok_cnt)
        
        print(f"{fname:<42} | {pcode:<15} | {pname[:26]:<28} | {net:<15} | {yes_cnt:<8} | {zero_cnt:<8} | {twok_cnt:<8} | {other_cnt:<8}")
    print("-" * len(header_line))
