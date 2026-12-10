import re
import pandas as pd

# Load mapping catalog
df_map = pd.read_excel('data/outputs/harbor_health/Harbor_Health_Universal_Determinant_to_Service_Mapping.xlsx', sheet_name='Unique Determinants Mapping')
map_dict = {str(r['Determinant ID']).strip(): r for _, r in df_map.iterrows()}

sme_10_dids = set()
with open(r'C:\Users\HP\.gemini\antigravity\brain\c2f35005-667f-4caa-b6ea-5eb777e07b38\.system_generated\steps\15775\output.txt', 'r', encoding='utf-8') as f:
    for line in f:
        m = re.match(r'Row\s+(\d+)\s+\|\s+DID:\s+(\S+)\s+\|\s+ST:\s+([^|]+)\|\s+Amt:\s+([^|]+)', line)
        if m and m.group(3).strip() == 'Co-insurance' and float(m.group(4).strip()) == 10.0:
            sme_10_dids.add(m.group(2).strip())

print(f"Total Unique SME 10% DIDs: {len(sme_10_dids)}")
print(f"{'Determinant ID':<35} | {'Schedule Row':<18} | {'Care Setting':<30} | {'Benefit Status'}")
print('-' * 95)
for did in sorted(sme_10_dids):
    info = map_dict.get(did)
    s_row = str(info['Market Schedule Row']) if info is not None else 'N/A'
    setting = str(info.get('Care Setting / Subcategory', '')) if info is not None else 'N/A'
    status = str(info.get('Benefit Status', '')) if info is not None else 'N/A'
    print(f"{did:<35} | {s_row:<18} | {setting:<30} | {status}")
