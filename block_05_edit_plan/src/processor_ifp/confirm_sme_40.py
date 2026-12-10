import re
from collections import Counter

sme_data = []
with open(r'C:\Users\HP\.gemini\antigravity\brain\c2f35005-667f-4caa-b6ea-5eb777e07b38\.system_generated\steps\15775\output.txt', 'r', encoding='utf-8') as f:
    for line in f:
        m = re.match(r'Row\s+(\d+)\s+\|\s+DID:\s+(\S+)\s+\|\s+ST:\s+([^|]+)\|\s+Amt:\s+([^|]+)', line)
        if m:
            r = int(m.group(1))
            did = m.group(2).strip()
            st = m.group(3).strip()
            amt = float(m.group(4).strip())
            sme_data.append((r, did, st, amt))

print('=' * 80)
print('VERIFICATION OF COST-SHARE VALUES IN SME REVIEW SHEET')
print('=' * 80)

# Total breakdown by (Share Type, Amount)
counts = Counter((st, amt) for _, _, st, amt in sme_data)
for (st, amt), cnt in sorted(counts.items(), key=lambda x: -x[1]):
    print(f"  {st:<15} {amt:5.1f} : {cnt:3d} rows")

print(f"\nTotal SME Reviewed Rows: {len(sme_data)}")

# Filter strictly for 10% Co-insurance
sme_10 = [(r, did, st, amt) for r, did, st, amt in sme_data if st == 'Co-insurance' and amt == 10.0]

print('\n' + '=' * 80)
print(f"CONFIRMED: EXACTLY {len(sme_10)} ROWS HAVE 10% COINSURANCE IN THE SME SHEET")
print('=' * 80)
print(f"{'#':<3} | {'Row':<6} | {'Determinant ID':<35} | {'Share Type':<14} | {'Amount'}")
print('-' * 80)
for idx, item in enumerate(sme_10, 1):
    r, did, st, amt = item
    print(f"{idx:<3} | Row {r:<3} | {did:<35} | {st:<14} | {amt:.1f}%")
