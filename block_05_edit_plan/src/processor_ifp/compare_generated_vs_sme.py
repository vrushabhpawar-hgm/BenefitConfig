import openpyxl
import re

# 1. Parse the exact SME-corrected values from the step 15775 inspection log
sme_data = {}
with open(r'C:\Users\HP\.gemini\antigravity\brain\c2f35005-667f-4caa-b6ea-5eb777e07b38\.system_generated\steps\15775\output.txt', 'r', encoding='utf-8') as f:
    for line in f:
        m = re.match(r'Row\s+(\d+)\s+\|\s+DID:\s+(\S+)\s+\|\s+ST:\s+([^|]+)\|\s+Amt:\s+([^|]+)', line)
        if m:
            r = int(m.group(1))
            did = m.group(2).strip()
            st = m.group(3).strip()
            amt = float(m.group(4).strip())
            sme_data[r] = {'did': did, 'st': st, 'amt': amt}

print(f"Total SME-corrected target rows parsed: {len(sme_data)}")

# 2. Load the freshly generated Silver 6A Grid
wb = openpyxl.load_workbook(r'C:\Users\HP\Downloads\Harbor_Health_Silver_6A_2027_Grid.xlsx', data_only=True)
ws = wb['HHIFPTX_PAR']

matches = []
diffs = []

for r, sme in sorted(sme_data.items()):
    gen_did = ws.cell(r, 4).value
    gen_st = ws.cell(r, 27).value
    gen_amt = ws.cell(r, 31).value
    
    try:
        gen_amt_f = float(gen_amt) if gen_amt is not None else None
    except:
        gen_amt_f = None
        
    is_match = (gen_st == sme['st'] and gen_amt_f == sme['amt'])
    if is_match:
        matches.append((r, sme['did'], sme['st'], sme['amt']))
    else:
        diffs.append((r, sme['did'], sme['st'], sme['amt'], gen_st, gen_amt_f))

total = len(sme_data)
pct = (len(matches) / total) * 100 if total > 0 else 0
print(f"Match count against SME-corrected sheet: {len(matches)} / {total} ({pct:.1f}%)")
print(f"Discrepancies count: {len(diffs)}")

# Group discrepancies by category
diff_cats = {}
for d in diffs:
    key = f"SME: {d[2]} {d[3]} vs Generated: {d[4]} {d[5]}"
    diff_cats.setdefault(key, []).append(d[1])

print("\nDiscrepancy Breakdown by Rule:")
for k, dids in sorted(diff_cats.items(), key=lambda x: -len(x[1])):
    print(f"  [{len(dids)} rows] {k}")
    print(f"     Examples: {dids[:4]}")

# Also check referrals
ref_sme_matches = 0
ref_sme_total = 0
for r in range(11, ws.max_row + 1):
    ref_val = ws.cell(r, 67).value
    if ref_val == 'Yes':
        ref_sme_matches += 1

print(f"\nActive Referral Flags Generated: {ref_sme_matches} (SME sheet had 112 Yes flags)")
