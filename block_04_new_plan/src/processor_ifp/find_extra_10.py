import openpyxl
import re

# 1. Parse all SME rows from step 15775
sme_10 = {}
sme_all = {}
with open(r'C:\Users\HP\.gemini\antigravity\brain\c2f35005-667f-4caa-b6ea-5eb777e07b38\.system_generated\steps\15775\output.txt', 'r', encoding='utf-8') as f:
    for line in f:
        m = re.match(r'Row\s+(\d+)\s+\|\s+DID:\s+(\S+)\s+\|\s+ST:\s+([^|]+)\|\s+Amt:\s+([^|]+)', line)
        if m:
            r = int(m.group(1))
            did = m.group(2).strip()
            st = m.group(3).strip()
            amt = float(m.group(4).strip())
            sme_all[r] = {'did': did, 'st': st, 'amt': amt}
            if st == 'Co-insurance' and amt == 10.0:
                sme_10[r] = {'did': did, 'st': st, 'amt': amt}

print(f"Total SME Coinsurance 10.0 rows: {len(sme_10)}")

# 2. Check generated grid for Coinsurance 10.0 rows
wb_gen = openpyxl.load_workbook(r'C:\Users\HP\Downloads\Harbor_Health_Silver_6A_2027_Grid.xlsx', data_only=True)
ws_gen = wb_gen['HHIFPTX_PAR']

hrow = 10
headers = {ws_gen.cell(hrow, c).value: c for c in range(1, ws_gen.max_column + 1) if ws_gen.cell(hrow, c).value}

gen_10 = {}
for r in range(11, ws_gen.max_row + 1):
    did = str(ws_gen.cell(r, headers['DETERMINANT ID']).value or '').strip()
    st = str(ws_gen.cell(r, headers['Share Type']).value or '').strip()
    amt_raw = ws_gen.cell(r, headers['Amount ($)']).value
    try: amt_f = float(amt_raw) if amt_raw is not None else None
    except: amt_f = None
    
    if st == 'Co-insurance' and amt_f == 10.0:
        gen_10[r] = {'did': did, 'st': st, 'amt': amt_f}

print(f"Total Generated Coinsurance 10.0 rows: {len(gen_10)}")

# Find the difference
extra_in_gen = set(gen_10.keys()) - set(sme_10.keys())
print(f"\nExtra rows in generated with 10% ({len(extra_in_gen)} rows):")
for r in sorted(list(extra_in_gen)):
    gen_did = gen_10[r]['did']
    sme_item = sme_all.get(r)
    # Also check what the baseline or unadjusted value was in the SME sheet for this row
    val_in_gen = ws_gen.cell(r, headers['Amount ($)']).value
    st_in_gen = ws_gen.cell(r, headers['Share Type']).value
    print(f"  Row {r:3d} | DID: {gen_did:<35} | Gen: {st_in_gen} {val_in_gen} | In SME Highlighted: {sme_item}")
