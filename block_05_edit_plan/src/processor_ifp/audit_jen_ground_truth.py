import openpyxl
from pathlib import Path

downloads = Path(r"C:\Users\HP\Downloads")

# Load Jennifer's ground truth files
wb_jen_5a = openpyxl.load_workbook(downloads / "Harbor_Health_Silver_5A_Grid_JenCreated.xlsx", data_only=True)
ws_jen_5a = wb_jen_5a['HHIFPTX_PAR']
jen_5a_refs = set()
for r in range(11, 449):
    if ws_jen_5a.cell(r, 64).value == 'Yes':
        did = str(ws_jen_5a.cell(r, 1).value or '').strip(' ="')
        jen_5a_refs.add(did)

wb_jen_5as = openpyxl.load_workbook(downloads / "Harbor_Health_Silver_5AS_Grid_JenCreated.xlsx", data_only=True)
ws_jen_5as = wb_jen_5as['HHIFPTX_PAR']
jen_5as_refs = set()
for r in range(11, 449):
    if ws_jen_5as.cell(r, 64).value == 'Yes':
        did = str(ws_jen_5as.cell(r, 1).value or '').strip(' ="')
        jen_5as_refs.add(did)

wb_jen_6as = openpyxl.load_workbook(downloads / "Harbor_Health_Silver_6AS_Grid_JenCreated.xlsx", data_only=True)
ws_jen_6as = wb_jen_6as['HHIFPTX_PAR']
jen_6as_refs = set()
for r in range(11, 449):
    if ws_jen_6as.cell(r, 64).value == 'Yes':
        did = str(ws_jen_6as.cell(r, 1).value or '').strip(' ="')
        jen_6as_refs.add(did)

print("=" * 75)
print("JENNIFER CREATED GROUND TRUTH AUDIT BASELINE:")
print("=" * 75)
print(f"1. Silver 5A  (HMO Non-Standard)  -> IsReferral == Yes count: {sum(1 for r in range(11, 449) if ws_jen_5a.cell(r, 64).value == 'Yes')} (Unique DIDs: {len(jen_5a_refs)})")
print(f"2. Silver 5AS (Standard / Open Access) -> IsReferral == Yes count: {len(jen_5as_refs)}")
print(f"3. Silver 6AS (Standard / Open Access) -> IsReferral == Yes count: {len(jen_6as_refs)}")

print("\n" + "=" * 75)
print("VERIFYING GENERATED DELIVERABLES AGAINST JENNIFER GROUND TRUTH:")
print("=" * 75)

test_plans = [
    ("Silver_2x", "Harbor_Health_Silver_2x_2027_Grid.xlsx", "HMO (Non-Standard)"),
    ("Gold_3x",   "Harbor_Health_Gold_3x_2027_Grid.xlsx",   "HMO (Non-Standard)"),
    ("Silver_1xs", "Harbor_Health_Silver_1xs_2027_Grid.xlsx", "Standard (Open Access)"),
]

for code, fname, pmodel in test_plans:
    fpath = downloads / fname
    wb = openpyxl.load_workbook(fpath, data_only=True)
    ws = wb['HHIFPTX_PAR']
    
    gen_refs = set()
    raw_yes_count = 0
    for r in range(11, 449):
        if ws.cell(r, 64).value == 'Yes':
            raw_yes_count += 1
            gen_refs.add(str(ws.cell(r, 1).value or '').strip(' ="'))
            
    expected_refs = jen_5a_refs if "HMO" in pmodel else jen_5as_refs
    expected_count = 112 if "HMO" in pmodel else 0
    is_match = (gen_refs == expected_refs) and (raw_yes_count == expected_count)
    
    print(f"Plan: {code:<12s} ({pmodel:<22s})")
    print(f"  - Generated Referrals: {raw_yes_count} rows ({len(gen_refs)} unique DIDs)")
    print(f"  - Jennifer Benchmark:  {expected_count} rows ({len(expected_refs)} unique DIDs)")
    print(f"  - Exact Match Result:  {'>> 100.0000% MATCH WITH JEN CREATED <<' if is_match else 'MISMATCH'}")
