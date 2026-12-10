import openpyxl
from pathlib import Path

downloads = Path(r"C:\Users\HP\Downloads")
wb = openpyxl.load_workbook(downloads / "Harbor_Health_Silver_5A_Grid_JenCreated.xlsx", data_only=True)
ws_par = wb['HHIFPTX_PAR']
ws_nonpar = wb['HHTX_NONPAR']

diff_cs = []
diff_moop = []
diff_refs = []
diff_auth_req = []
diff_auth_amt = []

for r in range(11, 449):
    did = str(ws_par.cell(r, 1).value or '').strip(' ="')
    
    # Cost share
    cs_par = (ws_par.cell(r, 24).value, ws_par.cell(r, 28).value)
    cs_nonpar = (ws_nonpar.cell(r, 24).value, ws_nonpar.cell(r, 28).value)
    if cs_par != cs_nonpar:
        diff_cs.append((r, did, cs_par, cs_nonpar))
        
    # MOOP (Col 4)
    moop_par = ws_par.cell(r, 4).value
    moop_nonpar = ws_nonpar.cell(r, 4).value
    if moop_par != moop_nonpar:
        diff_moop.append((r, did, moop_par, moop_nonpar))
        
    # Referrals (Col 64)
    ref_par = ws_par.cell(r, 64).value
    ref_nonpar = ws_nonpar.cell(r, 64).value
    if ref_par != ref_nonpar:
        diff_refs.append((r, did, ref_par, ref_nonpar))

    # Authorizations (Cols 33 & 34)
    auth_req_par = ws_par.cell(r, 33).value
    auth_req_nonpar = ws_nonpar.cell(r, 33).value
    if auth_req_par != auth_req_nonpar:
        diff_auth_req.append((r, did, auth_req_par, auth_req_nonpar))

    auth_amt_par = ws_par.cell(r, 34).value
    auth_amt_nonpar = ws_nonpar.cell(r, 34).value
    if auth_amt_par != auth_amt_nonpar:
        diff_auth_amt.append((r, did, auth_amt_par, auth_amt_nonpar))

print("=" * 75)
print("PAR (HHIFPTX_PAR) vs NONPAR (HHTX_NONPAR) IN JENNIFER SILVER 5A:")
print("=" * 75)
print(f"1. Cost-Share Differences:  {len(diff_cs)}")
print(f"2. MOOP Differences:        {len(diff_moop)}")
print(f"   -> PAR Yes count:        {sum(1 for r in range(11, 449) if ws_par.cell(r, 4).value == 'Yes')}")
print(f"   -> NONPAR Yes count:     {sum(1 for r in range(11, 449) if ws_nonpar.cell(r, 4).value == 'Yes')}")
print(f"3. Referral Differences:    {len(diff_refs)}")
print(f"   -> PAR Yes count:        {sum(1 for r in range(11, 449) if ws_par.cell(r, 64).value == 'Yes')}")
print(f"   -> NONPAR Yes count:     {sum(1 for r in range(11, 449) if ws_nonpar.cell(r, 64).value == 'Yes')}")
print(f"4. Authorization Differences:")
print(f"   -> Auth Required Diff:   {len(diff_auth_req)} rows (PAR Yes={sum(1 for r in range(11, 449) if ws_par.cell(r, 33).value == 'Yes')}, NONPAR Yes={sum(1 for r in range(11, 449) if ws_nonpar.cell(r, 33).value == 'Yes')})")
print(f"   -> Auth Amount Diff:     {len(diff_auth_amt)} rows")

if diff_auth_amt:
    print(f"\nSample Auth Amount Diffs (First 5):")
    for r, did, p, np in diff_auth_amt[:5]:
        print(f"  Row {r:3d} [{did:<35s}]: PAR=${p} vs NONPAR=${np}")
