import openpyxl
from pathlib import Path

downloads = Path(r"C:\Users\HP\Downloads")

def get_referral_dids(fpath):
    wb = openpyxl.load_workbook(fpath, data_only=True)
    ws = wb['HHIFPTX_PAR']
    headers = {ws.cell(10, c).value: c for c in range(1, ws.max_column + 1)}
    did_col = headers.get('DETERMINANT ID')
    ref_col = headers.get('IsReferral')
    
    dids = set()
    rows = []
    for r in range(11, ws.max_row + 1):
        if ws.cell(r, ref_col).value == 'Yes':
            v = str(ws.cell(r, did_col).value or '').strip(' ="')
            dids.add(v)
            rows.append((r, v))
    return dids, len(rows)

f_5a = downloads / "Harbor_Health_Silver_5A_Grid_JenCreated.xlsx"
f_4a = downloads / "Approved_Harbor_Health_Silver_4A_Grid_11_8_26.xlsx"
f_g1a = downloads / "Approved_Harbor_Health_Gold_1A_HH_Review_11_5_26 Updates from HAX.xlsx"

d_5a, cnt_5a = get_referral_dids(f_5a)
d_4a, cnt_4a = get_referral_dids(f_4a)
d_g1a, cnt_g1a = get_referral_dids(f_g1a)

print(f"Silver 5A (JenCreated): {cnt_5a} rows with Yes, {len(d_5a)} unique determinants")
print(f"Silver 4A (Approved):   {cnt_4a} rows with Yes, {len(d_4a)} unique determinants")
print(f"Difference 5A vs 4A:    {len(d_5a ^ d_4a)}")

print(f"Gold 1A (Approved):     {cnt_g1a} rows with Yes, {len(d_g1a)} unique determinants")
print(f"Is Silver 5A a strict subset of Gold 1A? {d_5a.issubset(d_g1a)}")
extra_g1a = d_g1a - d_5a
print(f"Extra unique determinants in Gold 1A ({len(extra_g1a)}):")
for did in sorted(list(extra_g1a)):
    print(f"  - {did}")
