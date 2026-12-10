import openpyxl
from collections import Counter

file_path = r"C:\Users\HP\Downloads\Harbor_Health_Silver_5A_Grid_JenCreated.xlsx"
wb = openpyxl.load_workbook(file_path, data_only=True)
ws = wb["HHTX_NONPAR"]

headers = [ws.cell(10, c).value for c in range(1, 65)]
h_idx = {h: i + 1 for i, h in enumerate(headers)}

col_did = h_idx["DETERMINANT ID"]
col_moop = h_idx["Applies to Plan MOOP"]
col_ded = h_idx["Applies to Plan Deductible"]

moop_vals = []
moop_by_det = {}

for r in range(11, 449):
    raw_did = ws.cell(r, col_did).value
    did = str(raw_did or "").replace('="', "").replace('"', "").strip()
    val = ws.cell(r, col_moop).value
    moop_vals.append(val)
    moop_by_det.setdefault(val, []).append((r, did))

counts = Counter(moop_vals)
print("HHTX_NONPAR (Silver 5A): 'Applies to Plan MOOP' Breakdown across all 438 rows:")
print("=" * 85)
for k, v in counts.items():
    print(f"  Value: '{k}' | Count: {v}/438 rows")

for k, rows in moop_by_det.items():
    print(f"\n=======================================================")
    print(f"Determinants where 'Applies to Plan MOOP' == '{k}' (Total: {len(rows)})")
    print(f"=======================================================")
    for r, did in rows:
        print(f"  Row {r:3d} | {did}")
