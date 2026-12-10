import openpyxl
from pathlib import Path

downloads = Path(r"C:\Users\HP\Downloads")

f_5a = downloads / "Harbor_Health_Silver_5A_Grid_JenCreated.xlsx"
f_5as = downloads / "Harbor_Health_Silver_5AS_Grid_JenCreated.xlsx"
f_6as = downloads / "Harbor_Health_Silver_6AS_Grid_JenCreated.xlsx"

wb_5a = openpyxl.load_workbook(f_5a, data_only=True)
wb_5as = openpyxl.load_workbook(f_5as, data_only=True)
wb_6as = openpyxl.load_workbook(f_6as, data_only=True)

ws_5a = wb_5a['HHIFPTX_PAR']
ws_5as = wb_5as['HHIFPTX_PAR']
ws_6as = wb_6as['HHIFPTX_PAR']

headers = [ws_5a.cell(10, c).value for c in range(1, 65)]

print("=" * 80)
print("1. PLAN-LEVEL HEADER DIFFERENCES (ROWS 1-7)")
print("=" * 80)
for r in range(1, 8):
    v_5a = [ws_5a.cell(r, c).value for c in range(1, 5)]
    v_5as = [ws_5as.cell(r, c).value for c in range(1, 5)]
    v_6as = [ws_6as.cell(r, c).value for c in range(1, 5)]
    print(f"Row {r:2d} | 5A:  {v_5a}")
    print(f"       | 5AS: {v_5as}")
    print(f"       | 6AS: {v_6as}")

print("\n" + "=" * 80)
print("2. COLUMN POPULATION AUDIT IN JENNIFER'S GRIDS")
print("=" * 80)
for c in range(1, 65):
    h = headers[c-1]
    pop_5a = sum(1 for r in range(11, 449) if ws_5a.cell(r, c).value is not None)
    pop_5as = sum(1 for r in range(11, 449) if ws_5as.cell(r, c).value is not None)
    if pop_5a != pop_5as or c in [4, 18, 19, 21, 22, 33, 37, 58, 60, 64]:
        print(f"Col {c:2d} ({h:<35s}): 5A={pop_5a}/438 | 5AS={pop_5as}/438")

print("\n" + "=" * 80)
print("3. ROW-BY-ROW COST SHARE COMPARISON (5A vs 5AS)")
print("=" * 80)
diff_cost_shares = []
diff_referrals = []
diff_other = []

for r in range(11, 449):
    did = str(ws_5a.cell(r, 1).value or '').strip(' ="')
    st_5a = ws_5a.cell(r, 18).value
    amt_5a = ws_5a.cell(r, 19).value
    ref_5a = ws_5a.cell(r, 64).value

    st_5as = ws_5as.cell(r, 18).value
    amt_5as = ws_5as.cell(r, 19).value
    ref_5as = ws_5as.cell(r, 64).value

    if (st_5a, amt_5a) != (st_5as, amt_5as):
        diff_cost_shares.append((r, did, (st_5a, amt_5a), (st_5as, amt_5as)))
    if ref_5a != ref_5as:
        diff_referrals.append((r, did, ref_5a, ref_5as))

print("\n" + "=" * 80)
print("4. ROW-BY-ROW COST SHARE COMPARISON (5AS 87 CSR vs 6AS 94 CSR)")
print("=" * 80)
diff_5as_6as = []
for r in range(11, 449):
    did = str(ws_5as.cell(r, 1).value or '').strip(' ="')
    st_5as = ws_5as.cell(r, 18).value
    amt_5as = ws_5as.cell(r, 19).value

    st_6as = ws_6as.cell(r, 18).value
    amt_6as = ws_6as.cell(r, 19).value

    if (st_5as, amt_5as) != (st_6as, amt_6as):
        diff_5as_6as.append((r, did, (st_5as, amt_5as), (st_6as, amt_6as)))

print(f"Total Rows with Cost-Share Differences (5AS vs 6AS): {len(diff_5as_6as)}")
for r, did, c_5as, c_6as in diff_5as_6as[:15]:
    print(f"  Row {r:3d} [{did:<35s}]: 5AS={c_5as} -> 6AS={c_6as}")

print(f"\nDeductible 5AS: ${ws_5as.cell(6, 2).value:,} / ${ws_5as.cell(6, 3).value:,} | Applies to Ded count: {sum(1 for r in range(11, 449) if ws_5as.cell(r, 3).value is not None)}")
print(f"Deductible 6AS: ${ws_6as.cell(6, 2).value:,} / ${ws_6as.cell(6, 3).value:,} | Applies to Ded count: {sum(1 for r in range(11, 449) if ws_6as.cell(r, 3).value is not None)}")
print(f"MOOP 5AS:       ${ws_5as.cell(7, 2).value:,} / ${ws_5as.cell(7, 3).value:,} | Applies to MOOP count: {sum(1 for r in range(11, 449) if ws_5as.cell(r, 4).value is not None)}")
print(f"MOOP 6AS:       ${ws_6as.cell(7, 2).value:,} / ${ws_6as.cell(7, 3).value:,} | Applies to MOOP count: {sum(1 for r in range(11, 449) if ws_6as.cell(r, 4).value is not None)}")

