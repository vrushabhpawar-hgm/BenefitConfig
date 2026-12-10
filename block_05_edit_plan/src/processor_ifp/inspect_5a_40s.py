import openpyxl
from pathlib import Path

downloads = Path(r"C:\Users\HP\Downloads")
wb = openpyxl.load_workbook(downloads / "Harbor_Health_Silver_5A_Grid_JenCreated.xlsx", data_only=True)
ws = wb['HHIFPTX_PAR']

rows_40 = []
for r in range(11, 449):
    amt = ws.cell(r, 28).value
    st = ws.cell(r, 24).value
    did = str(ws.cell(r, 1).value or '').strip(' ="')
    if amt == 40 or str(amt) == '40':
        rows_40.append((r, did, st, amt))

print(f"Total rows with Amount == 40 in JenCreated Silver 5A: {len(rows_40)}")
for r, did, st, amt in rows_40[:15]:
    print(f"  Row {r:3d} | DID: {did:<35s} | Share: {st} {amt}")
