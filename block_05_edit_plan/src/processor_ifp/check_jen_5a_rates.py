import openpyxl
from pathlib import Path

downloads = Path(r"C:\Users\HP\Downloads")
fpath = downloads / "Harbor_Health_Silver_5A_Grid_JenCreated.xlsx"
wb = openpyxl.load_workbook(fpath, data_only=True)
ws = wb['HHIFPTX_PAR']

headers = {ws.cell(10, c).value: c for c in range(1, ws.max_column + 1)}
did_col = headers['DETERMINANT ID']
st_col = headers['Share Type']
amt_col = headers['Amount ($)']

for r in range(11, 449):
    did = str(ws.cell(r, did_col).value or '').strip(' ="')
    if any(k == did for k in ['PCP_OFFICE_VISITS_1', 'SPEC_EVAL_MGMT_OFFICE_VISIT_COM', 'INPATIENT_ACUTE_CARE_FACILITY_1', 'ENTERNAL_PARENTAL_THERAPY_1_NO_PA', 'PT_OPH_1']):
        st = ws.cell(r, st_col).value
        amt = ws.cell(r, amt_col).value
        print(f"Row {r:3d} | DID: {did:<35s} | Share Type: {st} | Amount: {amt}")
