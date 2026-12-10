import openpyxl

p = r'data\outputs\harbor_health\Harbor_Health_2027_Review_Deliverables\04_Silver_6x\Harbor_Health_Silver_6x_2027_Grid.xlsx'
wb = openpyxl.load_workbook(p, data_only=True)
ws = wb['HHIFPTX_PAR']
headers = [ws.cell(10, c).value for c in range(1, ws.max_column + 1)]

pcode_col = headers.index('Plan Code') + 1
pname_col = headers.index('Plan Name') + 1
from_col = headers.index('From') + 1
to_col = headers.index('To') + 1
amt_col = headers.index('Amount ($)') + 1
st_col = headers.index('Share Type') + 1
ref_req_col = headers.index('Is Referral Required') + 1
is_ref_col = headers.index('IsReferral') + 1

print('=== 04_Silver_6x / Harbor_Health_Silver_6x_2027_Grid.xlsx ===')
print('Plan Code sample:', ws.cell(11, pcode_col).value)
print('Plan Name sample:', ws.cell(11, pname_col).value)
print('From sample:', repr(ws.cell(11, from_col).value), 'type:', type(ws.cell(11, from_col).value))
print('To sample:', repr(ws.cell(11, to_col).value), 'type:', type(ws.cell(11, to_col).value))

# Ambulance
amb_rows = [r for r in range(11, ws.max_row + 1) if 'AMBULANCE' in str(ws.cell(r, 4).value)]
print('\nAmbulance in Silver_6x:')
for r in amb_rows[:4]:
    print(f"  Row {r}: {ws.cell(r, 4).value} | {ws.cell(r, st_col).value} {ws.cell(r, amt_col).value}")

# OPH services (should be 30% per Austin CT Rows 27, 30, 36, 38)
oph_rows = [r for r in range(11, ws.max_row + 1) if any(x in str(ws.cell(r, 4).value) for x in ['SURGERY_OPH', 'CT_SCANS_OPH', 'MRI_MRA_OPH', 'X_RAY_OPH', 'ULTRASOUND_OPH', 'DIAG_PROC_TEST_OPH'])]
print('\nSample OPH services in Silver_6x:')
for r in oph_rows[:8]:
    print(f"  Row {r}: {ws.cell(r, 4).value} | {ws.cell(r, st_col).value} {ws.cell(r, amt_col).value}")

# Referral counts
ref_req_vals = {}
is_ref_vals = {}
for r in range(11, ws.max_row + 1):
    v1 = ws.cell(r, ref_req_col).value
    v2 = ws.cell(r, is_ref_col).value
    ref_req_vals[v1] = ref_req_vals.get(v1, 0) + 1
    is_ref_vals[v2] = is_ref_vals.get(v2, 0) + 1

print(f'\nCol 61 Is Referral Required: {ref_req_vals}')
print(f'Col 67 IsReferral: {is_ref_vals}')
