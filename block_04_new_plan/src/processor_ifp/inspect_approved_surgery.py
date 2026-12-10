import openpyxl, sys
sys.path.insert(0, '.')
from src.processor_ifp.discrepancy_auditor import extract_sheet_rows_from_ws

app_file = r"C:\Users\HP\Downloads\Approved_Harbor_Health_Gold_1A_HH_Review_11_5_26 Updates from HAX.xlsx"
wb = openpyxl.load_workbook(app_file, data_only=True, read_only=True)
ws = wb['HHIFPTX_PAR']
_, rows = extract_sheet_rows_from_ws(ws)

for r in rows:
    did = str(r.get('DETERMINANT ID'))
    if any(k in did for k in ['SURGERY_OPH_1', 'SURGERY_ASC_FACILITY_1_TIER', 'SPEC_EVAL_MGMNT_OFF', 'PCP_EVAL_MGMNT_OFF']):
        print(f"Approved {did} (Order {r.get('Order')}): ShareType='{r.get('Share Type')}', Amount={r.get('Amount ($)')}, Ded='{r.get('Applies to Plan Deductible')}', Auth='{r.get('Authorization Required (Y/N)')}', Ref='{r.get('IsReferral')}'")
