import sys
sys.path.insert(0, '.')
import openpyxl
from src.processor_ifp.discrepancy_auditor import extract_sheet_rows_from_ws

wb = openpyxl.load_workbook(r'C:\Users\HP\Downloads\Approved_Harbor_Health_Gold_1A_HH_Review_11_5_26 Updates from HAX.xlsx', data_only=True)
for net in ['HHIFPTX_PAR', 'HHTX_NONPAR', 'HHIFPFHTX_PAR']:
    _, rows = extract_sheet_rows_from_ws(wb[net])
    print(f'=== Net: {net} ===')
    for r in rows:
        did = r['DETERMINANT ID']
        if 'RADIOLOGY_DIAG_PROC' in did or 'SPEC_SURG_SVCS' in did:
            pa = r.get('Authorization Required (Y/N)')
            authamt = r.get('Authorization Amount ($)')
            st = r.get('Share Type')
            amt = r.get('Amount ($)')
            ord_v = r.get('Order')
            print(f'  {did} | ord={ord_v} | PA={pa} | authamt={authamt} | ST={st} | amt={amt}')
