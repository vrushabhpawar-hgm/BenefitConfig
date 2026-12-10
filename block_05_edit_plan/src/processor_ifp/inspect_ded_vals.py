import openpyxl, sys
sys.path.insert(0, '.')
from src.processor_ifp.discrepancy_auditor import extract_sheet_rows_from_ws

app_file = r"C:\Users\HP\Downloads\Approved_Harbor_Health_Gold_1A_HH_Review_11_5_26 Updates from HAX.xlsx"
wb_app = openpyxl.load_workbook(app_file, data_only=True, read_only=True)
ws_app = wb_app['HHIFPTX_PAR']
_, app_rows = extract_sheet_rows_from_ws(ws_app)

gen_file = r"data/outputs/harbor_health/Harbor_Health_Gold_1A_2027_Grid.xlsx"
wb_gen = openpyxl.load_workbook(gen_file, data_only=True, read_only=True)
ws_gen = wb_gen['HHIFPTX_PAR']
_, gen_rows = extract_sheet_rows_from_ws(ws_gen)

print("Approved 'Applies to Plan Deductible' sample values:")
for r in app_rows[:10]:
    print(f"  {r.get('DETERMINANT ID')}: raw={repr(r.get('Applies to Plan Deductible'))}")

print("\nGenerated 'Applies to Plan Deductible' sample values:")
for r in gen_rows[:10]:
    print(f"  {r.get('DETERMINANT ID')}: raw={repr(r.get('Applies to Plan Deductible'))}")
