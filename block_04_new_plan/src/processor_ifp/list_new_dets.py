import sys
sys.path.insert(0, '.')
import openpyxl
from src.processor_ifp.discrepancy_auditor import extract_sheet_rows_from_ws
from src.processor_ifp.grid_generation_agent import HarborHealthGridGeneratorAgent

agent = HarborHealthGridGeneratorAgent()
b_store, _ = agent.load_baseline_full(r'C:\Users\HP\Downloads\IFP101.xls')

wb_app = openpyxl.load_workbook(r'C:\Users\HP\Downloads\Approved_Harbor_Health_Gold_1A_HH_Review_11_5_26 Updates from HAX.xlsx', data_only=True)
_, rows_app = extract_sheet_rows_from_ws(wb_app['HHIFPTX_PAR'])

baseline_keys = set(k[1] for k in b_store if k[0] == 'HHIFPTX_PAR')
app_keys = set(r['DETERMINANT ID'] for r in rows_app)

new_in_2027 = sorted(app_keys - baseline_keys)
print(f'Total newly added determinants in 2027 Approved Gold 1A: {len(new_in_2027)}')
for d in new_in_2027:
    r = next(r for r in rows_app if r['DETERMINANT ID'] == d)
    st = r.get('Share Type')
    amt = r.get('Amount ($)')
    pa = r.get('Authorization Required (Y/N)')
    name = r.get('Determinant Name')
    print(f'  {d} | Name: {name} | ST: {st} | Amt: {amt} | PA: {pa}')
