import openpyxl
import pandas as pd

for fname, pname in [
    (r'C:\Users\HP\Downloads\IFP101.xls', 'IFP101'),
    (r'C:\Users\HP\Downloads\IFP401.xlsx', 'IFP401'),
    (r'C:\Users\HP\Downloads\IFP204.xlsx', 'IFP204')
]:
    if fname.endswith('.xls'):
        df = pd.read_csv(fname, sep='\t', encoding='utf-16le')
        df.columns = [c.replace('=', '').replace('"', '').strip() for c in df.columns]
        val_counts = df[df['Network'] == 'HHIFPTX_PAR']['Is Deductible'].value_counts(dropna=False)
    else:
        wb = openpyxl.load_workbook(fname, data_only=True)
        ws = wb.active
        hmap = {str(ws.cell(1, c).value or '').strip(): c for c in range(1, ws.max_column+1)}
        c_ded = hmap.get('Is Deductible')
        vals = [ws.cell(r, c_ded).value for r in range(2, ws.max_row+1) if ws.cell(r, hmap['Network']).value == 'HHIFPTX_PAR']
        val_counts = pd.Series(vals).value_counts(dropna=False)
    print(f'=== {pname} (HHIFPTX_PAR) Is Deductible values ===')
    print(val_counts)

print("\n--- In Approved Files ---")
for fname, pname in [
    (r'C:\Users\HP\Downloads\Approved_Harbor_Health_Gold_1A_HH_Review_11_5_26 Updates from HAX.xlsx', 'Approved Gold 1A'),
    (r'C:\Users\HP\Downloads\Approved_Harbor_Health_Gold_1AS_Grid_HH_Review_11_8_26_Corrections needed.xlsx', 'Approved Gold 1AS'),
    (r'C:\Users\HP\Downloads\Approved_Harbor_Health_Silver_4A_Grid_11_8_26.xlsx', 'Approved Silver 4A')
]:
    wb = openpyxl.load_workbook(fname, data_only=True)
    ws = wb['HHIFPTX_PAR']
    hmap = {str(ws.cell(10, c).value or '').strip(): c for c in range(1, ws.max_column+1)}
    c_ded = hmap.get('Applies to Plan Deductible')
    vals = [ws.cell(r, c_ded).value for r in range(11, ws.max_row+1)]
    print(f'=== {pname} (HHIFPTX_PAR) Applies to Plan Deductible ===')
    print(pd.Series(vals).value_counts(dropna=False))
