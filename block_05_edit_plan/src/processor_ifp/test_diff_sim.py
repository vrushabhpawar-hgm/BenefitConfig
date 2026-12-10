import pandas as pd
import openpyxl
import sys
sys.path.insert(0, '.')
from src.processor_ifp.discrepancy_auditor import extract_sheet_rows_from_ws

# Let's inspect how many mismatches remain on Gold 1A HHIFPTX_PAR when these business rules are applied!
app_file = r"C:\Users\HP\Downloads\Approved_Harbor_Health_Gold_1A_HH_Review_11_5_26 Updates from HAX.xlsx"
wb_a = openpyxl.load_workbook(app_file, data_only=True, read_only=True)
_, app_rows = extract_sheet_rows_from_ws(wb_a['HHIFPTX_PAR'])

gen_file = r"data/outputs/harbor_health/Harbor_Health_Gold_1A_2027_Grid.xlsx"
wb_g = openpyxl.load_workbook(gen_file, data_only=True, read_only=True)
_, gen_rows = extract_sheet_rows_from_ws(wb_g['HHIFPTX_PAR'])

diffs_current = 0
diffs_improved = 0

for ar, gr in zip(app_rows, gen_rows):
    did = ar.get('DETERMINANT ID')
    for col in ar.keys():
        if col.startswith('_'): continue
        va = ar.get(col)
        vg = gr.get(col)
        
        # normalize
        na = "" if va is None else str(va).strip()
        ng = "" if vg is None else str(vg).strip()
        
        if na != ng:
            diffs_current += 1
            
print(f"Current mismatches in Gold 1A HHIFPTX_PAR: {diffs_current} / 28032 cells")
