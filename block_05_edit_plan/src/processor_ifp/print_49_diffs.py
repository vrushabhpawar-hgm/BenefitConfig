import openpyxl

wb_rep = openpyxl.load_workbook(r'C:\Users\HP\Downloads\Harbor_Health_Silver_6A_Full_Cell_by_Cell_Audit.xlsx', data_only=True)
ws_diff = wb_rep['Cell Discrepancies']

print(f"Total Discrepancies: {ws_diff.max_row - 1}")
print(f"{'Row':<5} | {'Col Name':<28} | {'DID':<35} | {'SME Val':<15} | {'Gen Val'}")
print('-' * 95)
for r in range(2, ws_diff.max_row + 1):
    row_num = ws_diff.cell(r, 1).value
    col_name = ws_diff.cell(r, 3).value
    did = ws_diff.cell(r, 4).value
    sme_v = ws_diff.cell(r, 5).value
    gen_v = ws_diff.cell(r, 6).value
    print(f"{row_num:<5} | {col_name:<28} | {did:<35} | {str(sme_v):<15} | {str(gen_v)}")
