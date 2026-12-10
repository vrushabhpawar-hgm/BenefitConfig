import openpyxl
from collections import defaultdict

# Load the 3 Jen plans
files = {
    'S5A': r'C:\Users\HP\Downloads\Harbor_Health_Silver_5A_Grid_JenCreated.xlsx',
    'S5AS': r'C:\Users\HP\Downloads\Harbor_Health_Silver_5AS_Grid_JenCreated.xlsx',
    'S6AS': r'C:\Users\HP\Downloads\Harbor_Health_Silver_6AS_Grid_JenCreated.xlsx'
}
wbs = {k: openpyxl.load_workbook(v, data_only=True) for k, v in files.items()}

# Extract the universal 438-row template dictionary
template_rows = []
ws_ref = wbs['S5AS']['HHIFPTX_PAR']
headers = [ws_ref.cell(10, c).value for c in range(1, 65)]
h_idx = {h: i + 1 for i, h in enumerate(headers)}

for r in range(11, 449):
    row_dict = {h: ws_ref.cell(r, h_idx[h]).value for h in headers}
    template_rows.append(row_dict)

print(f"Loaded universal 438-row template with {len(headers)} columns.")
print("Sample row 1:", template_rows[0]['DETERMINANT ID'])
print("Sample row 424:", template_rows[413]['DETERMINANT ID'])
print("Sample row 425:", template_rows[414]['DETERMINANT ID'])
