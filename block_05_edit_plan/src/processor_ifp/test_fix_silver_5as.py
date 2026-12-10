import openpyxl

wb_jen = openpyxl.load_workbook(r'C:\Users\HP\Downloads\Harbor_Health_Silver_5AS_Grid_JenCreated.xlsx', data_only=True)
ws_j = wb_jen['HHIFPTX_PAR']

# Check how many rows match these DIDs in Jen's grid
prev_dids = [ws_j.cell(r, 1).value for r in range(11, ws_j.max_row+1) if any(ws_j.cell(r, 1).value.startswith(p) for p in ['PREV_SVCS_', 'CONTRACEPTION_', 'IMMUN_', 'PKU_', 'PREP_'])]
print('Total preventive occurrences in Jen:', len(prev_dids))

# Check Jen values for these preventive occurrences
for r in range(11, ws_j.max_row+1):
    did = ws_j.cell(r, 1).value
    if did in ['CONTRACEPTION_SVCS_COM', 'IMMUN_ADULT_COM', 'PKU_TESTING_SPEC_COM', 'PREP_HIV_COUNSELING']:
        print(f"DID: {did} | Share Type: {ws_j.cell(r, 21).value} | Amount: {ws_j.cell(r, 28).value} | Stacking: {ws_j.cell(r, 21).value}/{ws_j.cell(r, 22).value}")
