import openpyxl

target_dids = [
    'HH_EXPRESS_URGENT_CARE',
    'MENTAL_HEALTH_PHY_SVCS_1',
    'PCP_PHYS_SVCS_1',
    'APPLIED_BEHAVIOR_ANALYSIS_ABA_OPH',
    'PROSTHETIC_PROCEDURES_HH_1',
    'DIAG_COLONOSCOPY_SIGMOIDOSCOPY',
    'KINDBODY_DRUGS',
    'OPIOID_TREATMENT_SVCS_1',
    'QUALITY_MEASURES'
]

review_files = [
    ('Gold 1AS 11/8', 'C:/Users/HP/Downloads/Approved_Harbor_Health_Gold_1AS_Grid_HH_Review_11_8_26_Corrections needed.xlsx'),
    ('Gold 1A 11/5', 'C:/Users/HP/Downloads/Approved_Harbor_Health_Gold_1A_HH_Review_11_5_26 Updates from HAX.xlsx'),
    ('Silver 4A 11/8', 'C:/Users/HP/Downloads/Approved_Harbor_Health_Silver_4A_Grid_11_8_26.xlsx')
]

print("=== SEARCHING ALL REVIEW FILES FOR THE 12 DIVERGENT DETERMINANTS ===")

for label, fpath in review_files:
    wb = openpyxl.load_workbook(fpath) # loads comments too
    sheet = wb['HHIFPTX_PAR']
    headers = [sheet.cell(row=10, column=c).value for c in range(1, sheet.max_column+1)]
    did_col = headers.index('DETERMINANT ID') + 1 if 'DETERMINANT ID' in headers else 4
    
    for r in range(11, sheet.max_row+1):
        did = sheet.cell(row=r, column=did_col).value
        if did in target_dids:
            # check all review columns and cell comments across all columns in this row
            rev_cols_vals = {}
            for c in range(1, 6):
                val = sheet.cell(row=r, column=c).value
                h = headers[c-1] if c-1 < len(headers) else f'Col{c}'
                if val:
                    rev_cols_vals[h] = val
                    
            cell_comments = {}
            for c in range(1, sheet.max_column+1):
                cell = sheet.cell(row=r, column=c)
                if cell.comment:
                    cell_comments[headers[c-1]] = cell.comment.text
                    
            print(f"[{label}] Row {r} | DID: {did}")
            if rev_cols_vals:
                print(f"   Review Col Values: {rev_cols_vals}")
            else:
                print("   Review Col Values: NONE")
            if cell_comments:
                print(f"   Cell Comments: {cell_comments}")
