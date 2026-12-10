import openpyxl

g1a_file = r'data/outputs/harbor_health/Harbor_Health_Gold_1A_2027_Grid.xlsx'
wb = openpyxl.load_workbook(g1a_file, data_only=True)

ws_par = wb['HHIFPTX_PAR']
ws_nonpar = wb['HHTX_NONPAR']
ws_fh = wb['HHIFPFHTX_PAR']

h_idx = {ws_par.cell(10, c).value: c for c in range(1, 65)}

print("=== AUDIT OF GOLD 1A AGAINST NOV 16 SME REVIEW CORRECTIONS (C1-C12) ===")

# C1 & C2: NONPAR Authorization
nonpar_auth_yes = sum(1 for r in range(11, 449) if ws_nonpar.cell(r, h_idx['Authorization Required (Y/N)']).value == 'Yes')
nonpar_auth_amt_0 = sum(1 for r in range(11, 449) if ws_nonpar.cell(r, h_idx['Authorization Required (Y/N)']).value == 'Yes' and ws_nonpar.cell(r, h_idx['Authorization Amount ($)']).value == 0)
nonpar_dme_2000 = sum(1 for r in range(11, 449) if ws_nonpar.cell(r, h_idx['Authorization Amount ($)']).value == 2000)
par_dme_2000 = sum(1 for r in range(11, 449) if ws_par.cell(r, h_idx['Authorization Amount ($)']).value == 2000)
print(f"C1: NONPAR Auth Required = Yes count: {nonpar_auth_yes} (Expected: 388, all non-emergent)")
print(f"C1: NONPAR Auth Amount = $0 count:     {nonpar_auth_amt_0} (Expected: 388)")
print(f"C2: NONPAR Auth Amount = $2,000 count: {nonpar_dme_2000} (Expected: 0 - 2000 removed from NONPAR)")
print(f"C2: PAR Auth Amount = $2,000 count:    {par_dme_2000} (Expected: 17 on DME/orthotics)")

# C3: Limit Per Type
lim_cal_yr = sum(1 for r in range(11, 449) if ws_par.cell(r, h_idx['Primary Limit Value Per Type']).value == 'Calendar Year')
lim_legacy = sum(1 for r in range(11, 449) if ws_par.cell(r, h_idx['Primary Limit Value Per Type']).value in ['Benefit Period', 'Year'])
print(f"C3: Primary Limit Per Type = Calendar Year: {lim_cal_yr} | Legacy Benefit Period/Year: {lim_legacy} (Expected: 0)")

# C4: Visit Capture Grouped Networks
bad_vc_nets = sum(1 for r in range(11, 449) if any(x in str(ws_par.cell(r, h_idx['Visit Capture Grouped Networks']).value) for x in ['OPTUM_PAR', 'KINDBODY_PAR', 'GREEN_IMAGING_PAR']))
print(f"C4: Vendor Networks in Visit Capture: {bad_vc_nets} (Expected: 0)")

# C6: Quantity Basis
qb_per_visit = sum(1 for r in range(11, 449) if ws_par.cell(r, h_idx['Quantity Basis']).value == 'Per Visit')
print(f"C6: Quantity Basis = Per Visit count: {qb_per_visit} (Expected: 25)")

# C7: Vision Limits
vis_exam_row = [r for r in range(11, 449) if ws_par.cell(r, h_idx['DETERMINANT ID']).value == 'VISION_PEDIATRIC_ROUTINE_EXAM'][0]
lim_val = ws_par.cell(vis_exam_row, h_idx['Primary Limit Value']).value
lim_type = ws_par.cell(vis_exam_row, h_idx['Primary Limit Type']).value
lim_p_val = ws_par.cell(vis_exam_row, h_idx['Primary Limit Value Per Value']).value
lim_p_type = ws_par.cell(vis_exam_row, h_idx['Primary Limit Value Per Type']).value
print(f"C7: Pediatric Routine Vision Exam Limit: {lim_val} {lim_type} per {lim_p_val} {lim_p_type} (Expected: 1 Visits per 1 Calendar Year)")

# C8: Pay Actions
chemo_pa = [ws_nonpar.cell(r, h_idx['Pay Actions']).value for r in range(11, 449) if 'CHEMO' in str(ws_nonpar.cell(r, 1).value)]
print(f"C8: Chemo Pay Actions: {set(chemo_pa)} (Expected: {{None}})")

# C10: Plan Code Formatting
pcode_vals = set(ws_par.cell(r, h_idx['Plan Code']).value for r in range(11, 449))
print(f"C10: Plan Code values across all rows: {pcode_vals} (Expected: {{'Gold_1A'}})")

# C11: System Order
sys_order_vals = set(ws_par.cell(r, h_idx['System Order']).value for r in range(11, 449))
print(f"C11: System Order values across all rows: {sys_order_vals} (Expected: {{'Deductible/Copay'}})")

# C12: Stacking
unstacked_covered_amts = sum(1 for r in range(11, 449) if ws_par.cell(r, h_idx['Status']).value == 'Covered' and ws_par.cell(r, h_idx['Amount ($)']).value not in [0, None, '0', 'None'] and (ws_par.cell(r, h_idx['Copay Stacking']).value != 'Yes' or ws_par.cell(r, h_idx['Coinsurance Stacking']).value != 'Yes'))
print(f"C12: Covered rows with Amount > 0 missing Stacking: {unstacked_covered_amts} (Expected: 0)")
