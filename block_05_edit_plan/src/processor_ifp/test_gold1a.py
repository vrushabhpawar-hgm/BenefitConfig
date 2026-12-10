import sys
sys.path.insert(0, '.')
import openpyxl
from src.processor_ifp.grid_generation_agent import HarborHealthGridGeneratorAgent
from src.processor_ifp.discrepancy_auditor import extract_sheet_rows_from_ws, normalize_val

agent = HarborHealthGridGeneratorAgent()

# Let's test generating Gold 1A and compare directly against Approved
code = 'Gold_1A'
name = 'Harbor Health Gold 1A'
baseline_path = r'C:\Users\HP\Downloads\IFP101.xls'

# Run generator
out_path, idx_path = agent.generate_grid_for_plan(code, name, baseline_path)
print(f'Generated: {out_path}')

# Now audit Gold 1A cell-by-cell
wb_app = openpyxl.load_workbook(r'C:\Users\HP\Downloads\Approved_Harbor_Health_Gold_1A_HH_Review_11_5_26 Updates from HAX.xlsx', data_only=True)
wb_gen = openpyxl.load_workbook(out_path, data_only=True)

target_nets = ['HHIFPTX_PAR', 'HHTX_NONPAR', 'HHIFPFHTX_PAR']

total_cells = 0
matching_cells = 0
mismatches_by_col = {}

for net in target_nets:
    h_app, rows_app = extract_sheet_rows_from_ws(wb_app[net])
    h_gen, rows_gen = extract_sheet_rows_from_ws(wb_gen[net])
    
    map_app = {(r['DETERMINANT ID'], normalize_val(r['Order'])): r for r in rows_app}
    map_gen = {(r['DETERMINANT ID'], normalize_val(r['Order'])): r for r in rows_gen}
    
    net_mismatches = 0
    net_cells = len(rows_app) * 64
    total_cells += net_cells
    
    for k, r_app in map_app.items():
        r_gen = map_gen.get(k)
        if not r_gen:
            net_mismatches += 64
            continue
        for col in r_app:
            if col.startswith('_'): continue
            v_a = normalize_val(r_app[col])
            v_g = normalize_val(r_gen.get(col))
            if v_a != v_g:
                net_mismatches += 1
                mismatches_by_col[col] = mismatches_by_col.get(col, 0) + 1
                
    net_matches = net_cells - net_mismatches
    matching_cells += net_matches
    print(f'Sheet {net}: {net_matches}/{net_cells} matching ({net_matches/net_cells*100:.2f}%) | Mismatches: {net_mismatches}')

print(f'\nTOTAL GOLD 1A: {matching_cells}/{total_cells} ({matching_cells/total_cells*100:.2f}%)')
print('Top mismatch columns in Gold 1A:')
for col, cnt in sorted(mismatches_by_col.items(), key=lambda x: x[1], reverse=True)[:15]:
    print(f'  {col}: {cnt}')
