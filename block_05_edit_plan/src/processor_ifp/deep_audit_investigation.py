import openpyxl
import pandas as pd
from collections import defaultdict

plans = [
    {
        'name': 'Gold 1A',
        'app_path': r'C:\Users\HP\Downloads\Approved_Harbor_Health_Gold_1A_HH_Review_11_5_26 Updates from HAX.xlsx',
        'gen_path': r'C:\Users\HP\Downloads\modular_pipeline\modular_pipeline\data\outputs\harbor_health\Harbor_Health_Gold_1A_2027_Grid.xlsx',
        'net': 'HHIFPTX_PAR'
    },
    {
        'name': 'Gold 1AS',
        'app_path': r'C:\Users\HP\Downloads\Approved_Harbor_Health_Gold_1AS_Grid_HH_Review_11_8_26_Corrections needed.xlsx',
        'gen_path': r'C:\Users\HP\Downloads\modular_pipeline\modular_pipeline\data\outputs\harbor_health\Harbor_Health_Gold_1AS_2027_Grid.xlsx',
        'net': 'HHIFPTX_PAR'
    },
    {
        'name': 'Silver 4A',
        'app_path': r'C:\Users\HP\Downloads\Approved_Harbor_Health_Silver_4A_Grid_11_8_26.xlsx',
        'gen_path': r'C:\Users\HP\Downloads\modular_pipeline\modular_pipeline\data\outputs\harbor_health\Harbor_Health_Silver_4A_2027_Grid.xlsx',
        'net': 'HHIFPTX_PAR'
    }
]

for p in plans:
    p_name = p['name']
    print('=' * 80)
    print(f'DEEP AUDIT FOR: {p_name}')
    print('=' * 80)
    wb_app = openpyxl.load_workbook(p['app_path'], data_only=True)
    wb_gen = openpyxl.load_workbook(p['gen_path'], data_only=True)
    ws_app = wb_app[p['net']]
    ws_gen = wb_gen[p['net']]
    
    # get app headers at row 10
    app_headers = {}
    for c in range(1, ws_app.max_column + 1):
        v = ws_app.cell(10, c).value
        if v:
            app_headers[str(v).strip()] = c
            
    # get gen headers at row 10
    gen_headers = {}
    for c in range(1, ws_gen.max_column + 1):
        v = ws_gen.cell(10, c).value
        if v:
            gen_headers[str(v).strip()] = c
            
    print(f'Approved Header Count: {len(app_headers)}')
    print(f'Generated Header Count: {len(gen_headers)}')
    
    # Which approved columns are missing from generated?
    missing_cols = [h for h in app_headers if h not in gen_headers]
    print(f'\nColumns in Approved MISSING from Generated ({len(missing_cols)}):')
    for mc in missing_cols:
        print(f'  - {mc}')
        
    # For common columns, check row-level match
    common_cols = [h for h in app_headers if h in gen_headers]
    print(f'\nCommon Columns Present in Both ({len(common_cols)}):')
    
    # Map occurrences in both
    def load_rows(ws, hmap):
        dcol = hmap.get('DETERMINANT ID')
        ocol = hmap.get('Order')
        data = {}
        for r in range(11, ws.max_row + 1):
            did = ws.cell(r, dcol).value if dcol else None
            if not did:
                continue
            did = str(did).strip()
            ord_v = ws.cell(r, ocol).value if ocol else 1
            try:
                ord_v = int(ord_v)
            except:
                ord_v = 1
            row_dict = {}
            for h, c in hmap.items():
                val = ws.cell(r, c).value
                row_dict[h] = val
            data[(did, ord_v)] = row_dict
        return data

    rows_app = load_rows(ws_app, app_headers)
    rows_gen = load_rows(ws_gen, gen_headers)
    
    print(f'Approved Occurrences: {len(rows_app)}')
    print(f'Generated Occurrences: {len(rows_gen)}')
    
    # Compare each common column
    print('\nField-by-Field Match on Common Columns:')
    for col in common_cols:
        if col in ['Row', 'DETERMINANT ID', 'Order']:
            continue
        matches = 0
        mismatches = []
        for k, r_app in rows_app.items():
            if k in rows_gen:
                r_gen = rows_gen[k]
                v_app = str(r_app.get(col, '')).strip() if r_app.get(col) is not None else ''
                v_gen = str(r_gen.get(col, '')).strip() if r_gen.get(col) is not None else ''
                if v_app.lower() in ['none', 'nan']: v_app = ''
                if v_gen.lower() in ['none', 'nan']: v_gen = ''
                # normalise floats
                try:
                    f_a = float(v_app)
                    f_g = float(v_gen)
                    is_match = (abs(f_a - f_g) < 1e-4)
                except:
                    is_match = (v_app.lower() == v_gen.lower())
                if is_match:
                    matches += 1
                else:
                    mismatches.append((k, v_app, v_gen))
            else:
                mismatches.append((k, r_app.get(col), 'MISSING_ROW'))
        total_k = len(rows_app)
        pct = (matches / total_k * 100) if total_k > 0 else 0
        print(f'  {col:<35}: {matches}/{total_k} ({pct:.1f}%) -- {len(mismatches)} diffs')
        if len(mismatches) > 0 and len(mismatches) <= 3:
            for m in mismatches:
                print(f'      {m[0]}: Approved={repr(m[1])} vs Generated={repr(m[2])}')
        elif len(mismatches) > 3:
            for m in mismatches[:2]:
                print(f'      {m[0]}: Approved={repr(m[1])} vs Generated={repr(m[2])}')
            print(f'      ... and {len(mismatches)-2} more')
