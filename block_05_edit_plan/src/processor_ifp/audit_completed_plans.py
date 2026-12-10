import sys
sys.path.insert(0, '.')
import openpyxl
from collections import defaultdict, Counter
from src.processor_ifp.discrepancy_auditor import extract_sheet_rows_from_ws, normalize_val, REVIEW_GRID_HEADERS

plans = [
    {
        'code': 'Gold_1A',
        'name': 'Harbor Health Gold 1A',
        'app_path': r'C:\Users\HP\Downloads\Approved_Harbor_Health_Gold_1A_HH_Review_11_5_26 Updates from HAX.xlsx',
        'gen_path': r'data/outputs/harbor_health/Harbor_Health_Gold_1A_2027_Grid.xlsx',
        'base_path': r'C:\Users\HP\Downloads\IFP101.xls'
    },
    {
        'code': 'Gold_1AS',
        'name': 'Harbor Health Gold 1AS',
        'app_path': r'C:\Users\HP\Downloads\Approved_Harbor_Health_Gold_1AS_Grid_HH_Review_11_8_26_Corrections needed.xlsx',
        'gen_path': r'data/outputs/harbor_health/Harbor_Health_Gold_1AS_2027_Grid.xlsx',
        'base_path': r'C:\Users\HP\Downloads\IFP401.xlsx'
    }
]

target_nets = ['HHIFPTX_PAR', 'HHTX_NONPAR', 'HHIFPFHTX_PAR']

for p in plans:
    print('=' * 90)
    print(f"PLAN AUDIT: {p['name']} ({p['code']})")
    print('=' * 90)
    
    wb_app = openpyxl.load_workbook(p['app_path'], data_only=True)
    wb_gen = openpyxl.load_workbook(p['gen_path'], data_only=True)
    
    total_cells = 0
    matched_cells = 0
    mismatches = []
    
    for net in target_nets:
        if net not in wb_app.sheetnames or net not in wb_gen.sheetnames:
            print(f"  Missing sheet {net}")
            continue
            
        _, r_app = extract_sheet_rows_from_ws(wb_app[net])
        _, r_gen = extract_sheet_rows_from_ws(wb_gen[net])
        
        m_app = {(r['DETERMINANT ID'], normalize_val(r['Order'])): r for r in r_app}
        m_gen = {(r['DETERMINANT ID'], normalize_val(r['Order'])): r for r in r_gen}
        
        net_total = len(r_app) * 64
        net_mismatch = 0
        total_cells += net_total
        
        for k, row_a in m_app.items():
            row_g = m_gen.get(k)
            if not row_g:
                net_mismatch += 64
                continue
            for col in REVIEW_GRID_HEADERS:
                v_a = normalize_val(row_a.get(col))
                v_g = normalize_val(row_g.get(col))
                if v_a != v_g:
                    net_mismatch += 1
                    mismatches.append({
                        'net': net,
                        'did': k[0],
                        'order': k[1],
                        'col': col,
                        'v_app': row_a.get(col),
                        'v_gen': row_g.get(col),
                        'norm_a': v_a,
                        'norm_g': v_g
                    })
                    
        net_match = net_total - net_mismatch
        matched_cells += net_match
        print(f"  Network {net:15s}: {net_match:5d} / {net_total:5d} matching ({net_match/net_total*100:.2f}%) | Mismatches: {net_mismatch}")
        
    print(f"\n  OVERALL SCORE: {matched_cells} / {total_cells} matching ({matched_cells/total_cells*100:.2f}%)")
    print(f"  Total Cell Mismatches: {len(mismatches)}")
    
    # Column breakdown
    col_counts = Counter(m['col'] for m in mismatches)
    print("\n  MISMATCHES BY COLUMN:")
    for col, count in col_counts.most_common(20):
        print(f"    - {col:35s}: {count:4d} mismatches")
        
    # Sample mismatches for top columns
    print("\n  SAMPLE RAW MISMATCH VALUES (Approved vs Generated):")
    seen_cols = set()
    sample_count = 0
    for m in mismatches:
        col = m['col']
        if col not in seen_cols or col_counts[col] <= 5:
            seen_cols.add(col)
            print(f"    * [{m['net']}] {m['did']} (ord {m['order']}) -> Col '{m['col']}': Approved='{m['v_app']}' vs Generated='{m['v_gen']}'")
            sample_count += 1
            if sample_count >= 15:
                break
    print()
