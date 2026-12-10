import sys
sys.path.insert(0, '.')
import openpyxl
from collections import defaultdict, Counter
from src.processor_ifp.discrepancy_auditor import extract_sheet_rows_from_ws

plans = [
    ('Gold 1A', r'C:\Users\HP\Downloads\Approved_Harbor_Health_Gold_1A_HH_Review_11_5_26 Updates from HAX.xlsx'),
    ('Gold 1AS', r'C:\Users\HP\Downloads\Approved_Harbor_Health_Gold_1AS_Grid_HH_Review_11_8_26_Corrections needed.xlsx'),
    ('Silver 4A', r'C:\Users\HP\Downloads\Approved_Harbor_Health_Silver_4A_Grid_11_8_26.xlsx'),
]

for p_name, path in plans:
    print('=' * 80)
    print(f'PLAN: {p_name}')
    wb = openpyxl.load_workbook(path, data_only=True)
    _, r_par = extract_sheet_rows_from_ws(wb['HHIFPTX_PAR'])
    _, r_non = extract_sheet_rows_from_ws(wb['HHTX_NONPAR'])
    _, r_fh = extract_sheet_rows_from_ws(wb['HHIFPFHTX_PAR'])
    
    m_par = {(r['DETERMINANT ID'], r['Order']): r for r in r_par}
    m_non = {(r['DETERMINANT ID'], r['Order']): r for r in r_non}
    m_fh = {(r['DETERMINANT ID'], r['Order']): r for r in r_fh}
    
    # Check what columns differ between PAR and NONPAR
    col_diffs = defaultdict(list)
    for k in m_par:
        if k in m_non:
            for c in m_par[k]:
                if c in ['_row_num', 'Network']: continue
                v_p = m_par[k][c]
                v_n = m_non[k][c]
                if v_p != v_n:
                    col_diffs[c].append((k, v_p, v_n))
                    
    print('  Columns differing between PAR and NONPAR:')
    for c, items in sorted(col_diffs.items(), key=lambda x: len(x[1]), reverse=True):
        print(f'    {c}: {len(items)} rows differ')
        # Show first 2 examples
        for eg in items[:2]:
            print(f'      eg: {eg[0][0]} (ord {eg[0][1]}): PAR="{eg[1]}" vs NONPAR="{eg[2]}"')

    # Check what columns differ between PAR and FHTX
    col_diffs_fh = defaultdict(list)
    for k in m_par:
        if k in m_fh:
            for c in m_par[k]:
                if c in ['_row_num', 'Network']: continue
                v_p = m_par[k][c]
                v_f = m_fh[k][c]
                if v_p != v_f:
                    col_diffs_fh[c].append((k, v_p, v_f))
                    
    print('\n  Columns differing between PAR and HHIFPFHTX_PAR:')
    for c, items in sorted(col_diffs_fh.items(), key=lambda x: len(x[1]), reverse=True):
        print(f'    {c}: {len(items)} rows differ')
        for eg in items[:2]:
            print(f'      eg: {eg[0][0]} (ord {eg[0][1]}): PAR="{eg[1]}" vs FHTX="{eg[2]}"')
