import os
import re
import sys
from pathlib import Path
PROJECT_ROOT = Path(__file__).resolve().parent.parent.parent
import sys
sys.path.insert(0, str(PROJECT_ROOT))

from collections import defaultdict
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import pandas as pd
from src.processor_ifp.grid_generation_agent import (
    HarborHealthGridGeneratorAgent,
    REVIEW_GRID_HEADERS,
    OUTPUT_DIR
)

def run_audit():
    agent = HarborHealthGridGeneratorAgent()
    
    plans = [
        {
            'code': 'Gold_1A',
            'name': 'Harbor Health Gold 1A',
            'baseline': r'C:\Users\HP\Downloads\IFP101.xls',
            'approved': r'C:\Users\HP\Downloads\Approved_Harbor_Health_Gold_1A_HH_Review_11_5_26 Updates from HAX.xlsx'
        },
        {
            'code': 'Gold_1AS',
            'name': 'Harbor Health Gold 1AS',
            'baseline': r'C:\Users\HP\Downloads\IFP401.xlsx',
            'approved': r'C:\Users\HP\Downloads\Approved_Harbor_Health_Gold_1AS_Grid_HH_Review_11_8_26_Corrections needed.xlsx'
        },
        {
            'code': 'Silver_4A',
            'name': 'Harbor Health Silver 4A',
            'baseline': r'C:\Users\HP\Downloads\IFP204.xlsx',
            'approved': r'C:\Users\HP\Downloads\Approved_Harbor_Health_Silver_4A_Grid_11_8_26.xlsx'
        }
    ]
    
    all_mismatches = []
    
    for p in plans:
        p_code = p['code']
        p_name = p['name']
        print(f"\n[Audit] Generating and Auditing: {p_name} ({p_code})...")
        out_multitab, _ = agent.generate_grid_for_plan(p_code, p_name, p['baseline'])
        
        # Load generated
        wb_gen = openpyxl.load_workbook(out_multitab, data_only=True)
        ws_gen = wb_gen['HHIFPTX_PAR']
        
        gen_col_map = {}
        for c in range(5, ws_gen.max_column + 1):
            val = ws_gen.cell(10, c).value
            if val: gen_col_map[str(val).strip()] = c
            
        gen_rows = {}
        d_col = gen_col_map['DETERMINANT ID']
        o_col = gen_col_map['Order']
        for r in range(11, ws_gen.max_row + 1):
            did = ws_gen.cell(r, d_col).value
            if not did: continue
            ord_v = ws_gen.cell(r, o_col).value or 1
            try: ord_v = int(ord_v)
            except: ord_v = 1
            gen_rows[(str(did).strip(), ord_v)] = {h: ws_gen.cell(r, c).value for h, c in gen_col_map.items()}
            
        # Load approved
        wb_app = openpyxl.load_workbook(p['approved'], data_only=True)
        ws_app = wb_app['HHIFPTX_PAR']
        
        app_col_map = {}
        for c in range(1, ws_app.max_column + 1):
            val = ws_app.cell(10, c).value
            if val: app_col_map[str(val).strip()] = c
            
        app_rows = {}
        d_col_a = app_col_map['DETERMINANT ID']
        o_col_a = app_col_map['Order']
        for r in range(11, ws_app.max_row + 1):
            did = ws_app.cell(r, d_col_a).value
            if not did: continue
            ord_v = ws_app.cell(r, o_col_a).value or 1
            try: ord_v = int(ord_v)
            except: ord_v = 1
            app_rows[(str(did).strip(), ord_v)] = {h: ws_app.cell(r, c).value for h, c in app_col_map.items()}
            
        for key, gr in gen_rows.items():
            ar = app_rows.get(key)
            if not ar:
                all_mismatches.append({
                    'Plan Code': p_code,
                    'Plan Name': p_name,
                    'Network': 'HHIFPTX_PAR',
                    'Determinant ID': key[0],
                    'Order': key[1],
                    'Field Name': 'ROW_EXISTENCE',
                    'Approved Value': 'MISSING_IN_APPROVED',
                    'Generated Value': 'EXISTS',
                    'Discrepancy Category': 'New Determinant Occurrence'
                })
                continue
                
            for col in REVIEW_GRID_HEADERS:
                va = ar.get(col)
                vg = gr.get(col)
                
                sa = str(va).strip() if va is not None else ''
                sg = str(vg).strip() if vg is not None else ''
                if sa.lower() in ['none', 'nan']: sa = ''
                if sg.lower() in ['none', 'nan']: sg = ''
                
                is_match = False
                try:
                    fa = float(sa)
                    fg = float(sg)
                    is_match = (abs(fa - fg) < 1e-4)
                except:
                    is_match = (sa.lower() == sg.lower())
                    
                if not is_match:
                    cat = 'Other'
                    if 'Amount' in col: cat = 'Cost Share Amount'
                    elif 'Share Type' in col: cat = 'Share Type'
                    elif 'Deductible' in col: cat = 'Deductible Applicability'
                    elif 'Claim Form' in col: cat = 'Claim Form Type'
                    elif 'Auth' in col: cat = 'Prior Authorization'
                    elif 'Limit' in col: cat = 'Primary/Secondary Limit'
                    elif 'Reason' in col or 'Action' in col: cat = 'Adjudication Rule'
                    elif 'Referral' in col: cat = 'Referral Flag'
                    
                    all_mismatches.append({
                        'Plan Code': p_code,
                        'Plan Name': p_name,
                        'Network': 'HHIFPTX_PAR',
                        'Determinant ID': key[0],
                        'Order': key[1],
                        'Field Name': col,
                        'Approved Value': sa,
                        'Generated Value': sg,
                        'Discrepancy Category': cat
                    })
                    
    # Write mismatch report
    mismatch_path = OUTPUT_DIR / "Harbor_Health_2027_Grid_Mismatch_Report.xlsx"
    df_mismatches = pd.DataFrame(all_mismatches)
    with pd.ExcelWriter(mismatch_path, engine='openpyxl') as writer:
        df_mismatches.to_excel(writer, sheet_name='All Discrepancies', index=False)
        if len(df_mismatches) > 0:
            summary = df_mismatches.groupby(['Plan Code', 'Field Name', 'Discrepancy Category']).size().reset_index(name='Mismatch Count')
            summary.to_excel(writer, sheet_name='Discrepancy Summary', index=False)
            
    print("\n" + "=" * 80)
    print(f"AUDIT COMPLETE. Mismatch report written to: {mismatch_path}")
    print(f"Total Discrepancies Across All Plans & 64 Fields: {len(all_mismatches)}")
    print("=" * 80)

if __name__ == '__main__':
    run_audit()
