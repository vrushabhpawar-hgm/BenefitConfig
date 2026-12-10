import os
import re
import sys
from pathlib import Path
import openpyxl
import pandas as pd

PROJECT_ROOT = Path(r"C:\Users\HP\Downloads\modular_pipeline\modular_pipeline")
sys.path.insert(0, str(PROJECT_ROOT))

from src.processor_ifp.grid_generation_agent import HarborHealthGridGeneratorAgent

def run_end_to_end_and_audit():
    print("=" * 80)
    print("1. RUNNING END-TO-END BENEFIT GRID GENERATION")
    print("=" * 80)
    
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
    
    generated_files = {}
    for p in plans:
        multitab, unified = agent.generate_grid_for_plan(
            plan_code=p['code'],
            plan_name=p['name'],
            baseline_file_path=p['baseline']
        )
        generated_files[p['code']] = multitab

    print("\n" + "=" * 80)
    print("2. COMPLETE FIELD-BY-FIELD MISMATCH AUDIT AGAINST APPROVED GRIDS")
    print("=" * 80)
    
    for p in plans:
        p_code = p['code']
        p_name = p['name']
        app_path = p['approved']
        gen_path = generated_files[p_code]
        
        print(f"\n--------------------------------------------------------------------------------")
        print(f"AUDITING PLAN: {p_name} ({p_code})")
        print(f"  Approved Reference:  {app_path}")
        print(f"  Generated 2027 Grid: {gen_path}")
        print(f"--------------------------------------------------------------------------------")
        
        wb_app = openpyxl.load_workbook(app_path, data_only=True)
        wb_gen = openpyxl.load_workbook(gen_path, data_only=True)
        
        # Test on primary operational network HHIFPTX_PAR
        sname = 'HHIFPTX_PAR'
        if sname not in wb_app.sheetnames or sname not in wb_gen.sheetnames:
            print(f"Network {sname} not found in sheets!")
            continue
            
        ws_app = wb_app[sname]
        ws_gen = wb_gen[sname]
        
        # Find header rows dynamically
        def get_header_map(ws):
            for r in range(1, 15):
                for c in range(1, ws.max_column + 1):
                    val = str(ws.cell(r, c).value or '').strip()
                    if val == 'DETERMINANT ID':
                        col_map = {}
                        for col in range(1, ws.max_column + 1):
                            hdr = str(ws.cell(r, col).value or '').strip()
                            if hdr:
                                col_map[hdr] = col
                        return r, col_map
            return None, {}
            
        hr_app, map_app = get_header_map(ws_app)
        hr_gen, map_gen = get_header_map(ws_gen)
        
        # Extract rows
        def extract_grid(ws, hr, cmap):
            res = {}
            for r in range(hr + 1, ws.max_row + 1):
                did = ws.cell(r, cmap['DETERMINANT ID']).value
                if not did:
                    continue
                did = str(did).strip()
                
                ord_v = ws.cell(r, cmap.get('Order', 10)).value or 1
                try:
                    ord_v = int(ord_v)
                except:
                    ord_v = 1
                    
                amt = ws.cell(r, cmap.get('Amount ($)', 15)).value
                try:
                    amt = float(amt) if amt is not None else 0.0
                except:
                    amt = 0.0
                    
                st = str(ws.cell(r, cmap.get('Share Type', 11)).value or '').strip()
                
                raw_ded = ws.cell(r, cmap.get('Applies to Plan Deductible', 4)).value
                ded = 'Yes' if str(raw_ded or '').strip().upper() == 'YES' else 'No'
                
                raw_moop = ws.cell(r, cmap.get('Applies to Plan MOOP', 5)).value
                moop = 'Yes' if str(raw_moop or '').strip().upper() == 'YES' else 'No'
                
                stat = str(ws.cell(r, cmap.get('Status', 18)).value or '').strip()
                claim = str(ws.cell(r, cmap.get('Claim Form Type', 16)).value or '').strip()
                
                res[(did, ord_v)] = {
                    'amt': amt,
                    'st': st,
                    'ded': ded,
                    'moop': moop,
                    'status': stat,
                    'claim': claim
                }
            return res
            
        d_app = extract_grid(ws_app, hr_app, map_app)
        d_gen = extract_grid(ws_gen, hr_gen, map_gen)
        
        common_keys = sorted(list(set(d_app.keys()).intersection(set(d_gen.keys()))))
        all_app_keys = set(d_app.keys())
        all_gen_keys = set(d_gen.keys())
        
        missing_in_gen = sorted(list(all_app_keys - all_gen_keys))
        extra_in_gen = sorted(list(all_gen_keys - all_app_keys))
        
        if missing_in_gen:
            print(f"  Missing Occurrences in Generated ({len(missing_in_gen)}): {missing_in_gen}")
        if extra_in_gen:
            print(f"  Extra Occurrences in Generated ({len(extra_in_gen)}): {extra_in_gen}")
            
        field_mismatches = []
        amt_diffs = []
        ded_diffs = []
        st_diffs = []
        moop_diffs = []
        stat_diffs = []
        
        for k in common_keys:
            a = d_app[k]
            g = d_gen[k]
            diff_list = []
            
            if a['amt'] != g['amt']:
                diff_list.append(f"Amount [Approved=${a['amt']:g} vs Generated=${g['amt']:g}]")
                amt_diffs.append((k[0], k[1], a['amt'], g['amt']))
                
            if a['st'].upper() != g['st'].upper():
                diff_list.append(f"ShareType [Approved='{a['st']}' vs Generated='{g['st']}']")
                st_diffs.append((k[0], k[1], a['st'], g['st']))
                
            if a['ded'] != g['ded']:
                diff_list.append(f"Deductible [Approved='{a['ded']}' vs Generated='{g['ded']}']")
                ded_diffs.append((k[0], k[1], a['ded'], g['ded']))
                
            if a['moop'] != g['moop']:
                diff_list.append(f"MOOP [Approved='{a['moop']}' vs Generated='{g['moop']}']")
                moop_diffs.append((k[0], k[1], a['moop'], g['moop']))
                
            if a['status'].upper() != g['status'].upper():
                diff_list.append(f"Status [Approved='{a['status']}' vs Generated='{g['status']}']")
                stat_diffs.append((k[0], k[1], a['status'], g['status']))
                
            if diff_list:
                field_mismatches.append((k[0], k[1], diff_list))
                
        tot = len(common_keys)
        print(f"\nAUDIT METRICS FOR {p_name} ({sname}):")
        print(f"  Total Occurrences Audited: {tot}")
        print(f"  Exact Identical Occurrences: {tot - len(field_mismatches)} / {tot} ({(tot - len(field_mismatches))/tot*100:.2f}%)")
        print(f"  Amount Match:     {tot - len(amt_diffs)} / {tot} ({(tot - len(amt_diffs))/tot*100:.2f}%)")
        print(f"  Deductible Match: {tot - len(ded_diffs)} / {tot} ({(tot - len(ded_diffs))/tot*100:.2f}%)")
        print(f"  Share Type Match: {tot - len(st_diffs)} / {tot} ({(tot - len(st_diffs))/tot*100:.2f}%)")
        print(f"  Status Match:     {tot - len(stat_diffs)} / {tot} ({(tot - len(stat_diffs))/tot*100:.2f}%)")
        print(f"  MOOP Match:       {tot - len(moop_diffs)} / {tot} ({(tot - len(moop_diffs))/tot*100:.2f}%)")
        
        print(f"\n--- DETAILED MISMATCH BREAKDOWN FOR {p_name} ({len(field_mismatches)} occurrences have differences) ---")
        
        if amt_diffs:
            print(f"\n  [AMOUNT MISMATCHES ({len(amt_diffs)})]:")
            for did, ord_v, app_val, gen_val in amt_diffs:
                print(f"    - {did} (Order {ord_v}): Approved=${app_val:g} | Generated=${gen_val:g}")
                
        if st_diffs:
            print(f"\n  [SHARE TYPE MISMATCHES ({len(st_diffs)})]:")
            for did, ord_v, app_val, gen_val in st_diffs:
                print(f"    - {did} (Order {ord_v}): Approved='{app_val}' | Generated='{gen_val}'")
                
        if ded_diffs:
            print(f"\n  [DEDUCTIBLE APPLIES MISMATCHES ({len(ded_diffs)})]:")
            for did, ord_v, app_val, gen_val in ded_diffs:
                print(f"    - {did} (Order {ord_v}): Approved='{app_val}' | Generated='{gen_val}'")
                
        if moop_diffs:
            print(f"\n  [MOOP APPLIES MISMATCHES ({len(moop_diffs)})]:")
            for did, ord_v, app_val, gen_val in moop_diffs:
                print(f"    - {did} (Order {ord_v}): Approved='{app_val}' | Generated='{gen_val}'")

if __name__ == '__main__':
    run_end_to_end_and_audit()
