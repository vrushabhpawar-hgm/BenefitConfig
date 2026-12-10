"""
discrepancy_auditor.py
======================
Comprehensive 64-column cell-by-cell discrepancy audit engine for Harbor Health 2027 IFP plans.
Audits generated grids against the Approved reference grids:
- Gold 1A: Approved_Harbor_Health_Gold_1A_HH_Review_11_5_26 Updates from HAX.xlsx
- Gold 1AS: Approved_Harbor_Health_Gold_1AS_Grid_HH_Review_11_8_26_Corrections needed.xlsx
- Silver 4A: Approved_Harbor_Health_Silver_4A_Grid_11_8_26.xlsx

Generates full Excel mismatch workbook at:
data/outputs/harbor_health/Harbor_Health_2027_Grid_Mismatch_Report.xlsx
"""

import os
import re
import sys
from pathlib import Path
from collections import defaultdict, Counter
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import pandas as pd

PROJECT_ROOT = Path(r"c:\Users\HP\Downloads\modular_pipeline\modular_pipeline")
OUTPUT_DIR = PROJECT_ROOT / "data/outputs/harbor_health"
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

PLANS = [
    {
        'code': 'Gold_1A',
        'name': 'Harbor Health Gold 1A',
        'approved_path': Path(r"C:\Users\HP\Downloads\Approved_Harbor_Health_Gold_1A_HH_Review_11_5_26 Updates from HAX.xlsx"),
        'generated_path': OUTPUT_DIR / "Harbor_Health_Gold_1A_2027_Grid.xlsx",
    },
    {
        'code': 'Gold_1AS',
        'name': 'Harbor Health Gold 1AS',
        'approved_path': Path(r"C:\Users\HP\Downloads\Approved_Harbor_Health_Gold_1AS_Grid_HH_Review_11_8_26_Corrections needed.xlsx"),
        'generated_path': OUTPUT_DIR / "Harbor_Health_Gold_1AS_2027_Grid.xlsx",
    },
    {
        'code': 'Silver_4A',
        'name': 'Harbor Health Silver 4A',
        'approved_path': Path(r"C:\Users\HP\Downloads\Approved_Harbor_Health_Silver_4A_Grid_11_8_26.xlsx"),
        'generated_path': OUTPUT_DIR / "Harbor_Health_Silver_4A_2027_Grid.xlsx",
    },
]

REVIEW_GRID_HEADERS = [
    'DETERMINANT ID',
    'Determinant Name',
    'Applies to Plan Deductible',
    'Applies to Plan MOOP',
    'Plan Code',
    'Plan Name',
    'Network',
    'Benefit Determinant',
    'Benefit Grouping',
    'Rider',
    'In Life Time Max',
    'Life Time Max Amount ($)',
    'In Benefit Year Max',
    'In Benefit Year Max Amount ($)',
    'Deductible',
    'Deductible Amount ($)',
    'Out of Pocket',
    'Out of Pocket Amount ($)',
    'Include Spouse',
    'Include Dependent',
    'Copay Stacking',
    'Coinsurance Stacking',
    'Order',
    'Share Type',
    'Quantity Basis',
    'From',
    'To',
    'Amount ($)',
    'Limit',
    'System Order',
    'Frequency',
    'Claim Form Type',
    'Authorization Required (Y/N)',
    'Authorization Det',
    'Authorization Amount ($)',
    'Status',
    'Member Responsible (Y/N)',
    'Primary Limit Value',
    'Primary Limit Type',
    'Primary Limit Value Per Value',
    'Primary Limit Value Per Type',
    'Limit Condition And_Or',
    'Secondary Limit Value ',
    'Secondary Limit Type',
    'Secondary Limit Value Per Value',
    'Secondary Limit Value Per Type',
    'External Ben Capture-Benefit',
    'External Ben Capture-Ben Year Max',
    'External Ben Capture-Deductible',
    'External Ben Capture-Limit',
    'External Ben Capture-Lifetime Max',
    'External Ben Capture-Out of Pocket',
    'Pay Actions',
    'Adjustment Reason Code',
    'Encounter Capture',
    'Effective Date',
    'Terminated Date',
    'Is Referral Required',
    'Ref Det',
    'Referral Amount',
    'Visit Capture Grouped Networks',
    'Visit Capture Grouped Determinants',
    'Is Benefit Priority',
    'IsReferral',
]

def clean_header(h):
    if not h: return ''
    return str(h).strip()

def normalize_val(v):
    if v is None:
        return ''
    s = str(v).strip()
    if s.lower() in ['none', 'nan', 'null', '']:
        return ''
    # Strip trailing decimal if integer
    try:
        f = float(s.replace('$', '').replace('%', '').strip())
        if f.is_integer():
            return str(int(f))
        return f"{f:.4f}".rstrip('0').rstrip('.')
    except (ValueError, TypeError):
        pass
    if s.lower() == 'yes': return 'Yes'
    if s.lower() == 'no': return 'No'
    return s

def categorize_discrepancy(col, val_app, val_gen):
    col_clean = col.strip()
    norm_a = normalize_val(val_app)
    norm_g = normalize_val(val_gen)
    
    if 'Amount' in col_clean:
        return 'Cost Share Amount'
    elif 'Share Type' in col_clean:
        return 'Share Type'
    elif 'Deductible' in col_clean:
        return 'Deductible Applicability'
    elif 'Out of Pocket' in col_clean or 'MOOP' in col_clean:
        return 'MOOP Applicability'
    elif 'Claim Form' in col_clean:
        return 'Claim Form Type'
    elif 'Auth' in col_clean:
        return 'Prior Authorization'
    elif 'Referral' in col_clean or 'Ref' in col_clean:
        return 'Referral Flag'
    elif 'Limit' in col_clean:
        return 'Primary/Secondary Limit'
    elif 'Stacking' in col_clean:
        return 'Stacking Rule'
    elif 'Max' in col_clean:
        if norm_a == '' and norm_g in ['0', 'No']:
            return 'Baseline Blank Defaulted to 0/No'
        return 'Max Accumulator'
    elif 'Action' in col_clean or 'Reason' in col_clean or 'Encounter' in col_clean:
        return 'Adjudication Action/Reason'
    elif 'Plan Code' in col_clean or 'Plan Name' in col_clean:
        return 'Plan Identification'
    elif 'Member Responsible' in col_clean:
        return 'Member Responsible Flag'
    elif 'Status' in col_clean:
        return 'Status Field'
    else:
        return 'Other Attribute'

def explain_discrepancy(col, val_app, val_gen, cat):
    norm_a = normalize_val(val_app)
    norm_g = normalize_val(val_gen)
    
    if norm_a == '' and norm_g != '':
        return f"Approved has blank/None (baseline carry-forward), Generated populated '{norm_g}'"
    elif norm_a != '' and norm_g == '':
        return f"Approved requires '{norm_a}', Generated is blank/None"
    elif cat == 'Plan Identification':
        return f"Formatting mismatch: Approved '{val_app}' vs Generated '{val_gen}'"
    elif cat == 'Cost Share Amount':
        return f"Numerical difference: Approved '{val_app}' vs Generated '{val_gen}'"
    elif cat == 'Share Type':
        return f"Benefit cost model difference: Approved '{val_app}' vs Generated '{val_gen}'"
    elif cat == 'Deductible Applicability':
        return f"Deductible flag mismatch: Approved '{val_app}' vs Generated '{val_gen}'"
    elif cat == 'Prior Authorization':
        return f"Authorization rule mismatch: Approved '{val_app}' vs Generated '{val_gen}'"
    elif cat == 'Referral Flag':
        return f"Referral rule mismatch: Approved '{val_app}' vs Generated '{val_gen}'"
    else:
        return f"Value mismatch: Approved='{val_app}' vs Generated='{val_gen}'"

def extract_sheet_rows_from_ws(ws):
    header_col_map = {}
    det_col_idx = None
    data_rows = []
    
    for r_idx, row in enumerate(ws.iter_rows(values_only=True), 1):
        if r_idx < 8:
            continue
        if det_col_idx is None:
            # Look for DETERMINANT ID
            for c_idx, val in enumerate(row):
                if val and str(val).strip() == 'DETERMINANT ID':
                    det_col_idx = c_idx
                    for target_c, cell_val in enumerate(row):
                        c_clean = clean_header(cell_val)
                        if c_clean:
                            for can_h in REVIEW_GRID_HEADERS:
                                if c_clean.lower() == can_h.strip().lower():
                                    header_col_map[can_h] = target_c
                    break
            continue
            
        if det_col_idx is not None and len(row) > det_col_idx:
            did_val = row[det_col_idx]
            if did_val is not None and str(did_val).strip() != '':
                row_dict = {}
                for can_h in REVIEW_GRID_HEADERS:
                    c_pos = header_col_map.get(can_h)
                    row_dict[can_h] = row[c_pos] if (c_pos is not None and c_pos < len(row)) else None
                row_dict['_row_num'] = r_idx
                data_rows.append(row_dict)
                
    return header_col_map, data_rows

def run_audit():
    print("=" * 80, flush=True)
    print("STARTING 64-COLUMN DISCREPANCY AUDIT ACROSS ALL 2027 HARBOR HEALTH GRIDS", flush=True)
    print("=" * 80, flush=True)
    
    all_discrepancies = []
    all_missing_rows = []
    summary_stats = []
    
    target_networks = ['HHIFPTX_PAR', 'HHTX_NONPAR', 'HHIFPFHTX_PAR']
    
    for plan in PLANS:
        p_code = plan['code']
        p_name = plan['name']
        app_file = plan['approved_path']
        gen_file = plan['generated_path']
        
        print(f"\n>>> Auditing Plan: {p_name} ({p_code})", flush=True)
        print(f"    Approved Ref:  {app_file.name}", flush=True)
        print(f"    Generated Doc: {gen_file.name}", flush=True)
        
        if not app_file.exists():
            print(f"    [ERROR] Approved file does not exist: {app_file}", flush=True)
            continue
        if not gen_file.exists():
            print(f"    [ERROR] Generated file does not exist: {gen_file}", flush=True)
            continue
            
        print(f"    Loading Approved workbook: {app_file.name}...", flush=True)
        wb_app = openpyxl.load_workbook(app_file, data_only=True, read_only=True)
        print(f"    Loading Generated workbook: {gen_file.name}...", flush=True)
        wb_gen = openpyxl.load_workbook(gen_file, data_only=True, read_only=True)
        
        for net in target_networks:
            print(f"  --- Auditing Network Sheet: {net} ---", flush=True)
            if net not in wb_app.sheetnames:
                print(f"    [WARNING] Sheet {net} not in approved workbook!", flush=True)
                continue
            if net not in wb_gen.sheetnames:
                print(f"    [WARNING] Sheet {net} not in generated workbook!", flush=True)
                continue
                
            app_headers, app_rows = extract_sheet_rows_from_ws(wb_app[net])
            gen_headers, gen_rows = extract_sheet_rows_from_ws(wb_gen[net])
            
            print(f"      Approved Rows:  {len(app_rows)}", flush=True)
            print(f"      Generated Rows: {len(gen_rows)}", flush=True)
            
            gen_by_key = defaultdict(list)
            for gr in gen_rows:
                did = str(gr.get('DETERMINANT ID') or '').strip()
                cf = str(gr.get('Claim Form Type') or '').strip()
                ord_v = normalize_val(gr.get('Order'))
                gen_by_key[(did, cf, ord_v)].append(gr)
                gen_by_key[(did, cf)].append(gr)
                gen_by_key[did].append(gr)
                
            gen_consumed = set()
            net_total_cells = 0
            net_matched_cells = 0
            net_mismatched_cells = 0
            net_missing_rows_count = 0
            
            for ar in app_rows:
                did = str(ar.get('DETERMINANT ID') or '').strip()
                cf = str(ar.get('Claim Form Type') or '').strip()
                ord_v = normalize_val(ar.get('Order'))
                
                # Best-effort matching cascade:
                cand = None
                for c in gen_by_key.get((did, cf, ord_v), []):
                    if id(c) not in gen_consumed:
                        cand = c
                        break
                if cand is None:
                    for c in gen_by_key.get((did, cf), []):
                        if id(c) not in gen_consumed:
                            cand = c
                            break
                if cand is None:
                    for c in gen_by_key.get(did, []):
                        if id(c) not in gen_consumed:
                            cand = c
                            break
                            
                if cand is None:
                    net_missing_rows_count += 1
                    all_missing_rows.append({
                        'Plan Code': p_code,
                        'Plan Name': p_name,
                        'Network': net,
                        'Approved Row Num': ar['_row_num'],
                        'Determinant ID': did,
                        'Determinant Name': ar.get('Determinant Name'),
                        'Claim Form Type': cf,
                        'Order': ar.get('Order'),
                        'Share Type': ar.get('Share Type'),
                        'Amount ($)': ar.get('Amount ($)'),
                        'Applies to Plan Deductible': ar.get('Applies to Plan Deductible'),
                        'Applies to Plan MOOP': ar.get('Applies to Plan MOOP'),
                        'Status': 'MISSING_IN_GENERATED',
                        'Audit Note': f"Approved reference grid contains occurrence of '{did}' with Claim Form Type '{cf}', but generated grid is missing this row."
                    })
                    continue
                    
                gen_consumed.add(id(cand))
                
                for col in REVIEW_GRID_HEADERS:
                    net_total_cells += 1
                    v_app = ar.get(col)
                    v_gen = cand.get(col)
                    
                    norm_a = normalize_val(v_app)
                    norm_g = normalize_val(v_gen)
                    
                    if norm_a == norm_g:
                        net_matched_cells += 1
                    else:
                        net_mismatched_cells += 1
                        cat = categorize_discrepancy(col, v_app, v_gen)
                        expl = explain_discrepancy(col, v_app, v_gen, cat)
                        
                        all_discrepancies.append({
                            'Plan Code': p_code,
                            'Plan Name': p_name,
                            'Network': net,
                            'Approved Row': ar['_row_num'],
                            'Generated Row': cand['_row_num'],
                            'Determinant ID': did,
                            'Determinant Name': ar.get('Determinant Name'),
                            'Claim Form Type': cf,
                            'Order': ar.get('Order'),
                            'Field Name': col.strip(),
                            'Approved Value': "" if v_app is None else str(v_app),
                            'Generated Value': "" if v_gen is None else str(v_gen),
                            'Approved Normalized': norm_a,
                            'Generated Normalized': norm_g,
                            'Discrepancy Category': cat,
                            'Audit Note': expl
                        })
                        
            match_pct = (net_matched_cells / net_total_cells * 100.0) if net_total_cells > 0 else 0.0
            summary_stats.append({
                'Plan Code': p_code,
                'Plan Name': p_name,
                'Network': net,
                'Approved Rows': len(app_rows),
                'Generated Rows': len(gen_rows),
                'Missing Rows in Gen': net_missing_rows_count,
                'Total Cells Audited': net_total_cells,
                'Matching Cells': net_matched_cells,
                'Mismatched Cells': net_mismatched_cells,
                'Field Accuracy (%)': round(match_pct, 2)
            })
            print(f"      Matched Cells: {net_matched_cells}/{net_total_cells} ({match_pct:.2f}%), Mismatches: {net_mismatched_cells}, Missing Rows: {net_missing_rows_count}", flush=True)

    # Build Excel Workbook
    report_path = OUTPUT_DIR / "Harbor_Health_2027_Grid_Mismatch_Report.xlsx"
    print(f"\nWriting comprehensive mismatch report to: {report_path}...", flush=True)
    
    wb_out = openpyxl.Workbook()
    wb_out.remove(wb_out.active)
    
    f_title = Font(name='Calibri', size=14, bold=True, color='1F4E79')
    f_header = Font(name='Calibri', size=11, bold=True, color='FFFFFF')
    f_bold = Font(name='Calibri', size=11, bold=True)
    f_regular = Font(name='Calibri', size=10)
    
    fill_header = PatternFill(start_color='1F4E79', end_color='1F4E79', fill_type='solid')
    fill_zebra = PatternFill(start_color='F2F2F2', end_color='F2F2F2', fill_type='solid')
    fill_mismatch = PatternFill(start_color='FCE4D6', end_color='FCE4D6', fill_type='solid')
    fill_missing = PatternFill(start_color='F8CBAD', end_color='F8CBAD', fill_type='solid')
    
    border_thin = Border(
        left=Side(style='thin', color='D9D9D9'),
        right=Side(style='thin', color='D9D9D9'),
        top=Side(style='thin', color='D9D9D9'),
        bottom=Side(style='thin', color='D9D9D9')
    )
    
    # Sheet 1: Executive Summary
    ws_exec = wb_out.create_sheet(title='Executive Summary')
    ws_exec.cell(1, 1, "Harbor Health 2027 Benefit Grid Reconciliation — Discrepancy Audit Scorecard").font = f_title
    ws_exec.cell(2, 1, "Cell-by-cell validation against CMS/HH Approved Reference Grids across 64 Columns").font = Font(name='Calibri', size=11, italic=True, color='595959')
    
    exec_headers = [
        'Plan Code', 'Plan Name', 'Network Sheet', 'Approved Rows', 'Generated Rows',
        'Missing Rows in Gen', 'Total Cells Audited', 'Matching Cells', 'Mismatches', 'Match Rate (%)'
    ]
    for c_idx, h in enumerate(exec_headers, 1):
        c = ws_exec.cell(4, c_idx, h)
        c.font = f_header
        c.fill = fill_header
        c.alignment = Alignment(horizontal='center', vertical='center')
        
    for r_idx, s in enumerate(summary_stats, 5):
        ws_exec.cell(r_idx, 1, s['Plan Code']).font = f_regular
        ws_exec.cell(r_idx, 2, s['Plan Name']).font = f_regular
        ws_exec.cell(r_idx, 3, s['Network']).font = f_regular
        ws_exec.cell(r_idx, 4, s['Approved Rows']).font = f_regular
        ws_exec.cell(r_idx, 5, s['Generated Rows']).font = f_regular
        ws_exec.cell(r_idx, 6, s['Missing Rows in Gen']).font = f_bold if s['Missing Rows in Gen'] > 0 else f_regular
        if s['Missing Rows in Gen'] > 0: ws_exec.cell(r_idx, 6).fill = fill_missing
        ws_exec.cell(r_idx, 7, s['Total Cells Audited']).font = f_regular
        ws_exec.cell(r_idx, 8, s['Matching Cells']).font = f_regular
        ws_exec.cell(r_idx, 9, s['Mismatched Cells']).font = f_bold
        ws_exec.cell(r_idx, 10, f"{s['Field Accuracy (%)']}%").font = f_bold
        
        for c in range(1, 11):
            ws_exec.cell(r_idx, c).border = border_thin
            if r_idx % 2 == 1:
                if ws_exec.cell(r_idx, c).fill.fill_type is None:
                    ws_exec.cell(r_idx, c).fill = fill_zebra
                    
    start_cat_row = len(summary_stats) + 7
    ws_exec.cell(start_cat_row - 1, 1, "Discrepancy Category Breakdown Across All Plans:").font = f_title
    cat_headers = ['Discrepancy Category', 'Total Occurrences', '% of All Mismatches', 'Impact / Description']
    for c_idx, h in enumerate(cat_headers, 1):
        c = ws_exec.cell(start_cat_row, c_idx, h)
        c.font = f_header
        c.fill = fill_header
        c.alignment = Alignment(horizontal='center', vertical='center')
        
    cat_counts = Counter(d['Discrepancy Category'] for d in all_discrepancies)
    total_mismatches_all = len(all_discrepancies)
    
    cat_descriptions = {
        'Baseline Blank Defaulted to 0/No': 'Baseline carries blank/None for accumulators; generation agent emitted 0 or No.',
        'Cost Share Amount': 'Schedule of Benefits parsed rate differs from Approved (e.g. tier, in-office, or base benefit).',
        'MOOP Applicability': 'Out of Pocket / MOOP flag populated differently than Approved.',
        'Stacking Rule': 'Copay or Coinsurance stacking flag differed between baseline and approved.',
        'Plan Identification': "Minor formatting of Plan Code (e.g. 'Gold 1AS' with space vs 'Gold_1AS' with underscore).",
        'Deductible Applicability': 'Applies to Plan Deductible flag mismatch based on proposed deductible sets.',
        'Primary/Secondary Limit': 'Limit condition or value carried forward differently.',
        'Claim Form Type': 'Occurrence claim form type mismatch (HCFA vs Outpatient vs UB).',
        'Prior Authorization': 'Authorization flag or det mismatch.',
        'Referral Flag': 'IsReferral or Ref Det mismatch.',
        'Max Accumulator': 'Life Time Max or Benefit Year Max value mismatch.',
        'Member Responsible Flag': 'Member responsible Y/N difference.',
        'Status Field': 'Status field discrepancy.',
        'Adjudication Action/Reason': 'Pay Actions or Adjustment Reason Code mismatch.',
        'Other Attribute': 'Miscellaneous field difference.',
    }
    
    for r_idx, (cat, cnt) in enumerate(cat_counts.most_common(), start_cat_row + 1):
        pct = (cnt / total_mismatches_all * 100.0) if total_mismatches_all > 0 else 0.0
        ws_exec.cell(r_idx, 1, cat).font = f_bold
        ws_exec.cell(r_idx, 2, cnt).font = f_regular
        ws_exec.cell(r_idx, 3, f"{pct:.2f}%").font = f_regular
        ws_exec.cell(r_idx, 4, cat_descriptions.get(cat, 'Field level difference')).font = f_regular
        for c in range(1, 5):
            ws_exec.cell(r_idx, c).border = border_thin
            if r_idx % 2 == 1:
                ws_exec.cell(r_idx, c).fill = fill_zebra

    for col in ws_exec.columns:
        max_len = max(len(str(cell.value or '')) for cell in col)
        col_letter = get_column_letter(col[0].column)
        ws_exec.column_dimensions[col_letter].width = max(max_len + 3, 12)
        
    # Sheet 2: Field & Category Breakdown
    ws_breakdown = wb_out.create_sheet(title='Discrepancy Breakdown')
    df_disc = pd.DataFrame(all_discrepancies) if all_discrepancies else pd.DataFrame()
    if not df_disc.empty:
        pivot = df_disc.groupby(['Plan Code', 'Network', 'Field Name', 'Discrepancy Category']).size().reset_index(name='Mismatch Count')
        pivot = pivot.sort_values(by=['Plan Code', 'Network', 'Mismatch Count'], ascending=[True, True, False])
        
        ws_breakdown.cell(1, 1, "Field-by-Field Discrepancy Breakdown by Plan and Network").font = f_title
        bd_headers = ['Plan Code', 'Network', 'Field Name', 'Discrepancy Category', 'Mismatch Count']
        for c_idx, h in enumerate(bd_headers, 1):
            c = ws_breakdown.cell(3, c_idx, h)
            c.font = f_header
            c.fill = fill_header
            c.alignment = Alignment(horizontal='center', vertical='center')
            
        for r_idx, row in enumerate(pivot.itertuples(index=False), 4):
            for c_idx, val in enumerate(row, 1):
                cell = ws_breakdown.cell(r_idx, c_idx, val)
                cell.font = f_regular
                cell.border = border_thin
                if r_idx % 2 == 1:
                    cell.fill = fill_zebra
                    
        for col in ws_breakdown.columns:
            max_len = max(len(str(cell.value or '')) for cell in col)
            col_letter = get_column_letter(col[0].column)
            ws_breakdown.column_dimensions[col_letter].width = max(max_len + 3, 12)

    # Sheet 3: Missing Rows
    ws_missing = wb_out.create_sheet(title='Missing Determinants')
    ws_missing.cell(1, 1, "Determinant Occurrences Present in Approved Grids but Missing in Generated Grids").font = f_title
    
    missing_headers = [
        'Plan Code', 'Plan Name', 'Network', 'Approved Row Num', 'Determinant ID',
        'Determinant Name', 'Claim Form Type', 'Order', 'Share Type', 'Amount ($)',
        'Applies to Plan Deductible', 'Applies to Plan MOOP', 'Status', 'Audit Note'
    ]
    for c_idx, h in enumerate(missing_headers, 1):
        c = ws_missing.cell(3, c_idx, h)
        c.font = f_header
        c.fill = fill_header
        c.alignment = Alignment(horizontal='center', vertical='center')
        
    for r_idx, mr in enumerate(all_missing_rows, 4):
        for c_idx, h in enumerate(missing_headers, 1):
            cell = ws_missing.cell(r_idx, c_idx, mr.get(h))
            cell.font = f_regular
            cell.border = border_thin
            cell.fill = fill_missing
            
    for col in ws_missing.columns:
        max_len = max(len(str(cell.value or '')) for cell in col)
        col_letter = get_column_letter(col[0].column)
        ws_missing.column_dimensions[col_letter].width = max(max_len + 3, 12)

    # Sheet 4: All Discrepancies (Itemized)
    ws_all = wb_out.create_sheet(title='All Discrepancies')
    ws_all.cell(1, 1, "Full 64-Column Itemized Discrepancy Log").font = f_title
    
    all_headers = [
        'Plan Code', 'Plan Name', 'Network', 'Approved Row', 'Generated Row',
        'Determinant ID', 'Determinant Name', 'Claim Form Type', 'Order',
        'Field Name', 'Approved Value', 'Generated Value', 'Approved Normalized',
        'Generated Normalized', 'Discrepancy Category', 'Audit Note'
    ]
    for c_idx, h in enumerate(all_headers, 1):
        c = ws_all.cell(3, c_idx, h)
        c.font = f_header
        c.fill = fill_header
        c.alignment = Alignment(horizontal='center', vertical='center')
        
    for r_idx, d in enumerate(all_discrepancies, 4):
        for c_idx, h in enumerate(all_headers, 1):
            cell = ws_all.cell(r_idx, c_idx, d.get(h))
            cell.font = f_regular
            cell.border = border_thin
            if h in ['Approved Value', 'Generated Value', 'Discrepancy Category']:
                cell.fill = fill_mismatch
            elif r_idx % 2 == 1:
                cell.fill = fill_zebra
                
    for col in ws_all.columns:
        col_letter = get_column_letter(col[0].column)
        sample = [cell.value for cell in col[:100]]
        max_len = max(len(str(v or '')) for v in sample)
        ws_all.column_dimensions[col_letter].width = min(max(max_len + 3, 12), 40)
        
    wb_out.save(report_path)
    print(f"\n[AUDIT COMPLETE] Successfully saved report to {report_path}", flush=True)
    print(f"Total Discrepancies: {len(all_discrepancies)}", flush=True)
    print(f"Total Missing Rows: {len(all_missing_rows)}", flush=True)
    print("=" * 80, flush=True)
    return len(all_discrepancies), len(all_missing_rows)

if __name__ == '__main__':
    run_audit()
