import os
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from pathlib import Path
from typing import Dict, List, Any, Tuple
import pandas as pd

PROJECT_ROOT = Path(__file__).resolve().parent.parent.parent
OUTPUT_DIR = PROJECT_ROOT / "data/outputs/harbor_health"

def normalize_val(v):
    if v is None: return None
    s = str(v).strip()
    if s in ['', 'None', 'nan', '-', 'NULL']: return None
    try:
        return round(float(s), 4)
    except:
        pass
    if s.lower() in ['yes', 'true']: return 'YES_TRUE'
    if s.lower() in ['no', 'false']: return 'NO_FALSE'
    return s.replace(' - ', '  ').replace('-', ' ').lower()

def load_baseline_map(baseline_path: str, network: str = 'HHIFPTX_PAR') -> Dict[str, dict]:
    if baseline_path.endswith('.xls'):
        df_base = pd.read_csv(baseline_path, sep='\t', encoding='utf-16le')
        df_base.columns = [c.replace('=', '').replace('"', '').strip() for c in df_base.columns]
        for c in df_base.columns:
            df_base[c] = df_base[c].astype(str).str.replace('=', '').str.replace('"', '').str.strip()
    else:
        df_base = pd.read_excel(baseline_path)
        for c in df_base.columns:
            df_base[c] = df_base[c].astype(str).str.strip()
            
    par_df = df_base[df_base['Network'] == network]
    base_map = {}
    for _, row in par_df.iterrows():
        did = row['Determinant ID']
        try:
            ord_v = int(float(row.get('Order', 1)))
        except:
            ord_v = 1
        k = f"{did}_{ord_v}"
        base_map[k] = row.to_dict()
    return base_map

def extract_baseline_changes(gen_map: dict, base_map: dict) -> List[dict]:
    KEY_FIELDS_MAP = [
        ('Share Type', 'ShareType', 'Cost Share (Share Type)'),
        ('Amount ($)', 'Amount', 'Cost Share (Amount)'),
        ('Applies to Plan Deductible', 'Is Deductible', 'Deductible Applicability'),
        ('Authorization Required (Y/N)', 'AuthRequired', 'Prior Authorization'),
        ('Member Responsible (Y/N)', 'MemberResp', 'Member Responsibility'),
        ('Status', 'Covered', 'Coverage Status'),
        ('Primary Limit Value', 'Limit', 'Benefit Limit (Value)'),
        ('Primary Limit Type', 'LimitType', 'Benefit Limit (Type)'),
        ('Pay Actions', 'PayAction', 'Pay Action'),
        ('Adjustment Reason Code', 'AdjReason', 'Adjustment Reason Code'),
    ]
    
    changes = []
    for k, gen_row in sorted(gen_map.items()):
        if k not in base_map:
            continue
        base_row = base_map[k]
        did = k.rsplit('_', 1)[0]
        ord_v = int(k.rsplit('_', 1)[1])
        dname = gen_row.get('Determinant Name') or base_row.get('Determinant Name')
        
        for g_col, b_col, cat_label in KEY_FIELDS_MAP:
            g_raw = gen_row.get(g_col)
            b_raw = base_row.get(b_col)
            
            # format baseline values cleanly
            b_clean = b_raw
            if b_clean in ['nan', 'None', '', '-', 'NULL']:
                b_clean = None
            elif b_col in ['Is Deductible', 'AuthRequired', 'MemberResp', 'Covered']:
                if str(b_clean).lower() in ['yes', 'true', '1']:
                    b_clean = 'Yes'
                elif str(b_clean).lower() in ['no', 'false', '0']:
                    b_clean = 'No'
                    
            g_norm = normalize_val(g_raw)
            b_norm = normalize_val(b_clean)
            
            if g_norm != b_norm:
                changes.append({
                    'Determinant ID': did,
                    'Determinant Name': dname,
                    'Order': ord_v,
                    'Field Changed': g_col,
                    'Category': cat_label,
                    '2026 Baseline Value': b_clean if b_clean is not None else '(blank)',
                    '2027 Generated Value': g_raw if g_raw is not None else '(blank)'
                })
    return changes

def generate_difference_audit_workbook(gen_grid_path: str, approved_path: str, baseline_path: str, plan_name: str, plan_code: str, out_path: str):
    print(f"\n[Audit Reporter] Generating Complete Difference Audit & Baseline Changes Workbook for: {plan_name}...")
    wb_app = openpyxl.load_workbook(approved_path, data_only=True)
    wb_gen = openpyxl.load_workbook(gen_grid_path, data_only=True)
    
    s_app = wb_app['HHIFPTX_PAR']
    s_gen = wb_gen['HHIFPTX_PAR']
    
    headers_app = [s_app.cell(10, c).value for c in range(1, s_app.max_column+1)]
    headers_gen = [s_gen.cell(10, c).value for c in range(1, s_gen.max_column+1)]
    
    common_cols = [c for c in headers_app if c and c in headers_gen and 'Review' not in str(c)]
    
    def build_map(sheet, headers):
        did_col = headers.index('DETERMINANT ID') + 1
        ord_col = headers.index('Order') + 1
        rows_map = {}
        for r in range(11, sheet.max_row+1):
            did = sheet.cell(r, did_col).value
            ord_v = sheet.cell(r, ord_col).value or 1
            if did:
                rows_map[f"{did}_{ord_v}"] = {
                    headers[c-1]: sheet.cell(r, c).value for c in range(1, len(headers)+1) if headers[c-1]
                }
        return rows_map
    
    app_map = build_map(s_app, headers_app)
    gen_map = build_map(s_gen, headers_gen)
    base_map = load_baseline_map(baseline_path, 'HHIFPTX_PAR')
    base_dids = set(k.rsplit('_', 1)[0] for k in base_map.keys())
    
    col_stats = {}
    detailed_diffs = []
    total_cells = 0
    matching_cells = 0
    
    for k in sorted(app_map.keys()):
        if k not in gen_map: continue
        did = k.rsplit('_', 1)[0]
        ord_v = int(k.rsplit('_', 1)[1])
        if did not in base_dids: continue
        
        r_app = app_map[k]
        r_gen = gen_map[k]
        
        for col in common_cols:
            v_a = normalize_val(r_app.get(col))
            v_g = normalize_val(r_gen.get(col))
            
            total_cells += 1
            stat = col_stats.setdefault(col, {'total': 0, 'match': 0, 'diffs': []})
            stat['total'] += 1
            
            if v_a == v_g:
                matching_cells += 1
                stat['match'] += 1
            else:
                stat['diffs'].append((k, r_app.get(col), r_gen.get(col)))
                detailed_diffs.append({
                    'Determinant ID': did,
                    'Determinant Name': r_gen.get('Determinant Name') or r_app.get('Determinant Name'),
                    'Order': ord_v,
                    'Column Name': col,
                    'Generated Grid Value': r_gen.get(col),
                    'Approved Reference Value': r_app.get(col),
                    'Status': 'DIFF'
                })
                
    overall_match = (matching_cells / total_cells) * 100 if total_cells else 0
    
    # Baseline changes
    baseline_changes = extract_baseline_changes(gen_map, base_map)
    
    # Create Workbook
    wb_out = openpyxl.Workbook()
    wb_out.remove(wb_out.active)
    
    font_bold = Font(name='Calibri', size=11, bold=True)
    font_header = Font(name='Calibri', size=11, bold=True, color='FFFFFF')
    fill_header = PatternFill(start_color='1F4E79', end_color='1F4E79', fill_type='solid')
    fill_diff_hdr = PatternFill(start_color='C00000', end_color='C00000', fill_type='solid')
    fill_base_hdr = PatternFill(start_color='2E75B6', end_color='2E75B6', fill_type='solid')
    fill_diff = PatternFill(start_color='FCE4D6', end_color='FCE4D6', fill_type='solid')
    fill_match = PatternFill(start_color='E2EFDA', end_color='E2EFDA', fill_type='solid')
    border_thin = Border(left=Side(style='thin', color='D9D9D9'), right=Side(style='thin', color='D9D9D9'),
                         top=Side(style='thin', color='D9D9D9'), bottom=Side(style='thin', color='D9D9D9'))
    
    # 1. Summary Scorecard Tab
    ws_sum = wb_out.create_sheet(title='Scorecard Summary')
    ws_sum.cell(1, 1, f"Harbor Health Benefit Grid Audit & Review: {plan_name} ({plan_code})").font = Font(name='Calibri', size=14, bold=True, color='1F4E79')
    ws_sum.cell(3, 1, "Overall Comparison Metrics").font = font_bold
    ws_sum.cell(4, 1, "Total Cells Audited (vs Approved)"); ws_sum.cell(4, 2, total_cells)
    ws_sum.cell(5, 1, "Matching Cells"); ws_sum.cell(5, 2, matching_cells)
    ws_sum.cell(6, 1, "Differences vs Approved Reference"); ws_sum.cell(6, 2, len(detailed_diffs))
    ws_sum.cell(7, 1, "Overall Match Rate vs Approved Reference"); ws_sum.cell(7, 2, f"{overall_match:.2f}%")
    ws_sum.cell(7, 2).font = font_bold
    ws_sum.cell(8, 1, "Total Documented Changes from 2026 Baseline"); ws_sum.cell(8, 2, len(baseline_changes))
    ws_sum.cell(8, 2).font = font_bold
    
    headers_stat = ['Column Name', 'Total Audited', 'Matches', 'Differences', 'Match Rate (%)']
    for c_i, h in enumerate(headers_stat, 1):
        cell = ws_sum.cell(10, c_i, h)
        cell.font = font_header; cell.fill = fill_header; cell.alignment = Alignment(horizontal='center')
        
    for r_i, (col, s) in enumerate(sorted(col_stats.items(), key=lambda x: x[1]['match']/x[1]['total']), 11):
        pct = (s['match'] / s['total']) * 100
        ws_sum.cell(r_i, 1, col).border = border_thin
        ws_sum.cell(r_i, 2, s['total']).border = border_thin
        ws_sum.cell(r_i, 3, s['match']).border = border_thin
        ws_sum.cell(r_i, 4, len(s['diffs'])).border = border_thin
        p_cell = ws_sum.cell(r_i, 5, f"{pct:.1f}%")
        p_cell.border = border_thin
        p_cell.alignment = Alignment(horizontal='center')
        if pct < 100.0:
            p_cell.fill = fill_diff
        else:
            p_cell.fill = fill_match
            
    # 2. Detailed Differences Tab (Generated vs Approved)
    ws_diff = wb_out.create_sheet(title='Differences vs Approved')
    ws_diff.cell(1, 1, f"Field Differences (Generated 2027 vs Approved Reference): {plan_name}").font = Font(name='Calibri', size=13, bold=True, color='C00000')
    diff_headers = ['Determinant ID', 'Determinant Name', 'Order', 'Column Name', 'Generated Grid Value', 'Approved Reference Value', 'Status']
    for c_i, h in enumerate(diff_headers, 1):
        cell = ws_diff.cell(3, c_i, h)
        cell.font = font_header; cell.fill = fill_diff_hdr; cell.alignment = Alignment(horizontal='center')
        
    for r_i, d in enumerate(detailed_diffs, 4):
        ws_diff.cell(r_i, 1, d['Determinant ID']).border = border_thin
        ws_diff.cell(r_i, 2, d['Determinant Name']).border = border_thin
        ws_diff.cell(r_i, 3, d['Order']).border = border_thin
        ws_diff.cell(r_i, 4, d['Column Name']).border = border_thin
        ws_diff.cell(r_i, 5, str(d['Generated Grid Value'])).border = border_thin
        ws_diff.cell(r_i, 6, str(d['Approved Reference Value'])).border = border_thin
        s_cell = ws_diff.cell(r_i, 7, d['Status'])
        s_cell.border = border_thin
        s_cell.fill = fill_diff
        s_cell.alignment = Alignment(horizontal='center')

    # 3. Changes from Baseline Tab
    ws_base = wb_out.create_sheet(title='Changes from Baseline')
    ws_base.cell(1, 1, f"Changes from 2026 Baseline Evidence to 2027 Generated Grid: {plan_name}").font = Font(name='Calibri', size=13, bold=True, color='1F4E79')
    base_headers = ['Determinant ID', 'Determinant Name', 'Order', 'Change Category', 'Field Changed', '2026 Baseline Value', '2027 Generated Value']
    for c_i, h in enumerate(base_headers, 1):
        cell = ws_base.cell(3, c_i, h)
        cell.font = font_header; cell.fill = fill_base_hdr; cell.alignment = Alignment(horizontal='center')
        
    for r_i, c in enumerate(baseline_changes, 4):
        ws_base.cell(r_i, 1, c['Determinant ID']).border = border_thin
        ws_base.cell(r_i, 2, c['Determinant Name']).border = border_thin
        ws_base.cell(r_i, 3, c['Order']).border = border_thin
        ws_base.cell(r_i, 4, c['Category']).border = border_thin
        ws_base.cell(r_i, 5, c['Field Changed']).border = border_thin
        ws_base.cell(r_i, 6, str(c['2026 Baseline Value'])).border = border_thin
        ws_base.cell(r_i, 7, str(c['2027 Generated Value'])).border = border_thin

    # Column auto-fit width
    for ws in [ws_sum, ws_diff, ws_base]:
        for col in ws.columns:
            max_len = max(len(str(cell.value or '')) for cell in col)
            col_letter = openpyxl.utils.get_column_letter(col[0].column)
            ws.column_dimensions[col_letter].width = max(max_len + 3, 14)

    wb_out.save(out_path)
    print(f"[Audit Reporter] Difference Audit saved to: {out_path}")
    print(f"  Match Rate vs Approved: {overall_match:.2f}% ({len(detailed_diffs)} diffs) | Baseline Changes: {len(baseline_changes)}")
    return out_path, overall_match, len(detailed_diffs), len(baseline_changes)

def generate_baseline_review_workbook(gen_grid_path: str, baseline_path: str, plan_name: str, plan_code: str, out_path: str):
    """
    For plans without an approved reference sheet, generates a complete SME Review & Baseline Changes Workbook.
    """
    print(f"\n[Audit Reporter] Generating SME Baseline Review Workbook for: {plan_name}...")
    wb_gen = openpyxl.load_workbook(gen_grid_path, data_only=True)
    s_gen = wb_gen['HHIFPTX_PAR']
    headers_gen = [s_gen.cell(10, c).value for c in range(1, s_gen.max_column+1)]
    
    did_col = headers_gen.index('DETERMINANT ID') + 1
    ord_col = headers_gen.index('Order') + 1
    gen_map = {}
    for r in range(11, s_gen.max_row+1):
        did = s_gen.cell(r, did_col).value
        ord_v = s_gen.cell(r, ord_col).value or 1
        if did:
            gen_map[f"{did}_{ord_v}"] = {
                headers_gen[c-1]: s_gen.cell(r, c).value for c in range(1, len(headers_gen)+1) if headers_gen[c-1]
            }
            
    base_map = load_baseline_map(baseline_path, 'HHIFPTX_PAR')
    baseline_changes = extract_baseline_changes(gen_map, base_map)
    
    # Categorize changes
    cat_counts = {}
    for c in baseline_changes:
        cat_counts[c['Category']] = cat_counts.get(c['Category'], 0) + 1
        
    wb_out = openpyxl.Workbook()
    wb_out.remove(wb_out.active)
    
    font_bold = Font(name='Calibri', size=11, bold=True)
    font_header = Font(name='Calibri', size=11, bold=True, color='FFFFFF')
    fill_header = PatternFill(start_color='1F4E79', end_color='1F4E79', fill_type='solid')
    fill_base_hdr = PatternFill(start_color='2E75B6', end_color='2E75B6', fill_type='solid')
    border_thin = Border(left=Side(style='thin', color='D9D9D9'), right=Side(style='thin', color='D9D9D9'),
                         top=Side(style='thin', color='D9D9D9'), bottom=Side(style='thin', color='D9D9D9'))
    
    # 1. Summary of Changes Tab
    ws_sum = wb_out.create_sheet(title='Change Summary')
    ws_sum.cell(1, 1, f"Harbor Health Benefit Grid SME Review: {plan_name} ({plan_code})").font = Font(name='Calibri', size=14, bold=True, color='1F4E79')
    ws_sum.cell(3, 1, "Review Summary").font = font_bold
    ws_sum.cell(4, 1, "Total Determinants in Plan"); ws_sum.cell(4, 2, len(gen_map))
    ws_sum.cell(5, 1, "Total Baseline Changes Identified"); ws_sum.cell(5, 2, len(baseline_changes))
    ws_sum.cell(5, 2).font = font_bold
    
    ws_sum.cell(7, 1, "Changes Breakdown by Category").font = font_bold
    ws_sum.cell(8, 1, "Category").font = font_header; ws_sum.cell(8, 1).fill = fill_header
    ws_sum.cell(8, 2, "Count of Changes").font = font_header; ws_sum.cell(8, 2).fill = fill_header
    
    for r_i, (cat, cnt) in enumerate(sorted(cat_counts.items(), key=lambda x: -x[1]), 9):
        ws_sum.cell(r_i, 1, cat).border = border_thin
        ws_sum.cell(r_i, 2, cnt).border = border_thin
        
    # 2. Detailed Baseline Changes Tab
    ws_base = wb_out.create_sheet(title='Changes from Baseline')
    ws_base.cell(1, 1, f"All Changes from 2026 Baseline Evidence to 2027 Generated Grid: {plan_name}").font = Font(name='Calibri', size=13, bold=True, color='1F4E79')
    base_headers = ['Determinant ID', 'Determinant Name', 'Order', 'Change Category', 'Field Changed', '2026 Baseline Value', '2027 Generated Value']
    for c_i, h in enumerate(base_headers, 1):
        cell = ws_base.cell(3, c_i, h)
        cell.font = font_header; cell.fill = fill_base_hdr; cell.alignment = Alignment(horizontal='center')
        
    for r_i, c in enumerate(baseline_changes, 4):
        ws_base.cell(r_i, 1, c['Determinant ID']).border = border_thin
        ws_base.cell(r_i, 2, c['Determinant Name']).border = border_thin
        ws_base.cell(r_i, 3, c['Order']).border = border_thin
        ws_base.cell(r_i, 4, c['Category']).border = border_thin
        ws_base.cell(r_i, 5, c['Field Changed']).border = border_thin
        ws_base.cell(r_i, 6, str(c['2026 Baseline Value'])).border = border_thin
        ws_base.cell(r_i, 7, str(c['2027 Generated Value'])).border = border_thin

    for ws in [ws_sum, ws_base]:
        for col in ws.columns:
            max_len = max(len(str(cell.value or '')) for cell in col)
            col_letter = openpyxl.utils.get_column_letter(col[0].column)
            ws.column_dimensions[col_letter].width = max(max_len + 3, 14)

    wb_out.save(out_path)
    print(f"[Audit Reporter] Baseline Review Workbook saved to: {out_path}")
    print(f"  Total Changes Identified: {len(baseline_changes)}")
    return out_path, len(baseline_changes)
