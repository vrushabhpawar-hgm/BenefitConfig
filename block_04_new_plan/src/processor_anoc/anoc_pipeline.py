"""
run_anoc.py
===========
Takes the BASELINE EXCEL as-is (preserving ALL formatting, headers, merged cells),
applies ANOC changes to the correct cells, and highlights ENTIRE ROWS that changed
in yellow. Nothing else is touched.
"""

import logging
def setup_logger(log_dir: str):
    if not log_dir: return logging.getLogger('ANOC_Pipeline')
    log_path = Path(log_dir)
    log_path.mkdir(parents=True, exist_ok=True)
    logger = logging.getLogger('ANOC_Pipeline')
    logger.setLevel(logging.INFO)
    logger.handlers = []
    fmt = logging.Formatter('%(asctime)s | %(name)-15s | %(levelname)-7s | %(message)s', datefmt='%H:%M:%S')
    fh = logging.FileHandler(log_path / 'anoc_pipeline.log')
    fh.setFormatter(fmt)
    logger.addHandler(fh)
    sh = logging.StreamHandler()
    sh.setFormatter(fmt)
    logger.addHandler(sh)
    return logger

import sys
import os
import shutil
from pathlib import Path

import pandas as pd
import openpyxl
from openpyxl.styles import PatternFill, Font

PROJECT_ROOT = Path(__file__).resolve().parent.parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.append(str(PROJECT_ROOT))
sys.path.append(os.path.join(str(PROJECT_ROOT), 'src'))

from blocks.extract_eoc.anoc_agent import ANOCAgent
from blocks.ingest_baseline.baseline_agent import BaselineAgent

YELLOW = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")


def _str(val):
    s = str(val).strip()
    return '' if s in ('nan', 'None', 'NaN') else s


def _resolve_target_column(row: pd.Series) -> str:
    """
    Given a baseline row, decide which column holds the primary editable value
    that an ANOC cost change should be written into.
    """
    prim_type = _str(row.get('Primary Limit Type', '')).lower()
    amt       = _str(row.get('Amount ($)', ''))
    det_lower = _str(row.get('Determinant Name', '')).lower()

    if prim_type == 'dollars' and amt in ('', '0'):
        return 'Primary Limit Value'
    if 'deductible' in det_lower:
        return 'Deductible Amount ($)'
    if 'out of pocket' in det_lower or 'moop' in det_lower:
        return 'Out of Pocket Amount ($)'
    return 'Amount ($)'


def run_anoc_extraction(anoc_path: str, pbp_path: str, baseline_path: str, output_filename: str, log_dir: str = ''):
    logger = setup_logger(log_dir)
    import re

    # ── Step 0: Plan ID Cross-Contamination Check ────────────────────────
    # Generic: match any CMS contract (H####) + 3-digit plan number.
    _id_re = re.compile(r'(H\d{4})_(\d{3})', re.IGNORECASE)
    anoc_m = _id_re.search(anoc_path)
    pbp_m  = _id_re.search(pbp_path)
    base_m = re.search(r'\d{2}(\d{3})', Path(baseline_path).stem)

    anoc_id = f"{anoc_m.group(1)}_{anoc_m.group(2)}" if anoc_m else "UNKNOWN_ANOC"
    pbp_id  = f"{pbp_m.group(1)}_{pbp_m.group(2)}"   if pbp_m  else "UNKNOWN_PBP"
    base_id = base_m.group(1) if base_m else "UNKNOWN_BASE"
    
    anoc_plan = anoc_m.group(2) if anoc_m else None
    pbp_plan  = pbp_m.group(2)  if pbp_m  else None
    if not (anoc_plan and pbp_plan and anoc_plan == pbp_plan):
        logger.info(f"\n[WARNING] Plan ID Mismatch Detected!")
        logger.info(f"  Baseline Grid ID: {base_id}")
        logger.info(f"  ANOC ID:          {anoc_id}")
        logger.info(f"  PBP ID:           {pbp_id}")
        logger.info(f"  Proceeding anyway, but be careful!\n")

    logger.info(f"\n{'='*52}")
    logger.info(f"  ANOC     : {Path(anoc_path).name}")
    logger.info(f"  PBP      : {Path(pbp_path).name}")
    logger.info(f"  BASELINE : {Path(baseline_path).name}")
    logger.info(f"{'='*52}\n")

    # ── Step 1: Load baseline into pandas for data + ANOC logic ───────────
    logger.info("Loading baseline grid (pandas)...")
    agent_base = BaselineAgent(baseline_path)
    baseline_df, header_idx, df_raw = agent_base.load_grid(sheet_name=0)
    # baseline_df has clean headers; header_idx is the 0-based row in df_raw where headers live

    # ── Step 2: Run ANOC agent to get the extracted changes ───────────────
    agent = ANOCAgent(
        anoc_docx_path=anoc_path,
        pbp_report_path=pbp_path,
        baseline_df=baseline_df,
    )
    results = agent.extract_values()

    # ── Step 4: Copy the baseline Excel file as-is (preserves ALL formatting) ──
    logger.info(f"  -> Copying baseline to {output_filename}...")
    shutil.copy2(baseline_path, output_filename)

    # ── Step 5: Open the copy with openpyxl and apply changes ─────────────
    wb = openpyxl.load_workbook(output_filename)

    for sheet_name in ['PAR', 'NONPAR']:
        if sheet_name not in wb.sheetnames:
            continue
        
        ws = wb[sheet_name]
        
        excel_header_row = None
        for row in ws.iter_rows(max_row=20):
            for cell in row:
                if str(cell.value).strip() == 'PBP Section':
                    excel_header_row = cell.row
                    break
            if excel_header_row:
                break

        if not excel_header_row:
            logger.info(f"  [Error] Could not find header row in {sheet_name} sheet.")
            continue

        import pandas as pd
        sheet_df = pd.read_excel(baseline_path, sheet_name=sheet_name, header=excel_header_row - 1)
        
        cell_changes = []
        changed_row_indices = set()
        
        def _str(val):
            return str(val).strip() if pd.notna(val) else ''

        for bd_id, items in results.items():
            if not items:
                continue
            item = items[0]
            new_amount = item.get('EOC_Copay/Coinsurance')
            new_share_type = item.get('Share Type')
            new_limit = item.get('In Benefit Year Max Amount ($)')

            if str(new_amount).strip().lower() in ['none', 'n/a', 'null']: new_amount = None
            if str(new_share_type).strip().lower() in ['none', 'n/a', 'null']: new_share_type = None
            if str(new_limit).strip().lower() in ['none', 'n/a', 'null']: new_limit = None

            # Match primarily on Determinant Name
            mask = sheet_df['Determinant Name'].astype(str).str.strip().str.lower() == str(bd_id).strip().lower()
            if mask.sum() == 0 and 'NEW BD ID' in sheet_df.columns:
                mask = sheet_df['NEW BD ID'].astype(str).str.strip().str.lower() == str(bd_id).strip().lower()
            if mask.sum() == 0:
                continue

            for df_idx in sheet_df[mask].index:
                row = sheet_df.loc[df_idx]
                det_lower = _str(row.get('Determinant Name', '')).lower()
                
                target_col = 'Amount ($)'
                if 'deductible' in det_lower:
                    target_col = 'Deductible Amount ($)'
                elif 'out of pocket' in det_lower or 'moop' in det_lower:
                    target_col = 'Out of Pocket Amount ($)'

                if new_amount is not None and target_col in sheet_df.columns:
                    if _str(row[target_col]) != str(new_amount):
                        cell_changes.append((df_idx, target_col, new_amount))
                        changed_row_indices.add(df_idx)

                if new_share_type and 'Share Type' in sheet_df.columns:
                    if _str(row['Share Type']) != str(new_share_type):
                        cell_changes.append((df_idx, 'Share Type', new_share_type))
                        changed_row_indices.add(df_idx)

                if new_limit is not None:
                    if 'In Benefit Year Max Amount ($)' in sheet_df.columns:
                        if _str(row['In Benefit Year Max Amount ($)']) != str(new_limit):
                            cell_changes.append((df_idx, 'In Benefit Year Max Amount ($)', new_limit))
                            changed_row_indices.add(df_idx)
                    
                    if 'Primary Limit Value' in sheet_df.columns:
                        prim_type = _str(row.get('Primary Limit Type', '')).lower()
                        if prim_type == 'dollars':
                            if _str(row['Primary Limit Value']) != str(new_limit):
                                cell_changes.append((df_idx, 'Primary Limit Value', new_limit))
                                changed_row_indices.add(df_idx)

        col_index_map: dict[str, int] = {}
        for cell in ws[excel_header_row]:
            if cell.value:
                col_index_map[str(cell.value).strip()] = cell.column

        # --- DYNAMIC PLAN CODE & TITLE YEAR ROLLOVER ---
        target_contract_year = None
        if pbp_path and os.path.exists(pbp_path):
            try:
                pbp_wb_temp = openpyxl.load_workbook(pbp_path, read_only=True)
                pbp_ws_temp = pbp_wb_temp.active
                for row_cells in pbp_ws_temp.iter_rows(max_row=15, values_only=True):
                    for idx_c, cell_v in enumerate(row_cells):
                        if cell_v and 'contract year' in str(cell_v).lower():
                            for next_v in row_cells[idx_c + 1:]:
                                if next_v and str(next_v).strip().isdigit():
                                    target_contract_year = int(str(next_v).strip())
                                    break
                            if target_contract_year: break
                    if target_contract_year: break
                pbp_wb_temp.close()
            except Exception as e:
                logger.warning(f"Could not read contract year from PBP: {e}")

        if target_contract_year:
            target_yy = str(target_contract_year)[-2:]
            prior_yy = str(target_contract_year - 1)[-2:]
            
            # 1. Update any plan code references in pre-header rows (e.g. Plan Title)
            for r in range(1, excel_header_row):
                for c in range(1, ws.max_column + 1):
                    cell = ws.cell(row=r, column=c)
                    if cell.value and isinstance(cell.value, str):
                        cell.value = re.sub(rf'([A-Za-z]+){prior_yy}(\d{{3}})', rf'\g<1>{target_yy}\2', cell.value)

            # 2. Update the entire Plan Code column
            if 'Plan Code' in col_index_map:
                pc_col = col_index_map['Plan Code']
                for row_idx in range(excel_header_row + 1, ws.max_row + 1):
                    cell = ws.cell(row=row_idx, column=pc_col)
                    if cell.value:
                        cell.value = re.sub(rf'([A-Za-z]+){prior_yy}(\d{{3}})', rf'\g<1>{target_yy}\2', str(cell.value))
        # -----------------------------------------------

        df_index_start = sheet_df.index[0]

        def df_idx_to_excel_row(df_idx: int) -> int:
            offset = df_idx - df_index_start
            return excel_header_row + 1 + offset

        # Apply cell value changes
        for (df_idx, col_name, new_value) in cell_changes:
            col_num = col_index_map.get(col_name)
            if not col_num:
                continue
            excel_row = df_idx_to_excel_row(df_idx)
            ws.cell(row=excel_row, column=col_num).value = new_value

        # Highlight entire rows that had any change
        max_col = ws.max_column
        for df_idx in changed_row_indices:
            excel_row = df_idx_to_excel_row(df_idx)
            for col_num in range(1, max_col + 1):
                ws.cell(row=excel_row, column=col_num).fill = YELLOW

        # Extract Authorization, Referral, Deductible, and MOOP from PBP metadata
        auth_col = col_index_map.get("Authorization Required (Y/N)")
        ref_col = col_index_map.get("Is Referral Required")
        ded_col = col_index_map.get("Deductible")
        moop_col = col_index_map.get("Out of Pocket")
        pbp_col = col_index_map.get("PBP Section")
        
        if pbp_col:
            from shared.llm_caller import call_llm_agent
            import json
            import concurrent.futures
            import re
            
            RED_FILL = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")
            det_name_col = col_index_map.get("Determinant Name") or col_index_map.get("Benefit Description")
            
            # --- PHASE 1: GATHER UNIQUE QUERIES (CMS Benefit Sections Only) ---
            unique_rows = set()
            for row_idx in range(excel_header_row + 1, ws.max_row + 1):
                sec_val = str(ws.cell(row=row_idx, column=pbp_col).value or "").strip().lower()
                det_name = str(ws.cell(row=row_idx, column=det_name_col).value or "").strip()
                # Ignore blank/operational rows without a PBP benefit section
                if sec_val and sec_val not in ['nan', 'none', 'null', ''] and det_name:
                    unique_rows.add((sec_val, det_name))
            
            llm_mapping_cache = {}
            llm_extraction_cache = {}
            
            # --- PHASE 2: CONCURRENT MAPPING (Multi-Section & Leaf Sub-Benefit Disambiguation) ---
            def resolve_mapping(item):
                sec_val, det_name = item
                grid_secs = [s for s in re.split(r'[,/&\s]+', sec_val) if s]
                cands = [k for k in agent.pbp_section_texts.keys() if any(k.lower().startswith(g) for g in grid_secs)]
                if not cands:
                    cands = [k for k in agent.pbp_section_texts.keys() if any(re.sub(r'\D', '', g) in re.sub(r'\D', '', k) for g in grid_secs if re.sub(r'\D', '', g))]
                cands = list(set(cands))

                # Prioritize leaf sub-sections: exclude parent container headers that have child sub-sections
                leaf_cands = [c for c in cands if not any(other != c and other.startswith(c) for other in cands)]
                if leaf_cands:
                    cands = leaf_cands

                if not cands:
                    return item, None, ""
                if len(cands) == 1:
                    return item, cands[0], agent.pbp_section_texts[cands[0]]

                # --- SEMANTIC DISAMBIGUATION via MiniLM ---
                from sentence_transformers import util as st_util
                cand_display_names = [agent.pbp_section_map.get(c, c) for c in cands]
                det_emb = agent.embedder.encode(det_name, convert_to_tensor=True)
                cand_embs = agent.embedder.encode(cand_display_names, convert_to_tensor=True)
                scores = st_util.cos_sim(det_emb, cand_embs)[0].tolist()

                # Sort candidates by descending score
                scored = sorted(zip(scores, cands), reverse=True)
                top_score, top_cand = scored[0]
                second_score = scored[1][0] if len(scored) > 1 else 0.0

                # If top candidate is clearly better (gap > 0.05), use it directly
                if (top_score - second_score) > 0.05:
                    return item, top_cand, agent.pbp_section_texts[top_cand]

                # Tiebreaker: ask the LLM only when scores are too close to call
                pbp_payload = "\n\n".join([f"[{c}]\n{agent.pbp_section_texts[c]}" for c in cands])
                prompt = f"We are mapping the medical service '{det_name}'.\nHere are the available CMS PBP sections:\n{pbp_payload}\n\nPick the MOST SPECIFIC sub-section (leaf node) that governs this service. Return ONLY the section name exactly as it appears in brackets."
                _, reply = call_llm_agent([{'role': 'user', 'content': prompt}])
                if reply:
                    for c in sorted(cands, key=len, reverse=True):
                        if c.lower() in reply.strip().lower():
                            return item, c, agent.pbp_section_texts[c]

                # Final fallback: take the top semantic match
                return item, top_cand, agent.pbp_section_texts[top_cand]

            print(f"Starting {len(unique_rows)} mapping tasks...")
            with concurrent.futures.ThreadPoolExecutor(max_workers=30) as executor:
                mapping_results = list(executor.map(resolve_mapping, unique_rows))
                
            for item, resolved_k, matched_text in mapping_results:
                if resolved_k:
                    llm_mapping_cache[f"{item[0]}::{item[1]}"] = resolved_k

            # --- PHASE 3: BATCHED CONCURRENT EXTRACTION (BY PBP SECTION) ---
            section_to_services = {}
            section_to_text = {}
            for item, resolved_k, matched_text in mapping_results:
                if not resolved_k or not matched_text: continue
                det_name = item[1]
                if resolved_k not in section_to_services:
                    section_to_services[resolved_k] = []
                    section_to_text[resolved_k] = matched_text
                if det_name not in section_to_services[resolved_k]:
                    section_to_services[resolved_k].append(det_name)

            def resolve_batched_extraction(section_code):
                services = section_to_services[section_code]
                matched_text = section_to_text[section_code]
                
                chunk_size = 15
                all_results = {}
                
                for i in range(0, len(services), chunk_size):
                    chunk = services[i:i+chunk_size]
                    services_json_list = json.dumps(chunk)
                    
                    prompt = (
                        f"You are an expert Medicare compliance auditor.\n"
                        f"Review the following CMS PBP text for Section '{section_code}'.\n\n"
                        f"PBP Text:\n{matched_text}\n\n"
                        f"Target Medical Services:\n{services_json_list}\n\n"
                        f"Extraction Rules:\n"
                        f"1. Auth (Prior Authorization):\n"
                        f"   - Inspect the provided PBP text to determine whether authorization is required for each service.\n"
                        f"   - When the PBP specifically restricts authorization to non-emergency scenarios (e.g. notes state 'Authorization is required for non-emergency services'), emergent services, including emergent ambulance transportation and mileage, are explicitly exempt from prior authorization ('No'), whereas non-emergency services/transports require authorization ('Yes').\n"
                        f"   - If the PBP does not restrict authorization to non-emergency scenarios and requires authorization generally, return 'Yes'. If PBP states authorization is not required, return 'No'.\n"
                        f"   - If a service determinant explicitly contains '_NOAUTH', it requires no authorization ('No').\n"
                        f"   - In Primary Care (Section 7A), routine PCP management visits do NOT require prior auth ('No').\n"
                        f"   - In Diagnostic Lab Services (Section 8A2), clinical lab tests and CAH labs do NOT require prior auth ('No') and do NOT require referral ('No').\n"
                        f"   - Otherwise return 'Unknown'.\n"
                        f"2. Ref (Referral Required):\n"
                        f"   - Look for 'Referral required for this benefit?'.\n"
                        f"   - If PBP explicitly requires referral for this service/category, return 'Yes'. If not required, return 'No'. Otherwise 'Unknown'.\n"
                        f"3. Ded: Look for 'Is there a deductible?'. (Yes/No/Unknown)\n"
                        f"4. MOOP: Look for 'maximum enrollee out-of-pocket'. (Yes/No/Unknown)\n\n"
                        f"Return a JSON array of objects. For every service in Target Medical Services, return:\n"
                        f"[\n"
                        f'  {{"service_name": "<exact string from Target Medical Services>", "Auth": "Yes/No/Unknown", "Ref": "Yes/No/Unknown", "Ded": "Yes/No/Unknown", "MOOP": "Yes/No/Unknown"}}\n'
                        f"]"
                    )
                    _, ext_reply = call_llm_agent([{'role': 'user', 'content': prompt}])
                    try:
                        from shared.utils import parse_json_response
                        parsed = parse_json_response(ext_reply)
                        if isinstance(parsed, list):
                            for entry in parsed:
                                if isinstance(entry, dict) and 'service_name' in entry:
                                    all_results[str(entry['service_name']).strip().lower()] = entry
                        elif isinstance(parsed, dict):
                            for k, v in parsed.items():
                                if isinstance(v, dict):
                                    all_results[str(k).strip().lower()] = v
                    except Exception as e:
                        pass
                
                return section_code, all_results

            print(f"Starting batched extraction tasks for {len(section_to_services)} unique PBP Sections...")
            with concurrent.futures.ThreadPoolExecutor(max_workers=10) as executor:
                batched_results = list(executor.map(resolve_batched_extraction, section_to_services.keys()))
            
            # Reconstruct the original extraction cache with normalized matching
            for section_code, services_dict in batched_results:
                for target_srv in section_to_services.get(section_code, []):
                    srv_norm = target_srv.strip().lower()
                    ext = services_dict.get(srv_norm)
                    if not ext:
                        for k, v in services_dict.items():
                            if k in srv_norm or srv_norm in k:
                                ext = v
                                break
                    if ext:
                        key = f"{target_srv}::{section_code}"
                        llm_extraction_cache[key] = ext

            # --- PHASE 4: APPLY RESULTS (Skip Operational Rows With No PBP Section) ---
            for row_idx in range(excel_header_row + 1, ws.max_row + 1):
                sec_val = str(ws.cell(row=row_idx, column=pbp_col).value or "").strip().lower()
                det_name = str(ws.cell(row=row_idx, column=det_name_col).value or "").strip()
                if not sec_val or sec_val in ['nan', 'none', 'null', ''] or not det_name:
                    continue
                
                if sheet_name == 'NONPAR':
                    status_col = col_index_map.get("Status")
                    if status_col and str(ws.cell(row=row_idx, column=status_col).value).strip().lower() == 'not covered':
                        # Elective HMO out-of-network services are not covered
                        continue

                resolved_k = llm_mapping_cache.get(f"{sec_val}::{det_name}")
                extraction_key = f"{det_name}::{resolved_k or sec_val}"
                
                ext = llm_extraction_cache.get(extraction_key)
                if not ext:
                    for k, v in llm_extraction_cache.items():
                        if k.lower() == extraction_key.lower():
                            ext = v
                            break
                if not ext: continue
                
                if auth_col and ext.get("Auth") in ["Yes", "No"]:
                    c_auth = ws.cell(row=row_idx, column=auth_col)
                    if str(c_auth.value).strip().lower() != ext["Auth"].lower():
                        c_auth.value = ext["Auth"]
                        c_auth.fill = RED_FILL
                        
                if ref_col and ext.get("Ref") in ["Yes", "No"]:
                    c_ref = ws.cell(row=row_idx, column=ref_col)
                    if str(c_ref.value).strip().lower() != ext["Ref"].lower():
                        c_ref.value = ext["Ref"]
                        c_ref.fill = RED_FILL
                        
                if ded_col and ext.get("Ded") in ["Yes", "No"]:
                    c_ded = ws.cell(row=row_idx, column=ded_col)
                    if str(c_ded.value).strip().lower() != ext["Ded"].lower():
                        c_ded.value = ext["Ded"]
                        c_ded.fill = RED_FILL
                        
                if moop_col and ext.get("MOOP") in ["Yes", "No"]:
                    c_moop = ws.cell(row=row_idx, column=moop_col)
                    if str(c_moop.value).strip().lower() != ext["MOOP"].lower():
                        c_moop.value = ext["MOOP"]
                        c_moop.fill = RED_FILL

        # -------------------------------------------------------
        # -------------------------------------------------------

    wb.save(output_filename)
    logger.info(f"  -> Sheet processed.")
    logger.info(f"[COMPLETE] {output_filename}\n")

    return results



if __name__ == "__main__":
    import argparse
    parser = argparse.ArgumentParser(description="ANOC Processing Block")
    parser.add_argument("--anoc", required=True, help="Path to ANOC document")
    parser.add_argument("--pbp", required=True, help="Path to PBP report")
    parser.add_argument("--baseline", required=True, help="Path to Baseline Grid")
    parser.add_argument("--output", required=True, help="Path for Output Grid")
    parser.add_argument("--log-dir", required=False, default="", help="Log directory")
    args = parser.parse_args()
    
    run_anoc_extraction(args.anoc, args.pbp, args.baseline, args.output, getattr(args, 'log_dir', ''))
