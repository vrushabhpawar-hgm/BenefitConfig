import os
import re
import openpyxl
from openpyxl.styles import PatternFill
from typing import Dict, List, Optional


_GREEN_FILL = PatternFill(fill_type="solid", start_color="FFC6EFCE", end_color="FFC6EFCE")


def _norm_cell_val(val):
    """Convert placeholder N/A / null strings to None; clean enum underscores."""
    if val is None:
        return None
    if isinstance(val, str):
        s = val.strip()
        if not s or s.lower() in ("n/a", "na", "null", "none", "nan"):
            return None
        if s.lower() in ("benefit_year", "calendar_year", "per_day", "per_line", "per_visit", "per_admission", "per_benefit_period"):
            return s.replace("_", " ").title()
        return s
    return val


def _norm_pbp_sec(val) -> str:
    if val is None:
        return ""
    s = str(val).strip()
    m = re.search(r"(?:section\s*)?([0-9]+[A-Za-z0-9]*)", s, re.I)
    return m.group(1).upper() if m else s.upper()


def _infer_sheet_defaults(ws, header_idx: int, col_map: Dict[str, int]) -> Dict[str, Optional[str]]:
    """Read Plan Code / Plan Name / Network conventions from existing data rows on ws."""
    defaults: Dict[str, Optional[str]] = {"plan code": None, "plan name": None, "network": None}
    for r in range(header_idx + 1, min(ws.max_row + 1, header_idx + 80)):
        for key in list(defaults.keys()):
            if defaults[key] is None and key in col_map:
                v = ws.cell(r, col_map[key]).value
                if v is not None and str(v).strip() not in ("", "\xa0"):
                    defaults[key] = str(v).strip()
        if all(defaults.values()):
            break
    return defaults


def update_grid_workbooks(
    attachments_dir: str,
    changes: Dict,
    output_dir: Optional[str] = None,
    update_in_place: bool = True
) -> List[Dict]:
    """
    Applies extracted Benefit Grid updates (cell modifications AND inserting new BDID rows
    into a target PBP section when absent) directly to .xlsx grid workbooks.

    Args:
        attachments_dir: Directory containing .xlsx grid workbooks
        changes: { plan_code_or_filename: { network_sheet: { determinant_id: { field: new_value } } } }
        output_dir: Optional directory to save updated workbooks.
        update_in_place: If True, updates files directly in attachments_dir as well.
    """
    if not changes or not isinstance(changes, dict) or not os.path.exists(attachments_dir):
        return []

    if output_dir:
        os.makedirs(output_dir, exist_ok=True)

    audit_records: List[Dict] = []

    field_alias_map = {
        "pbp_section": ["pbp section"],
        "new_bd_id": ["new bd id", "benefit determinant"],
        "benefit_determinant": ["benefit determinant", "new bd id"],
        "determinant_name": ["determinant name"],
        "plan_code": ["plan code"],
        "plan_name": ["plan name"],
        "network": ["network"],
        "applies_to_deductible": ["applies to plan deductible", "deductible"],
        "applies_to_moop": ["applies to plan moop", "out of pocket"],
        "coinsurance_stacking": ["coinsurance stacking"],
        "copay_stacking": ["copay stacking"],
        "order": ["order"],
        "share_type": ["share type"],
        "sharetype": ["share type"],
        "quantity_basis": ["quantity basis"],
        "from": ["from"],
        "to": ["to"],
        "amount": ["amount ($/%)", "amount ($)", "amount"],
        "claim_form_type": ["claim form type"],
        "primarylimitvaluepertype": ["primary limit value per type", "limit timeframe", "frequency"],
        "primarylimitvalue": ["primary limit value", "limit value"],
        "primarylimittype": ["primary limit type", "limit type"],
        "primarylimitvaluepervalue": ["primary limit value per value"],
        "effective_date": ["effective date", "eff date"],
        "terminated_date": ["terminated date", "term date"],
        "authrequired": ["authorization required (y/n)", "authorization required", "auth required"],
        "auth_amount": ["authorization amount ($)", "authorization amount"],
        "pay_actions": ["pay actions", "benefit pay actions"],
        "payactions": ["pay actions", "benefit pay actions"],
        "adj_reason": ["adjustment reason code", "adjustment reason"],
        "adjreason": ["adjustment reason code", "adjustment reason"],
        "status": ["status", "supplemental"],
    }

    files = [f for f in os.listdir(attachments_dir) if f.lower().endswith(".xlsx")]

    for fname in files:
        fpath = os.path.join(attachments_dir, fname)
        file_stem = os.path.splitext(fname)[0]

        matching_change_key = None
        for k in changes.keys():
            if k == file_stem or k in fname or fname.startswith(k):
                matching_change_key = k
                break

        if not matching_change_key:
            continue

        file_changes = changes[matching_change_key]
        if not file_changes or not isinstance(file_changes, dict):
            continue

        try:
            wb = openpyxl.load_workbook(fpath, data_only=False)
        except Exception as e:
            print(f"[GRID MODIFIER] Error loading {fname}: {e}")
            continue

        wb_modified = False
        file_records_start = len(audit_records)

        for sheet_name, det_changes in file_changes.items():
            matched_ws = None
            for s in wb.sheetnames:
                if s.strip().upper() == sheet_name.strip().upper():
                    matched_ws = wb[s]
                    break

            if matched_ws is None:
                continue

            ws = matched_ws

            norm_s = ws.title.strip().upper()
            valid_targets = ("PAR", "NONPAR", "PASE", "NONPASE")
            if ws.max_column >= 60 and not any(vt in norm_s for vt in valid_targets):
                print(f"[GRID MODIFIER] Skipping auxiliary sheet {ws.title} per 65-column network sheet isolation rule.")
                continue

            header_idx = None
            for r_idx in range(1, min(35, ws.max_row + 1)):
                row_vals = [str(ws.cell(r_idx, c).value or "").lower().strip() for c in range(1, min(100, ws.max_column + 1))]
                if "benefit determinant" in row_vals and ("new bd id" in row_vals or "pbp section" in row_vals):
                    header_idx = r_idx
                    break
                if "benefit determinant" in row_vals or "new bd id" in row_vals:
                    header_idx = r_idx
                    break

            if header_idx is None:
                continue

            col_map: Dict[str, int] = {}
            for c in range(1, ws.max_column + 1):
                val = ws.cell(header_idx, c).value
                if val is not None and str(val).strip():
                    col_map[str(val).strip().lower()] = c

            det_col_idx = col_map.get("benefit determinant") or col_map.get("new bd id") or col_map.get("determinant")
            if not det_col_idx:
                continue

            sheet_defaults = _infer_sheet_defaults(ws, header_idx, col_map)

            for det_id, field_updates in det_changes.items():
                if not field_updates or not isinstance(field_updates, dict):
                    continue

                det_id_clean = str(det_id).strip().upper()
                insert_if_missing = bool(field_updates.get("__insert_if_missing"))

                resolved_col_updates: Dict[int, tuple] = {}
                for f_name, new_val in field_updates.items():
                    if str(f_name).startswith("__"):
                        continue
                    clean_val = _norm_cell_val(new_val)
                    f_name_lower = f_name.lower().strip()

                    target_c_idx = col_map.get(f_name_lower)
                    if not target_c_idx and f_name_lower in field_alias_map:
                        for alias in field_alias_map[f_name_lower]:
                            if alias in col_map:
                                target_c_idx = col_map[alias]
                                break

                    if target_c_idx:
                        resolved_col_updates[target_c_idx] = (f_name, clean_val)

                if not resolved_col_updates:
                    continue

                matched_rows = []
                for r in range(header_idx + 1, ws.max_row + 1):
                    cell_det = ws.cell(r, det_col_idx).value
                    if cell_det and str(cell_det).strip().upper() == det_id_clean:
                        matched_rows.append(r)

                if matched_rows:
                    for r in matched_rows:
                        for c_idx, (f_name, clean_val) in resolved_col_updates.items():
                            old_val = ws.cell(r, c_idx).value
                            cell = ws.cell(r, c_idx, value=clean_val)
                            cell.fill = _GREEN_FILL
                            wb_modified = True
                            audit_records.append({
                                "action": "UPDATED_CELL",
                                "file": fname,
                                "sheet": ws.title,
                                "row": r,
                                "determinant": det_id_clean,
                                "field": f_name,
                                "column_index": c_idx,
                                "old_value": None if old_val is None else str(old_val),
                                "new_value": None if clean_val is None else str(clean_val),
                            })
                elif insert_if_missing:
                    pbp_col = col_map.get("pbp section")
                    target_sec = _norm_pbp_sec(field_updates.get("pbp_section"))
                    last_sec_row = None
                    last_data_row = header_idx
                    for r in range(header_idx + 1, ws.max_row + 1):
                        row_det = ws.cell(r, det_col_idx).value
                        row_sec = ws.cell(r, pbp_col).value if pbp_col else None
                        if row_det is not None and str(row_det).strip():
                            last_data_row = r
                        if pbp_col and target_sec and _norm_pbp_sec(row_sec) == target_sec:
                            last_sec_row = r
                    insert_at = (last_sec_row + 1) if last_sec_row else (last_data_row + 1)
                    ws.insert_rows(insert_at, 1)

                    # Populate identity columns if not already in resolved_col_updates
                    identity_fills = {
                        col_map.get("new bd id"): ("NEW BD ID", det_id_clean),
                        col_map.get("benefit determinant"): ("Benefit Determinant", det_id_clean),
                        col_map.get("determinant name"): ("Determinant Name", _norm_cell_val(field_updates.get("determinant_name")) or det_id_clean.replace("_", " ")),
                        col_map.get("plan code"): ("Plan Code", _norm_cell_val(field_updates.get("plan_code")) or sheet_defaults.get("plan code") or matching_change_key),
                        col_map.get("plan name"): ("Plan Name", _norm_cell_val(field_updates.get("plan_name")) or sheet_defaults.get("plan name")),
                        col_map.get("network"): ("Network", _norm_cell_val(field_updates.get("network")) or sheet_defaults.get("network") or ws.title),
                        col_map.get("order"): ("Order", field_updates.get("order", 1)),
                        col_map.get("status"): ("Status", _norm_cell_val(field_updates.get("status")) or "Covered"),
                    }
                    if pbp_col and target_sec and pbp_col not in resolved_col_updates:
                        pbp_val = int(target_sec) if target_sec.isdigit() else target_sec
                        identity_fills[pbp_col] = ("PBP Section", pbp_val)

                    for c_idx, (f_name, val) in identity_fills.items():
                        if c_idx and c_idx not in resolved_col_updates and val is not None:
                            resolved_col_updates[c_idx] = (f_name, val)

                    for c_idx, (f_name, clean_val) in resolved_col_updates.items():
                        if clean_val is None:
                            continue
                        cell = ws.cell(insert_at, c_idx, value=clean_val)
                        cell.fill = _GREEN_FILL
                        wb_modified = True
                        audit_records.append({
                            "action": "INSERTED_ROW",
                            "file": fname,
                            "sheet": ws.title,
                            "row": insert_at,
                            "determinant": det_id_clean,
                            "field": f_name,
                            "column_index": c_idx,
                            "old_value": None,
                            "new_value": str(clean_val),
                        })

        if wb_modified:
            saved_path = None
            if output_dir:
                dest_path = os.path.join(output_dir, fname)
                wb.save(dest_path)
                saved_path = dest_path
                print(f"[GRID MODIFIER] Saved updated workbook to: {dest_path}")
                if update_in_place:
                    import shutil
                    shutil.copyfile(dest_path, fpath)
                    print(f"[GRID MODIFIER] Updated workbook in-place: {fpath}")
            elif update_in_place:
                wb.save(fpath)
                saved_path = fpath
                print(f"[GRID MODIFIER] Updated workbook in-place: {fpath}")
            if saved_path:
                for rec in audit_records[file_records_start:]:
                    rec["updated_file"] = saved_path
                    rec["file_path"] = fpath

    return audit_records
