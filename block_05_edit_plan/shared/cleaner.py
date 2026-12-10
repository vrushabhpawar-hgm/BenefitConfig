import re

def normalize_value(val):
    if val is None:
        return None
        
    if isinstance(val, (int, float)):
        return val

    if not isinstance(val, str):
        val = str(val)
        
    val = val.strip()
    
    # 1. Strip common spreadsheet placeholders
    if val.lower() in ("nan", "none", "n/a", "na", "null", "not specified", "not provided", ""):
        return None
        
    # 2. Strip trailing artifacts from codes (e.g., "K0561:", "A4213 (5)")
    val = re.sub(r'[\:\;]+$', '', val)
    val = re.sub(r'\s*\(\d+\)\s*$', '', val).strip()
    
    return val if val else None

def classify_code_type(code_val: str) -> str:
    r"""
    Deterministically distinguishes CPT vs HCPCS codes regardless of spreadsheet column header.
    - CPT:
      - 5 numeric digits: ^\d{5}$ (e.g. 64550, 90901, 97001, 99213)
      - Category II / III: ^\d{4}[A-Za-z]$ (e.g. 0019T, 0020T, 0501F, 0001U)
    - HCPCS Level II:
      - 1 letter followed by 4 digits/characters: ^[A-Za-z]\d{4}$ or ^[A-Za-z]\d{3}[A-Za-z\d]$
        (e.g. A4212, G0193, K0561, Q2052, J1234)
    - Returns 'CPT' or 'HCPCS' or None.
    """
    if not code_val:
        return None
    val = normalize_value(code_val)
    if not val:
        return None
    val_upper = str(val).strip().upper()
    
    if re.match(r'^\d{5}$', val_upper) or re.match(r'^\d{4}[A-Z]$', val_upper):
        return "CPT"
    elif re.match(r'^[A-Z]\d{4}$', val_upper) or re.match(r'^[A-Z]\d{3}[A-Z\d]$', val_upper):
        return "HCPCS"
    return "CPT" if val_upper.isdigit() else "HCPCS"

def recursive_normalize_json(data):
    if isinstance(data, dict):
        new_dict = {}
        for k, v in data.items():
            norm_v = recursive_normalize_json(v)
            if norm_v is not None:
                new_dict[k] = norm_v
        return new_dict
    elif isinstance(data, list):
        new_list = []
        for item in data:
            norm_item = recursive_normalize_json(item)
            if norm_item is not None:
                new_list.append(norm_item)
        return new_list
    else:
        return normalize_value(data)

def hydrate_payload_attachments(payload: dict, target_dir: str = None) -> list:
    """
    Extracts base64-encoded attachment payloads into local container storage.
    This guarantees downstream isolated containers (Block 02, 03, 04, 05, etc.)
    can access the physical files on disk that originated from Block 01 Zendesk Listener.
    """
    import base64
    import os

    if not isinstance(payload, dict):
        return []

    if target_dir is None:
        target_dir = os.getcwd()

    ticket_data = payload.get("ticket", {})
    ticket_id = str(ticket_data.get("ticket_id") or payload.get("ticket_id") or payload.get("unique_prefix", "common"))

    local_att_dir = os.path.join(target_dir, "attachments", ticket_id)
    os.makedirs(local_att_dir, exist_ok=True)

    att_sources = [
        payload.get("raw_attachments"),
        ticket_data.get("attachments"),
        payload.get("filtered_attachments")
    ]

    hydrated_paths = []
    seen_files = {}

    for att_group in att_sources:
        if not isinstance(att_group, list):
            continue
        for att in att_group:
            if not isinstance(att, dict):
                continue
            fn = att.get("filename") or att.get("file_name")
            if not fn:
                continue
            if fn in seen_files:
                abs_p = seen_files[fn]
                att["file_path"] = abs_p
                att["path"] = abs_p
                continue

            local_file = os.path.join(local_att_dir, fn)
            b64_str = att.get("data_base64")

            if b64_str and (not os.path.exists(local_file) or os.path.getsize(local_file) != att.get("size_bytes", 0)):
                try:
                    with open(local_file, "wb") as f:
                        f.write(base64.b64decode(b64_str))
                except Exception:
                    pass

            if os.path.exists(local_file):
                abs_p = os.path.abspath(local_file)
                att["file_path"] = abs_p
                att["path"] = abs_p
                seen_files[fn] = abs_p
                hydrated_paths.append(abs_p)

    return hydrated_paths
