import json
from typing import List, Dict

def detect_missing_change_details(
    ext_out: dict,
    schema: dict,
    sub_target: str,
    ticket_text: str = "",
    flags: List[dict] = None
) -> dict:
    if flags is None:
        flags = ext_out.get("flags", [])
        
    for f in flags:
        if f.get("code") == "ungrounded_field_value":
            return {
                "code": "needs_clarification",
                "severity": "blocking",
                "suggested_zendesk_comment": (
                    f"The extracted {sub_target.replace('_', ' ').title()} update contains values that "
                    f"are present in the attachment data but are not explicitly stated in the ticket request. "
                    f"Please confirm whether these values are the intended values to apply:\n\n"
                    f"We will proceed once you confirm the intended values."
                )
            }

    rows = ext_out.get("rows", [])
    if not rows:
        return {
            "code": "needs_clarification",
            "severity": "blocking",
            "suggested_zendesk_comment": f"Ticket describes an action for '{sub_target}' but no targets were found."
        }
        
    def _is_empty(val):
        if val is None:
            return True
        if isinstance(val, str) and str(val).strip().lower() in ("", "n/a", "null", "none"):
            return True
        return False

    missing_key_type = None

    if sub_target == "BENEFIT_LIMIT":
        for row in rows:
            has_plan = not _is_empty(row.get("Plan_Code")) or not _is_empty(row.get("Plan_Name"))
            has_det = not _is_empty(row.get("Determinant"))
            if not has_plan or not has_det:
                missing_key_type = "both Plan Code/Name and Determinant (BDID)"
                break
                
    elif sub_target in ("EDIT_DETERMINANT", "NEW_DETERMINANT"):
        text_upper = ticket_text.upper()
        for row in rows:
            has_det = not _is_empty(row.get("Determinant"))
            has_type = not _is_empty(row.get("Type"))
            
            if not has_det and not has_type:
                missing_key_type = "both Determinant ID (BDID) and Type (e.g., Benefit or Contract)"
                break
            elif not has_det:
                missing_key_type = "Determinant ID (BDID)"
                break
            elif not has_type:
                missing_key_type = "Type (e.g., Benefit or Contract)"
                break
                
    elif sub_target == "CONTRACT_EXCEPTION":
        for row in rows:
            has_contract = not _is_empty(row.get("Contract_ID"))
            has_exception = not _is_empty(row.get("Exception_Type"))
            if not has_contract or not has_exception:
                missing_key_type = "both Contract ID and Exception Name"
                break
                
    elif sub_target == "CONTRACT_DEFAULT":
        for row in rows:
            if _is_empty(row.get("Contract_ID")):
                missing_key_type = "Contract ID"
                break

    if missing_key_type:
        has_attachment_targets = ext_out.get("attachment_routing", {}).get("source_attachments", [])
        
        if has_attachment_targets:
            return {
                "code": "needs_clarification",
                "severity": "blocking",
                "suggested_zendesk_comment": (
                    f"These are the determinants found from the attachments for these plan codes, "
                    f"but the ticket does not specify what changes are to be made to these determinants.\n\n"
                    f"Please explicitly state the rules to apply."
                )
            }
        else:
            return {
                "code": "needs_clarification",
                "severity": "blocking",
                "suggested_zendesk_comment": (
                    f"Hi, thanks for the request -- to process this {sub_target.replace('_', ' ').title()} update, "
                    f"we need the mandatory search key: **{missing_key_type}**.\n\n"
                    f"Please specify the target {missing_key_type} so we can locate the correct record in the system."
                )
            }
            
    # Checking if ALL non-key fields are empty
    for row in rows:
        key_fields = {"Plan_Code", "Plan_Name", "Determinant", "Contract_ID", "Type", "Exception_Type"}
        non_key_vals = [v for k, v in row.items() if k not in key_fields and not _is_empty(v)]
        
        if not non_key_vals:
            has_attachment_targets = ext_out.get("attachment_routing", {}).get("source_attachments", [])
            if has_attachment_targets:
                return {
                    "code": "needs_clarification",
                    "severity": "blocking",
                    "suggested_zendesk_comment": (
                        f"These are the determinants found from the attachments for these plan codes, "
                        f"but the ticket does not specify what changes are to be made to these determinants.\n\n"
                        f"Please explicitly state the rules to apply."
                    )
                }
            else:
                return {
                    "code": "needs_clarification",
                    "severity": "blocking",
                    "suggested_zendesk_comment": (
                        f"Ticket describes an action for '{sub_target}' but required change details/values are missing."
                    )
                }

    return None

