"""
extract_sme_feedback.py
=======================
Extracts SME feedback from audit spreadsheets, markdown reports, or review notes,
and compiles them into a structured feedback JSON keyed by flow state.
"""

from __future__ import annotations

import os
import json
import re
from pathlib import Path
from typing import Dict, List, Any

from .guard_rail_formatting import format_guard_rail


def extract_feedback_from_audit(audit_file_path: str, out_json_path: Optional[str] = None) -> Dict[str, Any]:
    """
    Parse audit file (CSV or XLSX) to extract unverified blockers and map to workflow states.
    """
    if not os.path.exists(audit_file_path):
        return {}

    feedback_by_state: Dict[str, List[str]] = {
        "SemanticEocEntailment": [],
        "DeterministicBenefitMatch": [],
        "PbpCategoryLookup": [],
    }

    if audit_file_path.endswith(".csv"):
        import csv
        with open(audit_file_path, "r", encoding="utf-8") as f:
            reader = csv.DictReader(f)
            for row in reader:
                blocker = row.get("Reason") or row.get("Blocker")
                status = row.get("Disposition") or row.get("Status")
                if status in ("REVIEW_REQUIRED", "UNVERIFIED_CARRY_FORWARD") and blocker:
                    feedback_by_state["SemanticEocEntailment"].append(format_guard_rail(blocker))
    elif audit_file_path.endswith(".xlsx"):
        import openpyxl
        import pandas as pd
        wb = openpyxl.load_workbook(audit_file_path, read_only=True)
        sheet_to_read = None
        for sname in ["Review Queue", "Audit Trail", "Run Summary"]:
            if sname in wb.sheetnames:
                sheet_to_read = sname
                break
        wb.close()
        if sheet_to_read:
            df = pd.read_excel(audit_file_path, sheet_name=sheet_to_read)
            reason_col = next((c for c in df.columns if "reason" in c.lower() or "blocker" in c.lower()), None)
            disp_col = next((c for c in df.columns if "disposition" in c.lower() or "status" in c.lower()), None)
            if reason_col:
                for _, row in df.iterrows():
                    disp = str(row.get(disp_col, "")) if disp_col else "REVIEW_REQUIRED"
                    reason = str(row.get(reason_col, "")).strip()
                    if reason and reason.lower() not in ("none", "nan") and disp != "CLEAR":
                        feedback_by_state["SemanticEocEntailment"].append(format_guard_rail(reason))

    consolidated = {k: list(set(v)) for k, v in feedback_by_state.items() if v}

    if out_json_path:
        os.makedirs(os.path.dirname(out_json_path), exist_ok=True)
        with open(out_json_path, "w", encoding="utf-8") as f:
            json.dump(consolidated, f, indent=2)

    return consolidated
