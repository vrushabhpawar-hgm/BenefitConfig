import os
import sys
import re
import json
from pathlib import Path
from collections import defaultdict, Counter

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation

def run_verification():
    print("=" * 80)
    print("RUNNING AUTOMATED MULTI-ANGLE DETERMINISTIC MAPPING VERIFICATION")
    print("=" * 80)

    # 1. Load Market Services
    wb_mkt = openpyxl.load_workbook("data/inputs/harbor_health/FINAL_2027 IFP Plans by Market_8.8.26 10.2.26.xlsx", data_only=True)
    ws_mkt = wb_mkt['Austin CT']
    market_services = {}
    valid_market_rows = set()
    for r in range(16, ws_mkt.max_row + 1):
        val = ws_mkt.cell(r, 1).value
        g1 = ws_mkt.cell(r, 2).value
        if val and not str(val).startswith('http') and not str(val).startswith('URL'):
            cleaned = re.sub(r'\s+', ' ', str(val)).strip()
            first_line = str(val).strip().split('\n')[0].strip()
            market_services[r] = {
                "row": r,
                "name": first_line,
                "full_text": cleaned,
                "cost_share": str(g1).strip() if g1 is not None else "None"
            }
            valid_market_rows.add(r)

    # 2. Load Operational Template Metadata
    wb_grid = openpyxl.load_workbook("data/inputs/harbor_health/IFP101 Harbor Health G1.xlsx", data_only=True)
    ws_par = wb_grid['HHIFPTX_PAR']
    op_dets = {}
    for r in range(11, ws_par.max_row + 1):
        d_id = ws_par.cell(r, 2).value
        if d_id and str(d_id).strip() not in op_dets:
            op_dets[str(d_id).strip()] = {
                "status": str(ws_par.cell(r, 37).value or "").strip(),
                "pay_action": str(ws_par.cell(r, 54).value or "").strip(),
                "adj_code": str(ws_par.cell(r, 55).value or "").strip(),
                "share_type": str(ws_par.cell(r, 25).value or "").strip(),
                "amount": str(ws_par.cell(r, 29).value or "").strip(),
                "claim_form": str(ws_par.cell(r, 33).value or "").strip(),
                "auth": str(ws_par.cell(r, 34).value or "No").strip(),
                "referral": str(ws_par.cell(r, 65).value or "No").strip()
            }

    # 3. Load LLM Mapping Catalog
    with open("data/outputs/harbor_health/hh_brute_force_mapping_catalog.json", "r", encoding="utf-8") as f:
        catalog = json.load(f)

    # 4. Deterministic Verification Engine
    verification_results = []
    status_counts = Counter()

    for item in catalog:
        d_id = item.get("determinant_id", "").strip()
        op = op_dets.get(d_id, {})
        mkt_row = item.get("mkt_row")
        matched_svc = item.get("matched_service", "")
        setting = item.get("facility_setting", "")
        exp_name = item.get("expanded_name", "")

        decision = "Right"
        suggested_override = ""
        verification_notes = []

        # Check A: Valid Market Row Check
        if mkt_row is not None and mkt_row not in valid_market_rows:
            decision = "Wrong"
            verification_notes.append(f"Invalid Market Row {mkt_row}: Row is outside the Austin CT service rows (Rows 16-80).")
            # Special case: DIALYSIS_SVCS_PROCEDURES_1 -> Row 63: Therapeutic Treatments (Dialysis)
            if "DIALYSIS" in d_id:
                suggested_override = "Row 63: Therapeutic Treatments - Outpatient (Dialysis, Chemotherapy)"

        # Check B: Non-Covered / Denied Operational Status
        is_op_not_covered = (op.get("status") == "Not Covered" or op.get("pay_action") == "Deny")
        if is_op_not_covered:
            if mkt_row is not None:
                decision = "Wrong"
                verification_notes.append(f"Operational mismatch: Template sets Status='Not Covered' / Pay Action='Deny' (Reason: {op.get('adj_code')}), but mapped to active Row {mkt_row}.")
                suggested_override = "EXCLUDED / NOT_IN_SCHEDULE"
            else:
                verification_notes.append("Verified: Operational template specifies Not Covered / Deny; correctly excluded.")

        # Check C: Setting / Facility Modality
        if "_ASC_" in d_id and mkt_row is not None:
            if mkt_row not in [26, 61]: # ASC Surgeries / Scopic ASC
                decision = "Review Required"
                verification_notes.append(f"Setting check: Determinant specifies ASC, but mapped to Row {mkt_row} instead of Row 26 (Outpatient Surgery ASC).")
                suggested_override = "Row 26: Outpatient Surgery - Ambulatory Surgery Center"

        if "_OPH_" in d_id and mkt_row is not None:
            # Broad valid OPH service tiers across schedule
            oph_rows = [16, 17, 19, 21, 27, 30, 35, 36, 38, 40, 41, 46, 47, 54, 62, 63, 64]
            if mkt_row not in oph_rows:
                decision = "Review Required"
                verification_notes.append(f"Setting check: Determinant specifies Outpatient Hospital (OPH), mapped to Row {mkt_row}.")
            else:
                verification_notes.append(f"Verified: Outpatient Hospital (OPH) setting correctly aligned with Row {mkt_row}.")

        # Check D: Category / Keyword Entailment
        if "CARDIAC_REHAB" in d_id:
            if mkt_row != 41:
                decision = "Wrong"
                verification_notes.append(f"Clinical mismatch: Cardiac Rehab belongs to Row 41 (Rehabilitative Services), mapped to Row {mkt_row}.")
                suggested_override = "Row 41: Rehabilitative Services - Outpatient"
            else:
                verification_notes.append("Verified: Cardiac Rehab correctly mapped to Row 41 Rehabilitative Services.")

        if "PULMONARY" in d_id:
            if mkt_row != 41:
                decision = "Wrong"
                verification_notes.append(f"Clinical mismatch: Pulmonary Therapy belongs to Row 41 (Rehabilitative Services), mapped to Row {mkt_row}.")
                suggested_override = "Row 41: Rehabilitative Services - Outpatient"

        if ("HEARING_AIDS" in d_id or d_id == "HEARING_AIDS") and "DISPENSING" not in d_id and "FITTING" not in d_id:
            if mkt_row != 50:
                decision = "Wrong"
                verification_notes.append(f"Benefit mismatch: Hearing Aids must map to dedicated Row 50: Hearing Aids.")
                suggested_override = "Row 50: Hearing Aids"

        if "ORTHOTIC" in d_id and "HH" not in d_id:
            if mkt_row != 57:
                decision = "Review Required"
                verification_notes.append(f"Benefit check: Orthotics typically maps to Row 57: Orthotics.")
                suggested_override = "Row 57: Orthotics"

        if "PROSTHETIC" in d_id and "HH" not in d_id and "SUPPLIES" not in d_id:
            if mkt_row != 59:
                decision = "Review Required"
                verification_notes.append(f"Benefit check: Prosthetics typically maps to Row 59: Prosthetic Devices.")
                suggested_override = "Row 59: Prosthetic Devices"

        if d_id.startswith("AMBULANCE_") and mkt_row != 20:
            decision = "Wrong"
            verification_notes.append(f"Service mismatch: Ambulance services must map to Row 20: Ambulance.")
            suggested_override = "Row 20: Ambulance"

        if "URGENT_CARE" in d_id and mkt_row != 23:
            decision = "Wrong"
            verification_notes.append(f"Service mismatch: Urgent care services must map to Row 23: Urgent Care.")
            suggested_override = "Row 23: Urgent Care"

        # Check E: Claim Form Type Professional vs Facility Service Check
        claim_form = op.get("claim_form", "").upper()
        if d_id == "ER_IN_FACILITY_SVCS" or ("ER_" in d_id and claim_form == "HCFA"):
            if mkt_row in [17, 18]:
                verification_notes.append("Verified: ER in-facility service with Claim Form Type HCFA correctly mapped to Physician / Specialist service.")
            elif mkt_row == 21:
                verification_notes.append("Claim Form Type HCFA signifies Professional / Physician services in ER facility. Can align with Row 18 (Specialist) or Row 21 (Emergency Room) depending on plan benefit configuration.")

                # Check F: ACA Preventive Screening Entailment
        if (d_id.startswith("PREV_SVCS_") or d_id.startswith("PRV_SVCS_")) and not is_op_not_covered:
            # Allow legitimate preventive procedure/modality rows (e.g. Row 16, 17, 18, 19, 27, 30, 33, 38, 46)
            valid_prev_rows = [16, 17, 18, 19, 27, 30, 33, 37, 38, 46]
            if mkt_row in valid_prev_rows:
                verification_notes.append(f"Verified: ACA § 2713 preventive determinant correctly aligned with Row {mkt_row}.")
            elif mkt_row is None:
                # Excluded/not in schedule
                pass
            else:
                decision = "Review Required"
                verification_notes.append(f"Preventive service mapped to unexpected Row {mkt_row}.")

        # Compile final record
        notes_str = "; ".join(verification_notes) if verification_notes else "Verified: All deterministic clinical and place of service rules satisfied."
        status_counts[decision] += 1

        verification_results.append({
            "determinant_id": d_id,
            "expanded_name": exp_name,
            "facility_setting": setting,
            "mkt_row": mkt_row,
            "matched_service": matched_svc,
            "clinical_rationale": item.get("clinical_rationale", ""),
            "op_status": op.get("status", ""),
            "op_pay_action": op.get("pay_action", ""),
            "op_share_type": op.get("share_type", ""),
            "op_amount": op.get("amount", ""),
            "op_auth": op.get("auth", "No"),
            "op_referral": op.get("referral", "No"),
            "sme_decision": decision,
            "sme_override": suggested_override,
            "sme_notes": notes_str
        })

    print(f"\nVerification Results Summary across {len(verification_results)} Determinants:")
    for stat, cnt in status_counts.items():
        pct = (cnt / len(verification_results)) * 100
        print(f"  * {stat:<16}: {cnt:3d} ({pct:5.1f}%)")

    # 5. Save Verified Review Workbook
    output_verified_excel = "data/outputs/harbor_health/Harbor_Health_Brute_Force_Verified_SME_Review.xlsx"
    wb_out = openpyxl.Workbook()
    ws1 = wb_out.active
    ws1.title = "Verified SME Review"
    ws1.views.sheetView[0].showGridLines = True

    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    zebra_fill = PatternFill(start_color="F9FAFB", end_color="F9FAFB", fill_type="solid")
    right_fill = PatternFill(start_color="E8F8F5", end_color="E8F8F5", fill_type="solid")     # soft green
    wrong_fill = PatternFill(start_color="FDEDEC", end_color="FDEDEC", fill_type="solid")     # soft red
    review_fill = PatternFill(start_color="FEF9E7", end_color="FEF9E7", fill_type="solid")    # soft yellow
    thin_border = Border(
        left=Side(style='thin', color='D9D9D9'),
        right=Side(style='thin', color='D9D9D9'),
        top=Side(style='thin', color='D9D9D9'),
        bottom=Side(style='thin', color='D9D9D9')
    )

    headers = [
        "Market Service Row",
        "Market Benefit Service Category",
        "Mapped Determinant ID",
        "LLM Expanded Natural Name",
        "Facility Setting / Modality",
        "Current Share Type",
        "Current Amount / Coinsurance",
        "Referral Required (RCSR)",
        "Prior Auth Required",
        "Clinical Mapping Rationale",
        "Match Confidence",
        "SME Decision (Right / Wrong)",
        "SME Correction / Override Service",
        "SME Notes / Comments"
    ]

    for col_idx, h in enumerate(headers, 1):
        cell = ws1.cell(1, col_idx, h)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    sorted_results = sorted(verification_results, key=lambda x: (x.get("mkt_row") if x.get("mkt_row") is not None else 999, x.get("determinant_id", "")))
    dv = DataValidation(type="list", formula1='"Right,Wrong,Review Required"', allow_blank=True)
    ws1.add_data_validation(dv)

    for row_idx, item in enumerate(sorted_results, 2):
        mkt_row = item.get("mkt_row")
        mkt_row_display = mkt_row if mkt_row is not None else "EXCLUDED"
        if mkt_row is not None:
            srv_name = market_services.get(mkt_row, {}).get("name", item.get("matched_service", ""))
        else:
            srv_name = item.get("matched_service", "NOT_IN_SCHEDULE / EXCLUDED")

        dec = item.get("sme_decision", "Right")
        is_zebra = (row_idx % 2 == 0)

        row_data = [
            mkt_row_display,
            srv_name,
            item.get("determinant_id"),
            item.get("expanded_name"),
            item.get("facility_setting"),
            item.get("op_share_type"),
            item.get("op_amount"),
            item.get("op_referral"),
            item.get("op_auth"),
            item.get("clinical_rationale"),
            "High" if dec == "Right" else ("Medium" if dec == "Review Required" else "Low"),
            dec,
            item.get("sme_override"),
            item.get("sme_notes")
        ]

        for col_idx, val in enumerate(row_data, 1):
            cell = ws1.cell(row_idx, col_idx, val)
            cell.font = Font(name="Calibri", size=10)
            cell.border = thin_border
            cell.alignment = Alignment(vertical="center", wrap_text=(col_idx in [2, 4, 10, 14]))
            if col_idx in [1, 5, 6, 7, 8, 9, 11, 12]:
                cell.alignment = Alignment(horizontal="center", vertical="center")
            if col_idx == 12:
                if dec == "Right":
                    cell.fill = right_fill
                elif dec == "Wrong":
                    cell.fill = wrong_fill
                else:
                    cell.fill = review_fill
            elif col_idx in [13, 14]:
                if dec == "Wrong":
                    cell.fill = wrong_fill
                elif dec == "Review Required":
                    cell.fill = review_fill
            elif is_zebra:
                cell.fill = zebra_fill

        dv.add(ws1.cell(row_idx, 12))

    ws1.column_dimensions['A'].width = 14
    ws1.column_dimensions['B'].width = 38
    ws1.column_dimensions['C'].width = 34
    ws1.column_dimensions['D'].width = 36
    ws1.column_dimensions['E'].width = 24
    ws1.column_dimensions['F'].width = 16
    ws1.column_dimensions['G'].width = 16
    ws1.column_dimensions['H'].width = 16
    ws1.column_dimensions['I'].width = 16
    ws1.column_dimensions['J'].width = 48
    ws1.column_dimensions['K'].width = 14
    ws1.column_dimensions['L'].width = 20
    ws1.column_dimensions['M'].width = 34
    ws1.column_dimensions['N'].width = 50
    ws1.freeze_panes = "C2"

    wb_out.save(output_verified_excel)
    print(f"\nSUCCESS: Verified review sheet saved to: {output_verified_excel}")

    # Print any 'Wrong' or 'Review Required' items for transparency
    discrepancies = [r for r in verification_results if r["sme_decision"] in ["Wrong", "Review Required"]]
    print(f"\nFound {len(discrepancies)} items requiring SME attention or correction:")
    for d in discrepancies[:15]:
        print(f"  * [{d['sme_decision']:<15}] {d['determinant_id']:<32} -> {d['sme_notes']} -> Override: {d['sme_override']}")

if __name__ == "__main__":
    run_verification()
