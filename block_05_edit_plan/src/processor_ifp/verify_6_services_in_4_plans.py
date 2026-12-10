"""
verify_6_services_in_4_plans.py
===============================
Direct, field-by-field verification of the 6 key service categories
across the 4 target plans using their exact HealthAxis Determinant IDs:
  1. Silver_4xs (Open Access / EPO - CSR 73%)
  2. Silver_2x  (HMO - AI/AN $0 Cost Share)
  3. Gold_3x    (HMO - AI/AN Ltd Cost Share)
  4. Silver_1xs (Open Access / EPO - Base Silver)
"""

import openpyxl
from pathlib import Path

DOWNLOADS = Path(r"C:\Users\HP\Downloads")

PLANS = [
    ("Silver_4xs", DOWNLOADS / "Harbor_Health_Silver_4xs_2027_Grid.xlsx", "Open Access / EPO (CSR 73%)", False, 2900),
    ("Silver_2x",  DOWNLOADS / "Harbor_Health_Silver_2x_2027_Grid.xlsx",  "HMO (AI/AN $0 Cost Share)",   True,  0),
    ("Gold_3x",    DOWNLOADS / "Harbor_Health_Gold_3x_2027_Grid.xlsx",    "HMO (AI/AN Ltd Cost Share)",   True,  0),
    ("Silver_1xs", DOWNLOADS / "Harbor_Health_Silver_1xs_2027_Grid.xlsx", "Open Access / EPO (Base Silver)", False, 6400),
]

# The 6 key service categories mapped to their real verbatim Determinant IDs
TARGET_SERVICES = [
    {
        "service": "1. Inpatient Hospital Facility",
        "did": "IP_HOSP_ADMIT",
        "row_idx": 176,
        "name": "INPATIENT HOSPITAL ADMIT",
        "sched_source": "Row 28 (Inpatient Admissions)"
    },
    {
        "service": "2. Inpatient Hospital Physician",
        "did": "IP_FACILITY_PHYS_SVCS_1",
        "row_idx": 175,
        "name": "INPATIENT FACILITY PHYSICIAN SERVICES",
        "sched_source": "Row 28 (Inpatient Admissions)"
    },
    {
        "service": "3. Outpatient Hospital Surgery",
        "did": "SURGERY_OPH_1",
        "row_idx": 402,
        "name": "OPH - SURGERY",
        "sched_source": "Row 30 (Outpatient Surgery - Hospital)"
    },
    {
        "service": "4. Ambulatory Surgery Center (ASC)",
        "did": "SURGERY_ASC_FACILITY_1_TIER",
        "row_idx": 399,
        "name": "SURGERY_ASC_FACILITY_1_TIER",
        "sched_source": "Row 29 (Outpatient Surgery - ASC)"
    },
    {
        "service": "5. Diagnostic Radiology Procedure",
        "did": "RADIOLOGY_DIAG_PROC_PA_TIER",
        "row_idx": 361,
        "name": "RADIOLOGY_DIAG_PROC_PA_TIER",
        "sched_source": "Row 41 (X-ray & Diagnostic Ultrasound)"
    },
    {
        "service": "6. CT Scans Physician / Advanced Imaging",
        "did": "CT_SCANS_PHY_SVCS_1",
        "row_idx": 66,
        "name": "CT SCANS PHYSICIAN SERVICES",
        "sched_source": "Row 33 (Advanced Imaging)"
    }
]

print("=" * 135)
print("VERIFYING THE 6 SERVICES ACROSS THE 4 TARGET PLANS (REAL DETERMINANT IDS)")
print("=" * 135)

fmt = "{:<32} | {:<28} | {:<10} | {:<13} | {:<8} | {:<5} | {:<5} | {:<8} | {:<8} | {:<8}"

for plan_code, fpath, ptype, exp_ref, plan_ded in PLANS:
    print(f"\n########################################################################################################################")
    print(f"PLAN: {plan_code} | Type: {ptype} | Deductible: ${plan_ded:,}")
    print(f"Workbook Deliverable: {fpath.name}")
    print(f"########################################################################################################################")
    
    wb = openpyxl.load_workbook(fpath, data_only=True)
    ws = wb["HHIFPTX_PAR"]
    
    # Map headers from row 10
    col_map = {}
    for c in range(1, 65):
        h = ws.cell(row=10, column=c).value
        if h:
            col_map[str(h).strip()] = c
            
    c_did = col_map["DETERMINANT ID"]
    c_st = col_map["Share Type"]
    c_amt = col_map["Amount ($)"]
    c_ded = col_map["Applies to Plan Deductible"]
    c_moop = col_map["Applies to Plan MOOP"]
    c_status = col_map["Status"]
    c_ref = col_map["IsReferral"]
    c_auth = col_map["Authorization Required (Y/N)"]
    c_auth_amt = col_map["Authorization Amount ($)"]
    
    print(fmt.format("Service Category", "Real Determinant ID", "Status", "Share Type", "Amount", "Ded", "MOOP", "Referral", "Auth Req", "Auth Amt"))
    print("-" * 145)
    
    for item in TARGET_SERVICES:
        svc_name = item["service"]
        target_did = item["did"]
        r = item["row_idx"]
        
        # Verify row matches DID
        actual_did = ws.cell(row=r, column=c_did).value
        if actual_did != target_did:
            # Fallback search if row moved
            for check_r in range(11, 449):
                if ws.cell(row=check_r, column=c_did).value == target_did:
                    r = check_r
                    break
                    
        status = str(ws.cell(row=r, column=c_status).value or "")
        st = str(ws.cell(row=r, column=c_st).value or "")
        amt = ws.cell(row=r, column=c_amt).value
        ded = str(ws.cell(row=r, column=c_ded).value or "-")
        moop = str(ws.cell(row=r, column=c_moop).value or "-")
        ref = str(ws.cell(row=r, column=c_ref).value or "-")
        auth = str(ws.cell(row=r, column=c_auth).value or "-")
        auth_amt = ws.cell(row=r, column=c_auth_amt).value
        
        amt_str = f"{amt}" if amt is not None else "-"
        auth_amt_str = f"${auth_amt:,.0f}" if auth_amt is not None else "-"
        
        print(fmt.format(svc_name, target_did, status, st, amt_str, ded, moop, ref, auth, auth_amt_str))
