"""
verify_schedule_to_determinants.py
==================================
Extracts and audits the exact raw cost shares from the Schedule of Benefits
and reconciles them directly against the 4 generated deliverables:
  1. Harbor_Health_Silver_4xs_2027_Grid.xlsx
  2. Harbor_Health_Silver_2x_2027_Grid.xlsx
  3. Harbor_Health_Gold_3x_2027_Grid.xlsx
  4. Harbor_Health_Silver_1xs_2027_Grid.xlsx
"""

import openpyxl
from pathlib import Path
import json

DOWNLOADS = Path(r"C:\Users\HP\Downloads")
SCHEDULE_PATH = Path(r"data/inputs/harbor_health/FINAL_2027 IFP Plans by Market_8.8.26 10.2.26.xlsx")

wb_sched = openpyxl.load_workbook(SCHEDULE_PATH, data_only=True)
ws_rcsr = wb_sched["Austin RCSR"]

PLAN_COLS = {
    "Silver_4xs": 33,
    "Silver_2x": 8,
    "Gold_3x": 5,
    "Silver_1xs": 30
}

# 1. Print Raw Schedule Cost Shares for all Key Service Rows
print("=" * 115)
print("1. RAW SOURCE EVIDENCE: 2027 SCHEDULE OF BENEFITS (AUSTIN RCSR)")
print("=" * 115)
fmt = "{:<4} | {:<42} | {:<16} | {:<16} | {:<16} | {:<16}"
print(fmt.format("Row", "Service Category Description", "Silver_4xs (C33)", "Silver_2x (C8)", "Gold_3x (C5)", "Silver_1xs (C30)"))
print("-" * 115)

for r in range(14, 45):
    label = ws_rcsr.cell(row=r, column=1).value
    if not label:
        continue
    lbl_clean = " ".join(str(label).split())[:42]
    c_s4 = " ".join(str(ws_rcsr.cell(row=r, column=33).value or "").split())[:16]
    c_s2 = " ".join(str(ws_rcsr.cell(row=r, column=8).value or "").split())[:16]
    c_g3 = " ".join(str(ws_rcsr.cell(row=r, column=5).value or "").split())[:16]
    c_s1 = " ".join(str(ws_rcsr.cell(row=r, column=30).value or "").split())[:16]
    print(fmt.format(r, lbl_clean, c_s4, c_s2, c_g3, c_s1))

# 2. Check Key Clinical Determinants in the Generated Grids
print("\n" + "=" * 115)
print("2. DELIVERABLE RECONCILIATION: COST SHARE IN THE 4 GENERATED BENEFIT GRIDS")
print("=" * 115)

# Representative sample of core clinical determinants across all service categories
SAMPLE_DIDS = [
    # Primary Care
    ("PCP_PHYS_SVCS_1", "Primary Care Physician Visit", "Row 18 (PCP)"),
    ("EVAL_MGMNT_VISITS_PCP_SVCS_1", "PCP Evaluation & Management", "Row 18 (PCP)"),
    # Specialist
    ("SPEC_SVCS_EVAL_MGMNT", "Specialist Visit / E&M", "Row 21 (Specialist)"),
    ("SPEC_SVCS_NO_PA_1", "Specialist Services (No PA)", "Row 21 (Specialist)"),
    # Urgent Care & Emergency
    ("URGENT_CARE_OPH", "Urgent Care Clinic Visit", "Row 27 (Urgent Care)"),
    ("EMERGENCY_ROOM_OPH", "Emergency Room Facility Visit", "Row 25 (ER)"),
    ("ER_IN_FACILITY_SVCS", "Emergency Physician / Services", "Row 25 (ER)"),
    # Inpatient & Outpatient Surgery
    ("INPATIENT_HOSPITAL_FACILITY", "Inpatient Hospital Facility Stay", "Row 29 (Inpatient)"),
    ("INPATIENT_HOSPITAL_PHYS_SVCS", "Inpatient Physician & Surgical", "Row 29 (Inpatient)"),
    ("OUTPATIENT_SURGERY_FACILITY_OPH", "Outpatient Surgery Facility", "Row 30 (OP Surgery)"),
    ("AMBULATORY_SURGICAL_CENTER", "Ambulatory Surgery Center (ASC)", "Row 30 (ASC Surgery)"),
    # Diagnostic Imaging & Labs
    ("RADIOLOGY_DIAG_PROC_TIER", "Diagnostic Radiology / X-Ray", "Row 33 (Diag Imaging)"),
    ("CT_SCAN_PHYS_SVCS_SPEC", "CT Scan (High-Tech Radiology)", "Row 33 (Adv Imaging)"),
    ("LABS_INDEPENDENT_1_TIER", "Independent Diagnostic Lab", "Row 34 (Diagnostic Lab)"),
    # Outpatient Therapy & Rehab
    ("PT_PHYS_SVC_1", "Physical Therapy (PT)", "Row 40/41 (Therapy)"),
    ("OT_PHYS_SVCS_1", "Occupational Therapy (OT)", "Row 40/41 (Therapy)"),
    ("ST_PHY_SVCS_1", "Speech Therapy (ST)", "Row 40/41 (Therapy)"),
    ("CHIRO_PHYS_SVCS_1", "Chiropractic Care", "Row 40/41 (Therapy)"),
    # Ambulance & DME
    ("AMBULANCE_EMERGENT_GROUND", "Emergent Ground Ambulance", "Row 24 (Ambulance)"),
    ("DME_PURCHASE_OVER_2000", "DME Purchase > $2,000", "Row 42 (DME)"),
    # Preventive (ACA 2713)
    ("ANNUAL_PHYSICAL_EXAM", "Annual Preventive Physical Exam", "Row 16 (Preventive)"),
    ("DIAG_MAMMO_OPH_1", "Screening Mammography", "Row 16 (Preventive)"),
    # Excluded Services
    ("ACUPUNCTURE_OFFICE_VISITS_1", "Acupuncture Services", "N/A (Excluded)"),
    ("COSMETIC_SURGERY_COM", "Cosmetic Surgery", "N/A (Excluded)"),
    ("DENTAL_COMPREHENSIVE_SVCS_1", "Comprehensive Dental", "N/A (Excluded)")
]

GRID_FILES = {
    "Silver_4xs": DOWNLOADS / "Harbor_Health_Silver_4xs_2027_Grid.xlsx",
    "Silver_2x": DOWNLOADS / "Harbor_Health_Silver_2x_2027_Grid.xlsx",
    "Gold_3x": DOWNLOADS / "Harbor_Health_Gold_3x_2027_Grid.xlsx",
    "Silver_1xs": DOWNLOADS / "Harbor_Health_Silver_1xs_2027_Grid.xlsx"
}

for plan_code, fpath in GRID_FILES.items():
    print(f"\n>>> PLAN: {plan_code} (File: {fpath.name})")
    wb = openpyxl.load_workbook(fpath, data_only=True)
    ws = wb["HHIFPTX_PAR"]
    
    # Read headers from row 10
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
    
    # Index rows by DID
    did_rows = {}
    for r in range(11, 449):
        did = ws.cell(row=r, column=c_did).value
        if did and did not in did_rows:
            did_rows[did] = r
            
    print(f"{'DETERMINANT ID':<34} | {'Status':<11} | {'Share Type':<14} | {'Amount':<8} | {'Ded':<5} | {'MOOP':<5} | {'Referral':<8} | {'Parent Service'}")
    print("-" * 115)
    
    for did, desc, mkt_row in SAMPLE_DIDS:
        r = did_rows.get(did)
        if not r:
            print(f"{did:<34} | NOT FOUND")
            continue
            
        status = str(ws.cell(row=r, column=c_status).value or "")
        st = str(ws.cell(row=r, column=c_st).value or "")
        amt = ws.cell(row=r, column=c_amt).value
        ded = str(ws.cell(row=r, column=c_ded).value or "-")
        moop = str(ws.cell(row=r, column=c_moop).value or "-")
        ref = str(ws.cell(row=r, column=c_ref).value or "-")
        
        amt_str = f"{amt}" if amt is not None else "-"
        print(f"{did:<34} | {status:<11} | {st:<14} | {amt_str:<8} | {ded:<5} | {moop:<5} | {ref:<8} | {mkt_row}")
