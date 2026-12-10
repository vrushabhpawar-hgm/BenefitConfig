"""
audit_complete_cost_share_4_plans.py
====================================
Comprehensive cost-share & business rule verification for:
  - Silver_4xs (Open Access / EPO - CSR 73%)
  - Silver_2x  (HMO - AI/AN $0 Cost Share)
  - Gold_3x    (HMO - AI/AN Ltd Cost Share)
  - Silver_1xs (Open Access / EPO - Base Silver)
Across ALL major clinical services and their governing Schedule of Benefits rows.
"""

import openpyxl
from pathlib import Path
import pandas as pd

DOWNLOADS = Path(r"C:\Users\HP\Downloads")

PLANS = [
    ("Silver_4xs", DOWNLOADS / "Harbor_Health_Silver_4xs_2027_Grid.xlsx", "Open Access / EPO", "73% CSR", 2900, 9000, False),
    ("Silver_2x",  DOWNLOADS / "Harbor_Health_Silver_2x_2027_Grid.xlsx",  "HMO Gatekeeper",   "AI/AN $0", 0,    0,     True),
    ("Gold_3x",    DOWNLOADS / "Harbor_Health_Gold_3x_2027_Grid.xlsx",    "HMO Gatekeeper",   "AI/AN Ltd", 0,    9950,  True),
    ("Silver_1xs", DOWNLOADS / "Harbor_Health_Silver_1xs_2027_Grid.xlsx", "Open Access / EPO", "Base 70%", 6400, 10300, False),
]

CORE_SERVICES = [
    ("Primary Care (PCP)", "PCP_PHYS_SVCS_1", 18),
    ("Specialist Office Visit", "SPEC_SVCS_EVAL_MGMNT", 21),
    ("Urgent Care", "URGENT_CARE_OPH", 26),
    ("Emergency Room", "EMERGENCY_ROOM_OPH", 24),
    ("Ambulance (Emergent Ground)", "AMBULANCE_EMERGENT_GROUND", 23),
    ("Inpatient Hospital Facility", "IP_HOSP_ADMIT", 28),
    ("Inpatient Physician Services", "IP_FACILITY_PHYS_SVCS_1", 28),
    ("Outpatient Surgery (Hospital)", "SURGERY_OPH_1", 30),
    ("Outpatient Surgery (ASC)", "SURGERY_ASC_FACILITY_1_TIER", 29),
    ("Diagnostic Radiology / X-Ray", "RADIOLOGY_DIAG_PROC_PA_TIER", 41),
    ("CT Scans / Advanced Imaging", "CT_SCANS_PHY_SVCS_1", 33),
    ("Diagnostic Labs", "LABS_INDEPENDENT_1_TIER", 36),
    ("Physical Therapy (PT)", "PT_PHYS_SVC_1", 44),
    ("Chiropractic Care", "CHIRO_PHYS_SVCS_1", 44),
    ("DME Purchase", "DURABLE_MEDICAL_EQUIPMENT_1", 47),
    ("Annual Physical (Preventive)", "ANNUAL_PHYSICAL_EXAM", 19),
    ("Acupuncture (Excluded)", "ACUPUNCTURE_OFFICE_VISITS_1", None)
]

fmt = "{:<32} | {:<28} | {:<16} | {:<16} | {:<16} | {:<16}"
print("=" * 135)
print("COMPREHENSIVE AUDIT: COST SHARE ACROSS ALL CORE SERVICES IN THE 4 PLANS")
print("=" * 135)
print(fmt.format("Service Category", "Determinant ID", "Silver_4xs (EPO)", "Silver_2x (HMO)", "Gold_3x (HMO)", "Silver_1xs (EPO)"))
print("-" * 135)

# Load all 4 workbooks
workbooks = {}
for code, fpath, ptype, tier, ded, moop, is_ref in PLANS:
    wb = openpyxl.load_workbook(fpath, data_only=True)
    ws = wb["HHIFPTX_PAR"]
    # map did to row
    did_map = {}
    for r in range(11, 449):
        did = ws.cell(row=r, column=1).value
        if did:
            did_map[did] = r
    workbooks[code] = (ws, did_map)

for cat_name, target_did, sched_row in CORE_SERVICES:
    row_vals = []
    for code, fpath, ptype, tier, ded, moop, is_ref in PLANS:
        ws, did_map = workbooks[code]
        r = did_map.get(target_did)
        if not r:
            row_vals.append("NOT FOUND")
            continue
            
        status = ws.cell(row=r, column=36).value
        st = ws.cell(row=r, column=24).value
        amt = ws.cell(row=r, column=28).value
        ded_flag = ws.cell(row=r, column=3).value
        
        if status == "Not Covered":
            cell_str = "Not Covered ($0)"
        elif st == "Co-payment":
            cell_str = f"${amt} Copay"
        elif st == "Co-insurance":
            ded_suffix = " (after ded)" if ded_flag == "Yes" else ""
            cell_str = f"{amt}% Co-ins{ded_suffix}"
        else:
            cell_str = f"{st} {amt}"
            
        row_vals.append(cell_str)
        
    print(fmt.format(cat_name, target_did, row_vals[0], row_vals[1], row_vals[2], row_vals[3]))
