"""
audit_service_to_determinants_jen.py
====================================
End-to-end verification of Cost Share per Service Category and Determinant
directly against Jennifer's Ground Truth Workbooks using VERBATIM Determinant IDs:
  1. Silver_5AS (Open Access / EPO)
  2. Silver_5A  (HMO Gatekeeper)
  3. Silver_6AS (Open Access / EPO - 94% CSR)
"""

import openpyxl
from pathlib import Path

DOWNLOADS = Path(r"C:\Users\HP\Downloads")
SCHEDULE_PATH = Path(r"data/inputs/harbor_health/FINAL_2027 IFP Plans by Market_8.8.26 10.2.26.xlsx")

wb_sched = openpyxl.load_workbook(SCHEDULE_PATH, data_only=True)
ws_rcsr = wb_sched["Austin RCSR"]

# Jennifer Ground Truth Workbooks
JEN_PLANS = [
    ("Silver_5AS", DOWNLOADS / "Harbor_Health_Silver_5AS_Grid_JenCreated.xlsx", 34, "Open Access / EPO"),
    ("Silver_5A",  DOWNLOADS / "Harbor_Health_Silver_5A_Grid_JenCreated.xlsx",  11, "HMO Gatekeeper"),
    ("Silver_6AS", DOWNLOADS / "Harbor_Health_Silver_6AS_Grid_JenCreated.xlsx", 35, "Open Access / EPO (94% CSR)")
]

# EXACT Verbatim Determinant IDs as present in HealthAxis and Jennifer's Grids
VERBATIM_SERVICES = [
    {
        "category": "Primary Care (PCP)",
        "sched_row": 20,
        "dids": [
            ("PCP_PHYS_SVCS_1", "Primary Care Physician Visit"),
            ("TELEMED_PHY_SVCS_PCP_1", "Telemedicine Primary Care"),
            ("APPLIED_BEHAVIOR_ANALYSIS_ABA", "Applied Behavior Analysis (ABA)")
        ]
    },
    {
        "category": "Specialist Visit",
        "sched_row": 21,
        "dids": [
            ("SPEC_SVCS_EVAL_MGMNT", "Specialist Evaluation & Management"),
            ("TELEMED_PHY_SVCS_SPEC_1", "Telemedicine Specialist"),
            ("SPEC_SVCS_NO_PA_1", "Specialist Services (No PA)")
        ]
    },
    {
        "category": "Urgent Care",
        "sched_row": 26,
        "dids": [
            ("URGENT_CARE_OPH", "Urgent Care Outpatient Facility"),
            ("URGENT_CARE_VISITS", "Urgent Care Visits")
        ]
    },
    {
        "category": "Emergency Room",
        "sched_row": 24,
        "dids": [
            ("EMERGENCY_ROOM_OPH", "Emergency Room Outpatient Facility"),
            ("ER_IN_FACILITY_SVCS", "ER In-Facility Services")
        ]
    },
    {
        "category": "Ambulance",
        "sched_row": 23,
        "dids": [
            ("AMBULANCE_EMERGENT_GROUND", "Emergent Ground Ambulance"),
            ("AMBULANCE_EMERGENT_AIR", "Emergent Air Ambulance")
        ]
    },
    {
        "category": "Inpatient Admissions",
        "sched_row": 28,
        "dids": [
            ("IP_HOSP_ADMIT", "Inpatient Hospital Admission"),
            ("IP_FACILITY_PHYS_SVCS_1", "Inpatient Facility Physician Services"),
            ("IP_PSYCH_ADMIT", "Inpatient Psych Admission")
        ]
    },
    {
        "category": "Outpatient Surgery",
        "sched_row": 29,
        "dids": [
            ("SURGERY_OPH_1", "Outpatient Hospital Surgery Facility"),
            ("SURGERY_ASC_FACILITY_1_TIER", "Ambulatory Surgery Center (ASC) Facility"),
            ("SURGERY_SPEC_SVCS_COM", "Surgical Specialist Services")
        ]
    },
    {
        "category": "Therapy (PT/OT/ST/Chiro)",
        "sched_row": 44,
        "dids": [
            ("PT_PHYS_SVC_1", "Physical Therapy"),
            ("OT_PHYS_SVCS_1", "Occupational Therapy"),
            ("ST_PHY_SVCS_1", "Speech Therapy"),
            ("CHIRO_PHYS_SVCS_1", "Chiropractic Care")
        ]
    },
    {
        "category": "Diagnostic Labs",
        "sched_row": 36,
        "dids": [
            ("LABS_INDEPENDENT_1_TIER", "Independent Diagnostic Labs"),
            ("LABS_OFFICE_SPEC_1", "Specialist Office Labs"),
            ("GENETIC_TEST_LABS_TIER", "Genetic Testing Labs")
        ]
    },
    {
        "category": "Radiology & Advanced Imaging",
        "sched_row": 32,
        "dids": [
            ("CT_SCANS_OPH_1", "CT Scans Outpatient Facility"),
            ("CT_SCANS_PHY_SVCS_1", "CT Scans Physician Services"),
            ("RADIOLOGY_DIAG_PROC_PA_TIER", "Diagnostic Radiology Procedure")
        ]
    },
    {
        "category": "DME & Prosthetics",
        "sched_row": 47,
        "dids": [
            ("DURABLE_MEDICAL_EQUIPMENT_1", "Durable Medical Equipment Purchase"),
            ("DURABLE_MEDICAL_EQUIPMENT_AUTH", "DME Prior Auth Category"),
            ("PROSTHETIC_PROCEDURES_1", "Prosthetic Procedures")
        ]
    },
    {
        "category": "Preventive Care (ACA 2713)",
        "sched_row": 19,
        "dids": [
            ("ANNUAL_PHYSICAL_EXAM", "Annual Preventive Physical Exam"),
            ("DIAG_MAMMO_OPH_1", "Screening Mammography"),
            ("PREV_SVCS_COLONOSCOPIES_SIGMOIDOSCOPIES", "Preventive Colonoscopy")
        ]
    },
    {
        "category": "Excluded Services",
        "sched_row": None,
        "dids": [
            ("ACUPUNCTURE_OFFICE_VISITS_1", "Acupuncture Services"),
            ("COSMETIC_SURGERY_COM", "Cosmetic Surgery"),
            ("DENTAL_COMPREHENSIVE_SVCS_1", "Comprehensive Dental Services")
        ]
    }
]

print("=" * 135)
print("AUDIT: VERIFYING COST SHARE PER SERVICE & DETERMINANT AGAINST JENNIFER GROUND TRUTH")
print("=" * 135)

fmt = "{:<25} | {:<32} | {:<11} | {:<13} | {:<8} | {:<5} | {:<5} | {:<8} | {:<14}"

for plan_code, fpath, col_idx, model_type in JEN_PLANS:
    print(f"\n########################################################################################################################")
    print(f"PLAN: {plan_code} [{model_type}] (Col {col_idx} in Austin RCSR)")
    print(f"Benchmark Deliverable: {fpath.name}")
    print(f"########################################################################################################################")
    
    sched_ded = ws_rcsr.cell(row=16, column=col_idx).value
    sched_moop = ws_rcsr.cell(row=17, column=col_idx).value
    print(f"Schedule Deductible: {sched_ded} | Schedule MOOP: {sched_moop}\n")
    
    wb_jen = openpyxl.load_workbook(fpath, data_only=True)
    ws_jen = wb_jen["HHIFPTX_PAR"]
    
    # Map headers
    col_map = {}
    for c in range(1, 65):
        h = ws_jen.cell(row=10, column=c).value
        if h:
            col_map[str(h).strip()] = c
            
    c_did = col_map["DETERMINANT ID"]
    c_st = col_map["Share Type"]
    c_amt = col_map["Amount ($)"]
    c_ded = col_map["Applies to Plan Deductible"]
    c_moop = col_map["Applies to Plan MOOP"]
    c_status = col_map["Status"]
    c_ref = col_map["IsReferral"]
    c_lim_v = col_map["Primary Limit Value"]
    c_lim_t = col_map["Primary Limit Type"]
    
    # Index rows by DID
    did_rows = {}
    for r in range(11, 449):
        did = ws_jen.cell(row=r, column=c_did).value
        if did and did not in did_rows:
            did_rows[did] = r
            
    print(fmt.format("Service Category", "Determinant ID", "Status", "Share Type", "Amount", "Ded", "MOOP", "Referral", "Limit"))
    print("-" * 135)
    
    for svc in VERBATIM_SERVICES:
        cat = svc["category"]
        for did, desc in svc["dids"]:
            r = did_rows.get(did)
            if not r:
                print(fmt.format(cat, did, "NOT FOUND", "-", "-", "-", "-", "-", "-"))
                continue
                
            status = str(ws_jen.cell(row=r, column=c_status).value or "")
            st = str(ws_jen.cell(row=r, column=c_st).value or "")
            amt = ws_jen.cell(row=r, column=c_amt).value
            ded = str(ws_jen.cell(row=r, column=c_ded).value or "-")
            moop = str(ws_jen.cell(row=r, column=c_moop).value or "-")
            ref = str(ws_jen.cell(row=r, column=c_ref).value or "-")
            lim_v = ws_jen.cell(row=r, column=c_lim_v).value
            lim_t = ws_jen.cell(row=r, column=c_lim_t).value
            
            lim_str = f"{lim_v} {lim_t}" if lim_v is not None and str(lim_v).strip() != "" else "-"
            amt_str = f"{amt}" if amt is not None else "-"
            
            print(fmt.format(cat, did, status, st, amt_str, ded, moop, ref, lim_str))
