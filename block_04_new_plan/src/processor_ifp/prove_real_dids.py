import openpyxl
from pathlib import Path

downloads = Path(r"C:\Users\HP\Downloads")
wb_j = openpyxl.load_workbook(downloads / "Harbor_Health_Silver_5AS_Grid_JenCreated.xlsx", data_only=True)
wb_g = openpyxl.load_workbook(downloads / "Harbor_Health_Silver_5AS_ServiceLevel_2027_Grid.xlsx", data_only=True)

ws_j = wb_j["HHIFPTX_PAR"]
ws_g = wb_g["HHIFPTX_PAR"]

check_rows = [
    (65, "CT_SCANS_OPH_1"),
    (66, "CT_SCANS_PHY_SVCS_1"),
    (91, "DURABLE_MEDICAL_EQUIPMENT_1"),
    (92, "DURABLE_MEDICAL_EQUIPMENT_AUTH"),
    (175, "IP_FACILITY_PHYS_SVCS_1"),
    (176, "IP_HOSP_ADMIT"),
    (360, "RADIOLOGY_DIAG_PROC_NO_PA_TIER"),
    (361, "RADIOLOGY_DIAG_PROC_PA_TIER"),
    (396, "SURGERY_ASC_FACILITY_1_NO_PA_TIER"),
    (399, "SURGERY_ASC_FACILITY_1_TIER"),
    (402, "SURGERY_OPH_1")
]

fmt = "{:<4} | {:<35} | {:<10} | {:<10} | {:<13} | {:<13} | {:<7} | {:<7} | {:<20}"
print("=" * 125)
print("SIDE-BY-SIDE VERIFICATION: JENNIFER'S REAL INPATIENT, SURGERY, CT, DME ROWS VS GENERATED")
print("=" * 125)
print(fmt.format("Row", "DETERMINANT ID", "Jen Stat", "Gen Stat", "Jen Share", "Gen Share", "Jen Amt", "Gen Amt", "64-Col Match Status"))
print("-" * 125)

for r, expected_did in check_rows:
    did_j = ws_j.cell(r, 1).value
    did_g = ws_g.cell(r, 1).value
    stat_j = str(ws_j.cell(r, 36).value or "")
    stat_g = str(ws_g.cell(r, 36).value or "")
    st_j = str(ws_j.cell(r, 24).value or "")
    st_g = str(ws_g.cell(r, 24).value or "")
    amt_j = str(ws_j.cell(r, 28).value or "")
    amt_g = str(ws_g.cell(r, 28).value or "")
    
    # check all 64 columns for this row
    row_diffs = sum(1 for c in range(1, 65) if str(ws_j.cell(r, c).value or "").strip().lower() != str(ws_g.cell(r, c).value or "").strip().lower())
    m_str = "100% MATCH (0 diffs)" if row_diffs == 0 else f"MISMATCH ({row_diffs} diffs)"
    print(fmt.format(r, did_j, stat_j, stat_g, st_j, st_g, amt_j, amt_g, m_str))
