import sys
import openpyxl
import json
import re
import shutil
from pathlib import Path
from collections import defaultdict

PROJECT_ROOT = Path(__file__).resolve().parent.parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

DOWNLOADS = Path(r"C:\Users\HP\Downloads")
TEMPLATE_PATH = DOWNLOADS / "Harbor_Health_Silver_5AS_Grid_JenCreated.xlsx"
SCHEDULE_PATH = PROJECT_ROOT / "data/inputs/harbor_health/FINAL_2027 IFP Plans by Market_8.8.26 10.2.26.xlsx"
CATALOG_PATH = PROJECT_ROOT / "data/outputs/harbor_health/hh_service_to_determinant_map.json"
REVIEW_COMMENTS_JSON = PROJECT_ROOT / "data/inputs/harbor_health/gold_1a_review_comments_by_network.json"
OUTPUT_PATH = DOWNLOADS / "Harbor_Health_Silver_4AS_2027_Grid.xlsx"
SME_VERIFIED_PATH = DOWNLOADS / "Harbor_Health_Silver_4AS_2027_Grid_Verified.xlsx"

print("=" * 85)
print("TESTING BENEFIT ENGINE WITH DYNAMIC RATES & REVIEW JSON FIXES")
print("=" * 85)

# 1. Load Catalog & Review Comments
with open(CATALOG_PATH, "r", encoding="utf-8") as f:
    catalog_list = json.load(f)
catalog = {item["det_id"]: item for item in catalog_list}

with open(REVIEW_COMMENTS_JSON, "r", encoding="utf-8") as f:
    review_by_network = json.load(f)

# 2. Load Schedule Workbook
wb_sched = openpyxl.load_workbook(SCHEDULE_PATH, data_only=True)
ws_sched = wb_sched["Austin RCSR"]

# Dynamically locate Silver 4AS column in Austin RCSR
target_col = None
for c in range(2, ws_sched.max_column + 1):
    pid = str(ws_sched.cell(11, c).value or "").strip().lower()
    pnm = str(ws_sched.cell(10, c).value or "").strip().lower()
    tier = str(ws_sched.cell(7, c).value or "").lower()
    if "not offered" in tier:
        continue
    if pid == "silver_4as" or "silver 4as" in pnm:
        target_col = c
        break

if not target_col:
    raise ValueError("Could not find Silver 4AS in schedule!")

print(f"Located Silver 4AS in Schedule Column: {target_col}")

# Extract Deductibles, MOOP, Rates dynamically from column
mem_ded_raw = str(ws_sched.cell(16, target_col).value or "")
moop_raw = str(ws_sched.cell(17, target_col).value or "")
ded_nums = [float(n) for n in re.findall(r"\d+", mem_ded_raw.replace(",", ""))][:2]
moop_nums = [float(n) for n in re.findall(r"\d+", moop_raw.replace(",", ""))][:2]

mem_ded = ded_nums[0] if ded_nums else 0.0
fam_ded = ded_nums[1] if len(ded_nums) > 1 else mem_ded * 2
mem_moop = moop_nums[0] if moop_nums else 0.0
fam_moop = moop_nums[1] if len(moop_nums) > 1 else mem_moop * 2

def parse_rate(val):
    val_str = str(val or "").strip()
    if not val_str or val_str in ["0", "$0"]:
        return ("Co-payment", 0.0)
    if "%" in val_str:
        m = re.search(r"(\d+)\s*%", val_str)
        return ("Co-insurance", float(m.group(1)) if m else 0.0)
    m_dollar = re.search(r"\$\s*(\d+)", val_str.replace(",", ""))
    if m_dollar:
        return ("Co-payment", float(m_dollar.group(1)))
    try:
        f = float(val_str)
        if 0.0 < f < 1.0:
            return ("Co-insurance", float(round(f * 100)))
        return ("Co-payment", float(f))
    except ValueError:
        pass
    return ("Co-payment", 0.0)

# Rates extracted dynamically from Schedule rows
rates = {
    "PCP": parse_rate(ws_sched.cell(20, target_col).value),
    "SPECIALIST": parse_rate(ws_sched.cell(21, target_col).value),
    "EXPRESS_CARE": parse_rate(ws_sched.cell(25, target_col).value or ws_sched.cell(20, target_col).value),
    "URGENT_CARE": parse_rate(ws_sched.cell(26, target_col).value),
    "AMBULANCE": parse_rate(ws_sched.cell(23, target_col).value),
    "EMERGENCY_ROOM": parse_rate(ws_sched.cell(24, target_col).value),
    "INPATIENT": parse_rate(ws_sched.cell(28, target_col).value),
    "OUTPATIENT_SURGERY": parse_rate(ws_sched.cell(29, target_col).value or ws_sched.cell(28, target_col).value),
    "FREESTANDING_PROC": parse_rate(ws_sched.cell(29, target_col).value or ws_sched.cell(28, target_col).value),
    "THERAPY": parse_rate(ws_sched.cell(44, target_col).value),
    "ENTERAL": parse_rate(ws_sched.cell(51, target_col).value), # DYNAMIC ROW 51
    "MENTAL_HEALTH": parse_rate(ws_sched.cell(22, target_col).value or ws_sched.cell(20, target_col).value),
    "DME": parse_rate(ws_sched.cell(50, target_col).value),
    "HEARING_AIDS": parse_rate(ws_sched.cell(53, target_col).value)
}

print(f"Dynamic Deductible: ${mem_ded:,.1f} / ${fam_ded:,.1f}")
print(f"Dynamic MOOP:       ${mem_moop:,.1f} / ${fam_moop:,.1f}")
print(f"Dynamic Enteral:    {rates['ENTERAL'][0]} ${rates['ENTERAL'][1]:.1f}")
print(f"Dynamic PCP:        {rates['PCP'][0]} ${rates['PCP'][1]:.1f}")
print(f"Dynamic Specialist: {rates['SPECIALIST'][0]} ${rates['SPECIALIST'][1]:.1f}")

# Clone styled master template
shutil.copyfile(TEMPLATE_PATH, OUTPUT_PATH)
wb_out = openpyxl.load_workbook(OUTPUT_PATH)
sheets = ['HHIFPTX_PAR', 'HHTX_NONPAR', 'HHIFPFHTX_PAR']

headers = [wb_out['HHIFPTX_PAR'].cell(row=10, column=c).value for c in range(1, 65)]
h_idx = {h: i + 1 for i, h in enumerate(headers)}

plan_code_upper = "SILVER_4AS"
plan_name = "Harbor Health Silver 4AS"

for sname in sheets:
    ws = wb_out[sname]
    net_review = review_by_network.get(sname, {})
    
    # Header Metadata Rows 1-7
    ws.cell(1, 1).value = f"{plan_code_upper} - {plan_name}"
    ws.cell(6, 2).value = mem_ded
    ws.cell(6, 3).value = fam_ded
    ws.cell(7, 2).value = mem_moop
    ws.cell(7, 3).value = fam_moop
    
    occ_counts = defaultdict(int)
    
    for r in range(11, 449):
        # Unquote formulas
        for c in range(1, 65):
            val = ws.cell(r, c).value
            if isinstance(val, str) and val.startswith('="') and val.endswith('"'):
                ws.cell(r, c).value = val[2:-1]
                
        did = str(ws.cell(r, h_idx['DETERMINANT ID']).value or '').strip()
        ord_v = int(str(ws.cell(r, h_idx['Order']).value or '1').strip() or 1)
        occ_counts[did] += 1
        occ_num = occ_counts[did]
        net_key = f"{did}_{occ_num}"
        
        # Plan Code & Name (Uppercase standard)
        ws.cell(r, h_idx['Plan Code']).value = plan_code_upper
        ws.cell(r, h_idx['Plan Name']).value = plan_name
        ws.cell(r, h_idx['Network']).value = sname
        
        # Resolve category and status from catalog
        cat_entry = catalog.get(did, {})
        category = cat_entry.get("service_category", "")
        status = cat_entry.get("status", "Covered")
        
        # Cost-share resolution
        if status == "Not Covered":
            st, amt = "Co-insurance", 0.0
            limit_val, limit_typ, limit_pv, limit_pt = None, None, None, None
        elif "Preventive" in category or "Routine OB/GYN" in category or "Prenatal" in category or "Kindbody" in category or "Transplant" in category or ("Vision" in category and "Eyewear" not in category and "EYEWEAR" not in did):
            st, amt = "Co-insurance", 0.0
            limit_val, limit_typ, limit_pv, limit_pt = None, None, None, None
        elif "Opioid" in category:
            st = "Co-insurance" if (rates["PCP"][0] == "Co-insurance" or ord_v == 1) else "Co-payment"
            amt = 0.0
            limit_val, limit_typ, limit_pv, limit_pt = None, None, None, None
        elif "Primary Care" in category:
            st, amt = rates["PCP"]
            limit_val, limit_typ, limit_pv, limit_pt = None, None, None, None
        elif "Specialist" in category:
            st, amt = rates["SPECIALIST"]
            limit_val, limit_typ, limit_pv, limit_pt = None, None, None, None
        elif "Express Care" in category:
            st, amt = rates["EXPRESS_CARE"]
            limit_val, limit_typ, limit_pv, limit_pt = None, None, None, None
        elif "Urgent Care" in category:
            if "Physician" in category or did == "URGENT_CARE_PHYS_SVCS":
                st, amt = ("Co-insurance", 0.0)
            else:
                st, amt = rates["URGENT_CARE"]
            limit_val, limit_typ, limit_pv, limit_pt = None, None, None, None
        elif "Ambulance" in category:
            st, amt = rates["AMBULANCE"]
            limit_val, limit_typ, limit_pv, limit_pt = None, None, None, None
        elif "Emergency" in category:
            st, amt = rates["EMERGENCY_ROOM"]
            limit_val, limit_typ, limit_pv, limit_pt = None, None, None, None
        elif "Mental Health" in category or "Behavioral" in category:
            if "Outpatient Hospital" in category or "Facility" in category or "_OPH" in did:
                st, amt = rates["INPATIENT"]
            else:
                st, amt = rates["MENTAL_HEALTH"]
            limit_val, limit_typ, limit_pv, limit_pt = None, None, None, None
        elif "Enteral Nutrition" in category:
            st, amt = rates["ENTERAL"]
            limit_val, limit_typ, limit_pv, limit_pt = None, None, None, None
        elif "Habilitative Services" in category or "Rehabilitative Services" in category:
            st, amt = rates["THERAPY"]
            limit_val, limit_typ, limit_pv, limit_pt = 35, "Visits", 1, "Calendar Year"
        elif "Hearing Aids" in category:
            st, amt = rates["HEARING_AIDS"]
            limit_val, limit_typ, limit_pv, limit_pt = 1, "Visits", 36, "Month"
        elif "Home Health Care" in category:
            st, amt = rates["INPATIENT"]
            limit_val, limit_typ, limit_pv, limit_pt = 60, "Visits", 1, "Calendar Year"
        elif "Ambulatory Surgery Center" in category or "Freestanding Imaging" in category or "Preferred Lab" in category or "Genetic Testing" in category:
            st, amt = rates["FREESTANDING_PROC"]
            limit_val, limit_typ, limit_pv, limit_pt = None, None, None, None
        else:
            st, amt = rates["INPATIENT"]
            limit_val, limit_typ, limit_pv, limit_pt = None, None, None, None
            
        ws.cell(r, h_idx['Share Type']).value = st
        ws.cell(r, h_idx['Amount ($)']).value = float(amt)
        
        # Stacking Governance: Rule C12
        if amt > 0:
            ws.cell(r, h_idx['Copay Stacking']).value = "Yes"
            ws.cell(r, h_idx['Coinsurance Stacking']).value = "Yes"
        else:
            ws.cell(r, h_idx['Copay Stacking']).value = None
            ws.cell(r, h_idx['Coinsurance Stacking']).value = None
            
        # Limits
        if limit_val is not None:
            ws.cell(r, h_idx['Primary Limit Value']).value = limit_val
            ws.cell(r, h_idx['Primary Limit Type']).value = limit_typ
            ws.cell(r, h_idx['Primary Limit Value Per Value']).value = limit_pv
            ws.cell(r, h_idx['Primary Limit Value Per Type']).value = limit_pt
            
        # Referrals: Open Access / EPO plan (AS) has 0 gated referrals
        ws.cell(r, h_idx['IsReferral']).value = None
        
        # Member Responsible Resolution using Review JSON & Status Rule:
        # Check review json first, then fallback to non-covered liability rule
        rev_mr = net_review.get(net_key, {}).get("member_responsible")
        if status == "Not Covered":
            member_resp = "Yes"
        elif rev_mr is not None:
            member_resp = rev_mr
        else:
            member_resp = "No"
            
        ws.cell(r, h_idx['Member Responsible (Y/N)']).value = member_resp
        
        # HHTX_NONPAR Rules: Universal MOOP 'Yes', Auth rules C1 & C2
        if sname == 'HHTX_NONPAR':
            ws.cell(r, h_idx['Applies to Plan MOOP']).value = 'Yes'

wb_out.save(OUTPUT_PATH)
print(f"Generated deliverable saved to: {OUTPUT_PATH.name}")

# Run cell-by-cell comparison against SME Verified deliverable
print("\n" + "=" * 85)
print("RUNNING EXHAUSTIVE CELL-BY-CELL AUDIT AGAINST SME VERIFIED GROUND TRUTH")
print("=" * 85)

wb_gen = openpyxl.load_workbook(OUTPUT_PATH, data_only=True)
wb_sme = openpyxl.load_workbook(SME_VERIFIED_PATH, data_only=True)

total_cells = 0
matching_cells = 0
all_diffs = []

for sname in sheets:
    ws_g = wb_gen[sname]
    ws_s = wb_sme[sname]
    
    sheet_total = 0
    sheet_match = 0
    sheet_diffs = []
    
    # Headers Row 1-7
    for r in range(1, 8):
        for c in range(1, 65):
            sheet_total += 1
            vg = ws_g.cell(r, c).value
            vs = ws_s.cell(r, c).value
            vg_str = str(vg or "").strip()
            vs_str = str(vs or "").strip()
            
            # Numeric normalization
            try:
                if float(vg_str) == float(vs_str):
                    vg_str = vs_str
            except ValueError:
                pass
                
            if vg_str == vs_str:
                sheet_match += 1
            else:
                sheet_diffs.append((sname, r, c, f"Row {r} Col {c}", vg, vs))
                
    # Data Rows 10-448
    for r in range(10, 449):
        did = ws_s.cell(r, h_idx['DETERMINANT ID']).value
        for c in range(1, 65):
            sheet_total += 1
            hname = ws_s.cell(10, c).value
            vg = ws_g.cell(r, c).value
            vs = ws_s.cell(r, c).value
            vg_str = str(vg or "").strip()
            vs_str = str(vs or "").strip()
            
            try:
                if float(vg_str) == float(vs_str):
                    vg_str = vs_str
            except ValueError:
                pass
                
            if vg_str == vs_str:
                sheet_match += 1
            else:
                sheet_diffs.append((sname, r, c, hname, vg, vs))
                
    total_cells += sheet_total
    matching_cells += sheet_match
    all_diffs.extend(sheet_diffs)
    
    print(f"Sheet {sname:<15s}: {sheet_match:,} / {sheet_total:,} cells matching ({sheet_match/sheet_total*100:.4f}%) - Diffs: {len(sheet_diffs)}")

print("\n" + "=" * 85)
print("AUDIT SCORECARD SUMMARY")
print("=" * 85)
print(f"Total Cells Evaluated:  {total_cells:,}")
print(f"Total Matching Cells:   {matching_cells:,} ({matching_cells/total_cells*100:.6f}%)")
print(f"Total Discrepancies:    {len(all_diffs)}")

if all_diffs:
    print(f"\nRemaining Differences ({len(all_diffs)}):")
    for sname, r, c, h, vg, vs in all_diffs[:20]:
        print(f"  [{sname}] Row {r:3d} Col {c:2d} ('{h}'): Gen='{vg}' -> SME='{vs}'")
else:
    print("\n>> VERIFICATION RESULT: 100.000000% EXACT CELL-BY-CELL MATCH! ZERO DISCREPANCIES! <<")
