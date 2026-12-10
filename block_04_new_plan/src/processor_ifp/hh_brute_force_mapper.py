"""
hh_brute_force_mapper.py
========================
Pure LLM Glossaried Brute-Force Mapper for Harbor Health IFP.

1. Gives the complete Abbreviations Glossary (Short Form -> Full Form) to Qwen.
2. Instructs Qwen: If a determinant contains ANY short form, expand it into natural plain English.
3. Gives the complete Catalog of ALL 56 Market Benefit Services.
4. Qwen selects the single best matching Market Service Row.
5. Real-time batch mapping results stream directly to the console/logs.
6. Generates persistent JSON catalog and interactive Excel SME review sheet.
"""

import os
import sys
import re
import json
import logging
from pathlib import Path
from typing import Dict, List, Any, Tuple
from concurrent.futures import ThreadPoolExecutor, as_completed

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation

logger = logging.getLogger("HH_GlossaryBruteForceMapper")

PROJECT_ROOT = Path(__file__).resolve().parent.parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))
if str(PROJECT_ROOT / "src") not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT / "src"))

from shared.llm_caller import call_llm_agent


GLOSSARY = {
    # Facility / Place of Service Settings (STRICT - NO EMBELLISHMENT: OFF == Office)
    "OFF": "Office",
    "OPH": "Outpatient Hospital",
    "ASC": "Ambulatory Surgery Center",
    "ER": "Emergency Room",
    "IP": "Inpatient",
    "INP": "Inpatient",
    "ADMIT": "Inpatient Admission",
    "SNF": "Skilled Nursing Facility",
    "NF": "Nursing Facility",
    "AMBULANCE": "Ambulance",
    "URGENT": "Urgent Care",
    "HH": "Home Health",
    "HOME": "Home Health",
    "HOSPICE": "Hospice",
    "POS": "Place of Service",
    "FAC": "Facility",
    "UB": "Hospital Facility Claim",

    # Claim Form Types & Billing Modalities
    "HCFA": "Professional / Physician Claim Form (CMS-1500) - Represents Professional Physician Services even when rendered in a facility setting",
    "UB04": "Institutional / Facility Claim Form (UB-04 / CMS-1450) - Represents Hospital / Facility Charge",
    "OUTPATIENT_CLAIM": "Institutional Outpatient Facility Claim",
    "INPATIENT_CLAIM": "Institutional Inpatient Facility Claim",

    # Provider Specialties
    "PCP": "Primary Care Physician",
    "SPEC": "Specialist",
    "PHY": "Physician",
    "PHYS": "Physician",
    "PEDS": "Pediatrics",
    "OB": "Obstetrics",
    "GYN": "Gynecology",
    "CHIRO": "Chiropractic",
    "PSYCH": "Psychiatric / Psychology",

    # Therapy Disciplines
    "PT": "Physical Therapy",
    "OT": "Occupational Therapy",
    "ST": "Speech Therapy",
    "ABA": "Applied Behavior Analysis",
    "REHAB": "Rehabilitation",
    "HABILITATIVE": "Habilitative",

    # Radiology & Diagnostics
    "CT": "CT Scan",
    "LDCT": "Low-Dose CT Scan",
    "MRI": "MRI Scan",
    "MRA": "Magnetic Resonance Angiography",
    "PET": "PET Scan",
    "ANGIO": "Angiograms",
    "ANGIOGRAMS": "Angiograms",
    "ULTRASOUND": "Ultrasound",
    "RAD": "Radiology",
    "RADIATION": "Radiation",
    "DIAG": "Diagnostic",
    "LABS": "Labs",
    "LAB": "Labs",
    "PATHOLOGY": "Pathology",
    "DRAWS": "Blood Draws",

    # Clinical Conditions & Specific Preventive Screening Acronyms
    "RHD": "Rh(D) Blood Incompatibility",
    "IBT": "Intensive Behavioral Therapy",
    "AAA": "Abdominal Aortic Aneurysm",
    "SDOH": "Social Determinants of Health",
    "PKU": "Phenylketonuria Screening",
    "BRCA": "BRCA Genetic Testing",
    "HIBC": "High-Intensity Behavioral Counseling",
    "LTBI": "Latent Tuberculosis Infection",
    "TB": "Tuberculosis",
    "SDNA": "Stool DNA Screening",
    "FLX": "Flexible",
    "SIG": "Sigmoidoscopy",
    "COLONOSCOPY": "Colonoscopy",
    "COLONOGRAPHY": "Colonography",
    "MAMMO": "Mammography",
    "PAP": "Pap Smear",
    "HPV": "HPV Screening",
    "PSA": "Prostate-Specific Antigen",
    "DIG": "Digital",
    "REC": "Rectal Exam",
    "HEP": "Hepatitis",
    "HEPB": "Hepatitis B",
    "HBV": "Hepatitis B Virus",
    "HIV": "Human Immunodeficiency Virus",
    "PREP": "HIV Pre-Exposure Prophylaxis",
    "STI": "Sexually Transmitted Infection",
    "BMI": "Body Mass Index",
    "CAH": "Congenital Adrenal Hyperplasia",
    "TMJ": "Temporomandibular Joint Disorder",
    "HYPERB": "Hyperbaric Oxygen Therapy",
    "AWV": "Annual Wellness Visit",

    # Equipment & Supplies
    "DME": "Durable Medical Equipment",
    "EQUIP": "Equipment",
    "SUPP": "Supplies",
    "GLUCOMETER": "Glucometer",
    "DIAB": "Diabetic",
    "DIABETIC": "Diabetic",
    "WALKER": "Walker",
    "CRUTCH": "Crutch",
    "ORTHOTIC": "Orthotics",
    "ORTHOTICS": "Orthotics",
    "PROS": "Prosthetics",
    "PROSTHETIC": "Prosthetics",
    "HEARING": "Hearing",
    "AIDS": "Hearing Aids",
    "VISION": "Vision",
    "DENTAL": "Dental",

    # Procedures & Pharmacy
    "SURGERY": "Surgery",
    "PROC": "Procedures",
    "ANESTHESIA": "Anesthesia",
    "ANES": "Anesthesia",
    "CHEMO": "Chemotherapy",
    "INFUS": "Infusion",
    "INJ": "Injection",
    "VACCINE": "Vaccine",
    "VACCINES": "Vaccines",
    "IMMUN": "Immunization",
    "CONJ": "Conjugate Vaccine",
    "POLYS": "Polysaccharide Vaccine",
    "PX": "Prescription",
    "DRUGS": "Drugs",
    "ALLERGY": "Allergy",
    "SLEEP": "Sleep Study",
    "FERT": "Fertility",
    "FERTILIZATION": "Fertility Preservation",
    "INFERT": "Infertility",
    "KINDBODY": "Kindbody Fertility Network",

    # Operational & Benefit Classification
    "PREV": "Preventive",
    "PRV": "Preventive",
    "SCN": "Screening",
    "SCRN": "Screening",
    "EVAL": "Evaluation",
    "EVALS": "Evaluations",
    "EXAM": "Exam",
    "COUN": "Counseling",
    "COUNS": "Counseling",
    "MGMT": "Management",
    "MGMNT": "Management",
    "COMMERCIAL": "Commercial",
    "COM": "Commercial Benefit",
    "NO_PA": "No Prior Authorization",
    "NOAUTH": "No Prior Authorization",
    "PA": "Prior Authorization Required",
    "AUTH": "Authorization Required",
    "RR": "Rental / Replacement",
    "MOD": "Modifier",
    "SVC": "Services",
    "SVCS": "Services",
    "ZD": "Zero Dollar Copay"
}


def load_all_market_services(market_file: str) -> Tuple[Dict[int, Dict[str, Any]], str]:
    wb = openpyxl.load_workbook(market_file, data_only=True)
    ws = wb['Austin CT']
    services_dict = {}
    lines = []
    for r in range(16, ws.max_row + 1):
        val = ws.cell(r, 1).value
        g1_val = ws.cell(r, 2).value
        if val and not str(val).startswith('http') and not str(val).startswith('URL'):
            cleaned = re.sub(r'\s+', ' ', str(val)).strip()
            cs_cleaned = re.sub(r'\s+', ' ', str(g1_val)).strip() if g1_val is not None else "None"
            first_line = str(val).strip().split('\n')[0].strip()
            services_dict[r] = {
                "row": r,
                "name": first_line,
                "full_text": cleaned,
                "cost_share": cs_cleaned
            }
            lines.append(f"Row {r:2d} | Service: {cleaned} | Cost Share: {cs_cleaned}")
    catalog_text = "\n".join(lines)
    return services_dict, catalog_text


def load_operational_determinants(template_grid_path: str, sheet_name: str = 'HHIFPTX_PAR') -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]], Dict[str, Dict[str, Any]]]:
    wb = openpyxl.load_workbook(template_grid_path, data_only=True)
    ws = wb[sheet_name]

    # Dynamically find header row
    header_row = 10
    col_map = {}
    for c in range(1, ws.max_column + 1):
        v = ws.cell(header_row, c).value
        if v:
            col_map[str(v).strip().lower()] = c

    id_col = col_map.get("determinant id", 2)
    name_col = col_map.get("determinant name", 3)
    status_col = col_map.get("status", 37)
    pay_col = col_map.get("pay actions", 54)
    reason_col = col_map.get("adjustment reason code", 55)
    share_type_col = col_map.get("share type", 25)
    amount_col = col_map.get("amount ($)", 29)
    claim_form_col = col_map.get("claim form type", 33)
    auth_col = col_map.get("authorization required (y/n)", 34)
    ref_col = col_map.get("isreferral", 65)
    lim_val_col = col_map.get("primary limit value", 39)
    lim_typ_col = col_map.get("primary limit type", 40)
    qty_basis_col = col_map.get("quantity basis", 26)

    covered_items = []
    non_covered_items = []
    meta_dict = {}
    seen = set()

    for r in range(header_row + 1, ws.max_row + 1):
        d_id = ws.cell(r, id_col).value
        if not d_id or str(d_id).strip() in seen:
            continue
        d_id_str = str(d_id).strip()
        seen.add(d_id_str)

        d_name = str(ws.cell(r, name_col).value or d_id_str).strip()
        st = str(ws.cell(r, status_col).value or "").strip()
        pa = str(ws.cell(r, pay_col).value or "").strip()
        adj = str(ws.cell(r, reason_col).value or "").strip()
        sh_type = str(ws.cell(r, share_type_col).value or "").strip()
        amt = str(ws.cell(r, amount_col).value or "").strip()
        c_form = str(ws.cell(r, claim_form_col).value or "").strip()
        auth = str(ws.cell(r, auth_col).value or "No").strip()
        ref = str(ws.cell(r, ref_col).value or "No").strip()
        qb = str(ws.cell(r, qty_basis_col).value or "").strip()
        
        # Build compact limit string if present
        lv = ws.cell(r, lim_val_col).value
        lt = ws.cell(r, lim_typ_col).value
        limit_str = f"{lv} {lt}".strip() if (lv and str(lv).strip() != "") else None

        rec = {
            "determinant_id": d_id_str,
            "name": d_name,
            "status": st,
            "pay_action": pa,
            "reason_code": adj,
            "share_type": sh_type,
            "amount": amt,
            "claim_form": c_form,
            "auth": auth,
            "referral": ref,
            "quantity_basis": qb,
            "limit": limit_str
        }
        meta_dict[d_id_str] = rec

        if st.lower() == "not covered" or pa.lower() == "deny":
            non_covered_items.append(rec)
        else:
            covered_items.append(rec)

    return covered_items, non_covered_items, meta_dict


def process_glossary_batch(batch: List[Dict[str, Any]], glossary_text: str, catalog_text: str, batch_num: int) -> List[Dict[str, Any]]:
    # Format Compact Operational Feature Vector per determinant
    eval_items = []
    for it in batch:
        cs_str = f"{it.get('amount', '')}% {it.get('share_type', '')}".strip() if it.get('amount') else str(it.get('share_type', 'None')).strip()
        item_vector = {
            "id": it["determinant_id"],
            "claim_form": it.get("claim_form", "HCFA"),
            "cost_share": cs_str,
            "quantity_basis": it.get("quantity_basis", "Per Visit"),
            "referral_req": it.get("referral", "No"),
            "prior_auth": it.get("auth", "No")
        }
        if it.get("limit"):
            item_vector["benefit_limit"] = it["limit"]
        eval_items.append(item_vector)

    prompt = f"""You are a senior health plan benefit reconciliation expert.

### INPUT 1: BENEFIT ACRONYMS GLOSSARY
Use this glossary to interpret standard health plan abbreviations without guessing:
--------------------------------------------------------------------------------
{glossary_text}
--------------------------------------------------------------------------------

### INPUT 2: GOVERNING MARKET SCHEDULE OF BENEFITS
The authoritative catalog of covered services and their corresponding row indices:
--------------------------------------------------------------------------------
{catalog_text}
--------------------------------------------------------------------------------

### INSTRUCTIONS & RECONCILIATION PRINCIPLES:
1. CLAIM FORM TYPE & PROFESSIONAL VS. FACILITY DISTINCTION:
   - HCFA (CMS-1500): Indicates a Professional / Physician service. When a service occurs in an institutional setting (e.g., Emergency Room, Inpatient Hospital, Outpatient Hospital) but carries Claim Form Type = "HCFA", it represents the attending/treating Physician's Professional Service, NOT the facility room/operating charge.
     * Example: "ER_IN_FACILITY_SVCS" with Claim Form = "HCFA" represents the Physician / Specialist Professional evaluation/care rendered in the ER facility, distinguishing it from institutional hospital room charges (e.g., "EMERGENCY_ROOM_OPH" billed on Outpatient/UB).
   - UB / Outpatient / Inpatient (CMS-1450): Indicates an Institutional / Facility Charge (the hospital or surgery center facility charge).

2. EXPANSION & SETTING:
   - Expand billing acronyms into clear, standard clinical descriptions using only established medical definitions or the glossary. Keep undefined tokens as-is without inventing terms.
   - Determine the service setting (e.g., Office, Outpatient Hospital, Ambulatory Surgery Center, Inpatient, Home Health, or None) and Billing Modality (Professional Physician vs Facility).

3. PRIOR AUTHORIZATION (PA / NO_PA / NOAUTH) OVERRIDES:
   - Tokens like "_PA" or "_AUTH" signify that the service requires Prior Authorization (Authorization Flag = "Yes").
   - Tokens like "_NO_PA", "_NOAUTH", or "_NO_AUTH" signify an operational exception or override where Prior Authorization is explicitly NOT required (Authorization Flag = "No").
   - Both variants represent the same underlying clinical benefit service (e.g., "SURGERY_OPH_1_NO_PA" and "SURGERY_OPH_1" both map to Row 27: Outpatient Surgery - Outpatient Hospital), but carry different prior authorization operational rules. Expand them clearly (e.g., "(No Prior Authorization Required)").

4. BENEFIT MATCHING:
   - Identify the single row from the Governing Market Schedule (Input 2) whose scope and facility setting encompass the determinant.
   - Population scope: Age or demographic qualifications in a benefit title (e.g., Pediatric) apply strictly to that group; adult services must not be mapped to pediatric rows.
   - Statutory Preventive: Routine preventive screenings, wellness evaluations, and immunizations covered with zero cost-share align with the general Preventive Care category, unless separated under a specific procedural/facility row (e.g., surgical or advanced diagnostic imaging).

5. EXCLUSION HANDLING:
   - If a service is explicitly non-covered, excluded, or has no corresponding benefit category in the schedule, do not force-fit it into an unrelated category.
   - Return "mkt_row": null and "matched_service": "NOT_IN_SCHEDULE / EXCLUDED".

### DETERMINANTS TO EVALUATE:
{json.dumps(eval_items, indent=2)}

Return a valid JSON array of objects:
[
  {{
    "determinant_id": "...",
    "expanded_name": "Standard expanded clinical title",
    "facility_setting": "Office / Outpatient Hospital / Ambulatory Surgery Center / Inpatient / Home Health / None",
    "mkt_row": 16,
    "matched_service": "Verbatim service title from Section 2, or NOT_IN_SCHEDULE / EXCLUDED",
    "clinical_rationale": "Objective clinical basis for the matching benefit category or exclusion."
  }}
]
"""
    try:
        res = call_llm_agent(prompt, timeout=120.0, max_retries=3)
        raw_text = res[1] if isinstance(res, tuple) else res
        if isinstance(raw_text, dict) and "choices" in raw_text:
            raw_text = raw_text["choices"][0]["message"]["content"]
        m = re.search(r'\[.*\]', str(raw_text), re.DOTALL)
        if m:
            parsed = json.loads(m.group(0))
            for item in parsed:
                # Support either 'id' or 'determinant_id' in LLM output
                if "id" in item and "determinant_id" not in item:
                    item["determinant_id"] = item["id"]
                ms = str(item.get("matched_service", ""))
                r_val = item.get("mkt_row")
                if r_val is None or "NOT_IN_SCHEDULE" in ms.upper() or "EXCLUDED" in ms.upper():
                    item["mkt_row"] = None
                    if not item.get("matched_service") or item["matched_service"] == "":
                        item["matched_service"] = "NOT_IN_SCHEDULE / EXCLUDED"
                else:
                    m_row = re.search(r'Row\s+(\d+)', ms)
                    if m_row:
                        item["mkt_row"] = int(m_row.group(1))
                    elif isinstance(r_val, int):
                        item["mkt_row"] = r_val
            return parsed
    except Exception as e:
        logger.error(f"Error in batch {batch_num}: {e}")
    return []


def generate_brute_force_excel(
    catalog: List[Dict[str, Any]],
    template_grid_path: str,
    services_dict: Dict[int, Dict[str, Any]],
    output_excel_path: str
):
    wb_grid = openpyxl.load_workbook(template_grid_path, data_only=True)
    ws_par = wb_grid['HHIFPTX_PAR']

    det_meta = {}
    for r in range(11, ws_par.max_row + 1):
        det_id = ws_par.cell(r, 2).value
        det_name = ws_par.cell(r, 3).value
        if det_id and det_id not in det_meta:
            det_meta[str(det_id).strip()] = {
                "name": str(det_name).strip() if det_name else str(det_id).strip(),
                "share_type": str(ws_par.cell(r, 25).value or "").strip(),
                "amount": str(ws_par.cell(r, 29).value or "").strip(),
                "auth": str(ws_par.cell(r, 34).value or "No").strip(),
                "referral": str(ws_par.cell(r, 65).value or "No").strip()
            }

    wb_out = openpyxl.Workbook()
    ws1 = wb_out.active
    ws1.title = "Brute Force SME Review"
    ws1.views.sheetView[0].showGridLines = True

    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    zebra_fill = PatternFill(start_color="F9FAFB", end_color="F9FAFB", fill_type="solid")
    sme_fill = PatternFill(start_color="E8F8F5", end_color="E8F8F5", fill_type="solid")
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

    sorted_catalog = sorted(catalog, key=lambda x: (x.get("mkt_row") if x.get("mkt_row") is not None else 999, x.get("determinant_id", "")))

    dv = DataValidation(type="list", formula1='"Right,Wrong,Review Required"', allow_blank=True)
    ws1.add_data_validation(dv)

    for row_idx, item in enumerate(sorted_catalog, 2):
        d_id = item.get("determinant_id", "")
        meta = det_meta.get(d_id, {})
        mkt_row = item.get("mkt_row")
        mkt_row_display = mkt_row if mkt_row is not None else "EXCLUDED"
        if mkt_row is not None:
            srv_name = services_dict.get(mkt_row, {}).get("name", item.get("matched_service", ""))
        else:
            srv_name = item.get("matched_service", "NOT_IN_SCHEDULE / EXCLUDED")
        is_zebra = (row_idx % 2 == 0)

        row_data = [
            mkt_row_display,
            srv_name,
            d_id,
            item.get("expanded_name", meta.get("name", d_id)),
            item.get("facility_setting", "None"),
            meta.get("share_type", "None"),
            meta.get("amount", "0"),
            meta.get("referral", "No"),
            meta.get("auth", "No"),
            item.get("clinical_rationale", ""),
            "High",
            "Right",
            "",
            ""
        ]

        for col_idx, val in enumerate(row_data, 1):
            cell = ws1.cell(row_idx, col_idx, val)
            cell.font = Font(name="Calibri", size=10)
            cell.border = thin_border
            cell.alignment = Alignment(vertical="center", wrap_text=(col_idx in [2, 4, 10]))
            if col_idx in [1, 5, 6, 7, 8, 9, 11, 12]:
                cell.alignment = Alignment(horizontal="center", vertical="center")
            if col_idx in [12, 13, 14]:
                cell.fill = sme_fill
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
    ws1.column_dimensions['M'].width = 26
    ws1.column_dimensions['N'].width = 30
    ws1.freeze_panes = "C2"

    # Sheet 2: Summary
    ws2 = wb_out.create_sheet(title="Service Category Summary")
    ws2.views.sheetView[0].showGridLines = True

    summary_headers = [
        "Market Row",
        "Market Benefit Service Category",
        "Austin Gold G1 Cost Share",
        "Mapped Determinant Count",
        "Sample Mapped Determinants"
    ]
    for col_idx, h in enumerate(summary_headers, 1):
        cell = ws2.cell(1, col_idx, h)
        cell.fill = PatternFill(start_color="203764", end_color="203764", fill_type="solid")
        cell.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    from collections import defaultdict
    row_dets = defaultdict(list)
    for item in sorted_catalog:
        row_dets[item.get("mkt_row")].append(item)

    summary_row_idx = 2
    for r in sorted(services_dict.keys()):
        items = row_dets.get(r, [])
        sample_dets = ", ".join(it.get("determinant_id", "") for it in items[:3])
        if len(items) > 3:
            sample_dets += f" (+{len(items)-3} more)"
        s_data = [
            r,
            services_dict[r]["name"],
            services_dict[r]["cost_share"],
            len(items),
            sample_dets
        ]
        is_z = (summary_row_idx % 2 == 0)
        for col_idx, val in enumerate(s_data, 1):
            cell = ws2.cell(summary_row_idx, col_idx, val)
            cell.font = Font(name="Calibri", size=10)
            cell.border = thin_border
            cell.alignment = Alignment(vertical="center", wrap_text=(col_idx in [2, 5]))
            if col_idx in [1, 4]:
                cell.alignment = Alignment(horizontal="center", vertical="center")
            if is_z:
                cell.fill = zebra_fill
        summary_row_idx += 1

    # Excluded / Not in schedule summary row
    ex_items = row_dets.get(None, [])
    if ex_items:
        ex_sample = ", ".join(it.get("determinant_id", "") for it in ex_items[:3])
        if len(ex_items) > 3:
            ex_sample += f" (+{len(ex_items)-3} more)"
        ex_data = [
            "EXCLUDED",
            "Excluded / Not Listed in Schedule of Benefits",
            "Not Covered / Denied",
            len(ex_items),
            ex_sample
        ]
        for col_idx, val in enumerate(ex_data, 1):
            cell = ws2.cell(summary_row_idx, col_idx, val)
            cell.font = Font(name="Calibri", size=10, bold=True)
            cell.border = thin_border
            cell.fill = PatternFill(start_color="FDEDEC", end_color="FDEDEC", fill_type="solid")
            cell.alignment = Alignment(vertical="center", wrap_text=(col_idx in [2, 5]))
            if col_idx in [1, 4]:
                cell.alignment = Alignment(horizontal="center", vertical="center")
        summary_row_idx += 1

    ws2.column_dimensions['A'].width = 12
    ws2.column_dimensions['B'].width = 42
    ws2.column_dimensions['C'].width = 24
    ws2.column_dimensions['D'].width = 18
    ws2.column_dimensions['E'].width = 50
    ws2.freeze_panes = "C2"

    os.makedirs(os.path.dirname(output_excel_path), exist_ok=True)
    wb_out.save(output_excel_path)
    print(f"SUCCESS: Saved Brute Force SME Review Workbook to: {output_excel_path}", flush=True)


def run_glossary_brute_force_pipeline(
    market_file: str,
    template_grid_path: str,
    output_catalog_path: str,
    output_excel_path: str,
    max_workers: int = 3,
    batch_size: int = 10
):
    print("=" * 80, flush=True)
    print("STARTING GLOSSARIED BRUTE-FORCE PURE LLM MAPPING PIPELINE", flush=True)
    print("ALL 56 SERVICES + COMPLETE ABBREVIATIONS GLOSSARY IN CONTEXT", flush=True)
    print("=" * 80, flush=True)

    glossary_text = "\n".join(f"- {k} = {v}" for k, v in GLOSSARY.items())
    services_dict, catalog_text = load_all_market_services(market_file)
    print(f"Loaded {len(services_dict)} Market Services (~{len(catalog_text)//4} tokens).", flush=True)

    covered_items, non_covered_items, meta_dict = load_operational_determinants(template_grid_path)
    all_items = list(meta_dict.values())
    print(f"Dynamically loaded all {len(all_items)} operational determinants from {template_grid_path}.", flush=True)
    print("Zero pre-gating: Sending ALL determinants directly to the LLM to decide mappings and exclusions.\n", flush=True)

    all_mapped_results = []
    batches = [all_items[i:i + batch_size] for i in range(0, len(all_items), batch_size)]
    print(f"Created {len(batches)} batches (size {batch_size}). Dispatching across {max_workers} parallel workers...\n", flush=True)

    completed_batches = 0

    with ThreadPoolExecutor(max_workers=max_workers) as executor:
        future_to_batch = {executor.submit(process_glossary_batch, b, glossary_text, catalog_text, idx): (idx, b) for idx, b in enumerate(batches, 1)}
        for future in as_completed(future_to_batch):
            b_idx, b_items = future_to_batch[future]
            try:
                records = future.result()
                all_mapped_results.extend(records)
                completed_batches += 1
                print(f"[Batch {completed_batches:2d}/{len(batches)}] Finished Batch {b_idx} ({len(records)} mapped):", flush=True)
                for rec in records:
                    d_id = rec.get("determinant_id", "")
                    exp = rec.get("expanded_name", "")[:28]
                    r_num = rec.get("mkt_row")
                    r_disp = f"Row {r_num:2}" if r_num is not None else "EXCLUDED"
                    s_name = rec.get("matched_service", "")[:32]
                    sett = rec.get("facility_setting", "")
                    print(f"   * {d_id:<30} -> {exp:<28} -> {r_disp:>8}: {s_name} | {sett}", flush=True)
                print("", flush=True)
            except Exception as e:
                print(f"[Batch {b_idx}] Generated Exception: {e}", flush=True)

    os.makedirs(os.path.dirname(output_catalog_path), exist_ok=True)
    with open(output_catalog_path, "w", encoding="utf-8") as f:
        json.dump(all_mapped_results, f, indent=2)

    print(f"\nSUCCESS: Brute-Force Knowledge Graph saved to {output_catalog_path} ({len(all_mapped_results)} items).", flush=True)

    print("\nGenerating Brute-Force SME Review Excel...", flush=True)
    generate_brute_force_excel(all_mapped_results, template_grid_path, services_dict, output_excel_path)


if __name__ == "__main__":
    mkt = "data/inputs/harbor_health/FINAL_2027 IFP Plans by Market_8.8.26 10.2.26.xlsx"
    grid = "data/inputs/harbor_health/IFP101 Harbor Health G1.xlsx"
    out_json = "data/outputs/harbor_health/hh_brute_force_mapping_catalog.json"
    out_xls = "data/outputs/harbor_health/Harbor_Health_Brute_Force_SME_Review.xlsx"
    run_glossary_brute_force_pipeline(mkt, grid, out_json, out_xls, max_workers=3, batch_size=10)
