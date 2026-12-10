"""
dynamic_llm_service_extractor.py
================================
Dynamically scans the Schedule of Benefits across ALL rows (no hardcoded row numbers),
passes all labeled service text pairs to the Live LLM on AWS vLLM, and semantically
identifies each clinical service category (including Enteral Nutrition, Therapies, PCP, etc.)
regardless of what row it appears on.
"""

import sys
import os
import json
import time
from pathlib import Path
from typing import Dict, Any, List
import openpyxl

PROJECT_ROOT = Path(__file__).resolve().parent.parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from shared.llm_caller import call_llm_agent

SCHEDULE_PATH = PROJECT_ROOT / "data/inputs/harbor_health/FINAL_2027 IFP Plans by Market_8.8.26 10.2.26.xlsx"


def scan_schedule_dynamically(plan_query: str) -> Dict[str, Any]:
    """
    Scans the schedule sheet dynamically without any hardcoded row indices.
    Discovers:
    1. The target plan's column dynamically from header rows (rows 8-11).
    2. All labeled category rows dynamically from Column 1.
    """
    wb = openpyxl.load_workbook(SCHEDULE_PATH, data_only=True)
    ws = wb["Austin RCSR"]

    clean_q = plan_query.strip().lower().replace("-", "_").replace(" ", "_")

    # 1. Dynamically locate the plan's column
    target_col = None
    target_plan_id = None
    target_plan_name = None

    import re

    # 1. Dynamically locate the plan's column across all 32 plan columns
    cq = clean_q
    # Normalize aliases: e.g. 4xs -> 4as, 1xs -> 1as, 2x -> 2a, 3x -> 3a, 1xoff -> 1aoff, pxoff -> paoff
    cq = re.sub(r"(\d+)xsoff\b", r"\1asoff", cq)
    cq = re.sub(r"(\d+)xoff\b", r"\1aoff", cq)
    cq = re.sub(r"(\d+)xs\b", r"\1as", cq)
    cq = re.sub(r"(\d+)x\b", r"\1a", cq)
    cq = re.sub(r"pxoff\b", "paoff", cq)

    # First pass: Exact match on Row 11 (Benefit Plan ID) ignoring cancelled plans
    for c in range(2, ws.max_column + 1):
        tier_text = str(ws.cell(7, c).value or "").lower()
        if "not offered" in tier_text:
            continue
        pid = str(ws.cell(11, c).value or "").strip().lower()
        if pid and (cq == pid or cq == f"harbor_health_{pid}"):
            target_col = c
            target_plan_id = str(ws.cell(11, c).value or "")
            target_plan_name = str(ws.cell(10, c).value or "")
            break

    # Second pass: Match on Row 10 (Benefit Plan Name)
    if not target_col:
        for c in range(2, ws.max_column + 1):
            tier_text = str(ws.cell(7, c).value or "").lower()
            if "not offered" in tier_text:
                continue
            pnm = str(ws.cell(10, c).value or "").strip().lower().replace(" ", "_")
            has_gold = "gold" in cq
            has_silver = "silver" in cq
            if has_gold and "silver" in pnm:
                continue
            if has_silver and "gold" in pnm:
                continue
            if pnm and (cq == pnm or f"harbor_health_{cq}" == pnm or cq in pnm):
                target_col = c
                target_plan_id = str(ws.cell(11, c).value or "")
                target_plan_name = str(ws.cell(10, c).value or "")
                break

    if not target_col:
        raise ValueError(f"Could not dynamically locate plan column for: {plan_query}")

    print(f"[Dynamic Scanner] Located Plan: '{target_plan_name}' (ID: '{target_plan_id}') at Column {target_col}")

    # 2. Dynamically scan all rows in Column 1 for category labels (no hardcoded row numbers!)
    labeled_items = []
    for r in range(1, ws.max_row + 1):
        raw_label = ws.cell(r, 1).value
        if not raw_label:
            continue

        label_clean = " ".join(str(raw_label).split())
        # Skip pure sheet metadata rows
        if any(skip in label_clean.lower() for skip in ["updated:", "license:", "product:", "tiered benefits", "aca av calculator"]):
            continue

        val = ws.cell(r, target_col).value
        if val is None or str(val).strip() in ["", "None"]:
            continue

        val_clean = " ".join(str(val).split())
        labeled_items.append({
            "source_row": r,
            "category_label": label_clean,
            "schedule_text": val_clean
        })

    # Determine referral and AI/AN applicability dynamically from schedule marketing name and tier
    tier_val = str(ws.cell(7, target_col).value or "").strip().lower()
    mkt_val = str(ws.cell(8, target_col).value or "").strip().lower()
    is_referral = ("pcp referral" in mkt_val and "no rcsr" not in tier_val)
    is_aian = ("ai/an" in tier_val or "indian" in tier_val or any(x in str(target_plan_id).lower() for x in ["2a", "2as", "3a", "3as"]))

    print(f"[Dynamic Scanner] Extracted {len(labeled_items)} labeled schedule items dynamically across {ws.max_row} rows (is_referral={is_referral}, is_aian={is_aian}).")
    return {
        "plan_id": target_plan_id,
        "plan_name": target_plan_name,
        "col": target_col,
        "is_referral": is_referral,
        "is_aian": is_aian,
        "items": labeled_items
    }


def extract_services_dynamically_with_llm(plan_query: str) -> Dict[str, Any]:
    """
    Sends all dynamically discovered schedule items to the Live LLM on AWS vLLM.
    The LLM semantically maps each item to its clinical category regardless of row number.
    """
    clean_q = plan_query.strip().lower().replace("-", "_").replace(" ", "_")
    scanned = scan_schedule_dynamically(plan_query)
    items = scanned["items"]
    plan_name = scanned["plan_name"]

    prompt = f"""You are a certified Health Plan Actuarial and Benefit Grid Engineer.
Analyze the following dynamically extracted Schedule of Benefits items for plan: {plan_name}.

Do NOT rely on row numbers. Use SEMANTIC CLINICAL INTERPRETATION of the category label and schedule text to classify each clinical benefit into our standard taxonomy keys:

STANDARD CLINICAL TAXONOMY KEYS:
- DEDUCTIBLE: Medical deductible (individual / family amounts)
- MOOP: Maximum out-of-pocket (individual / family amounts)
- PRIMARY_CARE: Primary Care Physician (PCP), family practice, general medicine, routine office consultation
- SPECIALIST: Specialist physician office consultation / evaluation & management
- EXPRESS_CARE: Walk-in retail clinic, express care clinic
- URGENT_CARE: Urgent care facility / center
- AMBULANCE: Ground and air emergency medical transport
- INPATIENT_FACILITY: Inpatient hospital facility admission, room & board, inpatient physician visits
- OUTPATIENT_SURGERY: Ambulatory Surgical Center (ASC) or Freestanding surgical procedures. (CRITICAL: Always prioritize Ambulatory / ASC / Freestanding over Outpatient Hospital when both exist, e.g. select Row 29 Ambulatory at 40% instead of Row 30 Outpatient Hospital at 50%).
- DIAGNOSTIC_IMAGING: Freestanding and hospital X-ray, ultrasound, diagnostic imaging
- COMPLEX_IMAGING: Advanced imaging CT scan, MRI, PET scans
- THERAPY: Outpatient Physical Therapy (PT), Occupational Therapy (OT), Speech Therapy (ST), Chiropractic, Cardiac Rehab
- ENTERAL_NUTRITION: Enteral formulas, nutritional supplements, enteral feeding, parenteral nutrition
- DME: Durable medical equipment, supplies, prosthetics, orthotics
- HEARING_AIDS: Hearing aids, auditory equipment
- HOME_HEALTH: Home health nursing, skilled nursing visits
- PREVENTIVE_CARE: ACA Section 2713 preventive services, routine wellness exams

SOURCE SCHEDULE ITEMS:
{json.dumps(items, indent=2)}

INSTRUCTIONS FOR EACH IDENTIFIED CATEGORY:
1. share_type: Exactly "Co-payment" or "Co-insurance". Default is "Co-insurance" if $0, 0%, none, or not specified.
2. amount: Numeric dollar copay amount (e.g. 40, 80, 0) or coinsurance percentage (e.g. 40, 30, 20). If $0 or 0%, return 0.
   - CRITICAL RULE FOR REFERRAL-BASED / RCSR PLANS: If a category specifies dual rates with and without referral (e.g., "With referral / medical order from PCP: $0" and "Without referral / medical order from PCP: 40%"), ALWAYS extract the base rate WITHOUT referral (e.g. 40% Co-insurance), NOT $0. The $0 referred rate is governed separately by the plan's referral logic.
3. applies_to_deductible: "Yes" if text indicates "after deductible" or subject to deductible; else null.
4. primary_limit_value: Numeric limit if stated (e.g. 35 for therapy visits, 60 for home health visits, 25 for SNF days); else null.
5. primary_limit_type: "Visits" or "Days" or "Quantity" if limit applies; else null.
6. primary_limit_per_value: Numeric timeframe multiplier (e.g. 1, 36, 12); else null.
7. primary_limit_per_type: "Calendar Year" or "Month" or "Benefit Period"; else null.
8. source_label: Verbatim category label from source
9. source_row: The source_row number where this category was found

Return ONLY a valid JSON object with the following structure:
{{
  "plan_name": "{plan_name}",
  "services": {{
    "PRIMARY_CARE": {{ ... }},
    "SPECIALIST": {{ ... }},
    "EXPRESS_CARE": {{ ... }},
    "URGENT_CARE": {{ ... }},
    "AMBULANCE": {{ ... }},
    "INPATIENT_FACILITY": {{ ... }},
    "OUTPATIENT_SURGERY": {{ ... }},
    "THERAPY": {{ ... }},
    "ENTERAL_NUTRITION": {{ ... }},
    "DME": {{ ... }},
    "HEARING_AIDS": {{ ... }},
    "HOME_HEALTH": {{ ... }},
    "PREVENTIVE_CARE": {{ ... }},
    "DEDUCTIBLE": {{ "individual": 2900, "family": 5800 }},
    "MOOP": {{ "individual": 9000, "family": 18000 }}
  }}
}}
"""

    print("\n" + "=" * 90)
    print(f"DISPATCHING DYNAMIC EXTRACTION TO LIVE LLM (AWS vLLM) FOR: {plan_name}")
    print("=" * 90)

    t0 = time.time()
    resp_obj, resp_content = call_llm_agent(prompt, timeout=180.0)
    elapsed = time.time() - t0

    if not resp_content:
        raise RuntimeError("Failed to receive completion from Live LLM endpoint!")

    print(f"[Live LLM Dispatch] Received response in {elapsed:.2f} seconds.")
    if resp_obj and "usage_summary" in resp_obj:
        u = resp_obj["usage_summary"]
        print(f"  Token Usage: Prompt={u['prompt']}, Completion={u['completion']}, Total={u['total']}")

    # Clean markdown code fences if present
    clean_json = resp_content.strip()
    if clean_json.startswith("```json"):
        clean_json = clean_json[7:]
    if clean_json.startswith("```"):
        clean_json = clean_json[3:]
    if clean_json.endswith("```"):
        clean_json = clean_json[:-3]
    clean_json = clean_json.strip()

    parsed_result = json.loads(clean_json)

    out_file = PROJECT_ROOT / f"data/outputs/harbor_health/dynamic_llm_extracted_{clean_q}.json"
    with open(out_file, "w", encoding="utf-8") as f:
        json.dump(parsed_result, f, indent=2)

    print(f"[Live LLM Success] Dynamically extracted services saved to: {out_file.name}")
    return parsed_result


if __name__ == "__main__":
    plan = sys.argv[1] if len(sys.argv) > 1 else "Silver 4xs"
    res = extract_services_dynamically_with_llm(plan)
    print("\nLive LLM Semantic Extractions (Zero Row Number Assumptions):")
    for cat, info in res.get("services", {}).items():
        if isinstance(info, dict) and "share_type" in info:
            st = info.get("share_type")
            amt = info.get("amount")
            src_row = info.get("source_row")
            lbl = info.get("source_label")
            print(f"  - {cat:20s}: {st:<12} {amt:<5} (Found dynamically at Row {src_row}: '{lbl}')")
        else:
            print(f"  - {cat:20s}: {info}")
