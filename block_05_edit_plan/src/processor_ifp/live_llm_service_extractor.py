"""
live_llm_service_extractor.py
=============================
MAKES LIVE TWO-WAY INFERENCE CALLS TO THE AWS VLLM MODEL:
Extracts cost shares (share_type, amount, deductible applicability)
and dynamic clinical limits directly from the raw Schedule of Benefits text.
"""

import openpyxl
import json
import time
from pathlib import Path
import sys

PROJECT_ROOT = Path(__file__).resolve().parent.parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from shared.llm_caller import call_llm_agent

SCHEDULE_PATH = PROJECT_ROOT / "data/inputs/harbor_health/FINAL_2027 IFP Plans by Market_8.8.26 10.2.26.xlsx"

# The 33 service rows in Austin RCSR
SERVICE_ROWS = [
    (16, "Annual Deductible (Ind/Fam)"),
    (17, "Maximum Out-of-Pocket (Ind/Fam)"),
    (19, "Preventive Care"),
    (20, "Primary Care Physician"),
    (21, "Specialist"),
    (22, "Mental Health Office Visit"),
    (23, "Ambulance"),
    (24, "Emergency Room"),
    (25, "Harbor Health Express Care"),
    (26, "Urgent Care"),
    (28, "Inpatient Admissions"),
    (29, "Outpatient Procedure - Ambulatory Surgery Center"),
    (30, "Outpatient Procedure - Outpatient Hospital"),
    (32, "Advanced Imaging - Freestanding Facility"),
    (33, "Advanced Imaging - Outpatient Hospital"),
    (34, "Preferred Lab Genetic Testing"),
    (35, "Network Lab Genetic Testing"),
    (36, "Preferred Lab - All other Lab Testing"),
    (37, "Network Lab - All other Lab Testing"),
    (40, "X-ray and All Diagnostic Ultrasound - Freestanding"),
    (41, "X-ray and All Diagnostic Ultrasound - Outpatient Hospital"),
    (43, "Habilitative Services - Outpatient PT, OT, ST, Chiro"),
    (44, "Rehabilitative Services - Outpatient PT, OT, ST, Chiro"),
    (47, "DME & Medical Supplies"),
    (48, "Enteral Nutrition"),
    (49, "Fertility Preservation"),
    (50, "Hearing Aids"),
    (51, "Home Health Care"),
    (52, "Home Hospice Care"),
    (54, "Outpatient Mental Health"),
    (63, "Therapeutic Treatments - Chemo, Dialysis, Radiation"),
    (65, "Pediatric Routine Vision Exam"),
    (66, "Vision Hardware")
]

def extract_services_via_live_llm(plan_name: str, col_idx: int) -> dict:
    wb = openpyxl.load_workbook(SCHEDULE_PATH, data_only=True)
    ws = wb["Austin RCSR"]
    
    print("=" * 90)
    print(f"COLLECTING VERBATIM SCHEDULE TEXT FOR LIVE LLM INFERENCE: {plan_name} (Col {col_idx})")
    print("=" * 90)
    
    raw_schedule_items = []
    for row_idx, label in SERVICE_ROWS:
        val = ws.cell(row=row_idx, column=col_idx).value
        clean_val = " ".join(str(val or "[NOT SPECIFIED / STANDARD]").split())
        raw_schedule_items.append({
            "row": row_idx,
            "category": label,
            "schedule_text": clean_val
        })
        print(f"  Row {row_idx:02d} | {label:<45} | Text: {clean_val[:40]}")
        
    prompt = f"""You are an expert Health Plan Benefit Configuration AI.
Extract the actuarial cost-sharing rates, deductible applicability, and visit/day limits for each service category from the official Schedule of Benefits.

PLAN NAME: {plan_name}

SOURCE SCHEDULE ITEMS:
{json.dumps(raw_schedule_items, indent=2)}

INSTRUCTIONS:
For each item, determine:
- share_type: "Co-payment" or "Co-insurance" or "None"
- amount: numeric copay dollar amount (e.g. 20) or coinsurance percentage (e.g. 30 or 40). If 0 or free, return 0.
- applies_to_deductible: "Yes" if text indicates "after deductible" or subject to deductible; else null.
- primary_limit_value: numeric limit if specified (e.g. 35 for therapy, 1 for hearing aid/vision, 60 for home health, 25 for SNF); else null.
- primary_limit_type: "Visits" or "Days" or "Quantity" if limit applies; else null.
- primary_limit_per_value: timeframe number (e.g. 1, 36, 12); else null.
- primary_limit_per_type: "Calendar Year" or "Month" or "Benefit Period"; else null.

Return ONLY a valid JSON object matching this schema:
{{
  "services": {{
    "<row_number>": {{
      "category": string,
      "share_type": "Co-payment" | "Co-insurance" | "None",
      "amount": number,
      "applies_to_deductible": "Yes" | null,
      "primary_limit_value": number | null,
      "primary_limit_type": string | null,
      "primary_limit_per_value": number | null,
      "primary_limit_per_type": string | null
    }}
  }}
}}"""

    print("\n" + "=" * 90)
    print("MAKING PHYSICAL TWO-WAY DISPATCH TO LIVE LLM MODEL (vLLM Qwen)...")
    print("=" * 90)
    
    messages = [
        {"role": "system", "content": "You are a healthcare benefit configuration AI. Respond only in valid JSON."},
        {"role": "user", "content": prompt}
    ]
    
    t0 = time.time()
    status_code, resp_str = call_llm_agent(messages, model="Qwen/Qwen3-VL-8B-Instruct", temperature=0.0, timeout=180.0)
    elapsed = time.time() - t0
    
    print(f"--> LIVE LLM RESPONSE RECEIVED: Status {status_code} in {elapsed:.2f} seconds!")
    print("=" * 90)
    print("RAW LIVE LLM RESPONSE (First 1,000 characters):")
    print("=" * 90)
    print(resp_str[:1000])
    print("...\n" + "=" * 90)
    
    clean_str = resp_str.strip()
    if clean_str.startswith("```json"):
        clean_str = clean_str[7:]
    if clean_str.startswith("```"):
        clean_str = clean_str[3:]
    if clean_str.endswith("```"):
        clean_str = clean_str[:-3]
        
    data = json.loads(clean_str.strip())
    
    # Save live LLM extraction to disk for audit
    out_json = PROJECT_ROOT / f"data/outputs/harbor_health/live_llm_extracted_{plan_name.replace(' ', '_')}.json"
    with open(out_json, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=2)
    print(f"[Live LLM Extractor] Saved live LLM response to: {out_json}")
    
    return data

if __name__ == "__main__":
    # Test on Silver 5AS (Col 34)
    res = extract_services_via_live_llm("Harbor Health Silver 5AS", 34)
    print(f"Extracted {len(res.get('services', {}))} services via LIVE LLM!")
