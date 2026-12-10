import sys
import json
import httpx
from typing import Dict, Any, List

LLM_URL = "http://ec2-3-144-80-48.us-east-2.compute.amazonaws.com:8000/v1/chat/completions"

def build_test_prompt(
    plan_name: str,
    plan_code: str,
    product_type: str,
    did: str,
    dname: str,
    setting: str,
    status: str,
    sched_text: str,
    comments_text: str,
    review_11_8: str,
    review_11_5: str,
    base_occs: List[Dict[str, Any]]
) -> str:
    prompt = f"""You are an expert Health Plan Benefit Configuration Specialist.
Your task is to reconcile source plan design documentation against baseline benefit occurrences to produce the official plan benefit grid configuration.

=== PLAN & PRODUCT CONTEXT ===
- Plan: {plan_name} ({plan_code})
- Product Model: {product_type}

=== DETERMINANT CONTEXT ===
- Determinant ID: {did}
- Determinant Name: {dname}
- Benefit Status: {status}
- Care Setting / Taxonomy: {setting}

=== SOURCE BENEFIT DOCUMENTATION (2027 Schedule of Benefits) ===
\"\"\"
{sched_text or '[NOT SPECIFICALLY ENUMERATED IN SCHEDULE - CARRY FORWARD BASELINE]'}
\"\"\"

=== GOVERNING PLAN FOOTNOTES & DESIGN EXCEPTIONS ===
\"\"\"
{comments_text or '[NO APPLICABLE FOOTNOTES]'}
\"\"\"

=== CLIENT REVIEW & CORRECTIONS CONTEXT ===
- Latest Client Review (11/8/26): {review_11_8 or '[NONE]'}
- Prior Client Review (11/5/26): {review_11_5 or '[NONE]'}

=== ACTIVE BASELINE OCCURRENCES ===
{json.dumps(base_occs, indent=2)}

=== GENERALIZED RECONCILIATION GUARDRAILS ===
1. CLIENT REVIEW PRECEDENCE:
   - When client review notes are present, follow reviewer directives precisely:
     * Review 11/8/26 is the latest directive and OVERRIDES Review 11/5/26 if they conflict.
     * If note directs cost share (e.g. "set Share Type to Co-payment and Amount to 30; Applies to Plan Deductible stays blank"), apply it.
     * If note directs limits (e.g. "Add primary limit: 1 Visits per 36 Month" or "no limits"), configure the primary limit fields accordingly.
     * If note directs Member Responsible (e.g. "Set Member Responsible to Yes"), apply it.
     * If note directs Pay Action / Adjustment Reason (e.g. "Set Pay Action to Pend and Adjustment Reason to B0050" or "Set Status to Not Covered, Amount to 0, Pay Action to Deny, Adjustment Reason to B0017"), apply it.
     * If note directs "Set Authorization Required to Yes and Authorization Amount to 0", set auth_required to "Yes" and auth_amount to 0.

2. SCHEDULE BENEFIT LIMIT EXTRACTION:
   - When the 2027 Schedule of Benefits documentation explicitly states a benefit limit:
     * "limited to a single purchase per hearing impaired ear every 36 months" -> primary_limit_value: 1, primary_limit_type: "Visits", primary_limit_per_value: 36, primary_limit_per_type: "Month".
     * "1 pair of glasses ... every 12 months" -> primary_limit_value: 1, primary_limit_type: "Visits", primary_limit_per_value: 1, primary_limit_per_type: "Calendar Year".
     * "35 visits per benefit period" -> primary_limit_value: 35, primary_limit_type: "Visits", primary_limit_per_value: 1, primary_limit_per_type: "Benefit Period".
   - If documentation or reviews do not specify any limit changes, preserve baseline limit fields or leave null if none existed.

3. REFERRAL INFORMATION (2027 FINAL & PRODUCT MODEL):
   - For Open Access / EPO products (e.g. Gold 1AS): referrals are never required; set is_referral to null.
   - For Gatekeeper / HMO products (e.g. Gold 1A, Silver 4A):
     * If the service requires referral / medical order from PCP (such as Specialist visits, Outpatient Surgery, Advanced Imaging, Outpatient Therapies/Rehab, Home Health, Hospice, Scopic procedures, specialized diagnostic outpatient testing): set is_referral to "Yes".
     * For Primary Care (PCP), Urgent Care, Emergency Room, Preventive Care, Inpatient Acute Hospital Admissions, DME, Excluded/Not Covered: set is_referral to null.

4. BASE BENEFIT VS CONDITIONAL REDUCTIONS:
   - When documentation specifies both a conditional reduction (e.g. "CareTrack Reduction ... Cost Share = $0") and a "Base benefit Cost Share", ALWAYS configure the primary Base Benefit Cost Share. Do not configure promotional/conditional rates as the core plan benefit.
   - Fixed dollar -> "Co-payment", percentage -> "Co-insurance", $0 / 0% / No charge -> "Co-insurance" with amount 0.0. Excluded / Not Covered -> "None" with amount 0.

5. STRICT FAIL-CLOSED BASELINE CARRY-FORWARD:
   - For any field not explicitly changed by client reviews or source schedule text, STRICTLY carry forward the baseline occurrence value.
   - Never invent, extrapolate, or inject default synthetic values.

Return ONLY a valid JSON object matching this schema:
{{
  "occurrences": [
    {{
      "order": 1,
      "share_type": "Co-payment" | "Co-insurance" | "None" | null,
      "amount": number | null,
      "applies_to_deductible": "Yes" | null,
      "auth_required": "Yes" | "No" | null,
      "auth_amount": number | null,
      "is_referral": "Yes" | null,
      "status": "Covered" | "Not Covered" | null,
      "member_responsible": "Yes" | "No" | null,
      "pay_action": "Pend" | "Deny" | null,
      "adjustment_reason": string | null,
      "primary_limit_value": number | null,
      "primary_limit_type": "Visits" | "Dollars" | "Days" | null,
      "primary_limit_per_value": number | null,
      "primary_limit_per_type": "Month" | "Calendar Year" | "Benefit Period" | "Lifetime" | null,
      "reasoning": "Clinical and business rationale."
    }}
  ]
}}"""
    return prompt

def test_prompt(test_case: Dict[str, Any]):
    prompt = build_test_prompt(
        plan_name=test_case["plan_name"],
        plan_code=test_case["plan_code"],
        product_type=test_case["product_type"],
        did=test_case["did"],
        dname=test_case["dname"],
        setting=test_case["setting"],
        status=test_case["status"],
        sched_text=test_case["sched_text"],
        comments_text=test_case.get("comments_text", ""),
        review_11_8=test_case.get("review_11_8", ""),
        review_11_5=test_case.get("review_11_5", ""),
        base_occs=test_case["base_occs"]
    )
    
    messages = [
        {"role": "system", "content": "You are a healthcare benefit configuration AI. Respond only in valid JSON."},
        {"role": "user", "content": prompt}
    ]
    
    payload = {
        "model": "Qwen/Qwen3-VL-8B-Instruct",
        "messages": messages,
        "temperature": 0.0,
        "max_tokens": 1500
    }
    
    print(f"\n================================================================================")
    print(f"TESTING DETERMINANT: {test_case['did']} ({test_case['plan_name']})")
    print(f"================================================================================")
    print(f"Review 11/8: {test_case.get('review_11_8')}")
    print(f"Review 11/5: {test_case.get('review_11_5')}")
    print(f"Schedule Text: {test_case.get('sched_text')}")
    
    resp = httpx.post(LLM_URL, json=payload, timeout=60.0)
    if resp.status_code != 200:
        print(f"HTTP ERROR: {resp.status_code} - {resp.text}")
        return
        
    data = resp.json()
    content = data["choices"][0]["message"]["content"]
    clean_str = content.strip()
    if clean_str.startswith("```json"):
        clean_str = clean_str[7:]
    if clean_str.startswith("```"):
        clean_str = clean_str[3:]
    if clean_str.endswith("```"):
        clean_str = clean_str[:-3]
    parsed = json.loads(clean_str.strip())
    print("\nRAW LLM RESPONSE JSON:")
    print(json.dumps(parsed, indent=2))
    return parsed

if __name__ == "__main__":
    test_cases = [
        {
            "plan_name": "Harbor Health Gold 1AS",
            "plan_code": "Gold 1AS",
            "product_type": "EPO / Open Access",
            "did": "HEARING_AIDS",
            "dname": "HEARING AIDS",
            "setting": "Durable Medical Equipment",
            "status": "Covered",
            "sched_text": "Hearing Aids\nBenefits are limited to a single purchase per hearing impaired ear every 36 months. Repair and/or replacement of a hearing aid would apply to this limit in the same manner as a purchase.\nCost Share = 50% after deductible",
            "review_11_8": None,
            "review_11_5": "Add primary limit: 1 Visits per 36 Month.",
            "base_occs": [
                {
                    "order": 1,
                    "claim": "HCFA",
                    "share_type": "Co-insurance",
                    "amount": 50,
                    "applies_to_deductible": "Yes",
                    "auth_required": "Yes",
                    "auth_amount": None,
                    "is_referral": None,
                    "status": "Covered",
                    "member_responsible": "No",
                    "primary_limit_value": None,
                    "primary_limit_type": None,
                    "primary_limit_per_value": None,
                    "primary_limit_per_type": None
                }
            ]
        },
        {
            "plan_name": "Harbor Health Gold 1AS",
            "plan_code": "Gold 1AS",
            "product_type": "EPO / Open Access",
            "did": "VISION_THERAPY_PA",
            "dname": "VISION_THERAPY_PA",
            "setting": "Specialist / Therapy",
            "status": "Covered",
            "sched_text": "Vision Therapy\nBase benefit Cost Share = $30",
            "review_11_8": "Corrected update: set Share Type to Co-payment and Amount to 30; Applies to Plan Deductible stays blank; no limits.",
            "review_11_5": "Set Share Type to Co-insurance, Amount to 25 and Applies to Plan Deductible to Yes.",
            "base_occs": [
                {
                    "order": 1,
                    "claim": "HCFA",
                    "share_type": "Co-insurance",
                    "amount": 25,
                    "applies_to_deductible": "Yes",
                    "auth_required": "Yes",
                    "auth_amount": None,
                    "is_referral": None,
                    "status": "Covered",
                    "member_responsible": "No"
                }
            ]
        },
        {
            "plan_name": "Harbor Health Gold 1AS",
            "plan_code": "Gold 1AS",
            "product_type": "EPO / Open Access",
            "did": "TMJ_CHIRO_COM",
            "dname": "TMJ_CHIRO_COM",
            "setting": "Chiropractic / Specialist",
            "status": "Not Covered",
            "sched_text": "Temporomandibular Joint Disorder (TMJ) - Services excluded / not covered under plan.",
            "review_11_8": "Set Member Responsible to Yes.",
            "review_11_5": "Set Status to Not Covered, Amount to 0, Pay Action to Deny, Adjustment Reason to B0017 and Member Responsible to Yes.",
            "base_occs": [
                {
                    "order": 1,
                    "claim": "HCFA",
                    "share_type": "None",
                    "amount": 0,
                    "applies_to_deductible": None,
                    "auth_required": "No",
                    "auth_amount": None,
                    "is_referral": None,
                    "status": "Not Covered",
                    "member_responsible": "Yes"
                }
            ]
        },
        {
            "plan_name": "Harbor Health Gold 1A",
            "plan_code": "Gold 1A",
            "product_type": "HMO / Gatekeeper",
            "did": "SPEC_SVCS_NO_PA_1",
            "dname": "SPEC_SVCS_NO_PA_1",
            "setting": "Specialist Visit",
            "status": "Covered",
            "sched_text": "Specialist In-Person/Telemedicine\nCareTrack Reduction with enrollment in condition specific CareTrack and care navigated through preferred CareTrack providers. Cost Share = $0\nBase benefit Cost Share - $0. With medical order from PCP or from specialist the member was referred to by the PCP: $0. Without a medical order from PCP or from specialist the member was referred to by the PCP: 20%.",
            "review_11_8": None,
            "review_11_5": "Set Amount to 0.",
            "base_occs": [
                {
                    "order": 1,
                    "claim": "HCFA",
                    "share_type": "Co-payment",
                    "amount": 0,
                    "applies_to_deductible": None,
                    "auth_required": "No",
                    "auth_amount": None,
                    "is_referral": "Yes",
                    "status": "Covered",
                    "member_responsible": "No"
                }
            ]
        }
    ]
    
    for tc in test_cases:
        test_prompt(tc)
