import sys
import json
import time
from pathlib import Path

project_root = Path(__file__).resolve().parent.parent.parent
sys.path.insert(0, str(project_root))
sys.path.insert(0, str(project_root / "src"))

from shared.llm_caller import call_llm_agent

# Test 2: Multi-occurrence determinant: TMJ_SURGERY_COM
prompt_2 = """You are an expert Health Insurance Benefit Configuration Specialist and Plan Design Agent.
Your job is to reconcile 2027 Schedule of Benefits source text against the baseline occurrences of a benefit determinant to produce the 2027 benefit configuration.

Plan Information:
- Plan Name: Harbor Health G1 (Gold 1A)
- Product Type: HMO (HMO plans require referrals for specialist/tertiary care unless primary care/emergency; EPO plans do not require referrals).

Determinant Information:
- Determinant ID: TMJ_SURGERY_COM
- Determinant Name: TMJ Surgery Comprehensive
- Clinical Setting / Facility Hint: Outpatient Surgery

2027 Schedule of Benefits Documentation:
\"\"\"
Outpatient Surgery - Outpatient Hospital Surgery Center (attached to hospital) - Eligible CT Reduction
CareTrack Reduction with enrollment in condition specific CareTrack and care navigated through preferred CareTrack providers. Cost Share = $0 

Base benefit Cost Share - 50%
\"\"\"

Baseline Occurrences (from previous year's approved grid):
[
  {
    "order": 1,
    "claim_form_type": "HCFA",
    "share_type": "Co-insurance",
    "amount": 40.0,
    "applies_to_deductible": "No",
    "auth_required": "Yes",
    "is_referral": "Yes"
  },
  {
    "order": 2,
    "claim_form_type": "Outpatient",
    "share_type": "Co-insurance",
    "amount": 40.0,
    "applies_to_deductible": "No",
    "auth_required": "Yes",
    "is_referral": "Yes"
  }
]

Business Logic & Guardrails:
1. OCCURRENCE & CLAIM FORM AWARENESS:
   - HCFA (CMS-1500) represents Professional / Physician fees.
   - UB / Outpatient represents Institutional / Facility fees.
   - For services with multiple occurrences, update each occurrence appropriately based on its claim form type and role.
2. COST SHARE RECONCILIATION:
   - If the Schedule states a copay (e.g., "$50"), Share Type is "Co-payment" and Amount is the dollar value.
   - If the Schedule states a coinsurance (e.g., "50%", "40%"), Share Type is "Co-insurance" and Amount is the percentage (e.g., 50.0).
   - If the Schedule states "$0", Share Type is "Co-insurance" and Amount is 0.0.
   - If the Schedule is SILENT or does not mention this service/setting, STRICTLY CARRY FORWARD the baseline Share Type and Amount.
3. STRICT CARRY-FORWARD GUARDRAIL (ZERO SYNTHETIC DEFAULTS):
   - If a field is not explicitly modified in the 2027 Schedule text (including Auth, Limits, Deductible, Referrals), STRICTLY RETAIN the baseline value.
   - Do NOT invent or default any values.
4. DEDUCTIBLE APPLICABILITY:
   - If the 2027 Schedule text explicitly says "after deductible" for this service, 'applies_to_deductible' should be "Yes".
   - If not mentioned, retain the baseline 'applies_to_deductible'.
5. REFERRALS:
   - If the plan is EPO, referrals are "No".
   - If the plan is HMO and specialist/surgery care, referrals are "Yes" (or carry forward baseline).

Return ONLY a JSON response in the following format:
{
  "occurrences": [
    {
      "order": 1,
      "share_type": "Co-payment" | "Co-insurance",
      "amount": number,
      "applies_to_deductible": "Yes" | "No",
      "auth_required": "Yes" | "No",
      "is_referral": "Yes" | "No",
      "reasoning": "brief explanation"
    },
    {
      "order": 2,
      "share_type": "Co-payment" | "Co-insurance",
      "amount": number,
      "applies_to_deductible": "Yes" | "No",
      "auth_required": "Yes" | "No",
      "is_referral": "Yes" | "No",
      "reasoning": "brief explanation"
    }
  ]
}
"""

messages = [
    {"role": "system", "content": "You are a healthcare benefit configuration AI. Respond only in valid JSON."},
    {"role": "user", "content": prompt_2}
]

print("Calling LLM with Multi-occurrence TMJ_SURGERY_COM...")
t0 = time.time()
resp_obj, resp_str = call_llm_agent(messages, model="Qwen/Qwen3-VL-8B-Instruct", temperature=0.0)
print(f"Elapsed: {time.time()-t0:.2f}s")
print("Response:\n", resp_str)
