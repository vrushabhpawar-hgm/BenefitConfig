import sys
import json
import time
from pathlib import Path

project_root = Path(__file__).resolve().parent.parent.parent
sys.path.insert(0, str(project_root))
sys.path.insert(0, str(project_root / "src"))

from shared.llm_caller import call_llm_agent

prompt = """You are an expert Health Insurance Benefit Configuration Specialist and Plan Design Agent.
Your job is to reconcile 2027 Schedule of Benefits source text against the baseline occurrences of a benefit determinant to produce the 2027 benefit configuration.

Plan Information:
- Plan Name: Harbor Health G1 (Gold 1A)
- Product Type: HMO (HMO plans require referrals for specialist, surgical, therapies, and hospital/outpatient care; primary care, preventive, urgent care, emergency do not require referrals; EPO plans require zero referrals).

Determinant Information:
- Determinant ID: SURGERY_ASC_FACILITY_1_TIER
- Determinant Name: Ambulatory Surgery Center Facility
- Benefit Status: Covered
- Care Setting / Facility Hint: Freestanding ASC Facility

2027 Schedule of Benefits Documentation:
\"\"\"
Outpatient Surgery - Ambulatory Surgery Center (not attached to hospital) - Eligible CT Reduction
CareTrack Reduction with enrollment in condition specific CareTrack and care navigated through preferred CareTrack providers. Cost Share = $0 

Base benefit Cost Share - 40%
\"\"\"

Baseline Occurrences (from previous year's approved grid):
[
  {
    "order": 1,
    "claim_form_type": "Outpatient",
    "share_type": "Co-insurance",
    "amount": 40.0,
    "applies_to_deductible": "No",
    "auth_required": "Yes",
    "is_referral": "No"
  }
]

Business Logic & Guardrails:
1. BASE BENEFIT COST SHARE SELECTION:
   - When the Schedule lists both a conditional CareTrack Reduction (e.g., "$0") and a "Base benefit Cost Share" (e.g., 40% or 50%), ALWAYS CONFIGURE THE BASE BENEFIT COST SHARE (e.g., 40.0% for ASC, 50.0% for OPH). Do not use the conditional $0 rate as the plan base benefit.
2. OCCURRENCE & CLAIM FORM AWARENESS:
   - HCFA (CMS-1500) represents Professional / Physician fees.
   - UB / Outpatient represents Institutional / Facility fees.
   - Distinguish freestanding ASC (40%) vs hospital OPH (50%).
3. STRICT CARRY-FORWARD GUARDRAIL (ZERO SYNTHETIC DEFAULTS):
   - If a field is not explicitly modified in the 2027 Schedule text (including Auth, Limits, Deductible), STRICTLY RETAIN the baseline value.
4. REFERRALS:
   - If the plan is EPO, referrals are null.
   - If the plan is HMO and specialist, surgical, therapy, or outpatient facility care, referrals are "Yes".
   - If primary care, preventive, or emergency, referrals are null.

Return ONLY a JSON response in the following format:
{
  "occurrences": [
    {
      "order": 1,
      "share_type": "Co-payment" | "Co-insurance",
      "amount": number,
      "applies_to_deductible": "Yes" | "No" | null,
      "auth_required": "Yes" | "No",
      "is_referral": "Yes" | null,
      "status": "Covered" | "Not Covered",
      "reasoning": "brief explanation"
    }
  ]
}"""

messages = [
    {"role": "system", "content": "You are a healthcare benefit configuration AI. Respond only in valid JSON."},
    {"role": "user", "content": prompt}
]

t0 = time.time()
_, resp_str = call_llm_agent(messages, model="Qwen/Qwen3-VL-8B-Instruct", temperature=0.0)
print(f"Elapsed: {time.time()-t0:.2f}s")
print(resp_str.strip())
