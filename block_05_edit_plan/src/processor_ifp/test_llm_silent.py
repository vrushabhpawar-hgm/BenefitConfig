import sys
import json
import time
from pathlib import Path

project_root = Path(__file__).resolve().parent.parent.parent
sys.path.insert(0, str(project_root))
sys.path.insert(0, str(project_root / "src"))

from shared.llm_caller import call_llm_agent

# Test: Determinant NOT mentioned in 2027 schedule
prompt_silent = """You are an expert Health Insurance Benefit Configuration Specialist and Plan Design Agent.
Your job is to reconcile 2027 Schedule of Benefits source text against the baseline occurrences of a benefit determinant to produce the 2027 benefit configuration.

Plan Information:
- Plan Name: Harbor Health G1 (Gold 1A)
- Product Type: HMO (HMO plans require referrals for specialist/tertiary care unless primary care/emergency; EPO plans do not require referrals).

Determinant Information:
- Determinant ID: CRUTCHES_PURCHASE
- Determinant Name: Crutches Purchase
- Clinical Setting / Facility Hint: DME

2027 Schedule of Benefits Documentation:
\"\"\"
[NOT SPECIFICALLY MENTIONED IN 2027 SCHEDULE - SCHEDULE IS SILENT]
\"\"\"

Baseline Occurrences (from previous year's approved grid):
[
  {
    "order": 1,
    "claim_form_type": "HCFA",
    "share_type": "Co-insurance",
    "amount": 20.0,
    "applies_to_deductible": "No",
    "auth_required": "No",
    "is_referral": "No"
  }
]

Business Logic & Guardrails:
1. STRICT CARRY-FORWARD GUARDRAIL (ZERO SYNTHETIC DEFAULTS):
   - If the 2027 Schedule is SILENT or does not specifically mention this service/setting, STRICTLY CARRY FORWARD the baseline Share Type, Amount, Deductible, Auth, and Referral.
   - Do NOT invent or default any values.

Return ONLY a JSON response in the following format:
{
  "occurrences": [
    {
      "order": 1,
      "share_type": "Co-payment" | "Co-insurance" | null,
      "amount": number | null,
      "applies_to_deductible": "Yes" | "No" | null,
      "auth_required": "Yes" | "No" | null,
      "is_referral": "Yes" | "No" | null,
      "reasoning": "brief explanation"
    }
  ]
}
"""

messages = [
    {"role": "system", "content": "You are a healthcare benefit configuration AI. Respond only in valid JSON."},
    {"role": "user", "content": prompt_silent}
]

print("Calling LLM with silent determinant...")
t0 = time.time()
resp_obj, resp_str = call_llm_agent(messages, model="Qwen/Qwen3-VL-8B-Instruct", temperature=0.0)
print(f"Elapsed: {time.time()-t0:.2f}s")
print("Response:\n", resp_str)
