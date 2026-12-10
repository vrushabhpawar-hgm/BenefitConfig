import sys
import json
import time
from pathlib import Path

project_root = Path(__file__).resolve().parent.parent.parent
sys.path.insert(0, str(project_root))
sys.path.insert(0, str(project_root / "src"))

from shared.llm_caller import call_llm_agent
import pandas as pd
import openpyxl

# Load catalog
catalog_path = r"data/outputs/harbor_health/Harbor_Health_Universal_Determinant_to_Service_Mapping.xlsx"
df_map = pd.read_excel(catalog_path, sheet_name="Unique Determinants Mapping")
df_occ = pd.read_excel(catalog_path, sheet_name="Grid Occurrence Level Detail")

# Load Austin CT schedule
sched_path = r"data/inputs/harbor_health/FINAL_2027 IFP Plans by Market_8.8.26 10.2.26.xlsx"
wb_sched = openpyxl.load_workbook(sched_path, data_only=True)
ws_sched = wb_sched["Austin CT"]

# Plan column for Gold_1A is Col 2 (Harbor Health G1)
g1_col = 2

def get_schedule_info(m_row_str):
    if not m_row_str or "Excluded" in m_row_str or "N/A" in m_row_str:
        return "[SERVICE NOT LISTED IN 2027 SCHEDULE - SCHEDULE IS SILENT]"
    
    rows = [r.strip() for r in m_row_str.replace("/", ",").split(",") if "Row" in r]
    texts = []
    for r in rows:
        try:
            r_num = int(r.replace("Row", "").strip())
            lbl = ws_sched.cell(r_num, 1).value
            val = ws_sched.cell(r_num, g1_col).value
            texts.append(f"Row {r_num} ({lbl}): {val}")
        except:
            pass
    return "\n".join(texts) if texts else "[SERVICE NOT LISTED IN 2027 SCHEDULE - SCHEDULE IS SILENT]"

# Pick 5 diverse determinants to test
test_dids = [
    "PCP_EVAL_MGMNT_OFF",           # PCP visit ($0 copay)
    "SPEC_EVAL_MGMNT_OFF",          # Specialist visit (50% coinsurance, referral)
    "SURGERY_OPH_1",                # Outpatient hospital surgery (50% coinsurance)
    "SURGERY_ASC_FACILITY_1_TIER",  # ASC surgery (40% coinsurance)
    "ACUPUNCTURE_OFFICE_VISITS_1",  # Excluded benefit
    "CRUTCHES_PURCHASE"             # DME (silent/baseline carry-forward)
]

print("=== TESTING LLM RECONCILIATION WORKER ===")
for did in test_dids:
    row_map = df_map[df_map["Determinant ID"] == did]
    if not row_map.empty:
        dname = str(row_map["Determinant Name"].values[0])
        m_row = str(row_map["Market Schedule Row"].values[0])
        setting = str(row_map["Care Setting / Subcategory"].values[0]) if "Care Setting / Subcategory" in row_map.columns else ""
        status = str(row_map["Benefit Status"].values[0]) if "Benefit Status" in row_map.columns else "Covered"
    else:
        dname = did
        m_row = ""
        setting = ""
        status = "Covered"
    
    sched_text = get_schedule_info(m_row)
    
    occ_rows = df_occ[df_occ["Determinant ID"] == did]
    base_occs = []
    for _, orow in occ_rows.iterrows():
        base_occs.append({
            "order": int(orow.get("Occurrence Order", 1)),
            "claim_form_type": str(orow.get("Claim Form Type", "HCFA")),
            "share_type": str(orow.get("Gold 1A Share Type", "Co-insurance")),
            "amount": float(orow.get("Gold 1A Amount ($)", 0.0)) if pd.notna(orow.get("Gold 1A Amount ($)")) else 0.0,
            "applies_to_deductible": "No",
            "auth_required": str(orow.get("Auth Required", "No")),
            "is_referral": str(orow.get("Referral Required", "No"))
        })
    if not base_occs:
        base_occs = [{"order": 1, "claim_form_type": "HCFA", "share_type": "Co-insurance", "amount": 0.0, "applies_to_deductible": "No", "auth_required": "No", "is_referral": "No"}]

    prompt = f"""You are an expert Health Insurance Benefit Configuration Specialist and Plan Design Agent.
Your job is to reconcile 2027 Schedule of Benefits source text against the baseline occurrences of a benefit determinant to produce the 2027 benefit configuration.

Plan Information:
- Plan Name: Harbor Health G1 (Gold 1A)
- Product Type: HMO (HMO plans require referrals for specialist/tertiary care unless primary care/emergency; EPO plans do not require referrals).

Determinant Information:
- Determinant ID: {did}
- Determinant Name: {dname}
- Benefit Status: {status}
- Care Setting / Facility Hint: {setting}

2027 Schedule of Benefits Documentation:
\"\"\"
{sched_text}
\"\"\"

Baseline Occurrences (from previous year's approved grid):
{json.dumps(base_occs, indent=2)}

Business Logic & Guardrails:
1. OCCURRENCE & CLAIM FORM AWARENESS:
   - HCFA (CMS-1500) represents Professional / Physician fees.
   - UB / Outpatient represents Institutional / Facility fees.
   - For services with multiple occurrences, update each occurrence appropriately based on its claim form type and role.
2. COST SHARE RECONCILIATION:
   - If Benefit Status is "Not Covered" or "Excluded", set share_type to "None", amount to 0, status to "Not Covered".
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
   - If the plan is EPO, referrals are null.
   - If the plan is HMO and specialist/surgery/tertiary care, referrals are "Yes"; if primary care/preventive/emergency, referrals are null; otherwise carry forward baseline.

Return ONLY a JSON response in the following format:
{{
  "occurrences": [
    {{
      "order": 1,
      "share_type": "Co-payment" | "Co-insurance" | "None" | null,
      "amount": number | null,
      "applies_to_deductible": "Yes" | "No" | null,
      "auth_required": "Yes" | "No" | null,
      "is_referral": "Yes" | null,
      "status": "Covered" | "Not Covered" | null,
      "reasoning": "brief explanation"
    }}
  ]
}}"""

    messages = [
        {"role": "system", "content": "You are a healthcare benefit configuration AI. Respond only in valid JSON."},
        {"role": "user", "content": prompt}
    ]

    t0 = time.time()
    _, resp_str = call_llm_agent(messages, model="Qwen/Qwen3-VL-8B-Instruct", temperature=0.0)
    print(f"\n[{did}] in {time.time()-t0:.2f}s:")
    print(resp_str.strip())
