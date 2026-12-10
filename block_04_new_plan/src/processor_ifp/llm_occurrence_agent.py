"""
llm_occurrence_agent.py
======================
Resilient Occurrence-Aware LLM Inference Agent for Health Benefit Grids.

Features:
- Live two-way inference with vLLM Qwen.
- 10-minute cooldown with automatic health checking if LLM endpoint becomes unavailable.
- Resumes exactly where it left off from disk cache (ZERO dropping / zero loss of progress).
- Thread-safe immediate disk persistence.
"""

import os
import sys
import json
import time
import threading
from pathlib import Path
from typing import Dict, List, Any, Optional
from concurrent.futures import ThreadPoolExecutor, as_completed
import httpx

PROJECT_ROOT = Path(__file__).resolve().parent.parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))
if str(PROJECT_ROOT / "src") not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT / "src"))

from shared.llm_caller import call_llm_agent

HEALTH_URL = "http://ec2-3-144-80-48.us-east-2.compute.amazonaws.com:8000/v1/models"


class LLMOccurrenceAgent:
    def __init__(self, plan_code: str, plan_name: str, cache_dir: Optional[str] = None):
        self.plan_code = plan_code
        self.plan_name = plan_name
        clean = plan_code.upper()
        self.is_epo = any(x in clean for x in ['401', '402', '403', '501', '502', '503', '504', '505', '506']) or clean.endswith('S') or '1AS' in clean or '5AS' in clean or '6AS' in clean or 'S5S' in clean or 'S6S' in clean
        self.product_type = "EPO" if self.is_epo else "HMO"
        
        self.cache_dir = Path(cache_dir or (PROJECT_ROOT / "data/outputs/harbor_health"))
        self.cache_dir.mkdir(parents=True, exist_ok=True)
        self.cache_file = self.cache_dir / f"llm_cache_{plan_code}.json"
        
        self.lock = threading.RLock()
        self.cache: Dict[str, Any] = {}
        self._load_cache()

    def _load_cache(self):
        with self.lock:
            if self.cache_file.exists():
                try:
                    with open(self.cache_file, "r", encoding="utf-8") as f:
                        self.cache = json.load(f)
                    print(f"[LLM Agent] Loaded {len(self.cache)} cached LLM decisions from {self.cache_file.name}")
                except Exception as e:
                    print(f"[LLM Agent] Warning loading cache: {e}")
                    self.cache = {}

    def _save_cache_atomic(self):
        with self.lock:
            try:
                temp_file = self.cache_file.with_suffix(".tmp")
                with open(temp_file, "w", encoding="utf-8") as f:
                    json.dump(self.cache, f, indent=2)
                temp_file.replace(self.cache_file)
            except Exception as e:
                print(f"[LLM Agent] Warning saving cache: {e}")

    def _wait_for_cooldown(self, reason: str, cooldown_seconds: int = 600):
        """10-minute cooldown if LLM is unavailable, polling health every 30s."""
        print(f"\n" + "!" * 80)
        print(f"[LLM Agent] LLM UNAVAILABLE: {reason}")
        print(f"[LLM Agent] Initiating {cooldown_seconds // 60}-minute cooldown. Monitoring health every 30s...")
        print(f"[LLM Agent] Will resume exactly where left off without dropping any tasks.")
        print("!" * 80 + "\n")
        
        start_time = time.time()
        while time.time() - start_time < cooldown_seconds:
            time.sleep(30)
            elapsed = int(time.time() - start_time)
            remaining = cooldown_seconds - elapsed
            try:
                resp = httpx.get(HEALTH_URL, timeout=5.0)
                if resp.status_code == 200:
                    print(f"[LLM Agent] LLM endpoint recovered after {elapsed}s! Resuming execution immediately.")
                    return
            except Exception:
                pass
            print(f"[LLM Agent] Cooldown in progress: {remaining}s remaining...")
        print(f"[LLM Agent] Cooldown period completed. Resuming execution attempts.")

    def build_generalized_prompt(self, did: str, dname: str, setting: str, status: str,
                                 sched_text: str, base_occs: List[Dict[str, Any]],
                                 comments_text: str = "", review_note: str = "",
                                 review_11_8: str = "", review_11_5: str = "") -> str:
        prompt = f"""You are an expert Health Plan Benefit Configuration Specialist.
Your task is to reconcile source plan design documentation against baseline benefit occurrences to produce the official plan benefit grid configuration.

=== PLAN & PRODUCT CONTEXT ===
- Plan: {self.plan_name} ({self.plan_code})
- Product Model: {self.product_type}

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
- Latest Client Review (11/8/26): {review_11_8 or review_note or '[NONE]'}
- Prior Client Review (11/5/26): {review_11_5 or '[NONE]'}

=== ACTIVE BASELINE OCCURRENCES ===
{json.dumps(base_occs, indent=2)}

=== GENERALIZED RECONCILIATION GUARDRAILS ===
1. CLIENT REVIEW PRECEDENCE & DIRECTIVES:
   - When client review notes are present, follow reviewer directives precisely:
     * Review 11/8/26 is the latest directive and OVERRIDES Review 11/5/26 if they conflict.
     * If note directs cost share (e.g. "set Share Type to Co-payment and Amount to 30; Applies to Plan Deductible stays blank"), apply it.
     * If note directs limits (e.g. "Add primary limit: 1 Visits per 36 Month" or "no limits"), configure the primary limit fields accordingly.
     * If note directs Member Responsible (e.g. "Set Member Responsible to Yes" or "No"), apply it.
     * If note directs Pay Action / Adjustment Reason (e.g. "Set Pay Action to Pend and Adjustment Reason to B0050" or "Remove Pay Action Deny and Adjustment Reason B0017"), apply it.
     * If note directs "Set Authorization Required to Yes and Authorization Amount to 0", set auth_required to "Yes" and auth_amount to 0.

2. SCHEDULE BENEFIT LIMIT EXTRACTION:
   - When the 2027 Schedule of Benefits documentation explicitly states a benefit limit:
     * "limited to a single purchase per hearing impaired ear every 36 months" -> primary_limit_value: 1, primary_limit_type: "Visits", primary_limit_per_value: 36, primary_limit_per_type: "Month".
     * "1 pair of glasses (frames and lenses) or a 12-month supply of contact lenses every 12 months" -> primary_limit_value: 1, primary_limit_type: "Visits", primary_limit_per_value: 1, primary_limit_per_type: "Calendar Year".
     * "35 visits per benefit period" -> primary_limit_value: 35, primary_limit_type: "Visits", primary_limit_per_value: 1, primary_limit_per_type: "Benefit Period".
   - If documentation or reviews do not specify any limit changes, preserve baseline limit fields or leave null if none existed.

3. REFERRAL INFORMATION (2027 FINAL & PRODUCT MODEL):
   - For Open Access / EPO products (e.g. Gold 1AS): referrals are never required; set is_referral to null.
   - For Gatekeeper / HMO products (e.g. Gold 1A, Silver 4A):
     * If documentation states services require a medical order/referral from PCP (such as Specialist visits, Outpatient Surgery, Advanced Imaging, Outpatient Therapies/Rehab, Home Health, Hospice, Scopic procedures, specialized diagnostic outpatient testing): set is_referral to "Yes".
     * For Primary Care (PCP), Urgent Care, Emergency Room, Preventive Care, Inpatient Acute Hospital Admissions, DME, Excluded/Not Covered: set is_referral to null.

4. BASE BENEFIT VS CONDITIONAL REDUCTIONS & FOOTNOTES:
   - When documentation specifies both a conditional reduction (e.g. program enrollment discount, care management reduction, or conditional $0 incentive) and a "Base Benefit Cost Share", ALWAYS configure the primary Base Benefit Cost Share. Do not configure promotional or conditional rates as the core plan benefit.
   - If a specific footnote governs this service (e.g., Methadone/Opioid treatment set to $0 copay without deductible, Allergy injections subject to specialist visit rate, Dental excluded), apply that governing plan design exception.
   - If documentation specifies a fixed dollar copay (e.g. "$X"), set share_type to "Co-payment" and amount to X.
   - If documentation specifies a percentage coinsurance (e.g. "X%"), set share_type to "Co-insurance" and amount to X.
   - If documentation specifies "$0", "0%", or "No charge", set share_type to "Co-insurance" and amount to 0.0.
   - If Benefit Status is "Not Covered" or "Excluded", set share_type to "None", amount to 0, and status to "Not Covered".

5. COPAY & CO-INSURANCE STACKING GOVERNANCE (HEALTHAXIS PLATFORM STANDARD):
   - Client Review Directives Take Precedence:
     * If client review notes explicitly state "remove stacking", "no stacking", or "Remove copay and Co-insurance stacking", set copay_stacking to null and coinsurance_stacking to null.
     * If client review notes state "set stacking to Yes" or "stacking Yes", set copay_stacking to "Yes" and coinsurance_stacking to "Yes".
   - Cost Share Stacking Rule:
     * When a service receives an active member cost share (Amount > 0, whether Co-payment or Co-insurance), stacking applies: set copay_stacking to "Yes" and coinsurance_stacking to "Yes".
     * When a service has zero member cost share (Amount = 0 or 0.0, e.g. preventive care, routine $0 in-office lab/imaging, or Not Covered), stacking is removed: set copay_stacking to null and coinsurance_stacking to null.
   - If reviews and documentation are silent and cost share is unchanged from baseline, carry forward baseline stacking values.

6. MAXIMUM OUT-OF-POCKET (APPLIES TO PLAN MOOP):
   - In ACA Individual & Family Plans (IFP), all Essential Health Benefit (EHB) covered services apply toward the Plan Maximum Out-of-Pocket limit: set applies_to_moop to "Yes".
   - For services excluded or explicitly stated as not applying to MOOP, set applies_to_moop to null.

7. STRICT FAIL-CLOSED BASELINE CARRY-FORWARD:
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
      "applies_to_moop": "Yes" | null,
      "copay_stacking": "Yes" | null,
      "coinsurance_stacking": "Yes" | null,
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

    def reconcile_determinant(self, did: str, dname: str, setting: str, status: str,
                              sched_text: str, base_occs: List[Dict[str, Any]],
                              comments_text: str = "", review_note: str = "",
                              review_11_8: str = "", review_11_5: str = "") -> Dict[str, Any]:
        with self.lock:
            if did in self.cache:
                return self.cache[did]

        prompt = self.build_generalized_prompt(did, dname, setting, status, sched_text, base_occs, comments_text, review_note, review_11_8, review_11_5)
        messages = [
            {"role": "system", "content": "You are a healthcare benefit configuration AI. Respond only in valid JSON."},
            {"role": "user", "content": prompt}
        ]

        max_attempts = 10
        attempt = 0
        while attempt < max_attempts:
            attempt += 1
            try:
                _, resp_str = call_llm_agent(messages, model="Qwen/Qwen3-VL-8B-Instruct", temperature=0.0, timeout=120.0)
                if not resp_str:
                    # Endpoint unavailable or timed out -> 10-minute cooldown, start where left off
                    self._wait_for_cooldown(f"LLM returned None / timed out on {did}", cooldown_seconds=600)
                    continue
                clean_str = resp_str.strip()
                if clean_str.startswith("```json"):
                    clean_str = clean_str[7:]
                if clean_str.startswith("```"):
                    clean_str = clean_str[3:]
                if clean_str.endswith("```"):
                    clean_str = clean_str[:-3]
                data = json.loads(clean_str.strip())
                
                with self.lock:
                    self.cache[did] = data
                    self._save_cache_atomic()
                return data
            except (httpx.ConnectError, httpx.TimeoutException, httpx.RemoteProtocolError, httpx.HTTPStatusError) as net_err:
                # Network / availability issue -> Trigger 10-minute cooldown, do NOT drop
                self._wait_for_cooldown(f"Connection failure on {did}: {net_err}", cooldown_seconds=600)
            except json.JSONDecodeError as j_err:
                print(f"[LLM Agent] JSON parse retry {attempt}/{max_attempts} for {did}: {j_err}")
                time.sleep(2)
            except Exception as e:
                if "none" in str(e).lower() or "timeout" in str(e).lower():
                    self._wait_for_cooldown(f"Timeout/Null response on {did}: {e}", cooldown_seconds=600)
                else:
                    print(f"[LLM Agent] Unexpected error on {did} (attempt {attempt}): {e}")
                    time.sleep(5)

        # Fallback only if exhausted all retry attempts
        print(f"[LLM Agent] Max retries reached for {did}, falling back to strict baseline preservation.")
        fallback_occs = []
        for b in base_occs:
            fallback_occs.append({
                "order": b.get("order", 1),
                "share_type": b.get("share_type"),
                "amount": b.get("amount"),
                "applies_to_deductible": b.get("applies_to_deductible"),
                "auth_required": b.get("auth_required"),
                "is_referral": None if self.is_epo else b.get("is_referral"),
                "status": status,
                "reasoning": "Fallback carry-forward after exhausted retries."
            })
        res = {"occurrences": fallback_occs}
        with self.lock:
            self.cache[did] = res
            self._save_cache_atomic()
        return res

    def reconcile_all_batch(self, tasks: List[Dict[str, Any]], max_workers: int = 8) -> Dict[str, Any]:
        """Reconciles all determinants in parallel using continuous batching, resuming from cache."""
        with self.lock:
            pending_tasks = [t for t in tasks if t["did"] not in self.cache]
            cached_count = len(tasks) - len(pending_tasks)
            
        print(f"[LLM Agent] Total determinants: {len(tasks)} | Already Completed & Cached: {cached_count} | Pending: {len(pending_tasks)}", flush=True)
        
        if pending_tasks:
            print(f"[LLM Agent] Dispatching {len(pending_tasks)} pending tasks across {max_workers} parallel workers...", flush=True)
            t0 = time.time()
            completed_count = 0
            
            with ThreadPoolExecutor(max_workers=max_workers) as executor:
                future_map = {
                    executor.submit(
                        self.reconcile_determinant,
                        t["did"], t["dname"], t["setting"], t["status"],
                        t["sched_text"], t["base_occs"], t.get("comments_text", ""),
                        t.get("review_note", ""),
                        t.get("review_11_8", ""),
                        t.get("review_11_5", "")
                    ): t["did"] for t in pending_tasks
                }
                
                for f in as_completed(future_map):
                    did = future_map[f]
                    try:
                        res = f.result()
                        completed_count += 1
                        if completed_count % 25 == 0 or completed_count == len(pending_tasks):
                            print(f"[LLM Agent] Progress: {completed_count}/{len(pending_tasks)} determinants reconciled ({time.time()-t0:.1f}s)", flush=True)
                    except Exception as exc:
                        print(f"[LLM Agent] Task {did} generated an exception: {exc}", flush=True)
                        
            print(f"[LLM Agent] Completed all {len(pending_tasks)} LLM inference calls in {time.time()-t0:.1f}s.", flush=True)
        else:
            print("[LLM Agent] All determinants already present in cache. Zero pending calls.", flush=True)
            
        return self.cache
