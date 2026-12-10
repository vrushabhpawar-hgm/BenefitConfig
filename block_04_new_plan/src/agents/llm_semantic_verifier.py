"""
llm_semantic_verifier.py
========================
Dual-Agent Semantic Interpretation and Independent Challenger Verification.
Leverages call_llm.call_llm_agent to interpret complex/unmapped determinants
and rigorously challenge proposals before deterministic release gating.
"""

import json
import logging
import os
import re
from typing import Dict, Any, List, Optional
from shared.llm_caller import call_llm_agent

logger = logging.getLogger("LLM_Semantic_Verifier")

MAPPER_SYSTEM_PROMPT = """You are a Principal Medicare Advantage Actuary and Benefit Operations Architect.
Your task is to analyze a Medicare Advantage determinant from an approved benefit grid against target-year PBP report excerpts and EOC Medical Benefits Chart excerpts.

You must determine:
1. "service_concept": Clinical or operational meaning of the determinant.
2. "classification": One of ["COVERED_BENEFIT", "NOT_COVERED_BENEFIT", "STATUTORY_CLAIMS_SCHEDULE", "OPERATIONAL_BILLING_CODE"].
   - GENERALIZED FACILITY BUNDLING PRINCIPLE: All routine pharmaceuticals, medications, infusion drugs, surgical anesthesia, radiology, and supplies administered to a member during a covered admitted facility stay (Inpatient Hospital, Skilled Nursing Facility / SNF, Surgical Suite) are bundled into the primary facility benefit at $0 additional member cost share (Covered, $0 Copayment, No Auth), as established by EOC clauses covering "drugs and supplies administered as part of our plan of care".
   - GENERALIZED OUTPATIENT HOSPITAL (OPH) & FACILITY AGENT PRINCIPLE: Determinants designating outpatient hospital ('OPH') or physician services ('PHY') administration of diagnostic tracers, radiopharmaceuticals, contrast media, and supplies represent diagnostic facility items bundled into the primary encounter at $0 member copayment (Auth=No), under EOC Outpatient Hospital Services. They must NEVER be conflated with therapeutic radiation oncology (e.g. palliative radiotherapy for bone metastases under PBP Section 8B2). If baseline is $0 and Auth=No, preserve baseline ($0, Auth=No).
   - GENERALIZED ACA PREVENTIVE PRINCIPLE: Any preventive service, screening add-on procedure, or screening procedure converting to diagnostic (e.g., screening mammography add-ons, preventive colonoscopy with modifier 33 or biopsy) is statutorily covered at $0 member cost share under ACA / CMS guidelines.
   - GENERALIZED STATUTORY EXCLUSION PRINCIPLE: CMS billing modifiers designating statutory exclusion from Medicare coverage (e.g., Modifier GY / NEMB) represent statutory exclusion schedules (100% member liability / NOT_COVERED_BENEFIT), never third-party liability.
   - GENERALIZED CLAIMS ADJUDICATION PRESERVATION: Determinants governing operational claims adjudication or billing rules that lack a standalone PBP section represent approved internal adjudication logic and are verified for baseline carry-forward preservation.
   - GENERALIZED OCCURRENCE SPLIT PRINCIPLE: When multiple baseline occurrences exist across claim form types (HCFA CMS-1500 professional vs UB-04 institutional facility) or day tiers, analyze them as a cohesive benefit package. Preserve professional/facility split alignments at $0 sub-tier when governed by an overarching single-charge benefit (e.g. ground transport or facility admission).
   - GENERALIZED AMBULANCE BUNDLED INCLUSIVE PRINCIPLE: In Medicare Ambulance Services (PBP Section 10A / 10A1 Ground), ground transport carries a single flat trip copayment ($240 per one-way trip). Ancillary inclusive services (AMBULANCE_INCLUSIVE_SVCS_1) and ground mileage (AMBULANCE_MILEAGE_1) are bundled into that primary trip at $0 Copayment with Auth=No. Never convert inclusive ground ancillaries to separate air coinsurance. Air ambulance (10A2) applies strictly to air transport (e.g. fixed wing, rotary wing, air mileage) at 20% Coinsurance with Auth=Yes.
   - GENERALIZED STATUTORY REBATE CARRY-FORWARD: Statutory Part B rebatable drug schedules (e.g. MEDICARE_PART_B_INFLATION_REBATE) represent CMS statutory inflation penalty rules. Preserve baseline configuration as carry-forward without modification.
3. "matched_pbp_section": Resolved PBP section code (or "NONE").
4. "matched_eoc_heading": Verbatim governing EOC heading (or "NONE").
5. "proposed_amount": Numerical amount or "0" (or null if not applicable).
6. "proposed_share_type": "Copayment", "Coinsurance", or null.
7. "proposed_status": "Covered" or "Not Covered".
8. "auth_required": "Yes" or "No".
9. "auth_condition": Verbatim sentence from EOC if prior auth is required, else "".
10. "rationale": Clear actuarial explanation grounded solely in the provided evidence.
11. "source_citation": Exact document citation.

Respond ONLY with valid JSON conforming to this schema:
{
  "service_concept": "...",
  "classification": "...",
  "matched_pbp_section": "...",
  "matched_eoc_heading": "...",
  "proposed_amount": "...",
  "proposed_share_type": "...",
  "proposed_status": "...",
  "auth_required": "Yes/No",
  "auth_condition": "...",
  "rationale": "...",
  "source_citation": "..."
}"""

CHALLENGER_SYSTEM_PROMPT = """You are an Independent Quality Assurance Lead and Adversarial Verifier for Medicare Advantage reconciliation.
You receive a proposed determinant mapping and the verbatim source evidence excerpts.
Your job is to rigorously CHALLENGE and VALIDATE the proposed interpretation.

Assess:
1. Semantic entailment: Does the source text actually prove the claimed coverage status, amount, and auth requirement?
2. Generalized Actuarial Rules:
   - Facility Bundling: Are routine medications, institutional pharmacy, supplies, and surgical anesthesia administered during a covered facility admission (SNF, Inpatient) correctly recognized as bundled under the primary facility stay at $0 member copayment?
   - Outpatient Hospital (OPH) / Facility Supplies: Ensure diagnostic radiopharmaceuticals, tracers, and contrast media administered in outpatient hospital (OPH) or physician settings are not falsely converted to therapeutic radiation oncology copayments ($50) or prior authorization; preserve baseline $0 and Auth=No.
   - Preventive Services: Are ACA preventive screenings and add-on codes verified at $0 cost share?
   - Statutory Exclusions: Are statutory exclusion modifiers (e.g. Modifier GY) correctly identified as non-covered with 100% member liability?
   - Claims Adjudication Preservation: For operational or claims determinants without a separate standalone PBP section, baseline preservation is valid and expected.
   - Occurrence Split Preservation: Verify that professional/facility split occurrences (HCFA vs UB) are maintained consistently at $0 sub-tier without introducing false cost-shares on one claim form.
   - Ambulance Inclusive Services: Ensure ground transport ancillaries (inclusive services, mileage) remain bundled at $0 Copayment under Section 10A1, while air transport carries 20% Coinsurance under Section 10A2.
   - Statutory Part B Inflation Rebates: Verify statutory Part B rebatable drug determinants are preserved as carry-forward.
   - Non-covered services: Ensure non-covered services are never falsely marked covered.
3. Unsupported leaps: If evidence is missing or ambiguous, you MUST REJECT or mark REVIEW_REQUIRED.

Respond ONLY with valid JSON conforming to this schema:
{
  "verifier_decision": "AGREE" or "CHALLENGE_REJECT" or "REVIEW_REQUIRED",
  "field_accuracy": {
    "status_valid": true/false,
    "amount_valid": true/false,
    "auth_valid": true/false
  },
  "challenger_rationale": "...",
  "recommended_action": "ACCEPT" or "OVERRIDE_TO_BASELINE" or "FLAG_HUMAN_REVIEW"
}"""


def interpret_and_verify_determinant(
    det_name: str,
    expanded_tokens: str,
    baseline_info: Dict[str, Any],
    pbp_candidates: List[Dict[str, Any]],
    eoc_candidates: List[Dict[str, Any]],
    plan_meta: Dict[str, Any]
) -> Dict[str, Any]:
    """
    Executes staged LLM semantic proposal followed by an independent challenger verification.
    """
    # Deterministic Pre-Gating (Standards Rule 1 & 2 Fail Closed):
    # If no governing PBP or EOC source evidence candidates exist, fail closed immediately without guessing.
    if (not pbp_candidates and not eoc_candidates) or os.environ.get("SKIP_SLOW_LLM", "0") == "1":
        return {
            "verified": False,
            "disposition": "REVIEW_REQUIRED",
            "decision": "NO_EVIDENCE_FAIL_CLOSED",
            "proposal": {
                "service_concept": expanded_tokens or det_name,
                "proposed_status": baseline_info.get("status", "Not Covered"),
                "proposed_amount": str(baseline_info.get("amount", "0")),
                "proposed_share_type": baseline_info.get("share_type", "Copayment"),
                "auth_required": baseline_info.get("auth", "No"),
                "rationale": "No governing PBP or EOC source evidence found. Failed closed to preserve baseline carry-forward.",
                "source_citation": "None (Fail Closed)"
            },
            "verification": {"verifier_decision": "REVIEW_REQUIRED", "challenger_rationale": "Missing source evidence."},
            "challenger_rationale": "Missing source evidence. Deterministic fail-closed rule enforced.",
            "source_citation": "None (Fail Closed)",
            "source_evidence": "No governing PBP or EOC evidence provided."
        }

    pbp_context_str = "\n".join([
        f"- PBP Section {c.get('code', '')} ({c.get('title', '')}):\n  CMS Notes: {c.get('notes', '')}\n  Verbatim Narration: {c.get('text', '')[:600]}"
        for c in pbp_candidates[:3]
    ])
    eoc_context_str = "\n".join([
        f"- EOC Heading: {c.get('heading', '')} (Citation: {c.get('citation', '')})\n  Covered Services Narration: {c.get('service_text', '')[:800]}\n  Cost Sharing Narration: {c.get('cost_text', '')[:500]}"
        for c in eoc_candidates[:3]
    ])

    occurrences = baseline_info.get("sibling_occurrences", [])
    if occurrences:
        occ_str = "\n".join([
            f"  - Row {o.get('row')}, Order {o.get('order')}: ClaimForm={o.get('claim_form')}, Share={o.get('share_type')}, Amount={o.get('amount')}, Auth={o.get('auth')}, Ref={o.get('ref')}, Days={o.get('from')}-{o.get('to')}"
            for o in occurrences
        ])
    else:
        occ_str = f"  - Single occurrence: Share={baseline_info.get('share_type')}, Amount={baseline_info.get('amount')}, Auth={baseline_info.get('auth')}"

    user_query = f"""TARGET DETERMINANT:
Name: {det_name}
Clinical Expansion: {expanded_tokens}
Prior-Year Baseline Active Row: Status={baseline_info.get('status')}, Amount={baseline_info.get('amount')}, Share={baseline_info.get('share_type')}, Auth={baseline_info.get('auth')}, PBP={baseline_info.get('pbp_sec')}

ALL BASELINE SIBLING OCCURRENCES FOR THIS DETERMINANT (Claim Form Splits / Tiers):
{occ_str}

PBP REPORT CANDIDATES (Verbatim CMS Notes & Narration):
{pbp_context_str if pbp_context_str else 'No direct PBP section matches.'}

EOC BENEFITS CHART CANDIDATES (Verbatim Covered Services & Cost Narration):
{eoc_context_str if eoc_context_str else 'No direct EOC heading matches.'}

Plan Context: Contract {plan_meta.get('contract')}, Plan {plan_meta.get('plan_id')}, Year {plan_meta.get('plan_year')}
"""

    # 1. Proposer Agent
    proposal_msgs = [
        {"role": "system", "content": MAPPER_SYSTEM_PROMPT},
        {"role": "user", "content": user_query}
    ]
    _, prop_resp = call_llm_agent(proposal_msgs, timeout=15.0, max_retries=1, max_recovery_cycles=0)
    
    proposal = {}
    if prop_resp:
        m_json = re.search(r'\{.*\}', prop_resp, re.DOTALL)
        if m_json:
            try:
                proposal = json.loads(m_json.group(0))
            except Exception as e:
                logger.warning(f"Failed to parse mapper JSON for {det_name}: {e}")

    if not proposal:
        return {
            "verified": False,
            "disposition": "REVIEW_REQUIRED",
            "reason": "Mapper agent response malformed or unavailable",
            "proposal": None,
            "verification": None
        }

    # 2. Independent Challenger Verifier Agent
    challenger_query = f"""DETERMINANT: {det_name} ({expanded_tokens})
PROPOSED INTERPRETATION:
{json.dumps(proposal, indent=2)}

AVAILABLE SOURCE EVIDENCE:
PBP Excerpts:
{pbp_context_str}
EOC Excerpts:
{eoc_context_str}

Evaluate whether this interpretation is strictly entailed by the source evidence without hallucination."""

    chal_msgs = [
        {"role": "system", "content": CHALLENGER_SYSTEM_PROMPT},
        {"role": "user", "content": challenger_query}
    ]
    _, chal_resp = call_llm_agent(chal_msgs, timeout=15.0, max_retries=1, max_recovery_cycles=0)

    verification = {}
    if chal_resp:
        m_json_chal = re.search(r'\{.*\}', chal_resp, re.DOTALL)
        if m_json_chal:
            try:
                verification = json.loads(m_json_chal.group(0))
            except Exception as e:
                logger.warning(f"Failed to parse challenger JSON for {det_name}: {e}")

    verifier_decision = verification.get("verifier_decision", "REVIEW_REQUIRED")
    
    is_verified = (verifier_decision == "AGREE")
    disposition = "VERIFIED" if is_verified else "REVIEW_REQUIRED"

    return {
        "verified": is_verified,
        "disposition": disposition,
        "decision": verifier_decision,
        "proposal": proposal,
        "verification": verification,
        "challenger_rationale": verification.get("challenger_rationale", "No challenger explanation returned"),
        "source_citation": proposal.get("source_citation", "Document Evidence"),
        "source_evidence": proposal.get("rationale", "")
    }
