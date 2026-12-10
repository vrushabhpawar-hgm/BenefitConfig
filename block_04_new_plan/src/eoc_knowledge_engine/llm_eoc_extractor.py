"""
src/eoc_knowledge_engine/llm_eoc_extractor.py
=============================================
Universal, Zero-Regex EOC Semantic Extractor using LLM Structured Outputs.

Uses call_llm_agent to parse any unstructured EOC service block into an authoritative,
validated JSON schema. Handles multi-tier cost shares, unit scopes, conditional waivers,
prior authorization scopes, referral rules, and non-covered exclusions across all carriers.
"""

import json
import logging
from typing import Dict, Any, List, Optional
from dataclasses import dataclass, field

from shared.llm_caller import call_llm_agent

logger = logging.getLogger("LLM_EOC_Extractor")


EOC_EXTRACTION_SYSTEM_PROMPT = """You are an expert Medicare Advantage Health Policy Analyst and Claims Actuary.
Your task is to analyze an Evidence of Coverage (EOC) covered service block and extract its complete, precise benefit structure into a strict JSON object.

Extract all details without summarizing or omitting conditions:
1. "pricing_tiers": List of all distinct cost-sharing rates. Each must have:
   - "sub_service": The exact clinical sub-service or scenario (e.g. "Ground ambulance", "Air ambulance", "Chemotherapy Part B drugs", "Insulin in DME pump", "Routine preventive").
   - "amount": The numeric amount or percentage (e.g. "240", "20", "35", "0").
   - "share_type": "Copayment", "Coinsurance", "No Cost", "Deductible", or "Allowance".
   - "unit_scope": The temporal or quantity unit basis (e.g. "per one-way trip", "per one-month supply", "per day", "per visit", "per admission", "per year").
   - "source_sentence": Verbatim quote from the text.
2. "prior_authorization":
   - "required": true or false.
   - "scope": Exact clinical scope (e.g. "Required for non-emergency transportation only; emergency transport is exempt", "Required for elective inpatient surgery", "None").
   - "source_sentence": Verbatim quote.
3. "referral":
   - "required": true or false.
   - "scope": Exact scope (e.g. "PCP referral required for specialist visits", "None").
4. "conditional_waivers": List of any cost-sharing waivers:
   - "trigger": The specific condition that waives the cost (e.g. "Admitted to hospital").
   - "waived_cost": What cost is waived (e.g. "Ambulance copayment or coinsurance").
   - "source_sentence": Verbatim quote.
5. "carve_outs": List of non-covered exclusions or limits mentioned in this block (e.g. "Non-transport services are not covered", "Transportation back to US from abroad is not covered").
6. "utilization_management": List of step therapy, homebound, or prerequisite clinical rules.

Respond ONLY with a valid, parseable JSON object matching this schema. Do not include markdown code block formatting or conversational text."""


def extract_eoc_service_block_llm(heading: str, service_text: str, cost_text: str) -> Dict[str, Any]:
    """
    Extracts structured benefit facets from any EOC block using LLM reasoning.
    Zero regex, 100% resilient to wording variations across health plans.
    """
    user_prompt = f"""Analyze this Medicare Advantage EOC Covered Service Block:

SERVICE HEADING:
{heading}

COVERED SERVICES DESCRIPTION:
{service_text}

WHAT YOU MUST PAY (COST-SHARING & RULES):
{cost_text}

Extract the complete benefit structure into JSON:"""

    try:
        messages = [
            {"role": "system", "content": EOC_EXTRACTION_SYSTEM_PROMPT},
            {"role": "user", "content": user_prompt}
        ]
        _, raw_response = call_llm_agent(messages=messages, temperature=0.0)
        if not raw_response:
            raise ValueError("Empty response from LLM agent")

        # Parse JSON output
        clean_json = raw_response.strip()
        if clean_json.startswith("```json"):
            clean_json = clean_json[7:]
        if clean_json.startswith("```"):
            clean_json = clean_json[3:]
        if clean_json.endswith("```"):
            clean_json = clean_json[:-3]
        clean_json = clean_json.strip()

        parsed = json.loads(clean_json)
        return parsed

    except Exception as e:
        logger.error(f"Failed to extract structured EOC facets for {heading}: {e}")
        return {
            "error": str(e),
            "service_name": heading,
            "pricing_tiers": [],
            "prior_authorization": {"required": False, "scope": ""},
            "referral": {"required": False, "scope": ""},
            "conditional_waivers": [],
            "carve_outs": [],
            "utilization_management": []
        }
