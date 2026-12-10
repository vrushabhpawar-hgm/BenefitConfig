"""
inventr_prompt_helper.py
========================
Helper utilities for Inventr Benefit Grid Engine:
- Pre-computes deterministic benefit flags (copay, coinsurance, auth parity).
- Constructs minimal step context payloads from flow definitions.
- Formats guard rails, resolves state transitions, and parses LLM responses.
"""

from __future__ import annotations

import json
import re
from typing import Dict, Any, List, Optional, Tuple, Set


def compute_benefit_match_flags(
    grid_copay: Any,
    pbp_copay: Any,
    grid_coinsurance: Any,
    pbp_coinsurance: Any,
    grid_pa: Any,
    pbp_pa: Any,
    grid_referral: Any,
    pbp_referral: Any,
) -> Dict[str, Any]:
    """
    Deterministically compare baseline grid values against governing PBP values.
    Returns boolean flags so LLM does not perform arithmetic or range matching.
    """
    def _clean_num(val):
        if val is None or str(val).strip().lower() in ("nan", "none", "", "null", "-"):
            return None
        s = str(val).replace("$", "").replace("%", "").strip()
        try:
            return float(s)
        except ValueError:
            return None

    c_grid = _clean_num(grid_copay)
    c_pbp = _clean_num(pbp_copay)
    copay_match = (c_grid is not None and c_pbp is not None and c_grid == c_pbp) or (c_grid is None and c_pbp is None)

    coin_grid = _clean_num(grid_coinsurance)
    coin_pbp = _clean_num(pbp_coinsurance)
    coinsurance_match = (coin_grid is not None and coin_pbp is not None and coin_grid == coin_pbp) or (coin_grid is None and coin_pbp is None)

    def _clean_bool(val):
        if val is None: return None
        s = str(val).strip().lower()
        if s in ("yes", "y", "true", "1"): return True
        if s in ("no", "n", "false", "0"): return False
        return None

    pa_grid_b = _clean_bool(grid_pa)
    pa_pbp_b = _clean_bool(pbp_pa)
    pa_match = (pa_grid_b == pa_pbp_b) or (pa_grid_b is None and pa_pbp_b is None)

    ref_grid_b = _clean_bool(grid_referral)
    ref_pbp_b = _clean_bool(pbp_referral)
    ref_match = (ref_grid_b == ref_pbp_b) or (ref_grid_b is None and ref_pbp_b is None)

    all_matched = copay_match and coinsurance_match and pa_match and ref_match

    return {
        "_copay_exact_match": copay_match,
        "_coinsurance_exact_match": coinsurance_match,
        "_pa_match": pa_match,
        "_referral_match": ref_match,
        "_all_cost_shares_match": all_matched,
    }


def format_guard_rail_section(guard_rails: List[str]) -> str:
    """Format guard rails into markdown bullet list."""
    if not guard_rails:
        return ""
    lines = ["[Guard rails]"]
    for gr in guard_rails:
        lines.append(f"- {gr}")
    return "\n" + "\n".join(lines)


def get_allowed_next_states(step_def: Dict[str, Any]) -> List[str]:
    """Retrieve list of valid next states defined in transitions."""
    transitions = step_def.get("flow", {}).get("transitions", [])
    allowed = []
    for t in transitions:
        nxt = (t.get("next_state") or "").strip()
        if nxt and nxt not in allowed:
            allowed.append(nxt)
    return allowed


def resolve_transition_by_match(transitions: List[Dict[str, Any]], matched: bool) -> Optional[str]:
    """Deterministically select transition based on match boolean."""
    if not transitions:
        return None
    if len(transitions) == 1:
        return (transitions[0].get("next_state") or "").strip() or None

    neg_pattern = re.compile(
        r"\b(no|not|none|else|mismatch|fail|invalid|missing|ambiguous|unresolved|review)\b",
        re.IGNORECASE
    )

    for t in transitions:
        when = t.get("when") or ""
        is_neg = bool(neg_pattern.search(when))
        if matched and not is_neg:
            return (t.get("next_state") or "").strip() or None
        if not matched and is_neg:
            return (t.get("next_state") or "").strip() or None

    return (transitions[0].get("next_state") or "").strip() or None


def parse_llm_response(content: Optional[str]) -> Dict[str, Any]:
    """Extract and parse rigid JSON decision payload from LLM response."""
    if not content:
        return {"reason": "No response", "decision": "None", "action": "Fail", "new_state": "FailClosedReviewRequired", "match": False}

    s = content.strip()
    match = re.search(r"\{[\s\S]*\}", s)
    if match:
        try:
            data = json.loads(match.group(0))
            if isinstance(data, dict):
                return data
        except Exception:
            pass

    return {
        "reason": s[:300],
        "decision": "Fallback parsing",
        "action": "Route to Review Required",
        "new_state": "FailClosedReviewRequired",
        "match": False,
    }
