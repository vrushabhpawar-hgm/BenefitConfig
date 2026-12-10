"""
update_guardrail.py
===================
Updates guard_rail lists inside benefit_grid_mermaid_flow.json using extracted SME feedback.
"""

from __future__ import annotations

import os
import json
from typing import Dict, List, Any

from .guard_rail_formatting import format_guard_rail

_DEFAULT_FLOW_PATH = os.path.abspath(
    os.path.join(os.path.dirname(__file__), "..", "..", "..", "flows", "benefit_grid_mermaid_flow.json")
)


def update_flow_guardrails(feedback_json: Dict[str, List[str]], flow_path: str = _DEFAULT_FLOW_PATH) -> bool:
    """
    Merge approved feedback items into the respective state's guard_rail array in flow.json.
    """
    if not os.path.exists(flow_path):
        return False

    with open(flow_path, "r", encoding="utf-8") as f:
        flow = json.load(f)

    updated = False
    for state, new_rails in feedback_json.items():
        if state in flow and isinstance(flow[state], dict):
            current_rails = flow[state].get("guard_rail", [])
            existing_set = {r.strip().lower() for r in current_rails}
            for nr in new_rails:
                cleaned = format_guard_rail(nr)
                if cleaned and cleaned.lower() not in existing_set:
                    current_rails.append(cleaned)
                    existing_set.add(cleaned.lower())
                    updated = True
            flow[state]["guard_rail"] = current_rails

    if updated:
        with open(flow_path, "w", encoding="utf-8") as f:
            json.dump(flow, f, indent=2)

    return updated
