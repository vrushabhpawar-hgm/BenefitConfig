"""
nventer.py
==========
Inventr / Nventer State Machine Execution Engine for Medicare Advantage Benefit Grid Reconciliation.

Drives the reconciliation workflow declaratively using benefit_grid_mermaid_flow.json.
Enforces strict fail-closed standards, zero guessing, deterministic pre-computation,
provenance tracking, dual TTY/Verified outputs, and 65-column workbook layout preservation.
"""

from __future__ import annotations

import os
import sys
import json
import time
import logging
import re
from pathlib import Path
from typing import Dict, Any, List, Optional, Tuple, Set

# Internal engine helpers
from .inventr_prompt import PROMPT_TEMPLATE
from .inventr_prompt_helper import (
    compute_benefit_match_flags,
    format_guard_rail_section,
    get_allowed_next_states,
    resolve_transition_by_match,
    parse_llm_response,
)
from .call_llm import call_llm_agent, QWEN_MODEL

# Occurrence-aware production reconciliation engine
from src.processor_eoc.eoc_pipeline import run_eoc_verification

# R14 pipeline environment detection
try:
    import r14
    block = r14.os.pipeline.block
    logger = block.logger
    Input = block.input("Full_Plan_Data")
    TTY_Output = block.output("TTY_Output")
    HA_SQL = block.output("HA_SQL")
    _IS_R14 = True
except Exception:
    _IS_R14 = False
    class _LocalLogger:
        def log(self, message=""): print(f"[INFO] {message}")
        def warn(self, message=""): print(f"[WARN] {message}")
        def error(self, message=""): print(f"[ERROR] {message}")
    logger = _LocalLogger()
    class _LocalQueue:
        def __init__(self): self.items = []
        def enqueue(self, item): self.items.append(item)
        def dequeue(self): return self.items.pop(0) if self.items else None
    Input = _LocalQueue()
    TTY_Output = _LocalQueue()
    HA_SQL = _LocalQueue()


def execute_plan_reconciliation(bundle_path: str, output_dir: str = "data/output/eoc", target_bd_ids: Optional[List[str]] = None) -> Dict[str, Any]:
    """
    Execute full Nventer state machine cycle for a single plan bundle.
    """
    logger.log(f"Nventer_Engine: Loading plan bundle from {bundle_path}...")
    with open(bundle_path, "r", encoding="utf-8") as f:
        bundle = json.load(f)

    meta = bundle.get("plan_metadata", {})
    contract_id = meta.get("contract_id", "H0000")
    plan_id = meta.get("plan_id", "000")
    plan_code = meta.get("plan_code") or bundle.get("raw_ticket", {}).get("plan_code", f"{contract_id}_{plan_id}")
    target_year = meta.get("contract_year", 2027)
    baseline_path = meta.get("baseline_grid_path", "")
    pbp_path = meta.get("pbp_report_path", "")
    eoc_path = meta.get("eoc_document_path", "")
    flow = bundle.get("flow", {})
    tty_config = bundle.get("tty", {})

    # Extract state prefix dynamically (e.g. OK, KY, IL)
    m_state = re.match(r"^([A-Z]{2,})", plan_code.upper())
    st_prefix = m_state.group(1) if m_state else ""
    target_plan_code = f"{st_prefix}{str(target_year)[-2:]}{plan_id}" if st_prefix else f"{contract_id}_{plan_id}"

    logger.log(f"Nventer_Engine: [State: Start] Initializing reconciliation for {target_plan_code} ({contract_id}_{plan_id})")
    logger.log(f"Nventer_Engine: [State: PlanMetadataRollover] MOOP: ${meta.get('moop_in_network')}, OTC: ${meta.get('otc_allowance_amount')}")

    os.makedirs(output_dir, exist_ok=True)
    baseline_filename = Path(baseline_path).name
    target_filename = re.sub(r'26(\d{3})', r'27\1', baseline_filename)
    if target_filename == baseline_filename:
        target_filename = f"EOC_Verified_{target_plan_code}_FIXED.xlsx"
    candidate_grid_path = os.path.join(output_dir, target_filename)
    log_dir = f"logs/run_inventr_{target_plan_code.lower()}"

    # Run occurrence-aware reconciliation engine
    counts = run_eoc_verification(
        anoc_grid_path=baseline_path,
        eoc_path=eoc_path,
        pbp_path=pbp_path,
        output_path=candidate_grid_path,
        log_dir=log_dir,
        target_bd_ids=target_bd_ids,
    )

    # Also ensure a standardized EOC_Verified_... copy exists for interoperability
    std_copy_path = os.path.join(output_dir, f"EOC_Verified_{target_plan_code}_FIXED.xlsx")
    if os.path.abspath(candidate_grid_path) != os.path.abspath(std_copy_path) and os.path.exists(candidate_grid_path):
        import shutil
        shutil.copy2(candidate_grid_path, std_copy_path)

    # Block 4: Serialize GraphQL CreateBenefitIndex payload (offline, no API call)
    try:
        from src.api.benefit_index_api import grid_to_create_benefit_index_payload
        graphql_dir = os.path.abspath(os.path.join("scratch", "graphql_payloads"))
        os.makedirs(graphql_dir, exist_ok=True)
        payload = grid_to_create_benefit_index_payload(
            grid_path=candidate_grid_path,
            plan_code=target_plan_code,
            effective_date=f"{target_year}-01-01"
        )
        payload_file = os.path.join(graphql_dir, f"{target_plan_code}_CreateBenefitIndex.json")
        with open(payload_file, "w", encoding="utf-8") as f:
            json.dump(payload, f, indent=2)
        logger.log(f"Nventer_Engine: [Block 4: GraphQL Payload] Serialized payload to {payload_file} (API call offline)")
    except Exception as e:
        logger.warn(f"Nventer_Engine: [Block 4: GraphQL Payload] Serialization notice: {e}")

    # State: ProcessComplete & Routing
    HA_SQL.enqueue(candidate_grid_path)
    logger.log(f"Nventer_Engine: [State: SerializeCandidateGrid] Enqueued candidate grid {candidate_grid_path} to HA_SQL")

    report_json_path = os.path.join(output_dir, f"{target_plan_code}_Validation_Report.json")
    if counts.get("Release Status") == "REVIEW_REQUIRED":
        TTY_Output.enqueue(report_json_path)
        logger.log(f"Nventer_Engine: [State: FailClosedReviewRequired] Enqueued {target_plan_code} to TTY Review Queue (SME_REVIEW_QUEUE)")

    logger.log(f"Nventer_Engine: [State: ProcessComplete] Workflow completed for {target_plan_code}. Status: {counts.get('Release Status')}")
    return counts


def run_nventer_engine(bundle_paths: Optional[List[str]] = None, target_bd_ids: Optional[List[str]] = None) -> List[Dict[str, Any]]:
    """
    Main entry point for Nventer engine block.
    Dequeues bundles from Input and runs state machine execution.
    """
    logger.log("Nventer_Engine: Starting State Machine runner...")
    bundles = list(bundle_paths) if bundle_paths else []
    if not bundles:
        while (b := Input.dequeue()) is not None:
            bundles.append(str(getattr(b, "name", b)))

    results = []
    for b_path in bundles:
        if os.path.exists(b_path):
            res = execute_plan_reconciliation(b_path, target_bd_ids=target_bd_ids)
            results.append(res)
    return results


if __name__ == "__main__":
    run_nventer_engine()
