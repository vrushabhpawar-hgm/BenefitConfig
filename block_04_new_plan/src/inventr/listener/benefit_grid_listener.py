"""
benefit_grid_listener.py
========================
Inventr / Nventer Listener Block for Benefit Grid Reconciliation.

Monitors ticket manifests and input directories, checks cache to avoid duplicate processing,
generates unique job tracking prefixes (uniquePrefix), and enqueues standardized payloads
to DataOutput for the Preprocessor Microservice.
"""

import os
import sys
import json
import uuid
import datetime
import logging
from pathlib import Path
from typing import Optional, List, Dict, Any

# R14 environment detection
try:
    import r14
    block = r14.os.pipeline.block
    logger = block.logger
    DataOutput = block.output("DataOutput")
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
    DataOutput = _LocalQueue()

_TRACKER_FILE = os.path.join("data", "output", ".benefit_grid_tracker.json")


def _load_tracker() -> Dict[str, str]:
    if os.path.exists(_TRACKER_FILE):
        try:
            with open(_TRACKER_FILE, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return {}
    return {}


def _save_tracker(tracker: Dict[str, str]) -> None:
    os.makedirs(os.path.dirname(_TRACKER_FILE), exist_ok=True)
    try:
        with open(_TRACKER_FILE, "w", encoding="utf-8") as f:
            json.dump(tracker, f, indent=2)
    except Exception as e:
        logger.warn(f"Listener: failed to persist tracker: {e}")


def run_listener(manifest_path: str = "data/input/generated_ticket_manifest.json", force: bool = False) -> List[str]:
    """
    Scan manifest, create job payloads with uniquePrefix, and enqueue to DataOutput.
    Returns list of enqueued payload JSON paths.
    """
    logger.log(f"Benefit_Grid_Listener: scanning manifest at {manifest_path}")
    if not os.path.exists(manifest_path):
        logger.error(f"Benefit_Grid_Listener: manifest {manifest_path} not found.")
        return []

    with open(manifest_path, "r", encoding="utf-8") as f:
        manifest_data = json.load(f)

    tracker = _load_tracker()
    enqueued_paths = []

    # Manifest may be a list of tickets or a dict with "tickets" / plans
    tickets = manifest_data if isinstance(manifest_data, list) else manifest_data.get("tickets", manifest_data.get("plans", [manifest_data]))

    manifest_dir = Path(manifest_path).resolve().parent

    for ticket in tickets:
        raw_plan = str(ticket.get("plan_id", ticket.get("plan", ticket.get("plan_code", "unknown"))))
        files_dict = ticket.get("files", {})
        
        # Resolve baseline file
        b_name = files_dict.get("baseline") or ticket.get("baseline_grid") or ticket.get("grid_path") or ""
        p_name = files_dict.get("pbp") or ticket.get("pbp_report") or ticket.get("pbp_path") or ""
        e_name = files_dict.get("eoc") or ticket.get("eoc_document") or ticket.get("eoc_path") or ""

        b_path = str(manifest_dir / b_name) if b_name and not os.path.isabs(b_name) else b_name
        p_path = str(manifest_dir / p_name) if p_name and not os.path.isabs(p_name) else p_name
        e_path = str(manifest_dir / e_name) if e_name and not os.path.isabs(e_name) else e_name

        # Extract contract_id from pbp or eoc filename if present (e.g. HXXXX_YYY)
        import re
        m_contract = re.search(r"([HRE]\d{4})", f"{p_name}_{e_name}_{b_name}")
        contract_id = m_contract.group(1) if m_contract else str(ticket.get("contract_id", "H0000"))
        
        # Extract 3-digit plan number from plan identifier or contract pattern
        m_plan = re.search(r"(?:[A-Z]{2}\d{2}|[HRE]\d{4}_?)(\d{3})", raw_plan)
        if not m_plan:
            m_plan = re.search(r"(\d{3})", raw_plan)
        plan_num = m_plan.group(1) if m_plan else raw_plan

        job_key = f"{contract_id}_{plan_num}"

        # Ingestion payload check
        last_modified = str(ticket.get("last_modified", datetime.datetime.now(datetime.timezone.utc).isoformat()))
        if not force and tracker.get(job_key) == last_modified:
            logger.log(f"Benefit_Grid_Listener: {job_key} already processed up to {last_modified}. Skipping.")
            continue

        cur_time = datetime.datetime.now(datetime.timezone.utc)
        unique_prefix = f"{cur_time.strftime('%Y%m%d%H%M%S')}-{str(uuid.uuid4()).replace('-', '')[:12]}"

        job_payload = {
            "uniquePrefix": unique_prefix,
            "job_id": job_key,
            "contract_id": contract_id,
            "plan_id": plan_num,
            "plan_code": raw_plan,
            "target_year": ticket.get("target_year", ticket.get("year", 2027)),
            "plan_type": ticket.get("plan_type", ""),
            "files": {
                "baseline_grid": b_path,
                "pbp_report": p_path,
                "eoc_document": e_path,
            },
            "raw_ticket": ticket,
        }

        out_dir = os.path.abspath(os.path.join("scratch", "inventr_jobs"))
        os.makedirs(out_dir, exist_ok=True)
        job_file_path = os.path.join(out_dir, f"{unique_prefix}-{job_key}.json")

        with open(job_file_path, "w", encoding="utf-8") as f:
            json.dump(job_payload, f, indent=2, default=str)

        DataOutput.enqueue(job_file_path)
        enqueued_paths.append(job_file_path)
        tracker[job_key] = last_modified
        logger.log(f"Benefit_Grid_Listener: enqueued job {job_file_path} for {job_key}")

    _save_tracker(tracker)
    logger.log(f"Benefit_Grid_Listener: successfully enqueued {len(enqueued_paths)} job(s).")
    return enqueued_paths


if __name__ == "__main__":
    run_listener()
