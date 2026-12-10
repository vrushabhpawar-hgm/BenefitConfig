"""
benefit_grid_microservice.py
============================
Inventr / Nventer Preprocessor Microservice for Benefit Grid Reconciliation.

Ingests job payloads from Listener, reads benefit_grid_mermaid_flow.json to extract
required data paths, performs dynamic document ingestion (PBP, EOC DOCX/PDF, Baseline Grid),
extracts plan metadata (MOOP, Deductible, OTC), discovers exclusions, and serializes
a standardized {plan_id}_full.json package for the Inventr Execution Engine.
"""

import os
import sys
import json
import logging
from pathlib import Path
from typing import Dict, Any, List, Optional, Tuple, Set

import pandas as pd
import openpyxl

# Import proven parsers from pipeline
from src.processor_eoc.eoc_pipeline import (
    parse_eoc_document,
    parse_pbp_report,
    parse_eoc_exclusions,
)

# R14 environment detection
try:
    import r14
    block = r14.os.pipeline.block
    logger = block.logger
    Input = block.input("Input")
    Full_Plan_Data = block.output("Full_Plan_Data")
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
    Full_Plan_Data = _LocalQueue()

_FLOWS_DIR = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "..", "..", "flows"))
_FLOW_PATH = os.path.join(_FLOWS_DIR, "benefit_grid_mermaid_flow.json")
_CHART_PATH = os.path.join(_FLOWS_DIR, "benefit_grid_mermaid_flow.txt")
_TTY_PATH = os.path.join(_FLOWS_DIR, "benefit_grid_mermaid_tty.json")


def get_required_data_paths_from_flow(flow_path: str) -> Set[str]:
    """Extract union of all required data fields defined in flow.json."""
    if not os.path.exists(flow_path):
        return set()
    try:
        with open(flow_path, "r", encoding="utf-8") as f:
            flow = json.load(f)
        paths = set()
        for state, state_def in flow.items():
            if not isinstance(state_def, dict): continue
            data = state_def.get("data", {})
            if isinstance(data, dict):
                for category, fields in data.items():
                    if isinstance(fields, list):
                        for f_name in fields:
                            paths.add(f"{category}.{f_name}")
        return paths
    except Exception as e:
        logger.warn(f"Microservice: failed to read flow paths: {e}")
        return set()


def _load_flow_and_initial_state(flow_path: str) -> Tuple[Dict[str, Any], str]:
    if not os.path.exists(flow_path):
        return {}, "Start"
    try:
        with open(flow_path, "r", encoding="utf-8") as f:
            flow = json.load(f)
        first_step = next(iter(flow)) if flow else "Start"
        return flow, first_step
    except Exception:
        return {}, "Start"


def _load_text_file(file_path: str) -> str:
    if os.path.exists(file_path):
        try:
            with open(file_path, "r", encoding="utf-8") as f:
                return f.read()
        except Exception:
            pass
    return ""


def _load_json_file(file_path: str) -> Dict[str, Any]:
    if os.path.exists(file_path):
        try:
            with open(file_path, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            pass
    return {}


def preprocess_plan_bundle(
    baseline_grid_path: str,
    pbp_report_path: str,
    eoc_document_path: str,
    contract_id: str,
    plan_id: str,
    plan_code: Optional[str] = None,
    target_year: int = 2027,
    unique_prefix: Optional[str] = None,
    raw_ticket: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    """
    Ingest source documents, perform dynamic parsing & extraction,
    and build a complete self-contained plan bundle ready for Nventer execution.
    """
    logger.log(f"Microservice: Ingesting documents for {contract_id}_{plan_id} (Year {target_year})...")

    # 1. Parse EOC benefits chart & extract dynamic metadata (DOCX or PDF)
    eoc_blocks, metadata = parse_eoc_document(eoc_document_path)
    logger.log(f"Microservice: Parsed EOC -> {len(eoc_blocks)} benefit blocks extracted")
    logger.log(f"Microservice: Dynamic Metadata -> In-Network MOOP: ${metadata.get('moop')}, OTC: ${metadata.get('otc_amount')}")

    # 2. Parse PBP report
    pbp_dict, pbp_meta = parse_pbp_report(pbp_report_path)
    logger.log(f"Microservice: Parsed PBP -> {len(pbp_dict)} sections/categories loaded")

    # 3. Ingest baseline grid sheets (PAR and NONPAR)
    wb = openpyxl.load_workbook(baseline_grid_path, data_only=True)
    par_sheet_name = "PAR" if "PAR" in wb.sheetnames else wb.sheetnames[0]
    nonpar_sheet_name = "NONPAR" if "NONPAR" in wb.sheetnames else (wb.sheetnames[1] if len(wb.sheetnames) > 1 else None)

    par_df = pd.read_excel(baseline_grid_path, sheet_name=par_sheet_name)
    nonpar_df = pd.read_excel(baseline_grid_path, sheet_name=nonpar_sheet_name) if nonpar_sheet_name else pd.DataFrame()
    logger.log(f"Microservice: Loaded Baseline Grid -> PAR: {len(par_df)} rows, NONPAR: {len(nonpar_df)} rows")

    # 4. Extract EOC Table 19 General Exclusions
    det_col_name = "Benefit Determinant" if "Benefit Determinant" in par_df.columns else par_df.columns[0]
    all_grid_dets = [("PAR", str(d).strip()) for d in par_df[det_col_name].dropna()]
    if not nonpar_df.empty and det_col_name in nonpar_df.columns:
        all_grid_dets.extend([("NONPAR", str(d).strip()) for d in nonpar_df[det_col_name].dropna()])

    exclusions = parse_eoc_exclusions(eoc_document_path, all_grid_dets)
    logger.log(f"Microservice: Discovered {len(exclusions)} General Exclusion items")

    flow_dict, flow_state = _load_flow_and_initial_state(_FLOW_PATH)
    mermaid_chart = _load_text_file(_CHART_PATH)
    tty_config = _load_json_file(_TTY_PATH)

    bundle = {
        "flow_type": "benefit_grid_reconciliation",
        "uniquePrefix": unique_prefix or f"{contract_id}_{plan_id}",
        "plan_metadata": {
            "contract_id": contract_id,
            "plan_id": plan_id,
            "plan_code": plan_code or f"{contract_id}_{plan_id}",
            "contract_year": target_year,
            "baseline_grid_path": os.path.abspath(baseline_grid_path) if baseline_grid_path and os.path.isfile(baseline_grid_path) else "",
            "pbp_report_path": os.path.abspath(pbp_report_path) if pbp_report_path and os.path.isfile(pbp_report_path) else "",
            "eoc_document_path": os.path.abspath(eoc_document_path) if eoc_document_path and os.path.isfile(eoc_document_path) else "",
            "moop_in_network": metadata.get("moop") or metadata.get("moop_in_network"),
            "moop_combined": metadata.get("moop_combined"),
            "deductible_in_network": metadata.get("deductible_in_network"),
            "otc_allowance_amount": metadata.get("otc_amount") or metadata.get("otc_allowance_amount"),
            "otc_period": metadata.get("otc_period", "month"),
        },
        "raw_ticket": raw_ticket or {},
        "flow": flow_dict,
        "flow_state": flow_state,
        "mermaid_chart": mermaid_chart,
        "tty": tty_config,
        "eoc_table_records": eoc_blocks,
        "pbp_categories": pbp_dict,
        "exclusions": exclusions,
        "grid_rows_par": par_df.to_dict(orient="records"),
        "grid_rows_nonpar": nonpar_df.to_dict(orient="records") if not nonpar_df.empty else [],
        "par_sheet_name": par_sheet_name,
        "nonpar_sheet_name": nonpar_sheet_name,
    }

    return bundle


def run_microservice(job_paths: Optional[List[str]] = None) -> List[str]:
    """
    Process queued jobs from Listener, construct normalized bundle, and enqueue to Full_Plan_Data.
    """
    logger.log("Benefit_Grid_Microservice: Starting preprocessor block...")
    out_dir = os.path.abspath(os.path.join("scratch", "inventr_bundles"))
    os.makedirs(out_dir, exist_ok=True)
    enqueued_bundles = []

    # If job paths passed directly or in queue
    jobs_to_process = list(job_paths) if job_paths else []
    if not jobs_to_process:
        while (job_item := Input.dequeue()) is not None:
            p = str(getattr(job_item, "name", job_item))
            jobs_to_process.append(p)

    for job_path in jobs_to_process:
        if not os.path.exists(job_path):
            logger.warn(f"Microservice: Job path {job_path} does not exist.")
            continue

        try:
            with open(job_path, "r", encoding="utf-8") as f:
                payload = json.load(f)
        except Exception as e:
            logger.error(f"Microservice: Failed to read job {job_path}: {e}")
            continue

        contract_id = payload.get("contract_id", "unknown")
        plan_id = payload.get("plan_id", "unknown")
        target_year = payload.get("target_year", 2027)
        files = payload.get("files", {})
        unique_prefix = payload.get("uniquePrefix")

        bundle = preprocess_plan_bundle(
            baseline_grid_path=files.get("baseline_grid"),
            pbp_report_path=files.get("pbp_report"),
            eoc_document_path=files.get("eoc_document"),
            contract_id=contract_id,
            plan_id=plan_id,
            plan_code=payload.get("plan_code"),
            target_year=target_year,
            unique_prefix=unique_prefix,
            raw_ticket=payload.get("raw_ticket"),
        )

        out_bundle_path = os.path.join(out_dir, f"{unique_prefix}_{contract_id}_{plan_id}_full.json")
        with open(out_bundle_path, "w", encoding="utf-8") as f:
            json.dump(bundle, f, indent=2, default=str)

        Full_Plan_Data.enqueue(out_bundle_path)
        enqueued_bundles.append(out_bundle_path)
        logger.log(f"Microservice: Serialized and enqueued full bundle -> {out_bundle_path}")

    logger.log(f"Benefit_Grid_Microservice: completed processing {len(enqueued_bundles)} bundle(s).")
    return enqueued_bundles


if __name__ == "__main__":
    run_microservice()
