# block_07_benefits_contracts - Benefits Contracts & EOC
#
# Block shell follows the MS_U0371 pattern (app 5):
#   Input queue --dequeue--> file path --process--> one output JSON file
#   --enqueue(path)--> Output queue.
# Any failure raises and nothing is forwarded. No directory scanning, no polling, no dict-enqueue.

import datetime
import json
import os
import shutil
import sys
import traceback

lib_path = r"/mnt/r14-os/app-module/lib"
if os.path.exists(lib_path) and os.listdir(lib_path):
    sys.path += [lib_path]

_SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
if _SCRIPT_DIR not in sys.path:
    sys.path.insert(0, _SCRIPT_DIR)

try:
    import r14
    _USING_STUB = False
except ImportError:
    import r14_stub as r14
    _USING_STUB = True
    # All three Zendesk blocks share one queue root so a local run chains
    # 01 -> 02 -> 03 exactly like the canvas does. R14_STUB_QUEUE_DIR overrides.
    r14.use_queues(os.path.join(_SCRIPT_DIR, "..", "data", "intermediate", "zendesk_queues"))

block = r14.os.pipeline.block


# -- Canvas ports --------------------------------------------------------------
# Ports are looked up by name, but the block also asks the platform which ports it really has
# (block.listKeys()), so a naming difference on the canvas is resolved or reported, never guessed.

def _canvas_ports():
    """(inputs, outputs) as the platform reports them, or (None, None) when it cannot say (stub)."""
    try:
        io = block.listKeys()
    except Exception:
        return None, None

    def _names(v):
        out = []
        for x in (v or []):
            out.append((x.get("key") or x.get("name")) if isinstance(x, dict) else str(x))
        return [n for n in out if n]

    if isinstance(io, dict):
        return _names(io.get("inputs")), _names(io.get("outputs"))
    return None, None


class _MissingPort:
    """Stands in for an OPTIONAL output that is not on the canvas; only fails if it is used."""

    def __init__(self, name, available):
        self.name, self.available = name, available

    def enqueue(self, *_a, **_k):
        raise RuntimeError(
            f"output port {self.name!r} is not on this canvas block (outputs present: {self.available}). "
            f"Add it in the block's Inputs/Outputs tab."
        )


def _io(kind, *names, optional=False, sole_ok=True):
    """Open a canvas port. Order: a preferred name that exists; else the only port of that kind
    (when sole_ok); else, if the platform can't list ports, try each name; else fail listing what exists."""
    ins, outs = _canvas_ports()
    avail = ins if kind == "input" else outs
    pick = block.input if kind == "input" else block.output
    if avail is not None:
        chosen = next((n for n in names if n in avail), None)
        if chosen is None and sole_ok and not optional and len(avail) == 1:
            chosen = avail[0]
        if chosen is None:
            if optional:
                return _MissingPort(names[0], avail)
            raise ValueError(
                f"no {kind} port named any of {list(names)} on this canvas block; "
                f"the block has {kind}s {avail}. Rename/add a port with exactly one of those names."
            )
        block.logger.log(message=f"port {kind}: using {chosen!r} (canvas {kind}s: {avail})")
        return pick(chosen)
    for n in names:
        try:
            return pick(n)
        except ValueError:
            continue
    if optional:
        return _MissingPort(names[0], None)
    raise ValueError(f"no {kind} port named any of {list(names)} on this canvas block.")

Input = _io("input", "Input")
Output = _io("output", "Output", sole_ok=False)            # finished result -> Quality Gate
LLMRequest = _io("output", "LLM_Request", optional=True)   # prompts + guardrails -> LLM block (answers come back on Input)
Router_Feedback = _io("output", "Router_Feedback", optional=True, sole_ok=False)

try:
    IS_PROD = block.option("IS_PROD").lower() == "true"
except Exception:
    IS_PROD = False
try:
    IS_UAT = not IS_PROD and block.option("IS_UAT").lower() == "true"
except Exception:
    IS_UAT = False
IS_LIVE = IS_PROD or IS_UAT

_LOG = "block_07_benefits_contracts"
_NEXT_BLOCK = "Downstream"
_OUT_SUFFIX = "contracts07"
_DEFAULT_LLM_OUTPUT_PORT = "Block_07_Input"
_DEFAULT_LLM_MODEL = "avyukth/Qwen3.8-27B-AWQ-INT4"


def _opt(name: str, default: str = "") -> str:
    try:
        val = block.option(name)
        return val if val is not None else default
    except Exception:
        return default


class _BlockLog:
    """stdlib-style facade over r14's block.logger (log/warn/error(message=...))."""

    @staticmethod
    def _fmt(msg, a):
        return str(msg) % a if a else str(msg)

    def info(self, msg, *a, **kw):
        block.logger.log(message=self._fmt(msg, a))

    debug = info

    def warning(self, msg, *a, **kw):
        block.logger.warn(message=self._fmt(msg, a))

    def error(self, msg, *a, **kw):
        block.logger.error(message=self._fmt(msg, a))

    def exception(self, msg, *a, **kw):
        block.logger.error(message=self._fmt(msg, a) + "\n" + traceback.format_exc())


logger = _BlockLog()



"""
Block 07: Benefits Contracts
Decoupled Inventr Block for executing Contract EOC (Evidence of Coverage)
and DOC (Default) exception updates via HealthAxis live APIs.
Strictly decoupled: does not import or depend on other blocks' code.
"""
import copy
import json
import logging
import os
import sys
from typing import Any, Dict, List, Optional

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
if BASE_DIR not in sys.path:
    sys.path.append(BASE_DIR)

from shared.healthaxis_gateway import HealthAxisExecutionClient
from shared.cleaner import recursive_normalize_json



def run_block(payload: Any, output_file: Optional[str] = None) -> Dict[str, Any]:
    """
    Executes Benefits Contracts block logic.
    Consumes input payload, extracts contract exceptions, calls HealthAxis API,
    and returns updated payload with API execution records.
    """
    if isinstance(payload, (str, os.PathLike)):
        p_str = str(payload).strip()
        if os.path.exists(p_str):
            with open(p_str, "r", encoding="utf-8") as f:
                payload = json.load(f)
        else:
            try:
                payload = json.loads(p_str)
            except Exception:
                raise FileNotFoundError(f"Input payload file not found: {p_str}")
    if not isinstance(payload, dict):
        raise ValueError(f"Unsupported payload format: {type(payload)}")

    ticket_data = payload.get("ticket", {})
    ticket_id = str(ticket_data.get("ticket_id", payload.get("ticket_id", "UNKNOWN")))
    ticket_text = ticket_data.get("description", "")
    attachments = payload.get("filtered_attachments", payload.get("raw_attachments", []))
    from shared.determinant_validator import resolve_customer
    from shared.pipeline_config import normalize_customer
    att_text = " ".join(str(a.get("filename") or a.get("file_name") or "") for a in (attachments or []) if isinstance(a, dict))
    raw_env = payload.get("client_env") or ticket_data.get("customer")
    client_env = payload.get("client_env") or normalize_customer(resolve_customer(f"{ticket_text} {att_text}", explicit_customer=raw_env))

    intents = payload.get("intents", [])
    contract_intent = next((i for i in intents if i.get("intent") in ("EDIT_CONTRACT", "CONTRACT_EOC", "ADD_CONTRACT")), None)

    if not contract_intent:
        logger.info(f"[07_BENEFITS_CONTRACTS] No contract intent for Ticket #{ticket_id}, skipping.")
        output = dict(payload)
        output.setdefault("block_results", {})["benefits_contracts"] = {"status": "SKIPPED"}
        return output

    logger.info(f"[07_BENEFITS_CONTRACTS] Processing contract updates for Ticket #{ticket_id}...")

    # Consume pre-extracted contract schema from Block 03 if present; otherwise extract via 2-way LLM loop
    pre_extracted = payload.get("extracted_schema", {}).get("EDIT_CONTRACT") or payload.get("extracted_schema", {}).get("ADD_CONTRACT")
    if pre_extracted:
        logger.info(f"[07_BENEFITS_CONTRACTS] Consuming pre-extracted contract schema from Block 03 (0 LLM calls in Block 07).")
        clean_contract = pre_extracted
    else:
        logger.info(f"[07_BENEFITS_CONTRACTS] No pre-extracted contract schema; extracting via call_llm_agent for Ticket #{ticket_id}...")
        from shared.call_llm import call_llm_agent
        sub_targets = contract_intent.get("sub_targets", []) or []
        has_exc_sub = "CONTRACT_EXCEPTION" in sub_targets or any(i.get("intent") == "CONTRACT_EXCEPTION" for i in intents)
        att_summary = json.dumps(
            [{"filename": a.get("filename"), "workbook_meta": a.get("workbook_meta"), "structured_rows": (a.get("structured_rows") or [])[:50]} for a in (attachments or []) if isinstance(a, dict)],
            default=str,
        )
        sys_msg = (
            "You are a Healthcare Benefits Contract Extraction Agent. "
            "Extract contract updates (EDIT_CONTRACT / ADD_CONTRACT"
            + (" and CONTRACT_EXCEPTION sub-targets" if has_exc_sub else "")
            + ") from the ticket and attachments. Return ONLY valid JSON with keys: "
            "\"status\" (\"CONTRACT_COMPLETE\" or \"CONTRACT_NEEDS_CLARIFICATION\"), "
            "\"needs_clarification\" (bool), \"clarification_message\" (string or null), "
            "and \"changes\" (list of objects with Contract_ID, contract_target [\"EOC\"|\"DOC\"], Exception_Type, Effective_Date, Default_ID)."
        )
        usr_msg = f"Ticket #{ticket_id} (intent={contract_intent.get('intent')}, sub_targets={sub_targets}):\n{ticket_text}\n\nAttachments:\n{att_summary}"
        parsed, raw = call_llm_agent([{"role": "system", "content": sys_msg}, {"role": "user", "content": usr_msg}])
        if isinstance(parsed, dict):
            clean_contract = parsed
        elif isinstance(raw, str) and raw.strip():
            try:
                clean_contract = json.loads(raw)
            except Exception:
                clean_contract = {"status": "CONTRACT_NEEDS_CLARIFICATION", "needs_clarification": True, "clarification_message": "Failed to parse contract LLM output.", "changes": []}
        else:
            clean_contract = {"status": "CONTRACT_NEEDS_CLARIFICATION", "needs_clarification": True, "clarification_message": "No contract extraction returned by LLM.", "changes": []}

    # Live HealthAxis Contract Verification & Comparison
    contract_audit = None
    try:
        from shared.live_api_verifier import verify_contract_edit_against_db
        _es_for_verifier = dict(payload.get("extracted_schema") or {})
        _es_for_verifier["EDIT_CONTRACT"] = clean_contract
        contract_audit = verify_contract_edit_against_db(
            ticket_id=ticket_id,
            ticket_text=ticket_text,
            attachments=attachments,
            client_env=client_env,
            extracted_schema=_es_for_verifier
        )
        if contract_audit.get("customer") and contract_audit["customer"] != client_env:
            logger.info(f"[07_BENEFITS_CONTRACTS] Auto-resolved client_env {client_env} -> {contract_audit['customer']}")
            client_env = contract_audit["customer"]
        payload.setdefault("api_verification_audit", {})["EDIT_CONTRACT"] = contract_audit
        logger.info(f"[07_BENEFITS_CONTRACTS] Contract verification: zero_delta_halt={contract_audit.get('zero_delta_halt')}, db_verified={contract_audit.get('db_verified')}")
    except Exception as exc:
        logger.warning(f"[07_BENEFITS_CONTRACTS] Contract verification error: {exc}")

    # For large CSV/XLSX contract tables (>25 rows), deterministically collect non-deleted Contract Names
    _att_contracts = []
    _seen_contracts = set()
    for _att in (attachments or []):
        if not isinstance(_att, dict):
            continue
        _srows = _att.get("structured_rows") or []
        if len(_srows) <= 25:
            continue
        for _sr in _srows:
            if not isinstance(_sr, dict):
                continue
            if str(_sr.get("DELETE") or "").strip():
                continue
            _cn = _sr.get("Contract Name") or _sr.get("Contract_Name") or _sr.get("Contract_ID")
            if _cn:
                _cns = str(_cn).strip()
                if _cns and _cns not in _seen_contracts:
                    _seen_contracts.add(_cns)
                    _att_contracts.append(_cns)

    def _split_eoc_types(raw_etype: Any) -> List[str]:
        if isinstance(raw_etype, list):
            parts = []
            for item in raw_etype:
                parts.extend(_split_eoc_types(item))
            return parts or ["Inpatient"]
        txt = str(raw_etype or "Inpatient")
        import re as _re_eoc
        parts = [p.strip() for p in _re_eoc.split(r"\s*(?:&|,|\band\b|/)\s*", txt, flags=_re_eoc.IGNORECASE) if p.strip()]
        valid = [p for p in parts if any(k in p.lower() for k in ("inpatient", "outpatient", "hcfa", "ub", "cap", "eoc"))]
        return valid or ([txt.strip()] if txt.strip() else ["Inpatient"])

    # HealthAxis Live API Execution
    execution_client = HealthAxisExecutionClient(client_env)
    api_execution_results = []
    changes = clean_contract.get("changes", [])

    if _att_contracts and isinstance(changes, list):
        _sample_row = next((r for r in changes if isinstance(r, dict)), {})
        _eff_m = None
        import re as _re_dt
        _m_dt = _re_dt.search(r"\b(\d{1,2}/\d{1,2}/\d{4})\b", ticket_text or "")
        _default_eff = _sample_row.get("Effective_Date") or _sample_row.get("effective_date") or (_m_dt.group(1) if _m_dt else "")
        _default_et = _sample_row.get("Exception_Type") or _sample_row.get("form_type") or "Inpatient & Outpatient"
        if not any(k in str(_default_et).lower() for k in ("inpatient", "outpatient", "hcfa")):
            if "inpatient" in (ticket_text or "").lower() and "outpatient" in (ticket_text or "").lower():
                _default_et = "Inpatient & Outpatient"
        changes = [
            {
                "Contract_ID": _cn,
                "contract_target": "EOC",
                "Exception_Type": _default_et,
                "Effective_Date": _default_eff,
            }
            for _cn in _att_contracts
        ]
        clean_contract["changes"] = changes

    if contract_audit and (contract_audit.get("zero_delta_halt") or contract_audit.get("verdict") == "DB_VERIFICATION_ERROR" or contract_audit.get("db_verified") is False):
        status_msg = "ZERO_DELTA_SAFETY_HALT" if contract_audit.get("zero_delta_halt") else "DB_VERIFICATION_ERROR"
        logger.warning(f"[07_BENEFITS_CONTRACTS] {status_msg} triggered for Ticket #{ticket_id}. Halting mutating EOC writes.")
        api_execution_results.append({
            "target": "CONTRACT_EOC",
            "status": status_msg,
            "details": contract_audit.get("decision_message", "Attachment and DB data comparison halted mutation."),
            "api_audit": contract_audit
        })
    elif isinstance(changes, dict):
        c_ids = changes.get("Contract_ID", [])
        if isinstance(c_ids, str):
            c_ids = [c_ids]
        e_types = changes.get("Exception_Type", [])
        if isinstance(e_types, str):
            e_types = [e_types]
        eff_date = changes.get("Effective_Date", "")
        total_pairs = len(c_ids) * len(e_types)
        logger.info(f"[07_BENEFITS_CONTRACTS] Evaluating {len(c_ids)} unique contracts across {len(e_types)} exception types ({total_pairs} total pairs)...")

        for idx, cid in enumerate(c_ids, 1):
            for etype in e_types:
                try:
                    res = execution_client.execute_intelligent_contract_eoc_update(
                        contract_name=cid,
                        exception_type=etype,
                        effective_date=eff_date
                    )
                    api_execution_results.append({
                        "target": "CONTRACT_EOC",
                        "contract_name": cid,
                        "exception_type": etype,
                        "status": res.get("status"),
                        "details": res
                    })
                except Exception as e:
                    api_execution_results.append({
                        "target": "CONTRACT_EOC",
                        "contract_name": cid,
                        "exception_type": etype,
                        "status": "ERROR",
                        "error": str(e)
                    })

    elif isinstance(changes, list):
        for row in changes:
            target_type = row.get("contract_target", row.get("Type", "EOC"))
            cid = row.get("Contract_ID")
            if not cid:
                continue
            if target_type == "DOC":
                doc_payload = {
                    "contractId": cid,
                    "defaultId": row.get("default_id", row.get("Default_ID", 1)),
                }
                try:
                    res = execution_client.create_contract_default(doc_payload)
                    api_execution_results.append({
                        "target": "CONTRACT_DOC",
                        "contract_name": cid,
                        "status": "SUCCESS",
                        "response": res,
                    })
                except Exception as e:
                    api_execution_results.append({
                        "target": "CONTRACT_DOC",
                        "contract_name": cid,
                        "status": "ERROR",
                        "error": str(e),
                    })
            elif target_type == "EOC":
                etypes = _split_eoc_types(row.get("form_type", row.get("Exception_Type", "Inpatient")))
                eff_date = row.get("effective_date", row.get("Effective_Date", ""))
                for etype in etypes:
                    try:
                        res = execution_client.execute_intelligent_contract_eoc_update(
                            contract_name=cid,
                            exception_type=etype,
                            effective_date=eff_date
                        )
                        api_execution_results.append({
                            "target": "CONTRACT_EOC",
                            "contract_name": cid,
                            "exception_type": etype,
                            "status": res.get("status"),
                            "details": res
                        })
                    except Exception as e:
                        api_execution_results.append({
                            "target": "CONTRACT_EOC",
                            "contract_name": cid,
                            "exception_type": etype,
                            "status": "ERROR",
                            "error": str(e)
                        })

    blockers = [r["details"]["message"] for r in api_execution_results if r.get("status") == "BLOCKER" and "details" in r and "message" in r["details"]]
    db_err_halt = bool(contract_audit and (contract_audit.get("verdict") == "DB_VERIFICATION_ERROR" or contract_audit.get("db_verified") is False))
    is_zero_delta = bool(contract_audit and contract_audit.get("zero_delta_halt"))
    needs_clar = bool(is_zero_delta or db_err_halt or blockers or clean_contract.get("needs_clarification"))
    clar_msg = None
    if needs_clar:
        clar_msg = (
            (contract_audit or {}).get("decision_message")
            if (is_zero_delta or db_err_halt)
            else ("; ".join(blockers[:5]) if blockers else clean_contract.get("clarification_message"))
        )
        contract_status = "CONTRACT_NEEDS_CLARIFICATION"
        clean_contract["status"] = "CONTRACT_NEEDS_CLARIFICATION"
        clean_contract["needs_clarification"] = True
        clean_contract["clarification_message"] = clar_msg
    else:
        contract_status = clean_contract.get("status", "CONTRACT_COMPLETE")

    contract_result = {
        "status": contract_status,
        "needs_clarification": needs_clar,
        "zero_delta_halt": is_zero_delta,
        "clarification_message": clar_msg,
        "blockers": blockers,
        "extracted_changes": clean_contract,
        "api_execution_results": api_execution_results,
        "api_calls_count": len(api_execution_results)
    }

    output = dict(payload)
    output["client_env"] = client_env
    output.setdefault("block_results", {})["benefits_contracts"] = contract_result
    output.setdefault("api_execution_results", []).extend(api_execution_results)
    output.setdefault("extracted_schema", {})["EDIT_CONTRACT"] = clean_contract
    if needs_clar:
        output["overall_status"] = "NEEDS_CLARIFICATION"
        output["final_status"] = "NEEDS_CLARIFICATION"
        output["human_in_loop_required"] = True
        output["clarification_message"] = clar_msg

    return output



# -- Hand a document to the next block ---------------------------------------
# The queue IS the handoff. enqueue() needs a file path, so the doc is written to a
# throw-away temp file, enqueued, and deleted straight away (no output/ folder).

def _enqueue_doc(queue, name, doc):
    import tempfile
    with tempfile.TemporaryDirectory(prefix=f"{_LOG}_") as tmp:
        path = os.path.join(tmp, name)
        with open(path, "w", encoding="utf-8") as f:
            json.dump(doc, f, indent=2, default=str)
        queue.enqueue(path)
    return name


_SCRATCH = []


def _scratch_dir(tag):
    """Per-ticket scratch dir (unpacked attachments etc.), removed after the ticket."""
    import tempfile
    d = tempfile.mkdtemp(prefix=f"{_LOG}_{tag}_")
    _SCRATCH.append(d)
    return d


def _cleanup_scratch():
    while _SCRATCH:
        shutil.rmtree(_SCRATCH.pop(), ignore_errors=True)

# -- Emit the output file and hand it to the next block ----------------------

def _ticket_id_of(doc: dict) -> str:
    ticket = doc.get("ticket") or {}
    return str(doc.get("ticket_id") or ticket.get("ticket_id") or "unknown")


def _emit_output(out_doc: dict) -> str:
    """Write the output JSON, enqueue its path, drop the local copy when live."""
    ticket_id = _ticket_id_of(out_doc)
    unique_prefix = out_doc.get("uniquePrefix")
    out_name = (
        f"{unique_prefix}-{ticket_id}-{_OUT_SUFFIX}.json"
        if unique_prefix
        else f"{ticket_id}-{_OUT_SUFFIX}.json"
    )
    logger.info(f"{_LOG}: ENQUEUEING {out_name} -> Output")
    return _enqueue_doc(Output, out_name, out_doc)


def _emit_router_feedback(
    doc: dict,
    orch: dict,
    *,
    status: str,
    needs_review: bool = False,
    error: str | None = None,
    artifacts: dict | None = None,
    idempotent_skip: bool = False,
) -> str | None:
    """Enqueue a compact CHILD_COMPLETED event to Router_Feedback when wired."""
    if isinstance(Router_Feedback, _MissingPort):
        return None
    ticket_id = _ticket_id_of(doc)
    unique_prefix = doc.get("uniquePrefix")
    import re as _re
    child_id = _re.sub(r"[^A-Za-z0-9._-]+", "_", str(orch.get("child_execution_id", "child")))
    fb_name = (
        f"{unique_prefix}-{ticket_id}-{_OUT_SUFFIX}-{child_id}-feedback.json"
        if unique_prefix
        else f"{ticket_id}-{_OUT_SUFFIX}-{child_id}-feedback.json"
    )
    event = {
        "event_type": "CHILD_COMPLETED",
        "ticket_id": ticket_id,
        "uniquePrefix": unique_prefix,
        "client_env": doc.get("client_env"),
        "source_block": _LOG,
        "orchestration": orch,
        "status": status,
        "needs_review": bool(needs_review),
        "error": error,
        "artifacts": artifacts or {},
    }
    if idempotent_skip:
        event["idempotent_skip"] = True
    logger.info(f"{_LOG}: ENQUEUEING {fb_name} -> Router_Feedback (status={status})")
    return _enqueue_doc(Router_Feedback, fb_name, event)


# -- Block runtime -----------------------------------------------------------


def _batch_name(doc: dict):
    unique_prefix = doc.get("uniquePrefix")
    return f"{unique_prefix}-{_ticket_id_of(doc)}" if unique_prefix else None

def _state_for(out_doc: dict):
    ct_res = (out_doc.get("block_results") or {}).get("benefits_contracts") or {}
    msg = (
        out_doc.get("clarification_message")
        or ct_res.get("clarification_message")
        or out_doc.get("final_status")
        or out_doc.get("overall_status")
        or out_doc.get("release_gate")
        or "human_in_loop_required"
    )
    if (
        out_doc.get("human_in_loop_required")
        or out_doc.get("final_status") == "NEEDS_CLARIFICATION"
        or out_doc.get("overall_status") == "NEEDS_CLARIFICATION"
        or out_doc.get("release_gate") == "REVIEW_REQUIRED"
        or ct_res.get("needs_clarification")
    ):
        return f"NeedsReview-{_LOG}", "Review", str(msg)
    return f"InProgress IDP-{_NEXT_BLOCK}", "Success", _NEXT_BLOCK


# -- LLM loop: collect prompts, send to the LLM block, replay answers ---------

import copy
import re
from shared import call_llm
from shared.service_resilience import TransientServiceUnavailable, is_transient_error, wait_for_llm_health

_MAX_LLM_ROUNDS = int(os.environ.get("MAX_LLM_ROUNDS", "8"))
_MAX_LLM_ERROR_RETRIES = int(os.environ.get("MAX_LLM_ERROR_RETRIES", "3"))
_STALE_FLOW_KEYS = ("flow", "flow_state", "export_map", "state_exports", "mermaid_chart")
_STALE_VLLM_KEYS = (
    "response", "error", "requests", "prompts", "datas",
    "guardrails", "model_config", "output", "model", "system",
)
_GENERIC_GUARDRAILS = [
    "Return ONLY valid JSON matching the schema in the prompt; no prose, no markdown.",
    "Use only the data in the prompt; never invent identifiers, codes or values.",
]

call_llm.install_write_guards()


def _guardrails_for(system_prompt: str) -> list:
    rules = [l.strip() for l in (system_prompt or "").splitlines() if re.match(r"^\s*\d+\.\s", l)]
    return _GENERIC_GUARDRAILS + rules


def _build_llm_flow(pending: dict, round_no: int):
    """One flow step per pending prompt; the LLM block walks them in order."""
    names, flow, export_map, step_keys = [], {}, {}, {}
    for i, (key, req) in enumerate(pending.items(), 1):
        name = f"LLM_R{round_no}_{i:02d}"
        names.append(name)
        msgs = req["messages"]
        system_p = next((m.get("content", "") for m in msgs if m.get("role") == "system"), "")
        user_p = "\n\n".join(m.get("content", "") for m in msgs if m.get("role") != "system")
        flow[name] = {
            "flow": {"step_type": "extraction", "description": f"{_LOG} LLM request {i} of {len(pending)} (round {round_no})",
                     "condition": "", "human_in_loop": False, "transitions": []},
            "prompt": {"system": system_p, "user": user_p, "temperature": req.get("temperature", 0.0)},
            "guard_rail": _guardrails_for(system_p),
        }
        export_map[name] = [f"state_exports.{name}"]
        step_keys[name] = key
    for pos, name in enumerate(names):
        nxt = names[pos + 1] if pos + 1 < len(names) else "ProcessComplete"
        flow[name]["flow"]["transitions"] = [{"when": "Reply obtained", "next_state": nxt,
                                              "action": "Store the JSON reply under state_exports"}]
    flow["ProcessComplete"] = {"flow": {"step_type": "terminal", "description": "All prompts answered.",
                                        "condition": "", "human_in_loop": False, "transitions": []}}
    return flow, names[0], export_map, step_keys


def _merge_answers(doc: dict) -> dict:
    """Pull the LLM block's answers back into the cache; returns the loop state."""
    loop = doc.pop("llm_loop", None) or {"round": 0, "cache": {}, "step_keys": {}}
    step_keys = loop.get("step_keys") or {}
    responses = doc.get("response")
    if isinstance(responses, list) and isinstance(step_keys, list):
        for i, key in enumerate(step_keys):
            if i < len(responses) and isinstance(responses[i], dict):
                ans = responses[i].get("output")
                if ans not in (None, ""):
                    loop["cache"][key] = ans if isinstance(ans, str) else json.dumps(ans)
    else:
        exports = doc.get("state_exports") or {}
        for step, key in (step_keys.items() if isinstance(step_keys, dict) else ()):
            if step in exports and exports[step] not in (None, ""):
                ans = exports[step]
                loop["cache"][key] = ans if isinstance(ans, str) else json.dumps(ans)
    for k in _STALE_FLOW_KEYS + _STALE_VLLM_KEYS:
        doc.pop(k, None)
    loop["step_keys"] = {}
    if "orig_status" in loop:   # the request doc carried status=LLM_PENDING; put the real one back
        orig = loop.pop("orig_status")
        if orig is None:
            doc.pop("status", None)
        else:
            doc["status"] = orig
    return loop


def _pass(doc: dict, final: bool, cache: dict):
    """One run of the block's logic. Returns (output_or_None, stopped_at_write)."""
    call_llm.begin_pass(cache, final=final)
    try:
        return run_block(copy.deepcopy(doc)), False
    except call_llm.WriteBlocked:
        return None, True
    except Exception:
        if call_llm.pending():
            return None, False   # incomplete run (missing answers); its error is expected
        raise


def _send_to_llm(doc: dict, loop: dict, pending: dict, *, preserve_round: bool = False) -> str:
    import tempfile
    import zipfile

    round_no = loop["round"] if preserve_round else (loop["round"] + 1)
    loop.setdefault("orig_status", doc.get("status"))
    output_port = _opt("LLM_OUTPUT_PORT") or os.environ.get("LLM_OUTPUT_PORT") or _DEFAULT_LLM_OUTPUT_PORT
    model = _opt("LLM_MODEL") or os.environ.get("LLM_MODEL") or _DEFAULT_LLM_MODEL

    requests_list = []
    step_keys = []
    for key, req_item in pending.items():
        msgs = req_item.get("messages") or []
        system_p = next((m.get("content", "") for m in msgs if m.get("role") == "system"), "")
        user_p = "\n\n".join(m.get("content", "") for m in msgs if m.get("role") != "system")
        prompt_parts = [p.strip() for p in (system_p, user_p) if p and p.strip()]
        prompt_text = "\n\n".join(prompt_parts) or "Respond with valid JSON."
        requests_list.append({
            "prompts": prompt_text,
            "guardrails": _guardrails_for(system_p),
        })
        step_keys.append(key)

    req = dict(doc)
    req.update({
        "output": output_port,
        "model": model,
        "system": None,
        "prompts": requests_list[0]["prompts"] if requests_list else "Respond with valid JSON.",
        "requests": requests_list,
        "model_config": {
            "temperature": 0.0,
            "max_tokens": 8192,
            "chat_template_kwargs": {"enable_thinking": True},
            "response_format": {"type": "json_object"},
        },
        "status": "LLM_PENDING",
        "llm_loop": {
            "round": round_no,
            "error_retries": loop.get("error_retries", 0),
            "cache": loop["cache"],
            "step_keys": step_keys,
            "orig_status": loop.get("orig_status"),
        },
    })
    ticket_id = _ticket_id_of(req)
    prefix = req.get("uniquePrefix")
    raw_stem = f"{prefix}-{ticket_id}-{_OUT_SUFFIX}_llm_r{round_no}" if prefix else f"{ticket_id}-{_OUT_SUFFIX}_llm_r{round_no}"
    stem = re.sub(r"[^A-Za-z0-9._-]+", "_", raw_stem)
    json_name = f"{stem}.json"
    zip_name = f"{stem}.zip"
    wait_for_llm_health(log_fn=lambda m: block.logger.warn(message=f"{_LOG}: {m}"))
    logger.info(f"{_LOG}: round {round_no}: sending {len(pending)} prompt(s) to the LLM block -> LLMRequest ({zip_name})")
    with tempfile.TemporaryDirectory(prefix=f"{_LOG}_llm_") as tmp:
        zip_path = os.path.join(tmp, zip_name)
        with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            zf.writestr(json_name, json.dumps(req, indent=2, default=str))
        LLMRequest.enqueue(zip_path)
    return zip_name


def _run_one(item):
    try:
        _run_one_inner(item)
    finally:
        _cleanup_scratch()


def _read_queued_doc(item_path: str) -> dict:
    import zipfile

    if zipfile.is_zipfile(item_path):
        zip_stem = os.path.splitext(os.path.basename(item_path))[0]
        preferred = f"{zip_stem}.json"
        with zipfile.ZipFile(item_path, "r") as zf:
            names = [n for n in zf.namelist() if n.lower().endswith(".json") and not n.endswith("/")]
            if not names:
                raise ValueError(f"zip {item_path} contains no .json manifest")
            target = next((n for n in names if os.path.basename(n) == preferred), names[0])
            loaded = json.loads(zf.read(target).decode("utf-8"))
    else:
        with open(item_path, "r", encoding="utf-8") as f:
            loaded = json.load(f)
    doc = loaded[0] if isinstance(loaded, list) and loaded else loaded
    if not isinstance(doc, dict):
        raise ValueError(f"unsupported payload type {type(doc).__name__}")
    return doc


def _run_one_inner(item):
    """One queued ticket: run, collect prompts, send them to the LLM block, or finish."""
    if isinstance(item, dict):
        item_name = str(item.get("ticket_id") or (item.get("ticket") or {}).get("ticket_id") or "inline_dict")
        doc = item
    else:
        if isinstance(item, str):
            item_path = item
            item_name = os.path.basename(item)
        else:
            item_path = str(getattr(item, "name", item))
            item_name = str(getattr(item, "basename", None) or os.path.basename(item_path))
        try:
            doc = _read_queued_doc(item_path)
        except Exception as exc:
            block.logger.error(message=f"{_LOG}: failed to read {item_path}: {exc}\n{traceback.format_exc()}")
            return
    batch_name = _batch_name(doc)
    orch = doc.get("orchestration") if isinstance(doc.get("orchestration"), dict) and doc.get("orchestration") else None
    try:
        if doc.get("error"):
            err_msg = str(doc["error"])
            loop_peek = doc.get("llm_loop") if isinstance(doc.get("llm_loop"), dict) else {}
            err_retries = int(loop_peek.get("error_retries", 0))
            if err_retries < _MAX_LLM_ERROR_RETRIES:
                block.logger.warn(message=f"{_LOG}: LLM block returned error for {item_name} ({err_msg}); cooling off and retrying ({err_retries + 1}/{_MAX_LLM_ERROR_RETRIES})...")
                wait_for_llm_health(force=True, log_fn=lambda m: block.logger.warn(message=f"{_LOG}: {m}"))
                doc.pop("error", None)
                doc.pop("response", None)
                loop = _merge_answers(doc)
                loop["error_retries"] = err_retries + 1
                _pass(doc, False, loop["cache"])
                pending_retry = call_llm.pending()
                if pending_retry:
                    _send_to_llm(doc, loop, pending_retry, preserve_round=True)
                    block.logger.log(message=f"{_LOG}: {item_name} retrying with LLM block")
                    return
            raise TransientServiceUnavailable("LLM", err_msg)
        loop = _merge_answers(doc)
        out_doc, write_stop = _pass(doc, False, loop["cache"])
        pending = call_llm.pending()
        if pending:
            if loop["round"] >= _MAX_LLM_ROUNDS:
                raise RuntimeError(f"LLM loop did not converge after {_MAX_LLM_ROUNDS} rounds")
            _send_to_llm(doc, loop, pending)
            block.logger.log(message=f"{_LOG}: {item_name} waiting for the LLM block")
            return
        if write_stop:   # every answer is in; this run may now do the live writes
            out_doc, _ = _pass(doc, True, loop["cache"])
        if out_doc is None:
            raise RuntimeError("block produced no output")
        batch_name = _batch_name(out_doc) or batch_name
        out_name = _emit_output(out_doc)
    except Exception as exc:
        block.logger.error(message=f"{_LOG}: ticket {item_name} failed: {exc}\n{traceback.format_exc()}")
        if orch is not None:
            fb_status = "RETRY_TRANSIENT" if is_transient_error(exc) else "FAILED"
            _emit_router_feedback(
                doc,
                orch,
                status=fb_status,
                needs_review=False,
                error=str(exc)[:1000],
                artifacts={"transient_error": fb_status == "RETRY_TRANSIENT"},
            )
        return
    if orch is not None:
        state, status, message = _state_for(out_doc)
        is_needs_review = state.startswith("NeedsReview-")
        child_state = "NEEDS_REVIEW" if is_needs_review else "SUCCEEDED"
        artifacts = {"output_file": out_name}
        for k in ("final_status", "release_gate", "detected_plan_code", "plan_code"):
            if out_doc.get(k) is not None:
                artifacts[k] = out_doc.get(k)
        fb_doc = dict(out_doc)
        if not fb_doc.get("client_env") and doc.get("client_env"):
            fb_doc["client_env"] = doc.get("client_env")
        _emit_router_feedback(
            fb_doc,
            orch,
            status=child_state,
            needs_review=is_needs_review,
            error=message if is_needs_review else None,
            artifacts=artifacts,
        )
    block.logger.log(message=f"{_LOG}: finished {item_name}")


block.logger.log(message=f"{_LOG}: block started (IS_PROD={IS_PROD}, IS_UAT={IS_UAT})")
while (item := Input.dequeue()) is not None:
    _run_one(item)
block.logger.log(message=f"{_LOG}: block finished")
