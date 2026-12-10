# block_05_edit_plan - Edit Plan (includes Benefit Index)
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

_LOG = "block_05_edit_plan"
_NEXT_BLOCK = "Downstream"
_OUT_SUFFIX = "edit05"
_DEFAULT_LLM_OUTPUT_PORT = "Block_05_Input"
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



import glob
import os
import sys

lib_path = r"/mnt/r14-os/app-module/lib"
if os.path.exists(lib_path) and os.listdir(lib_path) and lib_path not in sys.path:
    sys.path.append(lib_path)


# Auto-configure Inventr IDE paths (app/ and lib/)
CURRENT_DIR = os.path.dirname(os.path.abspath(__file__))
PARENT_DIR = os.path.dirname(CURRENT_DIR)
LIB_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "lib")

for p in [LIB_DIR, CURRENT_DIR, PARENT_DIR]:
    if os.path.exists(p) and p not in sys.path:
        sys.path.insert(0, p)
BASE_DIR = PARENT_DIR



"""
Block 05: Edit Plan
Decoupled Inventr Block for executing plan-level changes:
Benefit Grids (in-place Excel modification on PAR/NONPAR sheets),
Benefit Limits, and Benefit Lists.
"""
import os
import sys

if CURRENT_DIR not in sys.path:
    sys.path.insert(0, CURRENT_DIR)

import copy
import json
import logging
import os
import re
import sys
from typing import Any, Dict, List, Optional

cur = os.path.abspath(__file__)
BASE_DIR = None
while cur != os.path.dirname(cur):
    if os.path.exists(os.path.join(cur, 'router')) and os.path.exists(os.path.join(cur, 'shared')):
        BASE_DIR = cur
        break
    cur = os.path.dirname(cur)
if not BASE_DIR:
    BASE_DIR = os.getcwd()
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)


from grid_modifier import update_grid_workbooks
from shared.cleaner import recursive_normalize_json
from shared.live_api_verifier import verify_plan_edit_against_db



def verify_attachment_vs_active_db(ticket_id: str, ticket_text: str, attachments: List[Dict], client_env: str) -> Dict[str, Any]:
    """
    Compares attachment cell values against the active HealthAxis database configuration.
    Delegates to the live API verifier to query active DB plan records and calculate delta.
    """
    return verify_plan_edit_against_db(ticket_id, ticket_text, attachments, client_env)


import datetime

def setup_inventr_logger(block_name: str, ticket_id: Any) -> str:
    """Logging goes through block.logger (see the shell); no per-ticket log files."""
    logger.info(f"[{block_name}] Started processing Ticket #{ticket_id}")
    return ""


def run_hierarchical_extraction(ticket_text, attachments, sub_target, intent_prompts=None, target_determinants=None, ticket_id=None):
    """Extract an EDIT_PLAN sub-target via call_llm_agent when pre-extracted schema is absent."""
    from shared.call_llm import call_llm_agent

    prompt_cfg = (intent_prompts or {}).get(sub_target, {}) if isinstance(intent_prompts, dict) else {}
    import re as _re_kw
    _kw_tokens = {
        w.lower() for w in _re_kw.findall(r"[A-Za-z0-9_]{3,}", f"{ticket_text} {' '.join(target_determinants or [])}")
        if w.lower() not in {"the", "for", "and", "with", "plan", "limit", "update", "increase", "benefit", "see", "attached", "workbook"}
    }
    _att_items = []
    if ticket_id:
        try:
            from shared.live_api_verifier import extract_grid_records_from_attachments
            _grid_recs = extract_grid_records_from_attachments(str(ticket_id), target_determinants=[t.upper() for t in _kw_tokens if len(t) >= 4] or None)
            if _grid_recs:
                _att_items.append({"grid_baseline_matches": _grid_recs[:25]})
        except Exception:
            pass
    # Note matched baseline grids in data/*_input/ if Plan_Code appears in ticket_text
    _app_root = os.path.dirname(os.path.abspath(__file__))
    _p_cands = _re_kw.findall(r"\b((?:KY|OK|PIN|PMO|HH|PP[A-Z]{2,4})\d{4,6}|[A-Z]{2,5}\d{5})\b", ticket_text or "")
    for _pc in _p_cands:
        for _dsub in ("sap_input", "ghp_input", "pphp_input", "qchp_input"):
            _dd = os.path.join(_app_root, "data", _dsub)
            if os.path.isdir(_dd):
                _matched_files = [fn for fn in os.listdir(_dd) if fn.lower().endswith(".xlsx") and _pc.lower() in fn.lower()]
                if _matched_files:
                    _att_items.append({"matched_baseline_grid_for_plan": _pc, "files": _matched_files})
                    break
    for a in (attachments or []):
        if not isinstance(a, dict):
            continue
        _sr = a.get("structured_rows") or []
        if len(_sr) > 50 and _kw_tokens:
            _matched = [r for r in _sr if any(tok in json.dumps(r, default=str).lower() for tok in _kw_tokens)]
            _rows_out = (_matched if _matched else _sr[:15])[:40]
        else:
            _rows_out = _sr[:30]
        _att_items.append({"filename": a.get("filename"), "workbook_meta": a.get("workbook_meta"), "structured_rows": _rows_out})
    att_summary = json.dumps(_att_items, default=str)
    sys_msg = prompt_cfg.get("system") or (
        f"You are a Healthcare Benefit Plan Edit Extraction Agent for sub-target {sub_target}. "
        "Return ONLY valid JSON with keys: \"status\" (\"COMPLETE\" or \"NEEDS_CLARIFICATION\"), "
        "\"needs_clarification\" (bool), \"clarification_message\" (string or null), "
        "\"changes\" (list or dict mapping plan_code -> network_sheet (PAR/NONPAR) -> determinant -> field updates), "
        "and \"rows\" (list of structured update objects with keys as applicable: "
        "\"Plan_Code\", \"Plan_Name\", \"PBP_Section\", \"Network\" ('PAR' or 'NONPAR' - emit TWO rows if PAR and NONPAR differ), "
        "\"Determinant\", \"Determinant_Name\", \"ShareType\" ('Copayment' or 'Coinsurance'), \"Amount\", "
        "\"AuthRequired\" ('Yes' or 'No'), \"Auth_Amount\", \"Is_Coinsurance_Stacking\" (bool), \"Is_Copay_Stacking\" (bool), "
        "\"Payactions\" ('Pend' or 'Deny' or null), \"Adjreason\" (e.g. 'B0100' or null), "
        "\"Effective_Date\" (YYYY-MM-DD or null), \"Terminated_Date\" (YYYY-MM-DD or null), "
        "\"Limit_Value\", \"Limit_Type\", \"Timeframe\", \"Year\" (4-digit int)). "
        "RULES: Leave any unstated field as null (NEVER output 'N/A'). "
        "Always copy the full exact Determinant/BDID string verbatim from the ticket (never truncate date suffixes). "
        "Ignore per-code pricing/ASP columns (e.g. Payment Limit, HCPCS Code Dosage) unless the ticket asks for a Benefit Limit. "
        "Only extract Plan_Code if an explicit Plan Code (e.g. KY26001, OK27001, PIN26001) appears in the ticket, clarification reply, or Benefit Grid workbook. "
        "NEVER invent placeholders or descriptive words like 'IRA_Codes', 'Benefit_Grid', 'GENERAL', or 'TBD' as Plan_Code. "
        "If no explicit Plan Code appears anywhere in the ticket or Benefit Grid workbook, set status='NEEDS_CLARIFICATION', needs_clarification=true, keep rows=[], and explain what Plan Code is missing in clarification_message — EXCEPT still put any parsed rule fields you can extract into 'changes'."
    )
    usr_msg = (
        f"Sub-target: {sub_target}\nTarget determinants: {target_determinants or []}\n"
        f"Ticket:\n{ticket_text}\n\nAttachments:\n{att_summary}"
    )
    parsed, raw = call_llm_agent([{"role": "system", "content": sys_msg}, {"role": "user", "content": usr_msg}])
    if isinstance(parsed, dict):
        return parsed
    if isinstance(raw, str) and raw.strip():
        try:
            res = json.loads(raw)
            if isinstance(res, dict):
                return res
        except Exception:
            pass
    return {"status": f"{sub_target}_NEEDS_CLARIFICATION", "needs_clarification": True, "changes": [], "rows": []}


def _run_block_single_plan(payload: Any, output_file: Optional[str] = None) -> Dict[str, Any]:
    """
    Executes Edit Plan block logic for ONE plan (see run_block for the multi-plan wrapper).
    Extracts plan modifications and modifies grid workbooks directly in-place.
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
    setup_inventr_logger("block_05_edit_plan", ticket_id)
    app_root = os.path.dirname(os.path.abspath(__file__))
    try:
        from shared.cleaner import hydrate_payload_attachments
        hydrate_payload_attachments(payload, app_root)
    except Exception as exc:
        logger.warning(f"[05_EDIT_PLAN] Attachment hydration notice: {exc}")
    ticket_text = ticket_data.get("description", "")
    attachments = payload.get("filtered_attachments", payload.get("raw_attachments", []))

    intents = payload.get("intents", [])
    edit_plan_intent = next((i for i in intents if i.get("intent") == "EDIT_PLAN"), None)

    if not edit_plan_intent:
        logger.info(f"[05_EDIT_PLAN] No EDIT_PLAN intent for Ticket #{ticket_id}, skipping.")
        updated_payload = dict(payload)
        updated_payload.setdefault("block_results", {})["edit_plan"] = {"status": "SKIPPED"}
        return updated_payload

    # Consume pre-extracted schema from Block 03 (The SOLE LLM Block)
    pre_extracted = payload.get("extracted_schema", {}).get("EDIT_PLAN")
    if pre_extracted:
        logger.info(f"[05_EDIT_PLAN] Consuming pre-extracted EDIT_PLAN schema from Block 03 (0 LLM calls in Block 05).")
        clean_sub_targets = pre_extracted
        needs_clarification = any(
            isinstance(v, dict) and v.get("status", "").endswith("NEEDS_CLARIFICATION")
            for v in clean_sub_targets.values()
        )
    else:
        logger.info(f"[05_EDIT_PLAN] Executing plan-level extraction fallback for Ticket #{ticket_id}...")
        sub_targets = edit_plan_intent.get("sub_targets", [])
        prompts_file = os.path.join(_SCRIPT_DIR, "prompts.json")
        intent_prompts = {}
        if os.path.exists(prompts_file):
            try:
                with open(prompts_file, "r", encoding="utf-8") as pf:
                    intent_prompts = json.load(pf)
            except Exception:
                pass

        extracted_sub_targets = {}
        needs_clarification = False
        _sub_clar_msgs = []

        for st in sub_targets:
            st_targets = edit_plan_intent.get("target_ids_per_sub_target", {}).get(st, []) or edit_plan_intent.get("target_ids", [])
            if isinstance(st_targets, str):
                st_targets = [st_targets]
            res = run_hierarchical_extraction(ticket_text, attachments, st, intent_prompts, target_determinants=st_targets, ticket_id=ticket_id)
            if res.get("status", "").endswith("NEEDS_CLARIFICATION") or res.get("needs_clarification"):
                needs_clarification = True
                if res.get("clarification_message"):
                    _sub_clar_msgs.append(str(res["clarification_message"]))
            extracted_sub_targets[st] = res

        clean_sub_targets = recursive_normalize_json(extracted_sub_targets)

    from shared import call_llm as _call_llm_ep
    if _call_llm_ep.pending():
        raise _call_llm_ep.WriteBlocked("block_05_llm_pending_before_db")

    # ── Database Delta Verification Engine ─────────────────────────────
    # Compare attachment data against active database configuration
    from shared.determinant_validator import resolve_customer
    from shared.pipeline_config import normalize_customer, get_default_effective_date
    att_text = " ".join(str(a.get("filename") or a.get("file_name") or "") for a in (attachments or []) if isinstance(a, dict))
    raw_env = payload.get("client_env") or ticket_data.get("customer")
    client_env = payload.get("client_env") or normalize_customer(resolve_customer(f"{ticket_text} {att_text}", explicit_customer=raw_env))
    from shared.live_api_verifier import verify_plan_edit_against_db
    db_check = verify_plan_edit_against_db(ticket_id=ticket_id, ticket_text=ticket_text, attachments=attachments, client_env=client_env, extracted_schema=payload.get('extracted_schema'))
    payload.setdefault("api_verification_audit", {})["EDIT_PLAN"] = db_check

    if db_check.get("verdict") == "SKIPPED_NOT_APPLICABLE":
        logger.info(f"[05_EDIT_PLAN] Plan edit not applicable for Ticket #{ticket_id}. Skipping.")
        updated_payload = dict(payload)
        updated_payload.setdefault("block_results", {})["edit_plan"] = {"status": "SKIPPED"}
        return updated_payload

    # Execute or stage HealthAxis SaveBenefitPlan REST Call (set ENABLE_PLAN_WRITE=0 to dry-run)
    ha_plan_res = None
    _plan_write_enabled = os.environ.get("ENABLE_PLAN_WRITE", "1").strip() == "1"
    _db_err = db_check.get("verdict") == "DB_VERIFICATION_ERROR" or db_check.get("db_verified") is False
    _plan_err_msg = None
    try:
        from shared.call_api import save_benefit_plan_rest
        from shared.pipeline_config import get_rest_base_url
        from shared.live_api_verifier import get_plan_codes_from_attachments, search_benefit_plans_by_year
        from src.api.benefit_index_api import load_id_plans_metadata

        id_meta = load_id_plans_metadata()
        admin_user_id = int(id_meta.get("admin_user_id", 3147) or 3147)
        avail_plans = get_plan_codes_from_attachments(ticket_id)
        target_p = (
            (avail_plans[0] if avail_plans else None)
            or payload.get("detected_plan_code")
            or payload.get("plan_code")
            or ticket_data.get("plan_code")
        )
        _bad_plan_tokens = {
            "ira_codes", "ira codes", "benefit_plan", "benefit_grid", "benefit_list",
            "benefit_index", "general_benefit", "general", "unknown", "none", "null",
            "tbd", "n/a", "pbp", "medicare", "pendb0100",
        }
        if not target_p:
            # Check extracted sub-target rows for an explicit non-numeric Plan_Code
            for _st_val in clean_sub_targets.values():
                if isinstance(_st_val, dict):
                    for _r in (_st_val.get("rows") or []):
                        if isinstance(_r, dict):
                            _cand = str(_r.get("Plan_Code") or _r.get("plan_code") or "").strip()
                            _clow = _cand.lower()
                            if (
                                _cand
                                and not _cand.isdigit()
                                and _cand != str(ticket_id)
                                and _clow not in _bad_plan_tokens
                                and not any(bad in _clow for bad in ("_codes", "ira_", "general_", "benefit_"))
                                and (
                                    any(ch.isdigit() for ch in _cand)
                                    or re.search(rf"\bplan\s*(?:code|id)?\s*[:=]?\s*{re.escape(_cand)}\b", ticket_text, re.I)
                                )
                            ):
                                target_p = _cand
                                break
                    if target_p:
                        break
        if not target_p:
            # Direct regex check on ticket_text (including Clarification Reply text) for explicit Plan Codes
            for _pm in re.finditer(r"\b((?:KY|OK|PIN|PMO|HH|PP[A-Z]{2,4})\d{4,6}|[A-Z]{2,5}\d{5})\b", ticket_text or ""):
                _cand = _pm.group(1).strip().upper()
                if _cand.lower() not in _bad_plan_tokens and not _cand.startswith("PEND"):
                    target_p = _cand
                    break
        if not target_p and isinstance(id_meta.get("plans"), dict):
            _t_low = (ticket_text or "").lower()
            for _pc, _pmeta in id_meta["plans"].items():
                if isinstance(_pmeta, dict) and _pmeta.get("plan_name") and _pmeta["plan_name"].lower() in _t_low:
                    target_p = _pc
                    break

        _yr_matches = re.findall(r"\b(20\d{2})\b", ticket_text or "")
        _lookup_yr = int(_yr_matches[0]) if _yr_matches else int(get_default_effective_date()[:4])

        if not target_p:
            _year_res = search_benefit_plans_by_year(_lookup_yr, customer=client_env)
            _yr_plans = _year_res.get("plans") or []
            _plan_err_msg = f"Ticket #{ticket_id} is missing an explicit Plan Code (required to update Benefit Grids / Benefit Index / Benefit Lists)."
            if _yr_plans:
                _sample_names = [f"{p.get('name')} (id={p.get('id')})" for p in _yr_plans[:10] if isinstance(p, dict)]
                _plan_err_msg += f" Found {len(_yr_plans)} active plan(s) for {_lookup_yr} in {client_env.upper()} (e.g. {', '.join(_sample_names)}); please specify the exact Plan Code."
            logger.error(f"[05_EDIT_PLAN] {_plan_err_msg}")
            ha_plan_res = {"status": "MISSING_PLAN_CODE", "error": _plan_err_msg, "year_lookup": _year_res}
        else:
            # Resolve Plan details using ID -Plan metadata + live HealthAxis benefitPlans query
            _known_plan = (id_meta.get("plans") or {}).get(target_p.upper(), {})
            target_p_name = _known_plan.get("plan_name") or payload.get("plan_name") or f"Benefit Plan {target_p}"
            default_eff = get_default_effective_date()
            yr = str(_known_plan.get("year") or _lookup_yr or default_eff[:4])
            _year_res = search_benefit_plans_by_year(int(yr), customer=client_env)
            _yr_plans = _year_res.get("plans") or []
            _matched_db_plan = next(
                (
                    p for p in _yr_plans
                    if isinstance(p, dict) and (
                        target_p.lower() in str(p.get("name") or "").lower()
                        or (target_p_name and target_p_name.lower() in str(p.get("name") or "").lower())
                        or (target_p_name and target_p_name.split("(")[0].strip().lower() in str(p.get("name") or "").lower())
                    )
                ),
                None,
            )

            _hp_id = int(id_meta.get("health_plan_id", 5) or 5)
            _acct_id = int(id_meta.get("account_id", 2) or 2)
            _lob_id = int(id_meta.get("lob_id", 5) or 5)
            _prod_id = int(id_meta.get("product_id", 1) or 1)
            _bpt_map = id_meta.get("benefit_plan_types") or {}
            _type_id = _bpt_map.get("DSNP", 1000112) if "DSNP" in target_p_name.upper() else _bpt_map.get("MULTI-TIER", 460)
            _net_map = id_meta.get("networks") or {}
            _par_net_id = (_net_map.get("SAP PAR") or _net_map.get("SAPPAR") or {}).get("id", 77)
            _nonpar_net_id = (_net_map.get("SAP NONPAR") or _net_map.get("SAPNONPAR") or {}).get("id", 78)

            plan_payload = {
                "BenefitPlanID": (_matched_db_plan or {}).get("id") or 0,
                "AccountID": _acct_id,
                "HealthPlanID": _hp_id,
                "LineOfBusinessID": _lob_id,
                "ProductID": _prod_id,
                "BenefitPlanTypeID": _type_id,
                "EffectiveDate": f"{yr}-01-01T00:00:00",
                "TerminatedDate": f"{yr}-12-31T00:00:00",
                "BenefitPlanName": target_p_name,
                "BenefitPlanIDValue": target_p,
                "Description": f"{target_p_name} ({target_p})",
                "RowState": "A",
                "AddBy": admin_user_id,
                "BenefitPlanNetworks": [
                    {"NetworkID": _par_net_id, "RowState": "A"},
                    {"NetworkID": _nonpar_net_id, "RowState": "A"},
                ],
            }

            if _matched_db_plan:
                ha_plan_res = {
                    "status": "EXISTING_PLAN_VERIFIED",
                    "client_env": client_env,
                    "plan_code": target_p,
                    "plan_name": _matched_db_plan.get("name") or target_p_name,
                    "benefit_plan_id": _matched_db_plan.get("id"),
                    "is_benefit_index_items_exists": True,
                    "plan_payload": plan_payload,
                }
                logger.info(f"[05_EDIT_PLAN] Verified existing plan {target_p} in {client_env.upper()} DB (BenefitPlanID={ha_plan_res['benefit_plan_id']}, name={ha_plan_res['plan_name']!r}).")
            else:
                svc_auth = (
                    os.environ.get(f"{client_env.upper()}_SVC_AUTH")
                    or os.environ.get("HEALTHAXIS_SVC_AUTH")
                    or (os.environ.get("SAP_SVC_AUTH") if client_env == "sap" else None)
                )
                if _plan_write_enabled and not _db_err and svc_auth:
                    raw_plan_res = save_benefit_plan_rest(
                        payload=plan_payload,
                        auth_header=svc_auth,
                        base_url=get_rest_base_url(client_env),
                    )
                    ha_plan_res = dict(raw_plan_res) if isinstance(raw_plan_res, dict) else {"raw": raw_plan_res}
                    ha_plan_res.setdefault("plan_code", target_p)
                    ha_plan_res.setdefault("plan_name", target_p_name)
                    if "is_benefit_index_items_exists" not in ha_plan_res and "IsBenefitIndexItemsExists" in ha_plan_res:
                        ha_plan_res["is_benefit_index_items_exists"] = ha_plan_res["IsBenefitIndexItemsExists"]
                    if "benefit_plan_id" not in ha_plan_res and "BenefitPlanID" in ha_plan_res:
                        ha_plan_res["benefit_plan_id"] = ha_plan_res["BenefitPlanID"]
                    logger.info(f"[05_EDIT_PLAN] Live HealthAxis SaveBenefitPlan ({client_env}): {ha_plan_res.get('status')} -> BenefitPlanID: {ha_plan_res.get('benefit_plan_id')}")
                else:
                    _skip_reason = "SKIPPED_DB_ERROR" if _db_err else ("STAGED_NO_SVC_AUTH" if _plan_write_enabled and not svc_auth else "PAYLOAD_PREPARED")
                    ha_plan_res = {"status": _skip_reason, "client_env": client_env, "plan_code": target_p, "plan_name": target_p_name, "plan_payload": plan_payload, "is_benefit_index_items_exists": True}
                    logger.info(f"[05_EDIT_PLAN] SaveBenefitPlan {_skip_reason} for {client_env}.")
    except Exception as exc:
        _plan_err_msg = f"SaveBenefitPlan failed for {client_env}: {exc}"
        logger.warning(f"[05_EDIT_PLAN] Live HealthAxis plan commit notice: {exc}")
        ha_plan_res = {"status": "ERROR", "error": str(exc)}

    zero_delta_halt = False
    clarification_message = None

    # Check if DB verification failed with an error, or if Plan Code / SaveBenefitPlan failed
    if db_check.get("verdict") == "DB_VERIFICATION_ERROR" or db_check.get("db_verified") is False:
        needs_clarification = True
        zero_delta_halt = False
        clarification_message = db_check.get("decision_message") or db_check.get("error") or "Live HealthAxis DB verification failed."
        logger.error(f"[05_EDIT_PLAN] DB Verification Error: {clarification_message}")
    elif _plan_err_msg and not avail_plans:
        needs_clarification = True
        zero_delta_halt = False
        clarification_message = _plan_err_msg
    elif isinstance(ha_plan_res, dict) and ha_plan_res.get("error") and ha_plan_res.get("status") == "MISSING_PLAN_CODE":
        needs_clarification = True
        zero_delta_halt = False
        clarification_message = str(ha_plan_res["error"])
    elif db_check.get("zero_delta_halt"):
        _plan_check_ok = isinstance(ha_plan_res, dict) and ha_plan_res.get("status") not in (None, "SKIPPED_DB_ERROR", "ERROR", "FAILED", "MISSING_PLAN_CODE") and "is_benefit_index_items_exists" in ha_plan_res
        index_already_exists = ha_plan_res.get("is_benefit_index_items_exists", True) if _plan_check_ok else True
        if index_already_exists:
            zero_delta_halt = True
            needs_clarification = True
            clarification_message = db_check.get("decision_message") or db_check.get("clarification_message")
            logger.warning(f"[05_EDIT_PLAN] Zero-Delta Safety Halt: attachment values match active DB configuration. Mutating writes aborted.")
        else:
            needs_clarification = False
            zero_delta_halt = False
            logger.info(f"[05_EDIT_PLAN] Index items missing in HealthAxis DB (IsBenefitIndexItemsExists=False). Staging plan configuration.")
    else:
        zero_delta_halt = False
        if not needs_clarification:
            for _st_key, _st_val in clean_sub_targets.items():
                if isinstance(_st_val, dict) and (_st_val.get("needs_clarification") or str(_st_val.get("status", "")).endswith("NEEDS_CLARIFICATION")):
                    needs_clarification = True
                    clarification_message = _st_val.get("clarification_message") or clarification_message or f"Missing details for {_st_key}."
                    break
        # If target_p was resolved (e.g. from Clarification Reply), clear stale missing-plan/grid flags
        if target_p and not _db_err and not _plan_err_msg:
            _plan_grid_missing_toks = (
                "missing", "plan code", "plan_code", "benefit grid", "benefit_grid",
                "workbook", "not provided", "not attached", "not specified", "absent", "please specify",
            )
            if needs_clarification:
                _msg_low = str(clarification_message or "").lower()
                if not _msg_low or any(tok in _msg_low for tok in _plan_grid_missing_toks):
                    needs_clarification = False
                    clarification_message = None
            for _stk, _stv in clean_sub_targets.items():
                if isinstance(_stv, dict) and (_stv.get("needs_clarification") or str(_stv.get("status", "")).endswith("NEEDS_CLARIFICATION")):
                    _sm_low = str(_stv.get("clarification_message") or "").lower()
                    if not _sm_low or any(tok in _sm_low for tok in _plan_grid_missing_toks):
                        _stv["status"] = "COMPLETE"
                        _stv["needs_clarification"] = False
                        _stv["clarification_message"] = None

    # ── Shared Helper: Normalize Dates, N/A->None, & Parse Ticket Rule Defaults ──
    def _clean_na(val):
        if val is None:
            return None
        if isinstance(val, str) and val.strip().lower() in ("", "n/a", "na", "null", "none", "nan"):
            return None
        return val

    def _norm_date(val, fallback: Optional[str] = None) -> Optional[str]:
        v = _clean_na(val)
        if v is None:
            return fallback
        s = str(v).strip()
        m_slash = re.match(r"^(\d{1,2})/(\d{1,2})/(\d{4})$", s)
        if m_slash:
            return f"{int(m_slash.group(3)):04d}-{int(m_slash.group(1)):02d}-{int(m_slash.group(2)):02d}"
        m_iso = re.match(r"^(\d{4}-\d{2}-\d{2})", s)
        return m_iso.group(1) if m_iso else fallback

    def _infer_ticket_rule_defaults() -> Dict[str, Any]:
        t = ticket_text or ""
        t_low = t.lower()
        defaults: Dict[str, Any] = {}
        # Determinant BDID
        _bdid = None
        for _ev in (payload.get("extracted_schema") or {}).values():
            if isinstance(_ev, dict):
                _ch = _ev.get("changes") or _ev.get("fields") or {}
                if isinstance(_ch, dict):
                    _dv = _ch.get("Determinant") or _ch.get("Base_Determinant_Name") or _ch.get("determinant_id")
                    _bdid = _dv[0] if isinstance(_dv, list) and _dv else _dv
                    if _bdid:
                        break
        if not _bdid:
            _bm = re.search(r"\b([A-Z][A-Z0-9_]{6,}(?:_\d{6,8})+|[A-Z][A-Z0-9_]{8,})\b", t)
            if _bm:
                _bdid = _bm.group(1)
        if _bdid:
            defaults["Determinant"] = str(_bdid).strip().upper()
        # PBP Section
        _sec_m = re.search(r"\bPBP\s+Section\s+([0-9]+[A-Za-z0-9]*)\b", t, re.I)
        if _sec_m:
            defaults["PBP_Section"] = _sec_m.group(1)
        # Effective Date
        _eff_m = re.search(r"\beffective\s+(\d{1,2}/\d{1,2}/\d{4}|\d{4}-\d{2}-\d{2})", t, re.I)
        if _eff_m:
            defaults["Effective_Date"] = _norm_date(_eff_m.group(1))
        # Share Type & Amount
        _coins_m = re.search(r"(\d+(?:\.\d+)?)\s*%\s*co-?insurance", t_low)
        _copay_m = re.search(r"\$\s*(\d+(?:\.\d+)?)\s*co-?pay", t_low)
        if _coins_m:
            defaults["ShareType"] = "Coinsurance"
            defaults["Amount"] = _coins_m.group(1)
        elif _copay_m:
            defaults["ShareType"] = "Copayment"
            defaults["Amount"] = _copay_m.group(1)
        # Stacking
        defaults["Is_Coinsurance_Stacking"] = bool(re.search(r"co-?insurance\s+stacking", t_low))
        defaults["Is_Copay_Stacking"] = bool(re.search(r"co-?pay\s+stacking", t_low))
        # PayAction + AdjReason (e.g. PendB0100 or Pend B0100)
        _pa_m = re.search(r"\b(Pend|Deny|Pay)\s*([A-Z]\d{3,5})\b", t, re.I)
        if _pa_m:
            defaults["Payactions"] = _pa_m.group(1).title()
            defaults["Adjreason"] = _pa_m.group(2).upper()
        # Network Auth split (e.g. "no auth par/auth nonpar")
        _par_no_auth = bool(re.search(r"no\s+auth(?:orization)?\s+par\b", t_low))
        _par_auth = bool(re.search(r"(?<!no\s)\bauth(?:orization)?\s+par\b", t_low))
        _nonpar_no_auth = bool(re.search(r"no\s+auth(?:orization)?\s+non-?par\b", t_low))
        _nonpar_auth = bool(re.search(r"(?<!no\s)\bauth(?:orization)?\s+non-?par\b", t_low))
        defaults["par_auth"] = "No" if _par_no_auth else ("Yes" if _par_auth else None)
        defaults["nonpar_auth"] = "No" if _nonpar_no_auth else ("Yes" if _nonpar_auth else None)
        return defaults

    _ticket_defaults = _infer_ticket_rule_defaults()

    def _canonical_det(raw_det: Any) -> Optional[str]:
        """Resolve placeholder or truncated LLM determinant names back to canonical ticket BDID."""
        cand = _clean_na(raw_det)
        canon = _ticket_defaults.get("Determinant")
        if not cand:
            return canon
        cu = str(cand).strip().upper()
        if cu in ("GENERAL_BENEFIT", "UNKNOWN", "TBD", "BENEFIT_GRID", "IRA_CODES"):
            return canon
        if canon and cu != canon and (canon.startswith(cu) or cu in canon) and len(cu) >= 6:
            return canon
        return cu

    # ═══════════════════════════════════════════════════════════════════════════
    # HIERARCHY STEP 1: PLAN & BENEFIT GRID (Update or Insert Section Rows First)
    # ═══════════════════════════════════════════════════════════════════════════
    grid_execution_records = []
    bg_data = clean_sub_targets.get("BENEFIT_GRID") or clean_sub_targets.get("BENEFIT_LIMIT") or clean_sub_targets.get("BENEFIT_LIST") or {}
    bg_changes = bg_data.get("changes", {}) if isinstance(bg_data, dict) else {}

    def _to_grid_changes_dict(raw_ch: Any, raw_rows: Any, delta_obj: Any, fallback_plan: Optional[str]) -> Dict[str, Any]:
        out: Dict[str, Any] = {}
        items = []
        if isinstance(raw_ch, dict) and any(
            isinstance(v, dict) and any(isinstance(sv, dict) for sv in v.values())
            for v in raw_ch.values()
        ):
            # Unpack nested {plan_or_file: {sheet: {det: fields}}} through uniform normalizer
            for _pk, _pv in raw_ch.items():
                if not isinstance(_pv, dict):
                    continue
                for _sk, _sv in _pv.items():
                    if not isinstance(_sv, dict):
                        continue
                    for _dk, _fv in _sv.items():
                        if isinstance(_fv, dict):
                            _row = dict(_fv)
                            _row.setdefault("Plan_Code", fallback_plan or _pk)
                            _row.setdefault("Network", _sk)
                            _row.setdefault("Determinant", _dk)
                            items.append(_row)
        elif isinstance(raw_ch, list):
            items.extend(x for x in raw_ch if isinstance(x, dict))
        elif isinstance(raw_ch, dict) and raw_ch:
            items.append(raw_ch)
        if isinstance(raw_rows, list):
            items.extend(x for x in raw_rows if isinstance(x, dict))
        if isinstance(delta_obj, dict) and delta_obj and (delta_obj.get("Determinant") or delta_obj.get("determinant")):
            items.append(delta_obj)
        if not items and fallback_plan and _ticket_defaults.get("Determinant") and _ticket_defaults.get("PBP_Section"):
            items.append({
                "Plan_Code": fallback_plan,
                "Determinant": _ticket_defaults["Determinant"],
                "PBP_Section": _ticket_defaults["PBP_Section"],
                "ShareType": _ticket_defaults.get("ShareType"),
                "Amount": _ticket_defaults.get("Amount"),
                "Effective_Date": _ticket_defaults.get("Effective_Date"),
                "Is_Coinsurance_Stacking": _ticket_defaults.get("Is_Coinsurance_Stacking"),
                "Is_Copay_Stacking": _ticket_defaults.get("Is_Copay_Stacking"),
                "Payactions": _ticket_defaults.get("Payactions"),
                "Adjreason": _ticket_defaults.get("Adjreason"),
            })
        for it in items:
            det = _canonical_det(it.get("Determinant") or it.get("determinant") or it.get("target_determinant"))
            p_code = _clean_na(it.get("Plan_Code") or it.get("plan_code") or it.get("plan")) or fallback_plan
            if not det or not p_code:
                continue
            f_map: Dict[str, Any] = {}
            lv = _clean_na(it.get("Limit_Value") or it.get("limit_value") or it.get("primarylimitvalue") or it.get("limit_visits"))
            lt = _clean_na(it.get("Limit_Type") or it.get("limit_type") or it.get("primarylimittype"))
            if lv is not None and str(lt or "").strip().upper() != "ASP":
                f_map["primarylimitvalue"] = lv
            if lt is not None and str(lt).strip().upper() != "ASP":
                f_map["primarylimittype"] = lt
            tf = _clean_na(it.get("Timeframe") or it.get("timeframe") or it.get("primarylimitvaluepertype"))
            if tf is not None:
                f_map["primarylimitvaluepertype"] = tf
            pbp_sec = _clean_na(it.get("PBP_Section") or it.get("pbp_section") or _ticket_defaults.get("PBP_Section"))
            if pbp_sec is not None:
                f_map["pbp_section"] = pbp_sec
                f_map["__insert_if_missing"] = True
            # Prefer explicit ShareType from ticket_text (e.g. '20% coinsurance') over generic LLM 'Copayment'
            st = _ticket_defaults.get("ShareType") or _clean_na(it.get("ShareType") or it.get("share_type"))
            if st is not None:
                f_map["share_type"] = "Co-insurance" if str(st).lower() in ("coinsurance", "co-insurance") else st
            amt = _clean_na(it.get("Amount") if it.get("Amount") not in (None, "") else it.get("amount") or it.get("copay") or it.get("Coinsurance_Percentage") or _ticket_defaults.get("Amount"))
            if amt is not None:
                f_map["amount"] = str(amt).replace("$", "").replace("%", "").strip()
            eff = _norm_date(it.get("Effective_Date") or it.get("effective_date") or _ticket_defaults.get("Effective_Date"))
            if eff is not None:
                f_map["effective_date"] = eff
            term = _norm_date(it.get("Terminated_Date") or it.get("terminated_date"))
            if term is not None:
                f_map["terminated_date"] = term
            if it.get("Is_Coinsurance_Stacking") or _ticket_defaults.get("Is_Coinsurance_Stacking"):
                f_map["coinsurance_stacking"] = "Yes"
            if it.get("Is_Copay_Stacking") or _ticket_defaults.get("Is_Copay_Stacking"):
                f_map["copay_stacking"] = "Yes"
            pa = _clean_na(it.get("Payactions") or it.get("Pay_Actions") or it.get("pay_actions") or _ticket_defaults.get("Payactions"))
            if pa is not None:
                f_map["pay_actions"] = pa
            adj = _clean_na(it.get("Adjreason") or it.get("Adjustment_Reason") or it.get("adj_reason") or _ticket_defaults.get("Adjreason"))
            if adj is not None:
                f_map["adj_reason"] = adj

            row_auth = _clean_na(it.get("AuthRequired") or it.get("authrequired") or it.get("auth"))
            par_lv = _clean_na(it.get("par_limit_visits") or it.get("par_limit_value"))
            nonpar_lv = _clean_na(it.get("nonpar_limit_visits") or it.get("nonpar_limit_value"))
            net = it.get("Network") or it.get("network")
            p_bucket = out.setdefault(str(p_code).strip(), {})

            if par_lv is not None or nonpar_lv is not None:
                if par_lv is not None:
                    pf = dict(f_map)
                    pf["primarylimitvalue"] = par_lv
                    pf.setdefault("primarylimittype", "Visits")
                    p_bucket.setdefault("PAR", {})[str(det).strip().upper()] = pf
                if nonpar_lv is not None:
                    nf = dict(f_map)
                    nf["primarylimitvalue"] = nonpar_lv
                    nf.setdefault("primarylimittype", "Visits")
                    p_bucket.setdefault("NONPAR", {})[str(det).strip().upper()] = nf
                continue

            sheets = [str(net).strip().upper()] if net and str(net).strip().upper() in ("PAR", "NONPAR", "PASE", "NONPASE") else ["PAR", "NONPAR"]
            for sh in sheets:
                sf = dict(f_map)
                if sh == "PAR" and (_ticket_defaults.get("par_auth") or row_auth):
                    sf["authrequired"] = row_auth if net else (_ticket_defaults.get("par_auth") or row_auth)
                elif sh == "NONPAR" and (_ticket_defaults.get("nonpar_auth") or row_auth):
                    sf["authrequired"] = row_auth if net else (_ticket_defaults.get("nonpar_auth") or row_auth)
                elif row_auth is not None:
                    sf["authrequired"] = row_auth
                if sf:
                    p_bucket.setdefault(sh, {})[str(det).strip().upper()] = sf
        return out

    _delta_payload = (db_check.get("comparison") or {}).get("net_delta_to_apply")
    bg_changes_dict = _to_grid_changes_dict(
        bg_changes,
        bg_data.get("rows") if isinstance(bg_data, dict) else None,
        _delta_payload,
        target_p,
    )
    if not bg_changes_dict and db_check.get("target_value"):
        target_entity = db_check.get("target_entity") or "BENEFIT_GRID"
        bg_changes_dict = _to_grid_changes_dict(
            {"determinant": target_entity, "limit_value": db_check.get("target_value"), "limit_type": db_check.get("target_limit_type", "Visits")},
            None, None, target_p,
        )

    def _dir_has_benefit_grid(folder: str) -> bool:
        if not folder or not os.path.isdir(folder):
            return False
        import openpyxl as _ox
        for _fn in os.listdir(folder):
            if not _fn.lower().endswith(".xlsx"):
                continue
            try:
                _wb = _ox.load_workbook(os.path.join(folder, _fn), read_only=True, data_only=True)
                for _sn in _wb.sheetnames:
                    if any(v in _sn.upper() for v in ("PAR", "NONPAR", "PASE", "NONPASE")):
                        return True
            except Exception:
                continue
        return False

    if not zero_delta_halt and not needs_clarification and bg_changes_dict:
        app_root = os.path.dirname(os.path.abspath(__file__))
        att_dir = os.path.join(app_root, "attachments", str(ticket_id))
        if not os.path.exists(att_dir) or not os.listdir(att_dir):
            att_dir = os.path.join(BASE_DIR, "data", "zendesk", "attachments", str(ticket_id))
        if not os.path.exists(att_dir) or not os.listdir(att_dir):
            att_dir = os.path.join(BASE_DIR, "Attachments", str(ticket_id))
        if not os.path.exists(att_dir) or not os.listdir(att_dir):
            att_dir = os.path.join(app_root, "attachments")

        _staged_baseline_mode = False
        if not _dir_has_benefit_grid(att_dir) and target_p:
            # Ticket (e.g. clarification reply) attached no 65-col grid: stage matching baseline grid copy
            _cand_dirs = [
                os.path.join(app_root, "data", f"{client_env}_input"),
                os.path.join(app_root, "data", "sap_input"),
            ]
            _stage_in = _scratch_dir("grid_in")
            for _cd in _cand_dirs:
                if not os.path.isdir(_cd):
                    continue
                for _fn in os.listdir(_cd):
                    if _fn.lower().endswith(".xlsx") and target_p.lower() in _fn.lower():
                        shutil.copy2(os.path.join(_cd, _fn), os.path.join(_stage_in, _fn))
                        _staged_baseline_mode = True
                if _staged_baseline_mode:
                    att_dir = _stage_in
                    break

        updated_grids_dir = os.path.join(app_root, "updated_grids", str(ticket_id))
        logger.info(f"[05_EDIT_PLAN] [Step 1: Plan/Grid] Applying Benefit Grid modifications in {att_dir} (baseline_staged={_staged_baseline_mode})...")
        grid_execution_records = update_grid_workbooks(
            attachments_dir=att_dir,
            changes=bg_changes_dict,
            output_dir=updated_grids_dir,
            update_in_place=True,
        )
        logger.info(f"[05_EDIT_PLAN] [Step 1: Plan/Grid] Applied {len(grid_execution_records)} Benefit Grid cell change(s).")

        # Re-encode updated Excel workbooks to data_base64 so downstream blocks receive modified files
        _seen_u_paths = set()
        for r_rec in grid_execution_records:
            if _staged_baseline_mode:
                r_rec["source"] = "baseline_plan_grid_staged"
            u_path = r_rec.get("updated_file") or r_rec.get("file_path")
            if u_path and os.path.exists(u_path) and u_path not in _seen_u_paths:
                _seen_u_paths.add(u_path)
                try:
                    import base64
                    with open(u_path, "rb") as mf:
                        m_b64 = base64.b64encode(mf.read()).decode("utf-8")
                    _fname = os.path.basename(u_path)
                    _matched_att = False
                    for att in (payload.get("raw_attachments", []) + payload.get("ticket", {}).get("attachments", [])):
                        if isinstance(att, dict) and att.get("filename") == _fname:
                            att["data_base64"] = m_b64
                            att["size_bytes"] = os.path.getsize(u_path)
                            att["updated_file"] = u_path
                            _matched_att = True
                    if not _matched_att:
                        payload.setdefault("raw_attachments", []).append({
                            "filename": _fname,
                            "file_path": u_path,
                            "data_base64": m_b64,
                            "size_bytes": os.path.getsize(u_path),
                            "content_type": "xlsx",
                            "source": "edited_benefit_grid",
                        })
                except Exception:
                    pass

    # ═══════════════════════════════════════════════════════════════════════════
    # HIERARCHY STEP 2: BENEFIT INDEX (editBenefitIndex via EditBenefitIndexInput)
    # ═══════════════════════════════════════════════════════════════════════════
    index_data = (
        clean_sub_targets.get("BENEFIT_INDEX_ITEM")
        or payload.get("extracted_schema", {}).get("EDIT_PLAN", {}).get("sub_targets", {}).get("BENEFIT_INDEX_ITEM")
        or payload.get("extracted_schema", {}).get("EDIT_PLAN", {}).get("BENEFIT_INDEX_ITEM")
    )

    api_response = None
    _index_rows = list((index_data or {}).get("rows") or []) if isinstance(index_data, dict) else []
    if not _index_rows and not zero_delta_halt and not needs_clarification and target_p and _ticket_defaults.get("Determinant") and (index_data is not None or re.search(r"benefit\s+index", ticket_text or "", re.I)):
        # Synthesize PAR + NONPAR rows cleanly from extracted ticket directives
        for _net_lbl, _auth_key in (("PAR", "par_auth"), ("NONPAR", "nonpar_auth")):
            _index_rows.append({
                "Plan_Code": target_p,
                "Plan_Name": (ha_plan_res or {}).get("plan_name") or target_p,
                "Network": _net_lbl,
                "Determinant": _ticket_defaults["Determinant"],
                "ShareType": _ticket_defaults.get("ShareType") or "Coinsurance",
                "Amount": _ticket_defaults.get("Amount") or "0",
                "AuthRequired": _ticket_defaults.get(_auth_key),
                "Is_Coinsurance_Stacking": _ticket_defaults.get("Is_Coinsurance_Stacking", False),
                "Is_Copay_Stacking": _ticket_defaults.get("Is_Copay_Stacking", False),
                "Payactions": _ticket_defaults.get("Payactions"),
                "Adjreason": _ticket_defaults.get("Adjreason"),
                "Effective_Date": _ticket_defaults.get("Effective_Date"),
            })

    if _index_rows and not zero_delta_halt and not needs_clarification:
        logger.info(f"[05_EDIT_PLAN] [Step 2: Benefit Index] Preparing EditBenefitIndex payload for Ticket #{ticket_id}")
        from shared.call_api import HATokenManager, edit_benefit_index_graphql
        from src.api.benefit_index_api import load_id_plans_metadata

        _id_meta_idx = load_id_plans_metadata()
        plan_code = (
            _clean_na(_index_rows[0].get("Plan_Code"))
            or target_p
            or payload.get("plan_code")
            or (ha_plan_res or {}).get("plan_code")
        )
        eff_date = _norm_date(
            _index_rows[0].get("Effective_Date") or _ticket_defaults.get("Effective_Date"),
            fallback="2026-07-01",
        )

        # If rows came with generic/single entry but ticket explicitly states PAR vs NONPAR auth split, ensure both PAR & NONPAR items
        if len(_index_rows) == 1 and not _clean_na(_index_rows[0].get("Network")) and (_ticket_defaults.get("par_auth") or _ticket_defaults.get("nonpar_auth")):
            _base_r = dict(_index_rows[0])
            _r_par = dict(_base_r, Network="PAR", AuthRequired=_ticket_defaults.get("par_auth"))
            _r_nonpar = dict(_base_r, Network="NONPAR", AuthRequired=_ticket_defaults.get("nonpar_auth"))
            _index_rows = [_r_par, _r_nonpar]

        edit_items = []
        _seen_idx_keys = set()
        for r in _index_rows:
            net = str(_clean_na(r.get("Network")) or "PAR").strip().upper()
            det = _canonical_det(r.get("Determinant")) or ""
            if not det:
                continue
            _idx_k = (net, det)
            if _idx_k in _seen_idx_keys:
                continue
            _seen_idx_keys.add(_idx_k)
            share_raw = _ticket_defaults.get("ShareType") or _clean_na(r.get("ShareType") or r.get("Share_Type")) or "Copayment"
            share_type = "Coinsurance" if str(share_raw).lower() in ("coinsurance", "co-insurance") else str(share_raw)
            amount_raw = _clean_na(r.get("Amount") if r.get("Amount") not in (None, "") else r.get("Coinsurance_Percentage") or _ticket_defaults.get("Amount"))
            amount_val = str(amount_raw if amount_raw is not None else "0").replace("$", "").replace("%", "").strip() or "0"
            qty_basis = _clean_na(r.get("QuantityBasis") or r.get("Quantity_Basis")) or "Per Benefit Period"
            try:
                from_val = int(r["From"]) if r.get("From") not in (None, "", "N/A") else 1
            except (ValueError, TypeError):
                from_val = 1
            try:
                to_val = int(r["To"]) if r.get("To") not in (None, "", "N/A") else 20
            except (ValueError, TypeError):
                to_val = 20
            freq_val = _clean_na(r.get("Frequency")) or "Per Day"
            claim_form = _clean_na(r.get("ClaimFormType") or r.get("Claim_Form_Type")) or "Inpatient"
            row_eff = _ticket_defaults.get("Effective_Date") or _norm_date(r.get("Effective_Date"), fallback=eff_date)
            row_term = _norm_date(r.get("Terminated_Date"), fallback=None)

            coins_stack = bool(r.get("Is_Coinsurance_Stacking")) or bool(_ticket_defaults.get("Is_Coinsurance_Stacking"))
            copay_stack = bool(r.get("Is_Copay_Stacking")) or bool(_ticket_defaults.get("Is_Copay_Stacking"))

            raw_auth = _clean_na(r.get("AuthRequired"))
            if raw_auth is None:
                raw_auth = _ticket_defaults.get("par_auth") if "NON" not in net else _ticket_defaults.get("nonpar_auth")
            auth_req_bool = str(raw_auth or "").strip().lower() in ("yes", "true", "1")
            auth_amt_raw = _clean_na(r.get("Auth_Amount"))
            try:
                auth_amt_val = int(float(str(auth_amt_raw).replace("$", "").strip())) if auth_amt_raw is not None else 0
            except (ValueError, TypeError):
                auth_amt_val = 0

            pay_act = _clean_na(r.get("Payactions") or r.get("Pay_Actions") or _ticket_defaults.get("Payactions"))
            adj_reason = _clean_na(r.get("Adjreason") or r.get("Adjustment_Reason") or _ticket_defaults.get("Adjreason"))

            action_obj: Dict[str, Any] = {
                "benefitIndexActionId": r.get("benefitIndexActionId"),
                "shareActions": {
                    "order": 1,
                    "shareType": share_type,
                    "quantityBasis": qty_basis,
                    "from": from_val,
                    "to": to_val,
                    "amount": amount_val,
                    "limit": None,
                    "systemOrder": None,
                    "frequency": freq_val,
                    "claimFormType": claim_form,
                    "effectiveDate": row_eff,
                    "terminatedDate": row_term,
                },
                "authorizationActions": {
                    "authRequired": auth_req_bool,
                    "authDet": None,
                    "authAmount": auth_amt_val,
                },
                "coverageActions": {
                    "status": _clean_na(r.get("Status")) or "Covered",
                    "memberResp": None,
                },
                "limitActions": None,
                "externalBenefitCapture": None,
            }
            if pay_act or adj_reason:
                action_obj["benefitActions"] = {
                    "payActions": pay_act,
                    "adjReason": adj_reason,
                }

            edit_items.append({
                "benefitIndexItemId": r.get("benefitIndexItemId"),
                "network": net,
                "determinant": det,
                "accumulatorOptions": {
                    "isInLifeTimeMax": False,
                    "lifeTimeMaxAmount": "0",
                    "isInBenefitYearMax": False,
                    "benefitYearMaxAmount": "0",
                    "isDeductible": False,
                    "deductibleAmount": "0",
                    "isOutOfPocket": False,
                    "outOfPocketAmount": "0",
                    "isIncludeSpouse": False,
                    "isIncludeDependent": False,
                    "isCopayStacking": copay_stack,
                    "isCoinsuranceStacking": coins_stack,
                },
                "isBenefitPriority": False,
                "isReferral": False,
                "actions": [action_obj],
            })

        resolved_benefit_index_id = (
            payload.get("benefit_index_id")
            or (ha_plan_res or {}).get("benefitIndexId")
            or (ha_plan_res or {}).get("BenefitIndexID")
            or (ha_plan_res or {}).get("benefit_index_id")
            or (index_data or {}).get("benefit_index_id")
            or (_id_meta_idx.get("benefit_index_ids_by_plan") or {}).get(str(plan_code or "").upper())
        )
        try:
            resolved_benefit_index_id = int(resolved_benefit_index_id) if resolved_benefit_index_id is not None else None
        except (ValueError, TypeError):
            resolved_benefit_index_id = None

        ebi_payload = {
            "benefitIndexId": resolved_benefit_index_id,
            "header": {
                "planCode": plan_code,
                "type": "Medical",
                "payOption": "Member",
                "notes": f"Ticket #{ticket_id} benefit index update for {plan_code}",
            },
            "items": edit_items,
        }

        if _plan_write_enabled and resolved_benefit_index_id and resolved_benefit_index_id > 0:
            try:
                token = HATokenManager(client_env).get()
                api_response = edit_benefit_index_graphql(token, client_env, ebi_payload)
                logger.info(f"[05_EDIT_PLAN] [Step 2: Benefit Index] Executed editBenefitIndex ({client_env}) -> {api_response.get('data')}")
            except Exception as exc:
                logger.warning(f"[05_EDIT_PLAN] editBenefitIndex API call notice: {exc}")
                api_response = {"error": str(exc)}
        elif _plan_write_enabled and not resolved_benefit_index_id:
            api_response = {
                "status": "STAGED_MISSING_BENEFIT_INDEX_ID",
                "client_env": client_env,
                "mutation": "editBenefitIndex",
                "note": "EditBenefitIndex payload prepared; supply benefit_index_id to execute live mutation (HealthAxis GraphQL exposes no read query for benefitIndexId by planCode).",
                "payload": ebi_payload,
            }
            logger.info(f"[05_EDIT_PLAN] [Step 2: Benefit Index] Staged editBenefitIndex for {plan_code} (missing benefitIndexId in DB read API).")
        else:
            api_response = {
                "status": "PAYLOAD_PREPARED",
                "client_env": client_env,
                "mutation": "editBenefitIndex",
                "payload": ebi_payload,
            }
            logger.info(f"[05_EDIT_PLAN] [Step 2: Benefit Index] Staged editBenefitIndex payload for {client_env} (ENABLE_PLAN_WRITE!=1).")

    # ═══════════════════════════════════════════════════════════════════════════
    # HIERARCHY STEP 3: BENEFIT LIST (bulkCreateBenefitList via CreateBenefitListInput)
    # ═══════════════════════════════════════════════════════════════════════════
    bl_data = clean_sub_targets.get("BENEFIT_LIST")
    bl_api_response = None
    _bl_rows = list(bl_data.get("rows") or []) if isinstance(bl_data, dict) else []
    if not _bl_rows and not zero_delta_halt and not needs_clarification and target_p and _ticket_defaults.get("Determinant") and (bl_data is not None or re.search(r"benefit\s+list", ticket_text or "", re.I)):
        _bl_eff = _ticket_defaults.get("Effective_Date") or get_default_effective_date()
        _bl_rows.append({
            "Plan_Code": target_p,
            "Year": int(str(_bl_eff)[:4]),
            "Determinant": _ticket_defaults["Determinant"],
            "BenefitType": None,
            "Description": f"Ticket #{ticket_id} benefit list entry for {_ticket_defaults['Determinant']}",
        })

    if _bl_rows and not zero_delta_halt and not needs_clarification and target_p:
        logger.info(f"[05_EDIT_PLAN] [Step 3: Benefit List] Executing bulkCreateBenefitList for Ticket #{ticket_id}")
        from shared.call_api import HATokenManager, bulk_create_benefit_list_graphql
        from src.api.benefit_index_api import load_id_plans_metadata

        _admin_bl = int(load_id_plans_metadata().get("admin_user_id", 3147) or 3147)
        _seen_bl = set()
        _bulk_inputs = []
        for _r in _bl_rows:
            _bl_plan = str(_clean_na(_r.get("Plan_Code") or _r.get("benefitPlanId")) or target_p).strip()
            _bl_det = _canonical_det(_r.get("Determinant") or _r.get("determinantId")) or ""
            if not _bl_plan or not _bl_det:
                continue
            try:
                _bl_yr = int(_r.get("Year") or str(_ticket_defaults.get("Effective_Date") or get_default_effective_date())[:4])
            except (ValueError, TypeError):
                _bl_yr = int(get_default_effective_date()[:4])
            _key_bl = (_bl_plan.upper(), _bl_yr, _bl_det.upper())
            if _key_bl in _seen_bl:
                continue
            _seen_bl.add(_key_bl)
            _bulk_inputs.append({
                "benefitPlanId": _bl_plan,
                "year": _bl_yr,
                "determinantId": _bl_det,
                "benefitType": _clean_na(_r.get("BenefitType") or _r.get("benefitType")),
                "description": _clean_na(_r.get("Description") or _r.get("description")) or f"Ticket #{ticket_id} — {_bl_det}",
                "addBy": _admin_bl,
            })

        if _bulk_inputs:
            if _plan_write_enabled:
                try:
                    token = HATokenManager(client_env).get()
                    bl_api_response = bulk_create_benefit_list_graphql(token, client_env, _bulk_inputs)
                    logger.info(f"[05_EDIT_PLAN] [Step 3: Benefit List] Executed bulkCreateBenefitList ({client_env}) -> {bl_api_response.get('data')}")
                except Exception as exc:
                    logger.warning(f"[05_EDIT_PLAN] bulkCreateBenefitList API call notice: {exc}")
                    bl_api_response = {"error": str(exc)}
            else:
                bl_api_response = {
                    "status": "PAYLOAD_PREPARED",
                    "client_env": client_env,
                    "mutation": "bulkCreateBenefitList",
                    "inputs": _bulk_inputs,
                }
                logger.info(f"[05_EDIT_PLAN] [Step 3: Benefit List] Staged bulkCreateBenefitList payload for {client_env} (ENABLE_PLAN_WRITE!=1).")

    idx_status = "BENEFIT_INDEX_COMPLETE" if _index_rows else "SKIPPED"
    if isinstance(api_response, dict):
        if api_response.get("error"):
            idx_status = "FAILED"
        elif api_response.get("status") in ("STAGED_MISSING_BENEFIT_INDEX_ID", "PAYLOAD_PREPARED"):
            idx_status = str(api_response["status"])
        elif (api_response.get("data") or {}).get("editBenefitIndex", {}).get("success"):
            idx_status = "BENEFIT_INDEX_COMMITTED"

    bl_status = "SKIPPED"
    if _bl_rows and isinstance(bl_api_response, dict):
        if bl_api_response.get("error"):
            bl_status = "FAILED"
        elif bl_api_response.get("status") == "PAYLOAD_PREPARED":
            bl_status = "PAYLOAD_PREPARED"
        else:
            _bld = (bl_api_response.get("data") or {}).get("bulkCreateBenefitList") or {}
            bl_status = "BENEFIT_LIST_COMMITTED" if (_bld.get("successCount") or 0) > 0 else "BENEFIT_LIST_VALIDATED"

    index_result = {
        "status": idx_status,
        "mutation": "editBenefitIndex",
        "index_records": _index_rows,
        "api_response": api_response,
        "needs_clarification": index_data.get("needs_clarification", False) if isinstance(index_data, dict) else False,
    }
    benefit_list_result = {
        "status": bl_status,
        "mutation": "bulkCreateBenefitList",
        "list_records": _bl_rows,
        "api_response": bl_api_response,
    }

    if isinstance(api_response, dict) and api_response.get("error"):
        needs_clarification = True
        clarification_message = clarification_message or f"HealthAxis editBenefitIndex failed: {api_response.get('error')}"
    if isinstance(ha_plan_res, dict) and ha_plan_res.get("error") and not needs_clarification:
        needs_clarification = True
        clarification_message = clarification_message or str(ha_plan_res.get("error"))
    if needs_clarification and not clarification_message:
        clarification_message = "; ".join(
            str(_stv.get("clarification_message"))
            for _stv in clean_sub_targets.values()
            if isinstance(_stv, dict) and _stv.get("clarification_message")
        ) or "Clarification required for benefit plan update."

    edit_plan_result = {
        "status": "EDIT_PLAN_NEEDS_CLARIFICATION" if needs_clarification else "EDIT_PLAN_COMPLETE",
        "needs_clarification": needs_clarification,
        "zero_delta_halt": zero_delta_halt,
        "clarification_message": clarification_message,
        "ha_committed_plan": ha_plan_res,
        "db_comparison": db_check.get("comparison"),
        "sub_targets": clean_sub_targets,
        "grid_execution_records": grid_execution_records,
        "cell_updates_count": len(grid_execution_records),
        "benefit_index": index_result,
        "benefit_list": benefit_list_result,
    }

    updated_payload = dict(payload)
    updated_payload["api_verification_audit"] = payload.get("api_verification_audit", {})
    updated_payload.setdefault("block_results", {})["edit_plan"] = edit_plan_result
    updated_payload.setdefault("block_results", {})["benefit_index"] = index_result
    updated_payload.setdefault("block_results", {})["benefit_list"] = benefit_list_result
    updated_payload.setdefault("grid_execution_records", []).extend(grid_execution_records)
    updated_payload.setdefault("extracted_schema", {})["EDIT_PLAN"] = {
        "status": edit_plan_result["status"],
        "needs_clarification": needs_clarification,
        "zero_delta_halt": zero_delta_halt,
        "clarification_message": clarification_message,
        "sub_targets": clean_sub_targets,
    }
    if needs_clarification:
        updated_payload["overall_status"] = "NEEDS_CLARIFICATION"
        updated_payload["final_status"] = "NEEDS_CLARIFICATION"
        updated_payload["clarification_message"] = clarification_message
        updated_payload["human_in_loop_required"] = True

    return updated_payload


# -- Multi-plan fan-out --------------------------------------------------------
# A ticket that names no plan code but states a year (e.g. "effective 07/01/2026") applies to
# every active plan of that year. "Active plan" = a distinct plan code whose embedded year
# matches, that exists in the live HealthAxis DB. Duplicate records and ZZ/TEST plans are skipped.

_PLAN_CODE_RE = re.compile(r"\b([A-Z]{2,5})(\d{2})(\d{3})\b")
_TEST_PLAN_RE = re.compile(r"\b(?:ZZ|TEST)\b|TEST_", re.I)


def _live_year_plans_with_desc(year: int, client_env: str) -> List[Dict[str, Any]]:
    import requests
    from shared.live_api_verifier import get_live_token, get_graphql_url
    tok = get_live_token(client_env)
    if not tok:
        return []
    q = ("query($s:DateTime!,$e:DateTime!){ benefitPlans(first:200, where:{and:[{effectiveDate:{gte:$s}},"
         "{effectiveDate:{lte:$e}}]}){ nodes { id name description } } }")
    r = requests.post(
        get_graphql_url(client_env),
        json={"query": q, "variables": {"s": f"{year}-01-01T00:00:00Z", "e": f"{year}-12-31T23:59:59Z"}},
        headers={"Authorization": f"Bearer {tok}", "Content-Type": "application/json"},
        timeout=60,
    )
    r.raise_for_status()
    return ((r.json().get("data") or {}).get("benefitPlans") or {}).get("nodes") or []


def _resolve_year_plan_codes(year: int, client_env: str) -> List[Dict[str, Any]]:
    """Distinct live plan codes for `year` (code year digits must match), from live descriptions + ID-Plan metadata."""
    from src.api.benefit_index_api import load_id_plans_metadata
    yy = f"{year % 100:02d}"
    live = [p for p in _live_year_plans_with_desc(year, client_env)
            if isinstance(p, dict) and not _TEST_PLAN_RE.search(str(p.get("name") or ""))]
    found: Dict[str, Dict[str, Any]] = {}

    def _add(code, pid, name, source):
        if code not in found:
            found[code] = {"plan_code": code, "benefit_plan_id": pid, "plan_name": name, "source": source}

    for p in live:
        desc = str(p.get("description") or "")
        m = (re.search(r"Plan\s*Name\s*:\s*([A-Z]{2,5}\d{5})\b", desc, re.I)
             or re.search(r"\(([A-Z]{2,5}\d{5})\)\s*$", desc.strip())
             or re.search(r"\b([A-Z]{2,5}\d{5})\b", str(p.get("name") or "")))
        if m:
            cm = _PLAN_CODE_RE.fullmatch(m.group(1))
            if cm and cm.group(2) == yy:
                _add(m.group(1), p.get("id"), p.get("name"), "live_description")
    meta = (load_id_plans_metadata() or {}).get("plans") or {}
    live_names = {str(p.get("name") or "").strip().lower(): p for p in live}
    for code, pm in meta.items():
        if not isinstance(pm, dict) or str(pm.get("year")) != str(year):
            continue
        lp = live_names.get(str(pm.get("plan_name") or "").strip().lower())
        if lp is not None:
            _add(code.upper(), lp.get("id"), lp.get("name"), "id_plan_metadata")
    return sorted(found.values(), key=lambda x: x["plan_code"])


def run_block(payload: Any, output_file: Optional[str] = None) -> Dict[str, Any]:
    """
    Edit Plan entry point. Runs the single-plan flow; when it stops only because no plan code
    was given but the ticket states a year, re-runs it for every active plan of that year.
    """
    if isinstance(payload, (str, os.PathLike)):
        p_str = str(payload).strip()
        if os.path.exists(p_str):
            with open(p_str, "r", encoding="utf-8") as f:
                payload = json.load(f)
        else:
            payload = json.loads(p_str)
    base = copy.deepcopy(payload) if isinstance(payload, dict) else payload
    first = _run_block_single_plan(payload, output_file)

    ep = ((first or {}).get("block_results") or {}).get("edit_plan") or {}
    if (ep.get("ha_committed_plan") or {}).get("status") != "MISSING_PLAN_CODE":
        return first
    ticket_text = str(((base or {}).get("ticket") or {}).get("description") or "")
    years = re.findall(r"\b(20\d{2})\b", ticket_text)
    all_plans = re.search(r"\ball\s+(?:of\s+the\s+|the\s+)?plans\b", ticket_text, re.I)
    client_env = first.get("client_env") or (base or {}).get("client_env")
    if not (years or all_plans) or not client_env:
        return first  # neither a year nor "all plans" stated -> keep asking for the plan code
    if years:
        year = int(years[0])
    else:
        from shared.pipeline_config import get_default_effective_date
        year = int(get_default_effective_date()[:4])
    try:
        plans = _resolve_year_plan_codes(year, client_env)
    except Exception as exc:
        logger.warning(f"[05_EDIT_PLAN] Year-wide plan resolution failed for {year}/{client_env}: {exc}")
        return first
    if not plans:
        return first

    tid = str(((base or {}).get("ticket") or {}).get("ticket_id") or (base or {}).get("ticket_id") or "")
    _ep_intent = next((i for i in ((base or {}).get("intents") or [])
                       if isinstance(i, dict) and i.get("intent") == "EDIT_PLAN"), {})
    grid_requested = "BENEFIT_GRID" in (_ep_intent.get("sub_targets") or [])
    logger.info(f"[05_EDIT_PLAN] Ticket #{tid} has no plan code; applying to all {len(plans)} active {year} plan(s) in "
                f"{client_env.upper()}: {[p['plan_code'] for p in plans]}")
    per_plan, merged = [], None
    for p in plans:
        pl = copy.deepcopy(base)
        pl["plan_code"] = p["plan_code"]
        pl["plan_name"] = p.get("plan_name")
        out = _run_block_single_plan(pl, None)
        r = (out.get("block_results") or {}).get("edit_plan") or {}
        # A requested Benefit Grid update that changed nothing (e.g. no grid workbook for this plan) is not a success
        _grid_asked = grid_requested or re.search(r"benefit\s+grid", ticket_text, re.I)
        if (_grid_asked and not r.get("needs_clarification") and not r.get("zero_delta_halt")
                and int(r.get("cell_updates_count") or 0) == 0):
            r["needs_clarification"] = True
            r["status"] = "EDIT_PLAN_NEEDS_CLARIFICATION"
            r["clarification_message"] = (
                f"Benefit Grid update requested but no grid changes were applied for {p['plan_code']} "
                f"(no Benefit Grid workbook found for this plan)."
            )
        per_plan.append({
            "plan_code": p["plan_code"],
            "benefit_plan_id": p.get("benefit_plan_id"),
            "plan_name": p.get("plan_name"),
            "status": r.get("status"),
            "needs_clarification": bool(r.get("needs_clarification")),
            "clarification_message": r.get("clarification_message"),
            "benefit_index_status": ((out.get("block_results") or {}).get("benefit_index") or {}).get("status"),
            "benefit_list_status": ((out.get("block_results") or {}).get("benefit_list") or {}).get("status"),
            "edit_plan_result": copy.deepcopy(r),
        })
        if merged is None:
            merged = out
        else:
            merged.setdefault("grid_execution_records", []).extend(out.get("grid_execution_records") or [])

    blocked = [x for x in per_plan if x["needs_clarification"]]
    ep_m = merged.setdefault("block_results", {}).setdefault("edit_plan", {})
    ep_m["fanout"] = {"year": year, "client_env": client_env, "reason": "no plan code; " + ("year stated in ticket" if years else "ticket says all plans (default plan year)"),
                      "plans": [{k: v for k, v in x.items() if k != "edit_plan_result"} for x in per_plan]}
    ep_m["per_plan_results"] = per_plan
    ep_m["cell_updates_count"] = sum(int((x["edit_plan_result"] or {}).get("cell_updates_count") or 0) for x in per_plan)
    if blocked:
        msg = "; ".join(f"{x['plan_code']}: {x['clarification_message'] or x['status']}" for x in blocked)
        ep_m.update(status="EDIT_PLAN_NEEDS_CLARIFICATION", needs_clarification=True, clarification_message=msg)
        merged.update(overall_status="NEEDS_CLARIFICATION", final_status="NEEDS_CLARIFICATION",
                      clarification_message=msg, human_in_loop_required=True)
    else:
        ep_m.update(status="EDIT_PLAN_COMPLETE", needs_clarification=False, clarification_message=None)
        for k in ("overall_status", "final_status", "clarification_message", "human_in_loop_required"):
            merged.pop(k, None)
    merged.setdefault("extracted_schema", {}).setdefault("EDIT_PLAN", {}).update(
        status=ep_m["status"], needs_clarification=ep_m["needs_clarification"],
        clarification_message=ep_m.get("clarification_message"))
    return merged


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
    ep_res = (out_doc.get("block_results") or {}).get("edit_plan") or {}
    msg = (
        out_doc.get("clarification_message")
        or ep_res.get("clarification_message")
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
        or ep_res.get("needs_clarification")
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
            "max_tokens": 4096,
            "chat_template_kwargs": {"enable_thinking": False},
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
