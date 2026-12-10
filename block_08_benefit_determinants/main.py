# block_08_benefit_determinants - Benefit Determinants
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

_LOG = "block_08_benefit_determinants"
_NEXT_BLOCK = "Downstream"
_OUT_SUFFIX = "determinants08"
_DEFAULT_LLM_OUTPUT_PORT = "Block_08_Input"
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
Block 08: Benefit Determinants
Decoupled Inventr Block for BDID creation (NEW_DETERMINANT) and code/specialty additions
(EDIT_DETERMINANT). Pre-validates against live HealthAxis database.
Strictly decoupled: does not import or depend on other blocks' code.
"""
import copy
import json
import logging
import os
import re as _re_mod
import sys
from typing import Any, Dict, List, Optional, Tuple

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
if BASE_DIR not in sys.path:
    sys.path.append(BASE_DIR)

from shared.determinant_validator import resolve_customer, validate_determinant_edit, validate_new_determinant
from shared.cleaner import recursive_normalize_json

_PLACEHOLDER_BDIDS = {"BDID_1", "BDID_2", "NEW_BDID", "UNKNOWN", "MISSING", "NONE", "NULL", "TBD", "N/A", "NA", "PLACEHOLDER", "DETERMINANT_1"}


def _is_invalid_bdid(val: Any, ticket_id: str) -> bool:
    """Return True when candidate BDID is missing, pure digits / ticket_id, or a placeholder."""
    s = str(val or "").strip().upper()
    if not s:
        return True
    if s == str(ticket_id or "").strip().upper() or s.isdigit():
        return True
    if s in _PLACEHOLDER_BDIDS or s.startswith("BDID_"):
        return True
    return False


_DET_KEY_MAP = {
    "determinant": "Determinant",
    "determinants": "Determinant",
    "bdid": "Determinant",
    "type": "Type",
    "action": "Action",
    "group": "Group",
    "values": "Values",
    "include": "Include",
    "exclude": "Exclude",
    "excluded": "Excluded",
    "from": "From",
    "to": "To",
    "rangestart": "RangeStart",
    "range_start": "RangeStart",
    "rangeend": "RangeEnd",
    "range_end": "RangeEnd",
    "short_description": "Short_Description",
    "determinant_name": "Determinant_Name",
    "effective_date": "Effective_Date",
    "terminated_date": "Terminated_Date",
    "payactions": "Payactions",
    "pay_actions": "Payactions",
    "adjreason": "Adjreason",
    "adj_reason": "Adjreason",
    "coinsurance_percentage": "Coinsurance_Percentage",
    "coinsurance": "Coinsurance",
}


def _canonicalize_change_keys(res: Dict[str, Any]) -> Dict[str, Any]:
    """Ensure LLM lowercase/snake_case keys inside changes map cleanly to canonical Pascal/Title keys."""
    if not isinstance(res, dict):
        return res
    # Normalize top-level keys (status/needs_clarification/clarification_message/changes)
    top_map = {
        "status": "status",
        "needs_clarification": "needs_clarification",
        "clarification_message": "clarification_message",
        "changes": "changes",
    }
    for k in list(res.keys()):
        lk = str(k).lower()
        if lk in top_map and top_map[lk] not in res:
            res[top_map[lk]] = res[k]

    def _norm_row(row):
        if not isinstance(row, dict):
            return row
        out = dict(row)
        for k, v in row.items():
            canon = _DET_KEY_MAP.get(str(k).lower())
            if canon and canon not in out:
                out[canon] = v
        return out

    ch = res.get("changes")
    if isinstance(ch, list):
        res["changes"] = [_norm_row(r) for r in ch]
    elif isinstance(ch, dict):
        res["changes"] = _norm_row(ch)
    return res


def _collect_codes_from_attachments(attachments: List[Dict[str, Any]], min_rows: int = 50) -> List[str]:
    """Deterministically extract clean medical codes from large structured attachment tables."""
    out: List[str] = []
    seen = set()
    for att in (attachments or []):
        if not isinstance(att, dict):
            continue
        srows = att.get("structured_rows") or []
        if len(srows) <= min_rows:
            continue
        for sr in srows:
            if not isinstance(sr, dict):
                continue
            for k, v in sr.items():
                kl = str(k).lower()
                if not any(tok in kl for tok in ("hcpcs", "cpt", "icd", "proc code", "procedure code", "revenue code", "code")):
                    continue
                if "dosage" in kl or "description" in kl or "type" in kl:
                    continue
                if v is None:
                    continue
                cs = str(v).strip()
                # Strip trailing footnote markers e.g. 'A4213 (5)' -> 'A4213' and trailing punctuation ':' / ','
                cs = _re_mod.sub(r"\s*\(\d+\)\s*$", "", cs).rstrip(":,;").strip()
                if not cs or cs.lower() in ("none", "null", "n/a") or len(cs) > 15 or " " in cs:
                    continue
                # Real medical codes in code columns contain at least one digit (avoids header words like 'Therapy')
                if not any(ch.isdigit() for ch in cs):
                    continue
                if cs not in seen:
                    seen.add(cs)
                    out.append(cs)
    return out


_BDID_WINDOW_RE = _re_mod.compile(r"_(\d{8})_(\d{8})$")
_IRA_HINT_RE = _re_mod.compile(r"\bIRA\b|inflation[\s_-]*rebate|inflation[\s_-]*adjusted", _re_mod.I)


def _mmddyyyy_to_iso(s: str) -> Optional[str]:
    try:
        return f"{s[4:8]}-{s[0:2]}-{s[2:4]}" if len(s) == 8 and 1 <= int(s[0:2]) <= 12 and 1 <= int(s[2:4]) <= 31 else None
    except ValueError:
        return None


def _bdid_date_window(bdid: str) -> Tuple[Optional[str], Optional[str]]:
    """'X_07012026_09302026' -> ('2026-07-01', '2026-09-30'); (None, None) if no date suffix."""
    m = _BDID_WINDOW_RE.search(str(bdid or "").strip())
    if not m:
        return None, None
    return _mmddyyyy_to_iso(m.group(1)), _mmddyyyy_to_iso(m.group(2))


def _row_code(row: Dict[str, Any]) -> Optional[str]:
    for k, v in row.items():
        kl = str(k).lower()
        if v is None or kl.startswith("_") or any(t in kl for t in ("dosage", "description", "type")):
            continue
        if any(t in kl for t in ("hcpcs", "cpt", "code")):
            cs = str(v).strip()
            if cs and " " not in cs and len(cs) <= 15 and any(ch.isdigit() for ch in cs):
                return cs
    return None


def _select_flagged_codes(attachments: List[Dict[str, Any]], ticket_text: str, bdid: str = "") -> Optional[List[str]]:
    """
    When a ticket asks for a subset of a large reference table ("the IRA codes on the attached"),
    return only the flagged rows' codes instead of the whole table. Returns None when no subset
    rule applies (caller then keeps its normal behaviour).
      1. A BDID column whose cell names this BDID.
      2. IRA / inflation-rebate tickets: rows whose Notes mention inflation-adjusted coinsurance;
         if the table has no such notes, rows with coinsurance strictly between 0% and 20%
         (19.99%+ is treated as rounding noise of the standard 20%).
    """
    rows = [r for a in (attachments or []) if isinstance(a, dict)
            for r in (a.get("structured_rows") or []) if isinstance(r, dict)]
    if not rows:
        return None

    def _uniq(codes):
        seen, out = set(), []
        for c in codes:
            if c and c not in seen:
                seen.add(c)
                out.append(c)
        return out

    bd = str(bdid or "").strip().upper()
    if bd:
        by_bdid = [_row_code(r) for r in rows
                   if any("bdid" in str(k).lower() and str(v or "").strip().upper() == bd for k, v in r.items())]
        if any(by_bdid):
            return _uniq(by_bdid)

    if not _IRA_HINT_RE.search(f"{ticket_text} {bd}"):
        return None
    noted = [_row_code(r) for r in rows
             if any("note" in str(k).lower() and "inflation" in str(v or "").lower() for k, v in r.items())]
    if any(noted):
        return _uniq(noted)
    coins = []
    for r in rows:
        for k, v in r.items():
            if "coins" in str(k).lower().replace("-", "") and isinstance(v, (int, float)) and 0 < float(v) < 19.99:
                coins.append(_row_code(r))
                break
    return _uniq(coins) if any(coins) else None


def _extract_pend_code(ticket_text: str) -> Optional[str]:
    """'Pend B0100' / 'PendB0100' / 'Pend: B0100' -> 'B0100'."""
    m = _re_mod.search(r"\bpend\s*[:\-]?\s*([A-Z]\d{3,5})\b", ticket_text or "", _re_mod.I)
    return m.group(1).upper() if m else None


def _extract_auth_rules(ticket_text: str) -> Dict[str, Any]:
    """Best-effort deterministic capture of PAR/NONPAR authorization instructions (for review + Block 05)."""
    t = (ticket_text or "").lower()
    rules: Dict[str, Any] = {}
    m = _re_mod.search(r"auth(?:orization)?\s*amount\s*\$?\s*([\d,]+(?:\.\d+)?)", t)
    if m:
        rules["auth_amount"] = float(m.group(1).replace(",", ""))
    if _re_mod.search(r"\bno\s+auth(?:orization)?\s+(?:for\s+)?par\b", t):
        rules["par"] = "NO_AUTH"
    if _re_mod.search(r"(?<!no )\bauth(?:orization)?\s+(?:for\s+)?non[\s-]?par\b", t):
        rules["nonpar"] = "AUTH_REQUIRED"
    if "auth_amount" in rules and _re_mod.search(r"\bpar\s+and\s+non[\s-]?par\b", t):
        rules.setdefault("par", "AUTH_REQUIRED")
        rules.setdefault("nonpar", "AUTH_REQUIRED")
    if "coinsurance stacking" in t:
        rules["coinsurance_stacking"] = True
    return rules


def _compare_existing_determinant(
    bdid: str,
    client_env: str,
    db_name: Optional[str],
    requested_codes: List[str],
    eff_iso: Optional[str],
    term_iso: Optional[str],
) -> Dict[str, Any]:
    """
    Compare a pre-existing BDID with what the ticket asks for (read-only GraphQL).
    Returns {"matches": bool, "issues": [...], "matched_group": ..., "groups": [...]}.
    PayAction / coinsurance are not exposed by the read API and are reported as unverified.
    """
    issues: List[str] = []
    to_mdy = lambda iso: f"{iso[5:7]}/{iso[8:10]}/{iso[0:4]}" if iso else None
    req_from, req_to = to_mdy(eff_iso), to_mdy(term_iso)

    if db_name:
        n_eff, n_term = _bdid_date_window(db_name)
        if (n_eff or n_term) and (n_eff, n_term) != (eff_iso, term_iso) and term_iso:
            issues.append(
                f"Existing record name '{db_name}' implies window {n_eff}..{n_term}, "
                f"but the requested BDID window is {eff_iso}..{term_iso}."
            )

    groups: List[Dict[str, Any]] = []
    try:
        from shared.determinant_validator import HATokenManager
        from shared.call_api import get_determinant_group_graphql
        tok = HATokenManager(client_env).get()
        for gi in range(1, 11):
            g = ((get_determinant_group_graphql(tok, client_env, bdid, f"Group {gi}").get("data") or {})
                 .get("determinantGroup") or {})
            if not g.get("success"):
                break
            crit = g.get("criteria") or []
            dos = next((c.get("includeRange") for c in crit
                        if str(c.get("sourceTable")) == "Dates" and c.get("includeRange")), None)
            codes = {str(x).strip().upper() for c in crit
                     if str(c.get("sourceTable")) == "Codes" and "claim type" not in str(c.get("subSource", "")).lower()
                     for x in (c.get("include") or [])}
            groups.append({"group": g.get("groupName") or f"Group {gi}", "dos": dos, "codes": codes})
    except Exception as exc:
        return {"matches": False, "issues": issues + [f"Could not read live criteria for {bdid}: {exc}"], "groups": []}

    if not groups:
        issues.append(f"Existing BDID {bdid} has no readable criteria groups.")
        return {"matches": False, "issues": issues, "groups": []}

    def _dos_match(g):
        d = g.get("dos") or {}
        return (req_from is None or d.get("from") == req_from) and (req_to is None or d.get("to") == req_to)

    target = next((g for g in groups if _dos_match(g)), None)
    req = {str(c).strip().upper() for c in (requested_codes or []) if str(c).strip()}
    summary_groups = [{"group": g["group"], "dos": g["dos"], "code_count": len(g["codes"])} for g in groups]
    if target is None:
        issues.append(
            f"No criteria group on {bdid} covers date of service {req_from}..{req_to}; "
            f"live groups: {[(g['group'], g['dos']) for g in groups]}."
        )
        return {"matches": False, "issues": issues, "groups": summary_groups}

    missing = sorted(req - target["codes"])
    extra = sorted(target["codes"] - req)
    if missing:
        issues.append(f"{target['group']} is missing {len(missing)} requested code(s), e.g. {missing[:10]}.")
    if extra and req:
        issues.append(
            f"{target['group']} holds {len(extra)} code(s) not in the requested set "
            f"({len(target['codes'])} live vs {len(req)} requested), e.g. {extra[:10]}."
        )
    return {
        "matches": not issues,
        "issues": issues,
        "matched_group": target["group"],
        "groups": summary_groups,
        "missing_codes": missing,
        "extra_codes": extra,
        "unverified_fields": ["PayAction/pend code", "Coinsurance"],
    }



def run_block(payload: Any, output_file: Optional[str] = None) -> Dict[str, Any]:
    """
    Executes Benefit Determinants block logic.
    Consumes input payload, runs determinant extractions, validates against HealthAxis DB,
    and returns updated payload with validation reports.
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
    target_clients = payload.get("target_clients", [])
    att_text = " ".join(str(a.get("filename") or a.get("file_name") or "") for a in (attachments or []) if isinstance(a, dict))
    client_env = payload.get("client_env") or resolve_customer(
        f"{ticket_text} {att_text}",
        target_clients,
        explicit_customer=ticket_data.get("customer"),
    )

    intents = payload.get("intents", [])
    def _intent_name(i):
        return i.get("intent") if isinstance(i, dict) else str(i)
    has_edit_det = any(_intent_name(i) == "EDIT_DETERMINANT" for i in intents)
    has_new_det = any(_intent_name(i) == "NEW_DETERMINANT" for i in intents)

    if not has_edit_det and not has_new_det:
        logger.info(f"[08_BENEFIT_DETERMINANTS] No determinant intent for Ticket #{ticket_id}, skipping.")
        output = dict(payload)
        output.setdefault("block_results", {})["benefit_determinants"] = {"status": "SKIPPED"}
        return output

    logger.info(f"[08_BENEFIT_DETERMINANTS] Processing determinants for Ticket #{ticket_id}...")

    extracted_determinants = {}
    validation_reports = []
    needs_clarification = False
    clarification_questions = []
    review_required = False
    review_notes = []

    # 1. EDIT_DETERMINANT
    if has_edit_det:
        pre_extracted = payload.get("extracted_schema", {}).get("EDIT_DETERMINANT")
        if pre_extracted:
            logger.info(f"[08_BENEFIT_DETERMINANTS] Consuming pre-extracted EDIT_DETERMINANT schema from Block 03 (0 LLM calls in Block 08).")
            clean_res = pre_extracted
            extracted_determinants["EDIT_DETERMINANT"] = clean_res
            if clean_res.get("status", "").endswith("NEEDS_CLARIFICATION"):
                needs_clarification = True
                msg = clean_res.get("clarification_message") or "Target BDID missing for determinant update."
                clarification_questions.append(msg)
        else:
            logger.info(f"[08_BENEFIT_DETERMINANTS] No pre-extracted EDIT_DETERMINANT schema; extracting via call_llm_agent for Ticket #{ticket_id}...")
            from shared.call_llm import call_llm_agent
            edit_intent = next((i for i in intents if _intent_name(i) == "EDIT_DETERMINANT"), {})
            sub_targets = edit_intent.get("sub_targets", []) or []
            group_subs = [s for s in sub_targets if s in ("ADD_GROUP", "EDIT_GROUP")]
            _att_items = []
            for a in (attachments or []):
                if not isinstance(a, dict):
                    continue
                _sr = a.get("structured_rows") or []
                _sample = (_sr[:25] + _sr[-25:]) if len(_sr) > 50 else _sr
                _att_items.append({
                    "filename": a.get("filename"),
                    "workbook_meta": a.get("workbook_meta"),
                    "total_rows": len(_sr),
                    "structured_rows_sample": _sample,
                })
            att_summary = json.dumps(_att_items, default=str)
            sys_msg = (
                "You are a Healthcare Benefit Determinant Edit Extraction Agent. "
                "Extract EDIT_DETERMINANT changes"
                + (f" including sub-targets {group_subs}" if group_subs else "")
                + " from the ticket and attachments. Return ONLY valid JSON with keys: "
                "\"status\" (\"EDIT_DETERMINANT_COMPLETE\" or \"EDIT_DETERMINANT_NEEDS_CLARIFICATION\"), "
                "\"needs_clarification\" (bool), \"clarification_message\" (string or null), "
                "and \"changes\" (list of objects). Each change object must have: "
                "Determinant [list of BDIDs], Type [\"Benefit\"|\"Contract\"], Action (description), "
                "Group (e.g. \"Group 1\"), "
                "From (the starting code of the range being replaced, e.g. \"M26.00\", or null if unknown/not replacing a range), "
                "To (the ending code of the new range to set, e.g. \"M26.69\"), "
                "RangeStart (start of the new code range, e.g. \"M26.60\"), "
                "RangeEnd (end of the new code range, e.g. \"M26.69\"), "
                "Values [list of individual codes or range strings being added/removed — use compact ranges like \"00100-01999\", never enumerate individual codes]. "
                "If the ticket mentions multiple Groups (e.g. Group 1 for CPT codes and Group 2 for HCPCS codes), emit a SEPARATE change object in \"changes\" for EACH Group. "
                "Include ONLY determinant criteria edits (adding/removing codes or specialties on BDID groups); omit Benefit Grid / Benefit Index / Benefit List / authorization changes (those belong to EDIT_PLAN). "
                f"CRITICAL: Never use the ticket ID ('{ticket_id}') or placeholders like 'BDID_1' or 'TBD' as Determinant. "
                "If no explicit Determinant ID (BDID) is stated in the ticket or attachments, set status='EDIT_DETERMINANT_NEEDS_CLARIFICATION', needs_clarification=true, and specify what is missing in clarification_message."
            )
            # Fetch current group config from HealthAxis for each detected BDID (dynamic From state)
            detected_bdids = payload.get("detected_bdids") or []
            live_group_configs: dict = {}
            if detected_bdids and client_env:
                try:
                    from shared.determinant_validator import HATokenManager
                    from shared.call_api import get_determinant_group_graphql
                    _tok = HATokenManager(client_env).get()
                    for _bdid in detected_bdids[:10]:  # cap at 10 to stay within context
                        try:
                            _cfg = get_determinant_group_graphql(_tok, client_env, _bdid, "Group 1")
                            _grp = (_cfg.get("data") or {}).get("determinantGroup") or {}
                            if _grp.get("success"):
                                live_group_configs[_bdid] = {
                                    "groupName": _grp.get("groupName"),
                                    "criteria": _grp.get("criteria", []),
                                }
                        except Exception as _ge:
                            logger.warning(f"[08_BENEFIT_DETERMINANTS] GetGroupConfig failed for {_bdid}: {_ge}")
                except Exception as _te:
                    logger.warning(f"[08_BENEFIT_DETERMINANTS] Could not fetch live group configs: {_te}")

            live_ctx = (
                f"\n\nCURRENT DB STATE (GetGroupConfiguration per BDID):\n{json.dumps(live_group_configs, indent=2, default=str)}"
                if live_group_configs else ""
            )
            usr_msg = f"Ticket #{ticket_id} (EDIT_DETERMINANT, sub_targets={sub_targets}):\n{ticket_text}\n\nAttachments:\n{att_summary}{live_ctx}"
            parsed, raw = call_llm_agent([{"role": "system", "content": sys_msg}, {"role": "user", "content": usr_msg}])
            if isinstance(parsed, dict):
                clean_res = parsed
            elif isinstance(raw, str) and raw.strip():
                try:
                    clean_res = json.loads(raw)
                except Exception:
                    clean_res = {"status": "EDIT_DETERMINANT_NEEDS_CLARIFICATION", "needs_clarification": True, "clarification_message": "Failed to parse EDIT_DETERMINANT LLM output.", "changes": []}
            else:
                clean_res = {"status": "EDIT_DETERMINANT_NEEDS_CLARIFICATION", "needs_clarification": True, "clarification_message": "Target BDID missing for determinant update.", "changes": []}
            clean_res = _canonicalize_change_keys(clean_res)
            # Synthesize any explicit multi-group rows from ticket text (e.g., "Group 2 = Add HCPCS codes") omitted by LLM
            _ch_list = clean_res.get("changes")
            if isinstance(_ch_list, list) and _ch_list and isinstance(_ch_list[0], dict):
                _existing_grps = {str(r.get("Group") or "").strip().lower() for r in _ch_list if isinstance(r, dict)}
                _explicit_grps = _re_mod.findall(r"(?im)^\s*(Group\s+\d+)\s*[:=]\s*([^\n\r]+)", ticket_text or "")
                _full_codes = _collect_codes_from_attachments(attachments, min_rows=0)
                if _explicit_grps and _full_codes:
                    from shared.pipeline_config import separate_codes_by_subsource
                    _buckets = separate_codes_by_subsource(_full_codes)
                    _base_row = _ch_list[0]
                    for _g_name, _g_act in _explicit_grps:
                        if _g_name.strip().lower() not in _existing_grps:
                            _gl = _g_act.lower()
                            _g_vals = (
                                _buckets.get("HCPCS Codes", []) if ("hcpcs" in _gl and "cpt" not in _gl)
                                else (_buckets.get("CPT Codes", []) if ("cpt" in _gl and "hcpcs" not in _gl) else _full_codes)
                            )
                            if _g_vals:
                                _ch_list.append({
                                    "Determinant": list(_base_row.get("Determinant") or []) if isinstance(_base_row.get("Determinant"), list) else _base_row.get("Determinant"),
                                    "Type": _base_row.get("Type", "Benefit"),
                                    "Action": _g_act.strip(),
                                    "Group": _g_name.strip(),
                                    "Values": _g_vals,
                                })
                                _existing_grps.add(_g_name.strip().lower())
            extracted_determinants["EDIT_DETERMINANT"] = clean_res

            if clean_res.get("status", "").endswith("NEEDS_CLARIFICATION"):
                needs_clarification = True
                msg = clean_res.get("clarification_message") or "Target BDID missing for determinant update."
                clarification_questions.append(msg)

        # Strip out Benefit-Grid / Benefit-Index / Benefit-List-only rows with no criteria codes (handled by Block 05)
        changes = clean_res.get("changes", [])
        if isinstance(changes, list) and len(changes) > 1:
            _filtered_changes = []
            for _r in changes:
                if not isinstance(_r, dict):
                    continue
                _act = str(_r.get("Action") or "").lower()
                _has_vals = bool(_r.get("Values") or _r.get("Include") or _r.get("Exclude") or _r.get("RangeStart") or _r.get("From"))
                if not _has_vals and any(kw in _act for kw in ("benefit index", "benefit list", "benefit grid", "remove authorization")):
                    continue
                _filtered_changes.append(_r)
            if _filtered_changes:
                clean_res["changes"] = _filtered_changes
                changes = _filtered_changes

        # Validate BDIDs FIRST so client_env auto-resolves (e.g. sap -> pphp) before DB criteria audit
        if isinstance(changes, list):
            validated_dets_cache = {}
            for row in changes:
                dets = row.get("Determinant", [])
                if isinstance(dets, str):
                    dets = [dets]
                valid_dets = [d for d in dets if not _is_invalid_bdid(d, ticket_id)]
                if not valid_dets:
                    needs_clarification = True
                    msg = f"Ticket #{ticket_id} is missing a valid Determinant ID (BDID). Please provide the exact BDID to update."
                    clean_res["status"] = "EDIT_DETERMINANT_NEEDS_CLARIFICATION"
                    clean_res["needs_clarification"] = True
                    clean_res["clarification_message"] = msg
                    clarification_questions.append(msg)
                    continue
                det_type = row.get("Type", "Benefit")
                det_type_str = "Benefits" if str(det_type).lower() == "benefit" else "Contract"
                for d in valid_dets:
                    cache_key = (d, det_type_str)
                    if cache_key not in validated_dets_cache:
                        validated_dets_cache[cache_key] = validate_determinant_edit(d, client_env, det_type_str)
                    db_val = validated_dets_cache[cache_key]
                    validation_reports.append(db_val)
                    if db_val.get("customer") and db_val["customer"] != client_env:
                        logger.info(f"[08_BENEFIT_DETERMINANTS] Updated client_env {client_env} -> {db_val['customer']} from validated BDID '{d}'.")
                        client_env = db_val["customer"]
                        payload["client_env"] = client_env
                    if not db_val.get("valid"):
                        needs_clarification = True
                        clean_res["status"] = "EDIT_DETERMINANT_NEEDS_CLARIFICATION"
                        clean_res["needs_clarification"] = True
                        clean_res["clarification_message"] = db_val.get("error_message")
                        clarification_questions.append(db_val.get("error_message"))
                    elif db_val.get("db_record"):
                        row["DB_Determinant_Name"] = db_val["db_record"].get("determinantName")
                        row["DB_Determinant_Type"] = db_val["db_record"].get("determinantType")

        # Live HealthAxis DB Pre-Validation & Determinant Comparison
        # Only run verifier once the extraction LLM has responded and validated BDIDs
        if not clean_res.get("changes"):
            logger.info(f"[08_BENEFIT_DETERMINANTS] Skipping verifier — extraction not yet complete for Ticket #{ticket_id}.")
        elif not needs_clarification:
            try:
                from shared.live_api_verifier import verify_determinant_edit_against_db
                _es_for_verifier = dict(payload.get("extracted_schema") or {})
                _es_for_verifier["EDIT_DETERMINANT"] = clean_res
                det_audit = verify_determinant_edit_against_db(
                    ticket_id=ticket_id,
                    ticket_text=ticket_text,
                    attachments=attachments,
                    client_env=client_env,
                    extracted_schema=_es_for_verifier
                )
                payload.setdefault("api_verification_audit", {})["EDIT_DETERMINANT"] = det_audit
                if det_audit.get("zero_delta_halt") or det_audit.get("verdict") == "DB_VERIFICATION_ERROR" or det_audit.get("needs_clarification"):
                    needs_clarification = True
                    clean_res["status"] = "EDIT_DETERMINANT_NEEDS_CLARIFICATION"
                    clean_res["needs_clarification"] = True
                    msg = det_audit.get("decision_message") or det_audit.get("error") or "HealthAxis DB verification error."
                    clean_res["clarification_message"] = msg
                    clarification_questions.append(msg)
                    logger.info(f"[08_BENEFIT_DETERMINANTS] Safety Halt / DB Issue for Ticket #{ticket_id}: {msg}")
                elif not det_audit.get("zero_delta_halt") and det_audit.get("comparison", {}).get("new_codes_delta"):
                    net_codes = det_audit["comparison"]["new_codes_delta"]
                    clean_res["net_delta_codes"] = net_codes
                    logger.info(f"[08_BENEFIT_DETERMINANTS] Staged {len(net_codes)} LLM-verified net delta codes for BDID.")
            except Exception as exc:
                logger.warning(f"[08_BENEFIT_DETERMINANTS] Live determinant verification error: {exc}")

        # POST criteria via createDeterminantCriterion for each validated change after delta verification
        # Set env var ENABLE_CRITERION_WRITE=0 to dry-run without posting
        _write_enabled = os.environ.get("ENABLE_CRITERION_WRITE", "1").strip() == "1"
        if not needs_clarification and client_env and _write_enabled:
            try:
                from shared import call_llm as _call_llm
                if _call_llm.pending():
                    raise _call_llm.WriteBlocked("block_08_criterion_post_deferred_until_llm_complete")
                from shared.healthaxis_gateway import HealthAxisExecutionClient
                from shared.pipeline_config import resolve_criteria_source_and_subsource
                from shared.call_api import get_determinant_group_graphql
                from shared.determinant_validator import HATokenManager
                gw_client = HealthAxisExecutionClient(client_env)
                _tok = HATokenManager(client_env).get()
                criterion_results = []
                criterion_failed = []
                for row in (changes if isinstance(changes, list) else []):
                    dets = row.get("Determinant", [])
                    if isinstance(dets, str):
                        dets = [dets]
                    grp = row.get("Group", "Group 1")
                    action_low = str(row.get("Action") or "").lower()
                    explicit_inc = row.get("Include") or row.get("include") or []
                    explicit_exc = row.get("Exclude") or row.get("exclude") or row.get("Excluded") or []
                    if isinstance(explicit_inc, str):
                        explicit_inc = [explicit_inc]
                    if isinstance(explicit_exc, str):
                        explicit_exc = [explicit_exc]
                    values = row.get("Values") or row.get("net_delta_codes") or []
                    if isinstance(values, str):
                        values = [values]
                    # For large code-list attachments (>50 rows), merge all clean attachment codes
                    # (partitioned by CPT vs HCPCS when the group/action targets one code type)
                    _full_att_codes = _collect_codes_from_attachments(attachments, min_rows=50)
                    if _full_att_codes and not explicit_inc and not explicit_exc:
                        from shared.pipeline_config import separate_codes_by_subsource
                        _hint_txt = f"{grp} {action_low}".lower()
                        _buckets = separate_codes_by_subsource(_full_att_codes)
                        if "cpt" in _hint_txt and "hcpcs" not in _hint_txt and _buckets.get("CPT Codes"):
                            _full_att_codes = _buckets["CPT Codes"]
                        elif "hcpcs" in _hint_txt and "cpt" not in _hint_txt and _buckets.get("HCPCS Codes"):
                            _full_att_codes = _buckets["HCPCS Codes"]
                        _seen_ev = set(_full_att_codes)
                        for _rv in values:
                            _rvs = str(_rv).strip().rstrip(":,;")
                            if _rvs and _rvs not in _seen_ev and any(ch.isdigit() for ch in _rvs):
                                # Only append extra codes if no sub-source filter was active
                                if "cpt" not in _hint_txt and "hcpcs" not in _hint_txt:
                                    _seen_ev.add(_rvs)
                                    _full_att_codes.append(_rvs)
                        values = _full_att_codes
                        row["Values"] = values
                    if explicit_inc or explicit_exc:
                        inc_codes = list(explicit_inc)
                        exc_codes = list(explicit_exc)
                    elif "exclude" in action_low and "include" not in action_low:
                        inc_codes = []
                        exc_codes = list(values)
                    else:
                        inc_codes = list(values)
                        exc_codes = []
                    all_codes = inc_codes + exc_codes
                    if not all_codes:
                        logger.info(f"[08_BENEFIT_DETERMINANTS] Skipping empty-criteria EDIT_DETERMINANT row for {dets} (action={row.get('Action')!r}).")
                        continue
                    s_table, s_sub = resolve_criteria_source_and_subsource(all_codes, row, ticket_text)
                    for d in dets:
                        if not d or _is_invalid_bdid(d, ticket_id):
                            continue
                        # Look up the real groupId from HealthAxis before writing
                        real_group_id = 1
                        try:
                            _gcfg = get_determinant_group_graphql(_tok, client_env, d, grp)
                            _grp_data = (_gcfg.get("data") or {}).get("determinantGroup") or {}
                            if _grp_data.get("groupId"):
                                real_group_id = int(_grp_data["groupId"])
                        except Exception as _ge:
                            logger.warning(f"[08_BENEFIT_DETERMINANTS] Could not resolve groupId for {d}/{grp}: {_ge}")
                        cr = gw_client.execute_edit_determinant_criterion(
                            bdid=d,
                            group_name=grp,
                            group_id=real_group_id,
                            source_table=s_table,
                            sub_source=s_sub,
                            include_codes=inc_codes,
                            exclude_codes=exc_codes,
                        )
                        criterion_results.append(cr)
                        logger.info(f"[08_BENEFIT_DETERMINANTS] createDeterminantCriterion {d}/{grp} (groupId={real_group_id}): {cr.get('status')}")
                        if cr.get("status") == "CRITERION_ERROR":
                            gql_err = (cr.get("graphql_response") or {})
                            gql_inner = (gql_err.get("data") or {}).get("createDeterminantCriterion") or {}
                            err_msg = gql_inner.get("message") or gql_err.get("error") or "Unknown GraphQL error"
                            criterion_failed.append(f"{d}: {err_msg}")
                clean_res["criterion_post_results"] = criterion_results
                if criterion_failed:
                    needs_clarification = True
                    fail_msg = "createDeterminantCriterion failed for: " + "; ".join(criterion_failed)
                    clean_res["status"] = "EDIT_DETERMINANT_NEEDS_CLARIFICATION"
                    clean_res["needs_clarification"] = True
                    clean_res["clarification_message"] = fail_msg
                    clarification_questions.append(fail_msg)
                    logger.warning(f"[08_BENEFIT_DETERMINANTS] Criterion POST failures halting ticket #{ticket_id}: {fail_msg}")
            except Exception as exc:
                logger.warning(f"[08_BENEFIT_DETERMINANTS] createDeterminantCriterion POST error: {exc}")
                needs_clarification = True
                fail_msg = f"createDeterminantCriterion POST failed: {exc}"
                clean_res["status"] = "EDIT_DETERMINANT_NEEDS_CLARIFICATION"
                clean_res["needs_clarification"] = True
                clean_res["clarification_message"] = fail_msg
                clarification_questions.append(fail_msg)

    # 2. NEW_DETERMINANT
    if has_new_det:
        pre_extracted_new = payload.get("extracted_schema", {}).get("NEW_DETERMINANT")
        if pre_extracted_new:
            logger.info(f"[08_BENEFIT_DETERMINANTS] Consuming pre-extracted NEW_DETERMINANT schema from Block 03 (0 LLM calls in Block 08).")
            clean_res = pre_extracted_new
            extracted_determinants["NEW_DETERMINANT"] = clean_res
            if clean_res.get("status", "").endswith("NEEDS_CLARIFICATION"):
                needs_clarification = True
                msg = clean_res.get("clarification_message") or "Missing parameters for new determinant creation."
                clarification_questions.append(msg)
        else:
            logger.info(f"[08_BENEFIT_DETERMINANTS] No pre-extracted NEW_DETERMINANT schema; extracting via call_llm_agent for Ticket #{ticket_id}...")
            from shared.call_llm import call_llm_agent
            new_intent = next((i for i in intents if _intent_name(i) == "NEW_DETERMINANT"), {})
            sub_targets = new_intent.get("sub_targets", []) or []
            group_subs = [s for s in sub_targets if s in ("ADD_GROUP", "EDIT_GROUP")]
            _att_items = []
            for a in (attachments or []):
                if not isinstance(a, dict):
                    continue
                _sr = a.get("structured_rows") or []
                _sample = (_sr[:25] + _sr[-25:]) if len(_sr) > 50 else _sr
                _att_items.append({
                    "filename": a.get("filename"),
                    "workbook_meta": a.get("workbook_meta"),
                    "total_rows": len(_sr),
                    "structured_rows_sample": _sample,
                })
            att_summary = json.dumps(_att_items, default=str)
            sys_msg = (
                "You are a Healthcare Benefit Determinant Creation Extraction Agent. "
                "Extract NEW_DETERMINANT parameters"
                + (f" including sub-targets {group_subs}" if group_subs else "")
                + " from the ticket and attachments. Return ONLY valid JSON with keys: "
                "\"status\" (\"NEW_DETERMINANT_COMPLETE\" or \"NEW_DETERMINANT_NEEDS_CLARIFICATION\"), "
                "\"needs_clarification\" (bool), \"clarification_message\" (string or null), "
                "and \"changes\" (object with Determinant [list of BDIDs], Type [\"Benefit\"|\"Contract\"], Short_Description, Effective_Date, Terminated_Date, Values [list of codes], Payactions, Adjreason, Coinsurance_Percentage). "
                f"CRITICAL: Never use the ticket ID ('{ticket_id}') or placeholders like 'BDID_1' or 'TBD' as Determinant. "
                "If no explicit Determinant ID (BDID) is stated in the ticket or attachments, set status='NEW_DETERMINANT_NEEDS_CLARIFICATION', needs_clarification=true, and specify in clarification_message what BDID name is needed."
            )
            usr_msg = f"Ticket #{ticket_id} (NEW_DETERMINANT, sub_targets={sub_targets}):\n{ticket_text}\n\nAttachments:\n{att_summary}"
            parsed, raw = call_llm_agent([{"role": "system", "content": sys_msg}, {"role": "user", "content": usr_msg}])
            if isinstance(parsed, dict):
                clean_res = parsed
            elif isinstance(raw, str) and raw.strip():
                try:
                    clean_res = json.loads(raw)
                except Exception:
                    clean_res = {"status": "NEW_DETERMINANT_NEEDS_CLARIFICATION", "needs_clarification": True, "clarification_message": "Failed to parse NEW_DETERMINANT LLM output.", "changes": {}}
            else:
                clean_res = {"status": "NEW_DETERMINANT_NEEDS_CLARIFICATION", "needs_clarification": True, "clarification_message": "Missing parameters for new determinant creation.", "changes": {}}
            clean_res = _canonicalize_change_keys(clean_res)
            extracted_determinants["NEW_DETERMINANT"] = clean_res

            if clean_res.get("status", "").endswith("NEEDS_CLARIFICATION"):
                needs_clarification = True
                msg = clean_res.get("clarification_message") or "Missing parameters for new determinant creation."
                clarification_questions.append(msg)

        # DB Pre-Validation for NEW_DETERMINANT
        try:
            from shared.live_api_verifier import verify_new_determinant_against_db
            new_det_audit = verify_new_determinant_against_db(
                ticket_id=ticket_id,
                ticket_text=ticket_text,
                attachments=attachments,
                client_env=client_env,
                extracted_schema=payload.get("extracted_schema")
            )
            payload.setdefault("api_verification_audit", {})["NEW_DETERMINANT"] = new_det_audit
            if new_det_audit.get("already_exists"):
                logger.info(f"[08_BENEFIT_DETERMINANTS] Pre-check: BDID '{new_det_audit.get('target_entity')}' already exists in live DB.")
        except Exception as exc:
            logger.warning(f"[08_BENEFIT_DETERMINANTS] Live new determinant pre-check error: {exc}")

        changes = clean_res.get("changes", {})
        if isinstance(changes, dict):
            dets = changes.get("Determinant", [])
            if isinstance(dets, str):
                dets = [dets]
            det_type = changes.get("Type", "Benefit")
            det_type_str = "Benefits" if str(det_type).lower() == "benefit" else "Contract"
            for d in dets:
                if not d:
                    continue
                db_val = validate_new_determinant(d, client_env, det_type_str)
                validation_reports.append(db_val)
                if db_val.get("already_exists"):
                    changes["DB_Record_Already_Exists"] = True
                    changes["DB_Determinant_Name"] = db_val["db_record"].get("determinantName")
                    changes["Warning"] = db_val.get("warning")
                elif db_val.get("convention_matches"):
                    changes["Naming_Convention_Examples"] = [
                        m.get("determinantId") for m in db_val["convention_matches"]
                    ]

            # HealthAxis Live Creation Execution (Payload Preparation)
            from shared.healthaxis_gateway import HealthAxisExecutionClient
            from shared.pipeline_config import (
                to_iso_date,
                split_pay_action_and_reason,
                resolve_criteria_source_and_subsource,
                get_actor_user_id
            )
            client = HealthAxisExecutionClient(client_env)
            dets_to_create = changes.get("Determinant", [])
            if isinstance(dets_to_create, str):
                dets_to_create = [dets_to_create]
            valid_new_dets = [d for d in dets_to_create if not _is_invalid_bdid(d, ticket_id)]
            if not valid_new_dets and not needs_clarification:
                needs_clarification = True
                msg = f"Ticket #{ticket_id} requests creating a new benefit determinant, but no Determinant ID (BDID) was provided. Please specify the exact BDID name (and target client/environment if not stated)."
                clean_res["status"] = "NEW_DETERMINANT_NEEDS_CLARIFICATION"
                clean_res["needs_clarification"] = True
                clean_res["clarification_message"] = msg
                clarification_questions.append(msg)
            for d in valid_new_dets:
                if d and not needs_clarification:
                    # The BDID's own date suffix (e.g. _07012026_09302026) fills any date the LLM left out
                    _w_eff, _w_term = _bdid_date_window(d)
                    _eff_raw = changes.get("Effective_Date")
                    if _eff_raw in (None, "", "null", "None", "N/A") and _w_eff:
                        _eff_raw = _w_eff
                        changes["Effective_Date"] = _w_eff
                    eff_iso = to_iso_date(_eff_raw, default="2027-01-01")
                    _term_raw = changes.get("Terminated_Date")
                    if _term_raw in (None, "", "null", "None", "N/A") and _w_term:
                        _term_raw = _w_term
                        changes["Terminated_Date"] = _w_term
                    term_iso = (
                        to_iso_date(_term_raw, default="")
                        if _term_raw not in (None, "", "null", "None", "N/A")
                        else ""
                    )
                    if _w_eff and _w_term and (eff_iso, term_iso) != (_w_eff, _w_term):
                        review_required = True
                        review_notes.append(
                            f"BDID '{d}' encodes window {_w_eff}..{_w_term} but the extracted dates are {eff_iso}..{term_iso or 'open'}."
                        )
                    eff_dt = f"{eff_iso}T00:00:00" if eff_iso else None
                    term_dt = f"{term_iso}T00:00:00" if term_iso else None

                    raw_codes = changes.get("Values") or []
                    if isinstance(raw_codes, str):
                        raw_codes = [raw_codes]
                    _att_codes = _collect_codes_from_attachments(attachments, min_rows=50)
                    _seen_c = set(_att_codes)
                    if _att_codes:
                        for _rc in raw_codes:
                            _rcs = _re_mod.sub(r"\s*\(\d+\)\s*$", "", str(_rc).strip()).rstrip(":,;").strip()
                            if _rcs and _rcs not in _seen_c and any(ch.isdigit() for ch in _rcs):
                                _seen_c.add(_rcs)
                                _att_codes.append(_rcs)
                        raw_codes = _att_codes
                        changes["Values"] = raw_codes
                    else:
                        _dedup = []
                        _seen_d = set()
                        for _rc in raw_codes:
                            _rcs = str(_rc).strip().rstrip(":,;")
                            if _rcs and _rcs not in _seen_d:
                                _seen_d.add(_rcs)
                                _dedup.append(_rcs)
                        raw_codes = _dedup
                        changes["Values"] = raw_codes

                    # Subset request ("the IRA codes on the attached"): keep only the flagged rows, not the whole table
                    _flagged = _select_flagged_codes(attachments, ticket_text, d)
                    if _flagged:
                        logger.info(f"[08_BENEFIT_DETERMINANTS] Selected {len(_flagged)} flagged code(s) of {len(raw_codes)} attachment/LLM code(s) for {d}.")
                        raw_codes = _flagged
                        changes["Values"] = raw_codes
                        changes["Code_Selection"] = "flagged_rows_only"

                    # Pend code stated in the ticket wins over LLM free text (e.g. 'Pend coinsurance stacking')
                    _pend = _extract_pend_code(ticket_text)
                    if _pend:
                        changes["Payactions"] = "Pend"
                        changes["Adjreason"] = _pend
                    _auth_rules = _extract_auth_rules(ticket_text)
                    if _auth_rules:
                        changes["Authorization_Rules"] = _auth_rules

                    s_table, s_sub = resolve_criteria_source_and_subsource(raw_codes, changes, ticket_text)
                    p_act, p_adj = split_pay_action_and_reason(changes.get("Payactions"), changes.get("Adjreason"))
                    if p_act and p_adj:
                        _pa_val = f"{p_act}{' ' if (' ' in str(p_act) or ' ' in str(p_adj)) else ''}{p_adj}"
                    else:
                        _pa_val = p_act or p_adj or ""
                    raw_coins = changes.get("Coinsurance_Percentage")
                    if raw_coins in (None, ""):
                        raw_coins = changes.get("Coinsurance")
                    try:
                        coins_pct = float(str(raw_coins).replace("%", "").strip()) if raw_coins not in (None, "") else 0.0
                    except (ValueError, TypeError):
                        coins_pct = 0.0

                    creation_res = client.execute_create_new_determinant(
                        bdid=d,
                        # The BDID is the determinant name; LLM short descriptions here are phrases like "IRA Codes on the attached"
                        name=d,
                        effective_date=eff_dt or "2027-01-01T00:00:00",
                        terminated_date=term_dt,
                        criteria_codes=raw_codes,
                        payaction=_pa_val,
                        coinsurance_pct=coins_pct,
                        source_table=s_table,
                        sub_source=s_sub,
                        add_by=get_actor_user_id(payload)
                    )
                    clean_res["creation_result"] = creation_res
                    c_stat = creation_res.get("status")
                    logger.info(f"[08_BENEFIT_DETERMINANTS] execute_create_new_determinant status: {c_stat} -> {creation_res.get('bdid')}")
                    if c_stat in ("STAGED_NO_SVC_AUTH", "REST_ERROR", "CRITERION_ERROR"):
                        review_required = True
                        rest_resp = (creation_res.get("rest_call") or {}).get("response") or {}
                        err_detail = (
                            rest_resp.get("error")
                            or (rest_resp.get("response") if isinstance(rest_resp.get("response"), str) else None)
                            or f"SaveDeterminant/criterion status={c_stat} for BDID '{d}'"
                        )
                        review_notes.append(str(err_detail))
                        clean_res["status"] = f"NEW_DETERMINANT_{c_stat}"
                    elif c_stat == "ALREADY_EXISTS":
                        # An existing BDID is only a success if it actually matches what the ticket asks for
                        cmp = _compare_existing_determinant(
                            d, client_env, changes.get("DB_Determinant_Name"), raw_codes, eff_iso, term_iso
                        )
                        clean_res["existing_record_comparison"] = cmp
                        if cmp.get("matches"):
                            clean_res["status"] = "NEW_DETERMINANT_ALREADY_EXISTS_VERIFIED"
                            logger.info(f"[08_BENEFIT_DETERMINANTS] Existing BDID {d} matches requested criteria ({cmp.get('matched_group')}); PayAction/coinsurance not readable via API.")
                        else:
                            review_required = True
                            clean_res["status"] = "NEW_DETERMINANT_EXISTING_MISMATCH"
                            review_notes.append(
                                f"BDID '{d}' already exists in {str(client_env).upper()} but does not match the request: "
                                + " ".join(cmp.get("issues") or [])
                            )
                            logger.warning(f"[08_BENEFIT_DETERMINANTS] Existing BDID {d} mismatch: {cmp.get('issues')}")

    output = dict(payload)
    output["client_env"] = client_env
    bd_status = (
        "NEEDS_CLARIFICATION"
        if needs_clarification
        else ("REVIEW_REQUIRED" if review_required else "COMPLETE")
    )
    output.setdefault("block_results", {})["benefit_determinants"] = {
        "status": bd_status,
        "extracted_determinants": extracted_determinants,
        "validation_reports": validation_reports,
        "clarification_questions": clarification_questions,
        "review_notes": review_notes,
    }
    output.setdefault("determinant_validation_report", []).extend(validation_reports)
    output.setdefault("suggested_zendesk_followups", []).extend(clarification_questions)
    for k, v in extracted_determinants.items():
        output.setdefault("extracted_schema", {})[k] = v

    if needs_clarification:
        output["overall_status"] = "NEEDS_CLARIFICATION"
        output["final_status"] = "NEEDS_CLARIFICATION"
        output["human_in_loop_required"] = True
        output["clarification_message"] = " ".join(str(q) for q in clarification_questions if q) or "Clarification required for determinant configuration."
    elif review_required:
        output["overall_status"] = "REVIEW_REQUIRED"
        output["final_status"] = "REVIEW_REQUIRED"
        output["route_to_tty"] = True
        output["release_gate"] = "REVIEW_REQUIRED"
        output["clarification_message"] = " ".join(str(n) for n in review_notes if n) or "New determinant SaveDeterminant/criterion execution requires TTY review."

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
    bd_res = (out_doc.get("block_results") or {}).get("benefit_determinants") or {}
    questions = bd_res.get("clarification_questions") or []
    notes = bd_res.get("review_notes") or []
    msg = (
        out_doc.get("clarification_message")
        or (" ".join(str(q) for q in questions if q) if questions else None)
        or (" ".join(str(n) for n in notes if n) if notes else None)
        or out_doc.get("final_status")
        or out_doc.get("overall_status")
        or out_doc.get("release_gate")
        or "human_in_loop_required"
    )
    if (
        out_doc.get("human_in_loop_required")
        or out_doc.get("final_status") == "NEEDS_CLARIFICATION"
        or out_doc.get("overall_status") == "NEEDS_CLARIFICATION"
        or bd_res.get("status") == "NEEDS_CLARIFICATION"
    ):
        return f"NeedsReview-{_LOG}", "Review", str(msg)
    if (
        out_doc.get("route_to_tty")
        or out_doc.get("overall_status") in ("REVIEW_REQUIRED", "FAILED", "PARTIAL_SUCCESS")
        or out_doc.get("final_status") in ("REVIEW_REQUIRED", "FAILED", "PARTIAL_SUCCESS")
        or out_doc.get("release_gate") == "REVIEW_REQUIRED"
        or bd_res.get("status") in ("REVIEW_REQUIRED", "FAILED")
    ):
        return f"TTYReview-{_LOG}", "Review", str(msg)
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
        is_tty_review = state.startswith("TTYReview-")
        is_needs_review = state.startswith("NeedsReview-")
        child_state = "FAILED" if is_tty_review else ("NEEDS_REVIEW" if is_needs_review else "SUCCEEDED")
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
            error=message if (is_needs_review or is_tty_review) else None,
            artifacts=artifacts,
        )
    block.logger.log(message=f"{_LOG}: finished {item_name}")


block.logger.log(message=f"{_LOG}: block started (IS_PROD={IS_PROD}, IS_UAT={IS_UAT})")
while (item := Input.dequeue()) is not None:
    _run_one(item)
block.logger.log(message=f"{_LOG}: block finished")
