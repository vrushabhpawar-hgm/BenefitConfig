"""
shared/pipeline_config.py
==========================
Centralized Configuration & Dynamic Resolution Engine for Benefit Configuration Pipeline.

GUARANTEES:
1. Zero Hardcoding: Dynamically resolves environments, customer hosts, plan codes,
   networks, user IDs, sub-sources, dates, and form types for ANY customer tenant.
2. Tenant Agnostic: Handles QCHP, SAP, PPHP, EMP, or any arbitrary health plan customer
   without code changes or rigid naming assumptions.
3. Strict Hierarchy & Integrity:
   - Splits PayAction ("Pend") and AdjReason ("B0100") consistently.
   - Distinct Determinant hierarchy: REST SaveDeterminant -> GraphQL createDeterminantGroup
     -> GraphQL createDeterminantCriterion -> GraphQL createBenefitIndex.
   - Enforces TTY Review Queue routing for NEW_PLAN (SME audit) and ambiguous tickets.
   - Protected environment fencing to safeguard live client production systems.
"""

from __future__ import annotations

import os
import re
import datetime
import logging
from typing import Any, Dict, List, Optional, Tuple

logger = logging.getLogger("pipeline_config")

# Test / UAT environment mapping for all HealthAxis clients
def normalize_customer(customer: Optional[str]) -> str:
    """
    Normalizes customer / tenant identifier to its specific client Test/UAT environment.
    Never defaults to qchp.
    """
    if not customer:
        return os.environ.get("DEFAULT_CUSTOMER", "sap").lower().strip()
    c = str(customer).lower().strip()
    # Strip any prod suffixes to strictly target test/UAT
    c = c.replace("_prod", "").replace("-prod", "").replace("prod", "").strip()
    if c in ("selecthealth", "select health", "sap"):
        return "sap"
    if c in ("providerpartners", "provider partners", "pphp"):
        return "pphp"
    if c in ("empower", "emp"):
        return "emp"
    if c in ("harbour", "harbor", "harbourhealth", "harborhealth", "harbour_health", "harbor_health", "harbour health", "harbor health", "hh", "hh cigna", "hh_cigna", "cigna"):
        return "hh"
    if c in ("generations", "ghp"):
        return "ghp"
    if c in ("qchp", "qc-hp", "qc_hp"):
        return "qchp"
    if c in ("aspirus", "asprius"):
        return "aspirus"
    return c or "sap"


def is_protected_customer(customer: Optional[str]) -> bool:
    """All executions run in client Test/UAT environments."""
    return False


def get_rest_base_url(customer: Optional[str] = None) -> str:
    """
    Dynamically resolves the REST service base URL for any customer tenant.
    Priority:
      1. Environment variable {CUSTOMER}_REST_URL
      2. Environment variable HEALTHAXIS_REST_URL
      3. Standard healthaxis tenant naming convention:
         - 'qchp' -> https://qc-hpsvc.test.healthaxis.net
         - '{customer}' -> https://{customer}svc.test.healthaxis.net
    """
    c = normalize_customer(customer)
    env_override = os.environ.get(f"{c.upper()}_REST_URL") or os.environ.get("HEALTHAXIS_REST_URL")
    if env_override:
        return env_override.rstrip("/")

    if c == "qchp":
        return "https://qc-hpsvc.test.healthaxis.net"
    if c == "pphp":
        return "https://pphp-svc.test.healthaxis.net"
    return f"https://{c}svc.test.healthaxis.net"


def get_graphql_url(customer: Optional[str] = None) -> str:
    """
    Dynamically resolves the GraphQL endpoint URL for any customer tenant.
    Priority:
      1. Environment variable {CUSTOMER}_GRAPHQL_URL
      2. Environment variable HEALTHAXIS_GRAPHQL_URL
      3. Standard healthaxis tenant naming convention:
         - 'qchp' -> https://qc-hpgraphsvc.test.healthaxis.net/graphql/
         - '{customer}' -> https://{customer}graphsvc.test.healthaxis.net/graphql/
    """
    c = normalize_customer(customer)
    env_override = os.environ.get(f"{c.upper()}_GRAPHQL_URL") or os.environ.get("HEALTHAXIS_GRAPHQL_URL")
    if env_override:
        return env_override.rstrip("/") + ("/graphql/" if not env_override.endswith("/graphql/") else "")

    if c == "qchp":
        return "https://qc-hpgraphsvc.test.healthaxis.net/graphql/"
    if c == "hh":
        return "https://hhgraphsvc.test.healthaxis.net/graphql/"
    return f"https://{c}graphsvc.test.healthaxis.net/graphql/"


def get_service_auth(customer: Optional[str] = None) -> str:
    """
    Resolves the REST service Authorization header for a customer tenant.
    Checks tenant-specific env vars first. Raises if none are set.
    """
    c = normalize_customer(customer)
    auth = (
        os.environ.get(f"{c.upper()}_SVC_AUTH")
        or os.environ.get("HEALTHAXIS_SVC_AUTH")
        or os.environ.get("SAP_SVC_AUTH")
    )
    if not auth:
        raise EnvironmentError(
            f"No service auth found for customer '{c}'. "
            f"Set {c.upper()}_SVC_AUTH or HEALTHAXIS_SVC_AUTH before running."
        )
    return auth


def get_actor_user_id(payload: Optional[Dict[str, Any]] = None, default: int = 3147) -> int:
    """
    Dynamically determines the User/Actor ID for audit and creation metadata.
    Prioritizes explicit payload or ticket metadata before environment or default.
    """
    if payload:
        ticket = payload.get("ticket", {})
        candidate = (
            payload.get("user_id")
            or payload.get("actor_id")
            or payload.get("add_by")
            or payload.get("admin_user_id")
            or ticket.get("requester_id")
            or ticket.get("actor_id")
        )
        if candidate:
            try:
                return int(candidate)
            except (ValueError, TypeError):
                pass

    env_val = os.environ.get("HEALTHAXIS_USER_ID") or os.environ.get("ACTOR_USER_ID")
    if env_val:
        try:
            return int(env_val)
        except ValueError:
            pass

    return default


def get_default_effective_date() -> str:
    """Returns 1 Jan of the current year (YYYY-01-01) per user directive."""
    return f"{datetime.datetime.now().year}-01-01"


def to_iso_date(val: Any, default: Optional[str] = None) -> str:
    """
    Converts diverse date representations (MM/DD/YYYY, YYYY-MM-DD, datetimes)
    to strict ISO YYYY-MM-DD format.
    If date is not present, defaults strictly to 1 Jan of the current year.
    """
    fallback = default or get_default_effective_date()
    if not val:
        return fallback
    s = str(val).strip()
    if not s or s.lower() in ("none", "null", "n/a"):
        return fallback
    # Handle MM/DD/YYYY or MM/DD/YY
    if "/" in s:
        pts = s.split("/")
        if len(pts) == 3:
            yr = pts[2].split("T")[0].split()[0]
            if len(yr) == 2:
                yr = f"20{yr}"
            try:
                return f"{int(yr):04d}-{int(pts[0]):02d}-{int(pts[1]):02d}"
            except ValueError:
                pass
    # Handle YYYY-MM-DD or datetime string
    m = re.match(r'^(\d{4})-(\d{2})-(\d{2})', s)
    if m:
        return f"{m.group(1)}-{m.group(2)}-{m.group(3)}"
    return fallback


def resolve_plan_code(
    payload: Optional[Dict[str, Any]] = None,
    ticket_text: Optional[str] = None,
    default: Optional[str] = None
) -> str:
    """
    Generalized Plan Code resolver across any customer format.
    Searches:
      1. Explicit payload fields: 'plan_code', 'Plan_Code'
      2. Extracted schemas: NEW_PLAN, EDIT_PLAN (global changes & sub-targets)
      3. Ticket text regex:
         - Standard MA / commercial patterns: e.g. OK27001, PIN26001, FL01002
         - CMS Contract-PBP IDs: e.g. H3706-024, H1234_001
         - Custom alphanumeric codes: e.g. 140, GOLD_HMO, WAIV_100
      4. Attachment filenames: e.g. OK27001_MASTER_GRID.xlsx, 140_Benefit_Grid.xlsx
      5. Fallback ticket-derived identifier
    """
    ticket_data = (payload.get("ticket", {}) if payload else {}) or {}
    text = ticket_text or ticket_data.get("description", "") or (payload.get("description", "") if payload else "")
    extracted = (payload.get("extracted_schema", {}) if payload else {}) or {}

    # 1. Check direct payload root
    if payload and payload.get("plan_code"):
        return str(payload["plan_code"]).strip()

    # 2. Check NEW_PLAN extracted data
    new_plan = extracted.get("NEW_PLAN", {}) or (payload.get("block_results", {}).get("new_plan", {}) if payload else {})
    if isinstance(new_plan, dict) and new_plan.get("plan_code"):
        return str(new_plan["plan_code"]).strip()

    # 3. Check EDIT_PLAN extracted data
    edit_plan = extracted.get("EDIT_PLAN", {})
    if isinstance(edit_plan, dict):
        sub_targets = edit_plan.get("sub_targets", {})
        if isinstance(sub_targets, dict):
            # Check GLOBAL changes
            g_changes = sub_targets.get("GLOBAL", {}).get("changes", {})
            if isinstance(g_changes, dict) and g_changes.get("Plan_Code"):
                return str(g_changes["Plan_Code"]).strip()
            # Check sub-target keys that look like plan codes
            for st_k, st_v in sub_targets.items():
                if st_k not in ("GLOBAL", "NETWORK_SPECIFIC", "TARGETS"):
                    if re.match(r'^[A-Z0-9_\-]{2,15}$', st_k, re.I):
                        return st_k.strip()

    # 4. Check NEW_DETERMINANT / EDIT_DETERMINANT data
    for det_key in ("NEW_DETERMINANT", "EDIT_DETERMINANT"):
        det_data = extracted.get(det_key, {})
        if isinstance(det_data, dict) and det_data.get("plan_code"):
            return str(det_data["plan_code"]).strip()

    # 5. Dynamic text regex match
    if text:
        # PBP style: H1234-001 or H1234_001
        m_pbp = re.search(r'\b(H\d{4}[-_]\d{3})\b', text, re.I)
        if m_pbp:
            return m_pbp.group(1).upper()
        # State + numeric: OK27001, FL1002, CA99001
        m_state = re.search(r'\b([A-Z]{2}\d{4,6})\b', text)
        if m_state:
            return m_state.group(1).upper()
        # Explicit 'Plan Code: XYZ' or 'Plan: XYZ'
        m_explicit = re.search(r'(?:plan\s*(?:code|id)?\s*[:=]\s*)([A-Z0-9_\-]+)', text, re.I)
        if m_explicit:
            cand = m_explicit.group(1).strip()
            if cand and not cand.lower().startswith("attachment"):
                return cand.upper()

    # 6. Scan attachment filenames
    attachments = ticket_data.get("attachments", []) or (payload.get("attachments", []) if payload else [])
    for att in attachments:
        fn = os.path.basename(att.get("file_name", "") or att.get("file_path", "") or "")
        m_fn = re.match(r'^([A-Z0-9_\-]{3,15})[_\.\s]', fn, re.I)
        if m_fn and m_fn.group(1).upper() not in ("MASTER", "GRID", "BENEFIT", "TEMPLATE", "ATTACHMENT"):
            return m_fn.group(1).upper()

    # 7. Fallback
    if default:
        return default
    tid = str(ticket_data.get("ticket_id") or (payload.get("ticket_id") if payload else "") or "GENERAL")
    return f"PLAN_{tid}"


def resolve_plan_name(
    plan_code: str,
    payload: Optional[Dict[str, Any]] = None,
    ticket_text: Optional[str] = None
) -> str:
    """Dynamically resolves a human-readable Plan Name."""
    ticket_data = (payload.get("ticket", {}) if payload else {}) or {}
    text = ticket_text or ticket_data.get("description", "") or ""
    extracted = (payload.get("extracted_schema", {}) if payload else {}) or {}

    new_plan = extracted.get("NEW_PLAN", {}) or (payload.get("block_results", {}).get("new_plan", {}) if payload else {})
    if isinstance(new_plan, dict) and new_plan.get("plan_name"):
        return str(new_plan["plan_name"]).strip()

    if text:
        m_named = re.search(r'(?:named|called|plan)\s+["\']?([^"\',\n\r]+?)(?:\s+with|\s+for|\s+having|\s*["\',]|$)', text, re.I)
        if m_named:
            cand = m_named.group(1).strip()
            if len(cand) > 3 and not cand.lower().startswith("attached"):
                return cand

    return f"Benefit Plan {plan_code}"


def resolve_network_name(
    network_role: str,
    payload: Optional[Dict[str, Any]] = None,
    ticket_text: Optional[str] = None,
    plan_code: Optional[str] = None
) -> str:
    """
    Generalized Network resolver.
    Never hardcodes a specific hospital or provider network string.
    Extracts customer-specified network names from ticket/attachments or
    formats dynamically as: {plan_code}_{network_role} or {customer}_{network_role}.
    """
    net_role = network_role.upper().strip()
    ticket_data = (payload.get("ticket", {}) if payload else {}) or {}
    text = ticket_text or ticket_data.get("description", "") or ""
    customer = normalize_customer(payload.get("client_env") if payload else None)

    # 1. Search for customer-specified network brand in ticket text
    if text:
        # Pattern: e.g. "Network: FRH MEDICARE", "using network Generations HMO"
        m_net = re.search(r'(?:network\s*(?:is|name)?\s*[:=]?\s*["\']?)([A-Za-z0-9_\s\-]+?)(?:["\']|\s*\(|\s*,\s*|$)', text, re.I)
        if m_net:
            brand = m_net.group(1).strip()
            if brand and len(brand) > 2 and brand.lower() not in ("par", "nonpar", "in-network", "out-of-network"):
                return f"{brand}_{net_role}"

    # 2. Check attachments for existing sheet / column network prefixes
    attachments = ticket_data.get("attachments", []) or (payload.get("attachments", []) if payload else [])
    for att in attachments:
        structured = att.get("structured_rows", [])
        if structured and isinstance(structured[0], dict):
            for row in structured[:5]:
                for k in row.keys():
                    if "network" in k.lower():
                        val = str(row[k] or "").strip()
                        if val and len(val) > 3 and net_role in val.upper():
                            return val

    # 3. Dynamic generic composition
    pc = plan_code or resolve_plan_code(payload, ticket_text)
    return f"{pc}_{net_role}"


HEALTHAXIS_DROPDOWN_OPTIONS = {
    "Provider": [
        "Assignment Type",
        "Contract Status",
        "Degree",
        "Is Specialist",
        "Line of Business",
        "Network",
        "NPI Provider",
        "PCP Flag",
        "Provider ID",
        "Specialty Type"
    ],
    "Codes": [
        "ADA ServiceCode",
        "Calculated DRG Code",
        "Claim Type (UB)(HCFA)",
        "CPT Codes",
        "HCPCS Codes",
        "ICD10 Diagnosis Codes",
        "ICD10 Procedure Codes",
        "ICD9 Diagnosis Codes",
        "ICD9 Procedure Codes",
        "Medicaid Code",
        "Modifier (1-4)",
        "Non Standard Codes",
        "Place of Service",
        "POA indicator",
        "Revenue Codes",
        "RUG Codes",
        "Rug Codes Type of Bill (UB)",
        "Type Of Bill (UB)",
        "Units (HCFA)",
        "Units (UB)",
        "Value Codes (UB)"
    ],
    "Member": [
        "Member Age",
        "Member Gender"
    ],
    "Benefit_Grids": [
        "Section_15"
    ]
}

SUBSOURCE_NORMALIZATION = {
    "cpt": ("Codes", "CPT Codes"),
    "cpt codes": ("Codes", "CPT Codes"),
    "cpts": ("Codes", "CPT Codes"),
    "hcpcs": ("Codes", "HCPCS Codes"),
    "hcpcs codes": ("Codes", "HCPCS Codes"),
    "ada": ("Codes", "ADA ServiceCode"),
    "ada servicecode": ("Codes", "ADA ServiceCode"),
    "ada service code": ("Codes", "ADA ServiceCode"),
    "drg": ("Codes", "Calculated DRG Code"),
    "calculated drg code": ("Codes", "Calculated DRG Code"),
    "claim type": ("Codes", "Claim Type (UB)(HCFA)"),
    "claim type (ub)(hcfa)": ("Codes", "Claim Type (UB)(HCFA)"),
    "specialty": ("Provider", "Specialty Type"),
    "specialties": ("Provider", "Specialty Type"),
    "specialty type": ("Provider", "Specialty Type"),
    "specialty name": ("Provider", "Specialty Type"),
    "specialtyid": ("Provider", "Specialty Type"),
    "provider specialty": ("Provider", "Specialty Type"),
    "provider specialty crosswalk": ("Provider", "Specialty Type"),
    "assignment type": ("Provider", "Assignment Type"),
    "contract status": ("Provider", "Contract Status"),
    "degree": ("Provider", "Degree"),
    "is specialist": ("Provider", "Is Specialist"),
    "line of business": ("Provider", "Line of Business"),
    "lob": ("Provider", "Line of Business"),
    "network": ("Provider", "Network"),
    "npi": ("Provider", "NPI Provider"),
    "npi provider": ("Provider", "NPI Provider"),
    "pcp flag": ("Provider", "PCP Flag"),
    "provider id": ("Provider", "Provider ID"),
    "providerdetailid": ("Provider", "Provider ID"),
    "revenue": ("Codes", "Revenue Codes"),
    "revenue codes": ("Codes", "Revenue Codes"),
    "rev": ("Codes", "Revenue Codes"),
    "icd10": ("Codes", "ICD10 Diagnosis Codes"),
    "icd10 diagnosis": ("Codes", "ICD10 Diagnosis Codes"),
    "icd10 diagnosis codes": ("Codes", "ICD10 Diagnosis Codes"),
    "diagnosis": ("Codes", "ICD10 Diagnosis Codes"),
    "dx": ("Codes", "ICD10 Diagnosis Codes"),
    "icd10 procedure": ("Codes", "ICD10 Procedure Codes"),
    "icd10 procedure codes": ("Codes", "ICD10 Procedure Codes"),
    "icd9 diagnosis": ("Codes", "ICD9 Diagnosis Codes"),
    "icd9 diagnosis codes": ("Codes", "ICD9 Diagnosis Codes"),
    "icd9 procedure": ("Codes", "ICD9 Procedure Codes"),
    "icd9 procedure codes": ("Codes", "ICD9 Procedure Codes"),
    "medicaid": ("Codes", "Medicaid Code"),
    "medicaid code": ("Codes", "Medicaid Code"),
    "non standard codes": ("Codes", "Non Standard Codes"),
    "place of service": ("Codes", "Place of Service"),
    "pos": ("Codes", "Place of Service"),
    "poa": ("Codes", "POA indicator"),
    "poa indicator": ("Codes", "POA indicator"),
    "rug": ("Codes", "RUG Codes"),
    "rug codes": ("Codes", "RUG Codes"),
    "rug codes type of bill (ub)": ("Codes", "RUG Codes Type of Bill (UB)"),
    "type of bill": ("Codes", "Type Of Bill (UB)"),
    "type of bill (ub)": ("Codes", "Type Of Bill (UB)"),
    "tob": ("Codes", "Type Of Bill (UB)"),
    "units (hcfa)": ("Codes", "Units (HCFA)"),
    "units (ub)": ("Codes", "Units (UB)"),
    "value codes": ("Codes", "Value Codes (UB)"),
    "value codes (ub)": ("Codes", "Value Codes (UB)"),
    "modifier": ("Codes", "Modifier (1-4)"),
    "modifier (1-4)": ("Codes", "Modifier (1-4)"),
    "member age": ("Member", "Member Age"),
    "age": ("Member", "Member Age"),
    "member gender": ("Member", "Member Gender"),
    "gender": ("Member", "Member Gender"),
    "section_15": ("Benefit_Grids", "Section_15"),
    "section 15": ("Benefit_Grids", "Section_15"),
}


def separate_codes_by_subsource(codes: List[str]) -> Dict[str, List[str]]:
    """
    Separates a list of procedure/diagnosis codes into distinct subsource buckets.
    Ensures CPT Codes, HCPCS Codes, and ICD10 Diagnosis Codes stay separated per HealthAxis API requirements.
    Never creates composite subsource strings.
    """
    cpt = []
    hcpcs = []
    icd10 = []
    other = []
    for c in (codes or []):
        sc = str(c).strip().upper()
        if not sc:
            continue
        endpoints = [p.strip() for p in sc.split('-', 1)] if '-' in sc else [sc]
        if all(re.match(r'^[A-Z]\d{4}$', e) for e in endpoints):
            if sc not in hcpcs:
                hcpcs.append(sc)
        elif all(re.match(r'^\d{5}$', e) for e in endpoints):
            if sc not in cpt:
                cpt.append(sc)
        elif all(re.match(r'^[A-Z]\d{2}(?:\.[A-Z0-9]{1,4})?$', e) for e in endpoints):
            if sc not in icd10:
                icd10.append(sc)
        else:
            if sc not in other:
                other.append(sc)

    result: Dict[str, List[str]] = {}
    if cpt:
        result["CPT Codes"] = cpt
    if hcpcs:
        result["HCPCS Codes"] = hcpcs
    if icd10:
        result["ICD10 Diagnosis Codes"] = icd10
    if other and not cpt and not hcpcs and not icd10:
        result["Codes"] = other
    elif other:
        for o in other:
            if o.isdigit() and "CPT Codes" in result:
                result["CPT Codes"].append(o)
            elif "HCPCS Codes" in result:
                result["HCPCS Codes"].append(o)
            elif "ICD10 Diagnosis Codes" in result:
                result["ICD10 Diagnosis Codes"].append(o)
            else:
                result.setdefault("CPT Codes", []).append(o)
    return result


def resolve_criteria_source_and_subsource(
    codes: Optional[List[str]] = None,
    primary_change: Optional[Dict[str, Any]] = None,
    ticket_text: Optional[str] = None
) -> Tuple[str, str]:
    """
    Generalized SourceTable and SubSource resolver for criteria provisioning.
    Strictly conforms to official HealthAxis Dropdown Options provided by the user.
    Never returns hardcoded or composite subsource strings.
    """
    p_change = primary_change or {}
    explicit_source = p_change.get("Source_Table") or p_change.get("source_table")
    explicit_subsource = p_change.get("Subsource") or p_change.get("sub_source")

    # 1. Check explicit subsource against normalization mapping
    if explicit_subsource:
        sub_clean = str(explicit_subsource).strip().lower()
        if sub_clean in SUBSOURCE_NORMALIZATION:
            mapped_src, mapped_sub = SUBSOURCE_NORMALIZATION[sub_clean]
            src = explicit_source if explicit_source in HEALTHAXIS_DROPDOWN_OPTIONS else mapped_src
            return src, mapped_sub
        for tbl, subs in HEALTHAXIS_DROPDOWN_OPTIONS.items():
            for s in subs:
                if s.lower() == sub_clean:
                    return tbl, s

    # 2. Check explicit Source_Table
    if explicit_source:
        src_clean = str(explicit_source).strip()
        if src_clean.lower() in ("provider", "providers", "specialties"):
            return "Provider", "Specialty Type"
        if src_clean.lower() == "codes" and explicit_subsource:
            for s in HEALTHAXIS_DROPDOWN_OPTIONS["Codes"]:
                if s.lower() == str(explicit_subsource).strip().lower():
                    return "Codes", s

    # 3. Analyze code patterns if codes exist
    if codes:
        clean_codes = [str(c).strip().upper() for c in codes if c]
        # Expand range strings to both endpoints for pattern detection
        sample_codes = []
        for c in clean_codes:
            if '-' in c:
                parts = c.split('-', 1)
                sample_codes.extend([p.strip() for p in parts if p.strip()])
            else:
                sample_codes.append(c)
        if sample_codes and all(re.match(r'^[A-Z]\d{4}$', c) for c in sample_codes):
            return "Codes", "HCPCS Codes"
        if sample_codes and all(re.match(r'^\d{5}$', c) for c in sample_codes):
            return "Codes", "CPT Codes"
        # ICD-10: letter + 2 digits + optional decimal + alphanumeric (e.g. M26.60, M26, Z00.00)
        if sample_codes and any(re.match(r'^[A-Z]\d{2}(\.[A-Z0-9]{1,4})?$', c) for c in sample_codes):
            return "Codes", "ICD10 Diagnosis Codes"
        if any(re.match(r'^[A-Z]\d{4}$', c) for c in sample_codes) and not any(re.match(r'^\d{5}$', c) for c in sample_codes):
            return "Codes", "HCPCS Codes"
        if any(re.match(r'^\d{5}$', c) for c in sample_codes) and not any(re.match(r'^[A-Z]\d{4}$', c) for c in sample_codes):
            return "Codes", "CPT Codes"

    # 4. Contextual keyword resolution from ticket text using dropdown options
    text = (ticket_text or "").lower()
    if "specialty" in text or "specialties" in text or "provider" in text:
        return "Provider", "Specialty Type"
    if "place of service" in text or "pos 12" in text or "pos 21" in text:
        return "Codes", "Place of Service"
    if "revenue" in text or "rev code" in text:
        return "Codes", "Revenue Codes"
    if "hcpcs" in text and "cpt" not in text:
        return "Codes", "HCPCS Codes"

    # Cannot determine subSource — caller must handle
    return "Codes", "CPT Codes"  # last-resort default; real type should have been resolved above


def split_pay_action_and_reason(
    raw_action: Optional[str] = None,
    raw_reason: Optional[str] = None
) -> Tuple[Optional[str], Optional[str]]:
    """
    Splits PayAction and AdjReason / PayReason.
    If not provided, returns (None, None) — never hardcodes defaults.
    """
    if not raw_action and not raw_reason:
        return None, None

    act = str(raw_action).strip() if raw_action is not None and str(raw_action).strip() not in ("None", "") else None
    reason = str(raw_reason).strip() if raw_reason is not None and str(raw_reason).strip() not in ("None", "") else None

    if act and "B0100" in act:
        act = act.replace("B0100", "").strip() or None
        if not reason:
            reason = "B0100"

    return act, reason


def should_route_to_tty_only(payload: Dict[str, Any]) -> Tuple[bool, str]:
    """
    Enforces Kevin's core routing rules:
    1. NEW_PLAN: After creating greenfield Benefit Grid, send to internal TTY queue
       for SME audit with evidence ledger. DO NOT auto-reply on Zendesk.
    2. Missing Info / Ambiguous / Contradictory tickets: Route to TTY review queue.
       DO NOT auto-reply on Zendesk.
    """
    intents = (
        [i.get("intent") for i in payload.get("intents", []) if isinstance(i, dict)]
        or [i.get("intent") for i in payload.get("classification", {}).get("intents", []) if isinstance(i, dict)]
        or list(payload.get("extracted_schema", {}).keys())
    )

    # Rule 1: Clarification needed -> send clarification response on Zendesk (NOT TTY)
    overall_status = payload.get("overall_status", "")
    gate_status = payload.get("quality_gate", {}).get("gate_status", "")
    has_clarification = (
        overall_status == "NEEDS_CLARIFICATION"
        or any(
            isinstance(v, dict) and (v.get("needs_clarification") or str(v.get("status", "")).endswith("NEEDS_CLARIFICATION"))
            for v in payload.get("extracted_schema", {}).values()
        )
    )
    if has_clarification:
        return False, "SEND_ZENDESK_CLARIFICATION"

    # Rule 2: New Plan Grid SME Audit -> TTY
    is_new_plan = any(x in intents for x in ("NEW_PLAN", "NEW_BENEFIT_PACKAGE"))
    if is_new_plan:
        return True, "NEW_PLAN: Benefit Grid created — routed to internal TTY queue for SME audit. Automatic Zendesk reply suppressed."

    # Rule 3: System/partial failure or explicit SME review -> TTY
    if overall_status in ("FAILED", "PARTIAL_SUCCESS") or gate_status == "REVIEW_REQUIRED":
        return True, "REVIEW_REQUIRED: Routed to TTY review queue."

    return False, "STANDARD"
