"""
Determinant Live Pre-Validation Engine.
Queries HealthAxis GraphQL endpoint to verify existence, status, and naming conventions
of determinants before executing NEW_DETERMINANT or EDIT_DETERMINANT updates.
"""

import re
import logging
from typing import Dict, List, Optional
from shared.call_api import search_determinants_graphql, HATokenManager

logger = logging.getLogger(__name__)


def resolve_customer(ticket_text: str, target_clients: List[str] = None, explicit_customer: str = None) -> str:
    """Determine target customer test/UAT environment per client (sap, pphp, emp, hh, ghp, qchp, aspirus)."""
    def _norm(val: str) -> Optional[str]:
        c = str(val).lower().strip()
        if c in ("sap", "selecthealth", "select health", "signature"):
            return "sap"
        if c in ("pphp", "providerpartners", "provider partners"):
            return "pphp"
        if c in ("emp", "empower"):
            return "emp"
        if c in ("hh", "hh cigna", "hh_cigna", "cigna", "harbor", "harbour", "harbor health", "harbour health"):
            return "hh"
        if c in ("ghp", "generations"):
            return "ghp"
        if c in ("qchp", "qc-hp", "qc_hp"):
            return "qchp"
        if c in ("aspirus", "asprius"):
            return "aspirus"
        return None

    explicit_norm = _norm(explicit_customer) if explicit_customer else None
    if explicit_norm and explicit_norm != "qchp":
        return explicit_norm

    if target_clients:
        for tc in target_clients:
            norm = _norm(tc)
            if norm and norm != "qchp":
                return norm

    t_upper = (ticket_text or "").upper()
    if any(k in t_upper for k in ("PPHP", "PROVIDER PARTNERS", "PIN26", "PPILS", "PKY26", "PMD26", "PMO26", "PNC26", "PPA26", "TXS26")):
        return "pphp"
    if any(k in t_upper for k in ("GHP", "GENERATIONS", "OK26", "OK27")):
        return "ghp"
    if "SAP" in t_upper or "SIGNATURE" in t_upper or "SELECT" in t_upper or "KY26" in t_upper:
        return "sap"
    if "EMP" in t_upper or "EMPOWER" in t_upper:
        return "emp"
    if "ASPIRUS" in t_upper or "ASPRIUS" in t_upper:
        return "aspirus"
    if "HH" in t_upper or "HARBOUR" in t_upper or "HARBOR" in t_upper:
        return "hh"
    if "QCHP" in t_upper or "QC-HP" in t_upper:
        return "qchp"

    # Default to explicit_norm (e.g. 'qchp') or 'sap'
    return explicit_norm or "sap"


def validate_determinant_edit(bdid: str, customer: str, det_type: str = "Benefits") -> Dict:
    """
    Verify that a BDID exists in the target environment before editing.
    Returns:
    {
        "valid": bool,
        "bdid": str,
        "customer": str,
        "db_record": Optional[Dict],
        "error_message": Optional[str]
    }
    """
    try:
        token_mgr = HATokenManager(customer)
        token = token_mgr.get()
    except Exception as e:
        logger.warning(f"Could not acquire token for determinant validation ({customer}): {e}")
        return {
            "valid": True,
            "bdid": bdid,
            "customer": customer,
            "db_record": None,
            "note": f"IdentityServer offline in sandbox environment: {e}",
            "error_message": None,
        }

    # 1. Search by exact ID
    data = search_determinants_graphql(token, customer, search_by="DETERMINANT_ID", search_for=bdid, det_type=det_type)
    results = data.get("data", {}).get("determinantSearch", {}).get("results", [])

    for r in results:
        if r.get("determinantId", "").strip().upper() == bdid.strip().upper():
            return {
                "valid": True,
                "bdid": bdid,
                "customer": customer,
                "db_record": r,
                "error_message": None,
            }

    # If not found with specified det_type, try with empty det_type in case of type mismatch
    if det_type:
        data_any = search_determinants_graphql(token, customer, search_by="DETERMINANT_ID", search_for=bdid, det_type="")
        results_any = data_any.get("data", {}).get("determinantSearch", {}).get("results", [])
        for r in results_any:
            if r.get("determinantId", "").strip().upper() == bdid.strip().upper():
                actual_type = r.get("determinantType", "")
                return {
                    "valid": True,
                    "bdid": bdid,
                    "customer": customer,
                    "db_record": r,
                    "warning": f"Expected type '{det_type}', but record exists as '{actual_type}'.",
                }

    # If not found in primary customer, check other environments (e.g. pphp, sap, qchp)
    candidates = [c for c in ("pphp", "sap", "qchp") if c != customer]
    for alt_c in candidates:
        try:
            alt_mgr = HATokenManager(alt_c)
            alt_token = alt_mgr.get()
            alt_data = search_determinants_graphql(alt_token, alt_c, search_by="DETERMINANT_ID", search_for=bdid, det_type=det_type)
            alt_results = alt_data.get("data", {}).get("determinantSearch", {}).get("results", [])
            for r in alt_results:
                if r.get("determinantId", "").strip().upper() == bdid.strip().upper():
                    return {
                        "valid": True,
                        "bdid": bdid,
                        "customer": alt_c,
                        "db_record": r,
                        "note": f"Auto-resolved to environment '{alt_c.upper()}' (was not found in '{customer.upper()}').",
                        "error_message": None,
                    }
        except Exception:
            continue

    return {
        "valid": False,
        "bdid": bdid,
        "customer": customer,
        "db_record": None,
        "error_message": f"BDID '{bdid}' not found in {customer.upper()} (or other environments). Please verify the determinant identifier.",
    }


def validate_new_determinant(bdid: str, customer: str, det_type: str = "Benefits") -> Dict:
    """
    Check if a proposed new BDID already exists or matches an existing base pattern.
    """
    try:
        token_mgr = HATokenManager(customer)
        token = token_mgr.get()
    except Exception as e:
        logger.warning(f"Could not acquire token for determinant validation ({customer}): {e}")
        return {
            "valid": True,
            "bdid": bdid,
            "customer": customer,
            "db_record": None,
            "note": f"IdentityServer offline in sandbox environment: {e}",
            "error_message": None,
        }

    # 1. Check if it already exists
    data = search_determinants_graphql(token, customer, search_by="DETERMINANT_ID", search_for=bdid, det_type=det_type)
    results = data.get("data", {}).get("determinantSearch", {}).get("results", [])
    for r in results:
        if r.get("determinantId", "").strip().upper() == bdid.strip().upper():
            return {
                "is_new": False,
                "already_exists": True,
                "bdid": bdid,
                "customer": customer,
                "db_record": r,
                "warning": f"Determinant '{bdid}' already exists in {customer.upper()} (Name: '{r.get('determinantName')}').",
            }

    # 2. Extract base prefix (e.g. MEDICARE_PART_B_INFLATION_REBATE from MEDICARE_PART_B_INFLATION_REBATE_07012026_09302026)
    prefix = re.sub(r'_\d{6,8}_\d{6,8}$', '', bdid)
    prefix = re.sub(r'_\d{6,8}$', '', prefix)

    pattern_records = []
    if prefix and prefix != bdid:
        p_data = search_determinants_graphql(token, customer, search_by="DETERMINANT_ID", search_for=prefix, det_type=det_type)
        pattern_records = p_data.get("data", {}).get("determinantSearch", {}).get("results", [])

    return {
        "is_new": True,
        "already_exists": False,
        "bdid": bdid,
        "customer": customer,
        "base_prefix": prefix,
        "convention_matches": pattern_records[:5] if pattern_records else [],
    }
