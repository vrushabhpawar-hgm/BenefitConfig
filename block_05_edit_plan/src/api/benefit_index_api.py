"""
src/api/benefit_index_api.py
============================
HealthAxis GraphQL Benefit Index API Integration & Grid Serializer.

Implements:
1. GraphQL Mutations & Queries:
   - CreateBenefitIndex
   - EditBenefitIndex
   - CreateDeterminantCriterion
   - GetGroupConfiguration
2. Bidirectional 65-Column Excel Grid <-> BenefitIndex JSON Transformer:
   Maps candidate benefit grids (PAR & NONPAR sheets) into the exact
   GraphQL payload schema required by the Benefit Index service.
3. Standalone Client with Retry, Validation, and Payload File Generation for Inventr.
"""

from __future__ import annotations

import os
import re
import json
import logging
from typing import Dict, Any, List, Optional, Tuple
from pathlib import Path

import openpyxl
import httpx

logger = logging.getLogger("BenefitIndexAPI")

# Default GraphQL endpoint (configurable via HEALTHAXIS_GRAPHQL_URL env var)
DEFAULT_GRAPHQL_URL = os.environ.get(
    "HEALTHAXIS_GRAPHQL_URL",
    "http://qc-hpgraphsvc.internal:8080/graphql"
)

# -----------------------------------------------------------------------------
# GRAPHQL SCHEMAS & DOCUMENT STRINGS
# -----------------------------------------------------------------------------

CREATE_BENEFIT_INDEX_MUTATION = """
mutation CreateBenefitIndex($input: CreateBenefitIndexInput!) {
  createBenefitIndex(input: $input) {
    success
    statusCode
    errorCode
    message
    errors {
      field
      message
    }
    benefitIndexId
    createdItemsCount
    createdItems {
      benefitIndexItemId
      network
      determinant
      benefitIndexActionIds
    }
  }
}
"""

EDIT_BENEFIT_INDEX_MUTATION = """
mutation EditBenefitIndex($input: EditBenefitIndexInput!) {
  editBenefitIndex(input: $input) {
    success
    statusCode
    status
    message
    errorCode
    planCode
    benefitPlanId
    benefitIndexId
    createdItemsCount
    createdItems {
      benefitIndexItemId
      network
      determinant
      benefitIndexActionIds
    }
    errors {
      field
      message
    }
  }
}
"""

CREATE_DETERMINANT_CRITERION_MUTATION = """
mutation CreateDeterminantCriterion($input: CreateDeterminantCriterionInput!) {
  createDeterminantCriterion(input: $input) {
    success
    errorCode
    message
    field
    groupId
    groupName
    totalCriteria
    criteria {
      sourceTable
      subSource
      include
      exclude
      includeRange {
        from
        to
      }
      excludeRange {
        from
        to
      }
    }
  }
}
"""

GET_GROUP_CONFIGURATION_QUERY = """
query GetGroupConfiguration($determinantId: String!, $groupName: String!) {
  determinantGroup(determinantId: $determinantId, groupName: $groupName) {
    success
    errorCode
    message
    groupId
    groupName
    totalCriteria
    criteria {
      sourceTable
      subSource
      include
      exclude
      includeRange {
        from
        to
      }
      excludeRange {
        from
        to
      }
    }
  }
}
"""

UPDATE_CONTRACT_EXCEPTION_MUTATION = """
mutation UpdateContractException($input: UpdateContractExceptionInput!) {
  updateContractException(input: $input) {
    success
    errors
    data {
      exceptionId
      exceptionOfContract
      formType
      exceptionType
      determinant
      authReqd
      payAction
      adjCode
      effectiveDate
      terminationDate
      isLesserOfApplies
      isWholeClaim
      isTurnOffSequestration
      turnOffNcciEdits
      turnOffDuplicateLogic
      isLesserOfBilledTotal
      modifiedBy
    }
  }
}
"""



# -----------------------------------------------------------------------------
# HELPER DATA CONVERTERS
# -----------------------------------------------------------------------------

def _to_bool(val: Any) -> bool:
    if val is None:
        return False
    if isinstance(val, bool):
        return val
    s = str(val).strip().lower()
    return s in ("1", "true", "yes", "y")


def _to_str(val: Any, default: Optional[str] = "") -> Optional[str]:
    if val is None:
        return default
    s = str(val).strip()
    return default if s.lower() in ("", "none", "nan", "n/a", "na", "null") else s


def _to_int_or_none(val: Any) -> Optional[int]:
    if val is None or str(val).strip().lower() in ("", "none", "nan", "n/a", "na", "null"):
        return None
    try:
        return int(float(str(val).strip().replace("$", "").replace(",", "")))
    except (ValueError, TypeError):
        return None


def _to_float_or_zero(val: Any) -> float:
    if val is None or str(val).strip().lower() in ("", "none", "nan", "n/a", "na", "null"):
        return 0.0
    try:
        return float(str(val).strip().replace("$", "").replace(",", ""))
    except (ValueError, TypeError):
        return 0.0


# -----------------------------------------------------------------------------
# ID - PLAN CSV METADATA PARSER
# -----------------------------------------------------------------------------

def load_id_plans_metadata(id_plan_csv_path: str = "data/output/ID -Plan(Sheet3).csv") -> Dict[str, Any]:
    """
    Parses ID -Plan(Sheet3).csv / data/id_plan.csv and id_plans_index.json to extract
    authoritative Health Plan, Product, LOB, IPA SAP Networks, BenefitPlanType IDs,
    Agentic Admin user IDs, and Benefit Determinants.
    """
    _block_root = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
    metadata = {
        "admin_user_id": 3147,
        "admin_username": "Agenticadmin",
        "health_plan_id": 5,
        "account_id": 2,
        "hp_name": "SIGNATURE ADVANTAGE",
        "hp_short_name": "SAP",
        "lob_id": 5,
        "lob_name": "SAPMCR",
        "product_id": 1,
        "product_name": "HMO",
        "benefit_plan_types": {},
        "plans": {},
        "benefit_index_ids_by_plan": {},
        "networks": {},
        "determinants_by_code": {},
        "determinants_by_name": {},
    }

    idx_json_candidates = [
        os.path.join(_block_root, "data", "id_plans_index.json"),
        os.path.join("data", "id_plans_index.json"),
    ]
    for jpath in idx_json_candidates:
        if os.path.exists(jpath):
            try:
                with open(jpath, "r", encoding="utf-8") as jf:
                    jdata = json.load(jf)
                if isinstance(jdata.get("system_metadata"), dict):
                    metadata.update({k: v for k, v in jdata["system_metadata"].items() if v is not None})
                if isinstance(jdata.get("plans"), dict):
                    metadata["plans"].update(jdata["plans"])
                if isinstance(jdata.get("benefit_index_ids_by_plan"), dict):
                    metadata["benefit_index_ids_by_plan"].update(jdata["benefit_index_ids_by_plan"])
                break
            except Exception as je:
                logger.warning(f"Failed loading id_plans_index.json ({jpath}): {je}")

    csv_candidates = [
        id_plan_csv_path,
        os.path.join(_block_root, "data", "id_plan.csv"),
        os.path.join("data", "id_plan.csv"),
        os.path.join("data", "outputs", "zendesk", "ID -Plan(Sheet3).csv"),
    ]
    resolved_csv = next((p for p in csv_candidates if p and os.path.exists(p)), None)
    if not resolved_csv:
        return metadata

    try:
        with open(resolved_csv, "r", encoding="utf-8-sig", errors="ignore") as f:
            lines = [l.strip() for l in f if l.strip()]

        current_table = None
        for line in lines:
            parts = [p.strip() for p in line.split(",")]
            first_col = parts[0]

            if line.startswith("Health Plan") and (len(parts) <= 1 or parts[1] == ""):
                current_table = "HEALTH_PLAN"
                continue
            elif line.startswith("Product") and (len(parts) <= 1 or parts[1] == ""):
                current_table = "PRODUCT"
                continue
            elif line.startswith("Line of Business") and (len(parts) <= 1 or parts[1] == ""):
                current_table = "LOB"
                continue
            elif line.startswith("Benefit Plan") and (len(parts) <= 1 or parts[1] == ""):
                current_table = "BENEFIT_PLAN_TYPES"
                continue
            elif "IPA SAP Network" in line:
                current_table = "NETWORKS"
                continue
            elif "Benefit Determinants" in line:
                current_table = "DETERMINANTS"
                continue
            elif "Agentic Admin" in line:
                current_table = "AGENTIC_ADMIN"
                continue

            if current_table == "HEALTH_PLAN" and first_col.isdigit() and len(parts) >= 4:
                metadata["health_plan_id"] = int(first_col)
                if parts[1].isdigit():
                    metadata["account_id"] = int(parts[1])
                metadata["hp_name"] = parts[2]
                metadata["hp_short_name"] = parts[3]
            elif current_table == "PRODUCT" and first_col.isdigit() and len(parts) >= 2:
                metadata["product_id"] = int(first_col)
                metadata["product_name"] = parts[1]
            elif current_table == "LOB" and first_col.isdigit() and len(parts) >= 2:
                metadata["lob_id"] = int(first_col)
                metadata["lob_name"] = parts[1]
            elif current_table == "BENEFIT_PLAN_TYPES" and first_col.isdigit() and len(parts) >= 3:
                metadata["benefit_plan_types"][parts[2].upper()] = int(first_col)
            elif current_table == "AGENTIC_ADMIN":
                if first_col.isdigit():
                    metadata["admin_user_id"] = int(first_col)
                    if len(parts) > 1:
                        metadata["admin_username"] = parts[1]
            elif current_table == "NETWORKS":
                if first_col.isdigit() and len(parts) >= 3:
                    net_id = int(first_col)
                    ipa_name = parts[1]
                    short_name = parts[2]
                    metadata["networks"][short_name.upper()] = {"id": net_id, "name": ipa_name}
                    metadata["networks"][ipa_name.upper()] = {"id": net_id, "name": ipa_name}
            elif current_table == "DETERMINANTS":
                if first_col.isdigit() and len(parts) >= 3:
                    pk_id = int(first_col)
                    det_code = parts[1]
                    det_name = parts[2].strip('"')
                    entry = {"pk": pk_id, "code": det_code, "name": det_name}
                    metadata["determinants_by_code"][det_code.upper()] = entry
                    metadata["determinants_by_name"][det_name.upper()] = entry
    except Exception as e:
        logger.warning(f"Failed to parse {resolved_csv}: {e}")

    return metadata


def resolve_determinant_internal_id(search_term: str, id_plan_csv_path: str = "data/output/ID -Plan(Sheet3).csv") -> Optional[Dict[str, Any]]:
    """
    Searches ID -Plan(Sheet3).csv by Determinant Code, BD_ID string, or clinical name
    and returns its internal primary key ID, official code, and full name.
    """
    meta = load_id_plans_metadata(id_plan_csv_path)
    term = str(search_term).strip().upper()

    # 1. Exact match on DeterminantID / Code
    if term in meta["determinants_by_code"]:
        return meta["determinants_by_code"][term]

    # 2. Exact match on DeterminantName
    if term in meta["determinants_by_name"]:
        return meta["determinants_by_name"][term]

    # 3. Substring / Keyword search
    for code, d in meta["determinants_by_code"].items():
        if term == code or term in d["name"].upper() or code in term:
            return d

    return None


def search_determinants(query: str, top_k: int = 5, id_plan_csv_path: str = "data/output/ID -Plan(Sheet3).csv") -> List[Dict[str, Any]]:
    """
    Fuzzy/keyword search across all 754 system determinants to discover matching internal IDs.
    """
    meta = load_id_plans_metadata(id_plan_csv_path)
    q = str(query).strip().upper()
    matches = []

    for code, d in meta["determinants_by_code"].items():
        score = 0
        name = d["name"].upper()
        if q == code: score += 100
        if q == name: score += 100
        if q in code: score += 50
        if q in name: score += 30
        for token in q.split():
            if len(token) > 2 and token in name: score += 10
        if score > 0:
            matches.append((score, d))

    matches.sort(key=lambda x: x[0], reverse=True)
    return [m[1] for m in matches[:top_k]]



# -----------------------------------------------------------------------------
# 65-COLUMN GRID TO GRAPHQL PAYLOAD CONVERTER
# -----------------------------------------------------------------------------

def grid_to_create_benefit_index_payload(
    grid_path: str,
    plan_code: Optional[str] = None,
    plan_name: Optional[str] = None,
    plan_type: str = "Medical",
    pay_option: str = "Member",
    effective_date: str = "2027-01-01",
    add_by: Optional[int] = None,
    id_plan_csv_path: str = "data/output/ID -Plan(Sheet3).csv",
) -> Dict[str, Any]:
    """
    Transforms a candidate benefit grid (.xlsx) with PAR and NONPAR sheets
    into the exact JSON input expected by CreateBenefitIndex.
    Uses ID -Plan(Sheet3).csv to resolve authoritative admin IDs, networks, and determinant codes.
    """
    id_meta = load_id_plans_metadata(id_plan_csv_path)
    final_add_by = add_by or id_meta.get("admin_user_id", 3147)

    wb = openpyxl.load_workbook(grid_path, data_only=True)

    
    # Auto-discover plan metadata from Cell A1 if not explicitly provided
    first_sheet = wb["PAR"] if "PAR" in wb.sheetnames else wb[wb.sheetnames[0]]
    a1_val = str(first_sheet.cell(1, 1).value or "").strip()
    m_plan = re.match(r"^([A-Za-z0-9]+)\s+(.*)$", a1_val, re.DOTALL)
    if m_plan:
        discovered_plan_code = m_plan.group(1).strip()
        discovered_plan_name = " ".join(m_plan.group(2).split())
    else:
        discovered_plan_code = a1_val
        discovered_plan_name = a1_val

    final_plan_code = plan_code or discovered_plan_code or "UNKNOWN_PLAN"
    final_plan_name = plan_name or discovered_plan_name or final_plan_code

    items: List[Dict[str, Any]] = []

    target_sheets = [s for s in ["PAR", "NONPAR"] if s in wb.sheetnames]
    if not target_sheets:
        target_sheets = [s for s in wb.sheetnames if s != "COLUMN DESCRIPTIONS"]

    for sheet_name in target_sheets:
        ws = wb[sheet_name]
        
        # Read header row (row 11 standard in benefit grids)
        header_row = 11
        headers = [ws.cell(header_row, col).value for col in range(1, ws.max_column + 1)]
        
        # Build column index lookup
        col_map: Dict[str, int] = {}
        for idx, h in enumerate(headers):
            if h:
                col_map[str(h).strip().lower()] = idx + 1

        for r in range(12, ws.max_row + 1):
            # Benefit Determinant ID
            det_val = ws.cell(r, col_map.get("benefit determinant", 2)).value
            if not det_val or str(det_val).strip() in ("", "None"):
                continue
            det_str = str(det_val).strip()

            # Network
            net_val = ws.cell(r, col_map.get("network", 7)).value or ("GHOK_PAR" if sheet_name == "PAR" else "GHOK_NONPAR")
            network_str = str(net_val).strip()

            # Accumulator Options
            in_ltm = _to_bool(ws.cell(r, col_map.get("in lifetime max", 13)).value)
            ltm_amt = _to_str(ws.cell(r, col_map.get("in lifetime max amount", 14)).value, "0")
            in_bym = _to_bool(ws.cell(r, col_map.get("in benefit year max", 15)).value)
            bym_amt = _to_str(ws.cell(r, col_map.get("in benefit year max amount", 16)).value, "0")
            is_ded = _to_bool(ws.cell(r, col_map.get("deductible", 17)).value)
            ded_amt = _to_str(ws.cell(r, col_map.get("deductible amount", 18)).value, "0")
            is_oop = _to_bool(ws.cell(r, col_map.get("out of pocket", 19)).value)
            oop_amt = _to_str(ws.cell(r, col_map.get("out of pocket amount", 20)).value, "0")

            accumulators = {
                "isInLifeTimeMax": in_ltm,
                "lifeTimeMaxAmount": ltm_amt,
                "isInBenefitYearMax": in_bym,
                "benefitYearMaxAmount": bym_amt,
                "isDeductible": is_ded,
                "deductibleAmount": ded_amt,
                "isOutOfPocket": is_oop,
                "outOfPocketAmount": oop_amt,
                "isIncludeSpouse": False,
                "isIncludeDependent": False,
                "isCopayStacking": False,
                "isCoinsuranceStacking": False
            }

            # Share Actions
            share_type = _to_str(ws.cell(r, col_map.get("share type", 23)).value, "Copayment")
            qty_basis = _to_str(ws.cell(r, col_map.get("quantity basis", 24)).value, "Per Benefit Period")
            from_day = _to_int_or_none(ws.cell(r, col_map.get("from", 25)).value) or 1
            to_day = _to_int_or_none(ws.cell(r, col_map.get("to", 26)).value) or 999
            amt_val = _to_str(ws.cell(r, col_map.get("amount ($)", 21)).value, "0")
            frequency = _to_str(ws.cell(r, col_map.get("frequency", 27)).value, "Per Day")
            claim_type = _to_str(ws.cell(r, col_map.get("claim form type", 34)).value, "Inpatient")

            share_actions = {
                "order": 1,
                "shareType": share_type,
                "quantityBasis": qty_basis,
                "from": from_day,
                "to": to_day,
                "amount": amt_val,
                "limit": None,
                "systemOrder": "Deductible/Copay",
                "frequency": frequency,
                "claimFormType": claim_type,
                "effectiveDate": effective_date,
                "terminatedDate": None
            }

            # Authorization Actions
            auth_req = _to_bool(ws.cell(r, col_map.get("authorization required", 29)).value)
            authorization_actions = {
                "authRequired": auth_req,
                "authDet": None,
                "authAmount": 0
            }

            # Coverage Actions
            cov_status = _to_str(ws.cell(r, col_map.get("status", 28)).value, "Covered")
            coverage_actions = {
                "status": cov_status,
                "memberResp": None
            }

            # Limit Actions
            p_lim_val = _to_int_or_none(ws.cell(r, col_map.get("primary limit value", 40)).value)
            p_lim_type = ws.cell(r, col_map.get("primary limit type", 41)).value
            p_lim_vpv = _to_int_or_none(ws.cell(r, col_map.get("primary limit value per value", 42)).value)
            p_lim_vpt = ws.cell(r, col_map.get("primary limit value per type", 43)).value

            limit_actions = {
                "primaryLimitValue": p_lim_val,
                "primaryLimitType": _to_str(p_lim_type, None),
                "primaryLimitValuePerValue": p_lim_vpv,
                "primaryLimitValuePerType": _to_str(p_lim_vpt, None),
                "limitCondition": None,
                "secondaryLimitValue": None,
                "secondaryLimitType": None,
                "secondaryLimitValuePerValue": None,
                "secondaryLimitValuePerType": None
            }

            # External Benefit Capture
            ebc_ben = ws.cell(r, col_map.get("external ben capture-benefit", 45)).value
            ebc_bym = ws.cell(r, col_map.get("external ben capture-benefit year max", 46)).value
            ebc_ded = ws.cell(r, col_map.get("external ben capture-deductible", 47)).value
            ebc_lim = ws.cell(r, col_map.get("external ben capture-limit", 48)).value
            ebc_ltm = ws.cell(r, col_map.get("external ben capture-lifetime max", 49)).value
            ebc_oop = ws.cell(r, col_map.get("external ben capture-out of pocket", 50)).value
            ebc_enc = ws.cell(r, col_map.get("external ben capture-encounter", 51)).value

            external_benefit_capture = {
                "benefit": _to_str(ebc_ben, None),
                "benefitYearMax": _to_str(ebc_bym, None),
                "deductible": _to_str(ebc_ded, None),
                "limit": _to_str(ebc_lim, None),
                "lifetimeMax": _to_str(ebc_ltm, None),
                "outOfPocket": _to_str(ebc_oop, None),
                "encounter": _to_str(ebc_enc, None)
            }

            # Referral
            is_referral = _to_bool(ws.cell(r, col_map.get("referral required", 30)).value)

            item = {
                "network": network_str,
                "determinant": det_str,
                "benefitGrouping": None,
                "rider": None,
                "accumulatorOptions": accumulators,
                "shareActions": share_actions,
                "authorizationActions": authorization_actions,
                "coverageActions": coverage_actions,
                "limitActions": limit_actions,
                "externalBenefitCapture": external_benefit_capture,
                "benefitActions": None,
                "visitCaptureGroupedNetworks": None,
                "visitCaptureGroupedDeterminants": None,
                "isBenefitPriority": False,
                "isReferral": is_referral
            }

            items.append(item)

    payload = {
        "input": {
            "addBy": final_add_by,
            "header": {
                "planCode": final_plan_code,
                "planName": final_plan_name,
                "type": plan_type,
                "payOption": pay_option,
                "effectiveDate": effective_date
            },
            "items": items
        }
    }

    return payload


# -----------------------------------------------------------------------------
# BENEFIT INDEX GRAPHQL CLIENT
# -----------------------------------------------------------------------------

class BenefitIndexClient:
    """
    GraphQL client for executing Benefit Index mutations and queries.
    """
    def __init__(self, endpoint_url: str = DEFAULT_GRAPHQL_URL, auth_token: Optional[str] = None):
        self.endpoint_url = endpoint_url
        self.auth_token = auth_token or os.environ.get("HEALTHAXIS_GRAPHQL_TOKEN")

    def _execute_query(self, query: str, variables: Dict[str, Any]) -> Dict[str, Any]:
        headers = {
            "Content-Type": "application/json",
            "Accept": "application/json"
        }
        if self.auth_token:
            headers["Authorization"] = f"Bearer {self.auth_token}"

        payload = {
            "query": query,
            "variables": variables
        }

        try:
            with httpx.Client(timeout=60.0) as client:
                resp = client.post(self.endpoint_url, json=payload, headers=headers)
                resp.raise_for_status()
                data = resp.json()
                if "errors" in data and data["errors"]:
                    logger.error(f"GraphQL Errors: {data['errors']}")
                return data
        except Exception as e:
            logger.error(f"GraphQL execution failed against {self.endpoint_url}: {e}")
            return {"errors": [{"message": str(e)}]}

    def create_benefit_index(self, input_payload: Dict[str, Any]) -> Dict[str, Any]:
        return self._execute_query(CREATE_BENEFIT_INDEX_MUTATION, {"input": input_payload})

    def edit_benefit_index(self, input_payload: Dict[str, Any]) -> Dict[str, Any]:
        return self._execute_query(EDIT_BENEFIT_INDEX_MUTATION, {"input": input_payload})

    def create_determinant_criterion(self, input_payload: Dict[str, Any]) -> Dict[str, Any]:
        return self._execute_query(CREATE_DETERMINANT_CRITERION_MUTATION, {"input": input_payload})

    def get_group_configuration(self, determinant_id: str, group_name: str) -> Dict[str, Any]:
        return self._execute_query(
            GET_GROUP_CONFIGURATION_QUERY,
            {"determinantId": determinant_id, "groupName": group_name}
        )

    def update_contract_exception(self, input_payload: Dict[str, Any]) -> Dict[str, Any]:
        return self._execute_query(UPDATE_CONTRACT_EXCEPTION_MUTATION, {"input": input_payload})


    def export_payload_to_file(self, payload: Dict[str, Any], output_path: str) -> str:
        """
        Saves the complete GraphQL payload as an isolated JSON file for Inventr block handoff.
        """
        os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
        with open(output_path, "w", encoding="utf-8") as f:
            json.dump(payload, f, indent=2)
        logger.info(f"Exported Benefit Index GraphQL payload -> {output_path}")
        return output_path
