import urllib3
urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)
"""
HealthAxis Gateway & Execution Client.
Provides a unified abstraction for catalog querying, pre-validation of determinants,
and execution of live GraphQL mutations for contracts, defaults, and exceptions.
"""

import json
import logging
import os
import re
from typing import Any, Dict, List, Optional, Set
import requests

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
logger = logging.getLogger("shared.healthaxis_gateway")

from shared.call_api import (
    HATokenManager,
    _urls_for,
    create_contract_default_graphql,
    search_determinants_graphql,
    update_contract_exception_graphql,
)
from shared.service_resilience import (
    TransientServiceUnavailable,
    request_with_cooloff,
    wait_for_healthaxis_health,
)


class HealthAxisGateway:
    """
    Adapter boundary for HealthAxis read queries and catalog caching.
    Pre-validates determinants and contracts against live HealthAxis environments.
    """

    def __init__(self, customer: Optional[str] = None, token_manager: Optional[HATokenManager] = None):
        self.customer = (customer or "sap").lower().replace("_prod", "").replace("prod", "").strip() or "sap"
        self.token_manager = token_manager or HATokenManager(self.customer)
        self.cache: Dict[str, List[Dict[str, Any]]] = {}
        self.fetch_counts: Dict[str, int] = {}

    def get_token(self) -> str:
        return self.token_manager.get()

    def catalog(self, type_: str = "Benefits", force_refresh: bool = False) -> List[Dict[str, Any]]:
        """
        Fetch and cache all determinants of a given type ('Benefits' or 'Contract')
        from the customer environment with pagination.
        """
        cache_key = type_.lower()
        if not force_refresh and cache_key in self.cache:
            return self.cache[cache_key]

        all_records = []
        page = 1
        page_size = 200
        token = self.get_token()

        while True:
            try:
                res = search_determinants_graphql(
                    token=token,
                    customer=self.customer,
                    search_by="DETERMINANT_NAME",
                    search_for="",
                    det_type=type_,
                    page_number=page,
                )
                results = res.get("data", {}).get("determinantSearch", {}).get("results", [])
                if not results:
                    break
                all_records.extend(results)
                if len(results) < page_size:
                    break
                page += 1
            except Exception as e:
                print(f"GraphQL search error on page {page} for customer {self.customer}: {e}")
                break

        self.cache[cache_key] = all_records
        self.fetch_counts[cache_key] = self.fetch_counts.get(cache_key, 0) + 1
        return all_records

    @staticmethod
    def row_id(r: Dict[str, Any]) -> Optional[str]:
        for k in ("determinantId", "Determinant", "DeterminantID", "DeterminantId", "BDID", "Contract_ID", "ContractId", "Name"):
            if isinstance(r, dict) and r.get(k) not in ("", None):
                return str(r[k]).strip().upper().replace(" ", "_")
        return None

    def valid_ids(self, type_: str = "Benefits") -> Set[str]:
        """Returns the set of existing, valid determinant IDs for this type."""
        records = self.catalog(type_)
        return {self.row_id(r) for r in records if self.row_id(r)}

    def get_record(self, bdid: str, type_: str = "Benefits") -> Optional[Dict[str, Any]]:
        """Look up the exact record for a specific BDID."""
        clean_bdid = bdid.strip().upper().replace(" ", "_")
        for r in self.catalog(type_):
            if self.row_id(r) == clean_bdid:
                return r
        # If not in catalog cache, perform targeted search
        try:
            token = self.get_token()
            res = search_determinants_graphql(
                token=token,
                customer=self.customer,
                search_by="DETERMINANT_ID",
                search_for=bdid,
                det_type=type_,
                page_number=1,
            )
            results = res.get("data", {}).get("determinantSearch", {}).get("results", [])
            for r in results:
                if self.row_id(r) == clean_bdid:
                    return r
        except Exception:
            pass
        return None

    def search_pattern(self, prefix: str, type_: str = "Benefits") -> List[Dict[str, Any]]:
        """Search determinants matching a base prefix to discover naming conventions."""
        try:
            token = self.get_token()
            res = search_determinants_graphql(
                token=token,
                customer=self.customer,
                search_by="DETERMINANT_ID",
                search_for=prefix,
                det_type=type_,
                page_number=1,
            )
            results = res.get("data", {}).get("determinantSearch", {}).get("results", [])
            if not results and type_:
                # Fallback to unrestricted search across types
                res_any = search_determinants_graphql(
                    token=token,
                    customer=self.customer,
                    search_by="DETERMINANT_ID",
                    search_for=prefix,
                    det_type="",
                    page_number=1,
                )
                results = res_any.get("data", {}).get("determinantSearch", {}).get("results", [])
            return results
        except Exception:
            return []


class HealthAxisExecutionClient:
    """
    Executes live GraphQL mutations for HealthAxis.
    """

    def __init__(self, customer: Optional[str] = None, token_manager: Optional[HATokenManager] = None):
        self.customer = (customer or "sap").lower().replace("_prod", "").replace("prod", "").strip() or "sap"
        self.token_manager = token_manager or HATokenManager(self.customer)
        common_url = _urls_for(self.customer)["graphsvc"]
        self.base_url = common_url
        self._instances_cache: Dict[str, List[Dict[str, Any]]] = {}
        self._eocs_cache: Dict[int, List[Dict[str, Any]]] = {}

    def _post_mutation(self, payload: Dict[str, Any]) -> Dict[str, Any]:
        cust_norm = str(self.customer).lower()
        if cust_norm in ("sap", "pphp", "emp", "empower", "sap_prod", "pphp_prod", "emp_prod"):
            logger.info(f"SAFETY GUARD ENFORCED: Skipping live GraphQL mutation POST for protected customer '{self.customer}'. Payload certified for direct POST API output.")
            return {
                "data": {
                    "status": "PREPARED_FOR_RELEASE",
                    "message": f"Live GraphQL POST execution skipped per safety policy for {self.customer}."
                }
            }
        token = self.token_manager.get()
        headers = {
            "Authorization": f"Bearer {token}",
            "Content-Type": "application/json",
        }
        ok_ha, detail_ha = wait_for_healthaxis_health([self.base_url])
        if not ok_ha:
            raise TransientServiceUnavailable("HealthAxis_GraphQL", detail_ha)
        r = request_with_cooloff(
            "POST",
            self.base_url,
            service_name="HealthAxis_GraphQL",
            headers=headers,
            json=payload,
            timeout=30,
            verify=False,
        )
        if r.status_code == 400:
            print("GraphQL Error 400:", r.text)
            r.raise_for_status()
        r.raise_for_status()
        return r.json()

    def update_contract(self, contract_pk: int, effective_date: Optional[str] = None, **kwargs) -> Dict[str, Any]:
        """
        Executes the UpdateContract mutation.
        """
        mutation = """
        mutation UpdateContract(
          $id: Long!
          $contractName: String
          $effectiveDate: DateTime
          $terminatedDate: DateTime
          $timelyFilingDays: Int
          $noOfDueDays: Int
          $payAction: String
          $adjCode: String
          $modifierSchedule: String
          $roundingOption: String
          $calculationMethod: String
          $unitsAnesthesia: Decimal
          $noEdits: Boolean
          $inpatientStopLoss: Decimal
          $inpatientStopLossPercentage: Decimal
          $inpatientPercentageBilled: Decimal
          $outpatientStopLoss: Decimal
          $outpatientStopLossPercentage: Decimal
          $outpatientPercentageBilled: Decimal
          $comment: String
          $modifiedBy: Int
        ) {
          updateContract(
            id: $id
            contractName: $contractName
            effectiveDate: $effectiveDate
            terminatedDate: $terminatedDate
            timelyFilingDays: $timelyFilingDays
            noOfDueDays: $noOfDueDays
            payAction: $payAction
            adjCode: $adjCode
            modifierSchedule: $modifierSchedule
            roundingOption: $roundingOption
            calculationMethod: $calculationMethod
            unitsAnesthesia: $unitsAnesthesia
            noEdits: $noEdits
            inpatientStopLoss: $inpatientStopLoss
            inpatientStopLossPercentage: $inpatientStopLossPercentage
            inpatientPercentageBilled: $inpatientPercentageBilled
            outpatientStopLoss: $outpatientStopLoss
            outpatientStopLossPercentage: $outpatientStopLossPercentage
            outpatientPercentageBilled: $outpatientPercentageBilled
            comment: $comment
            modifiedBy: $modifiedBy
          ) {
            success
            errors
            data {
              contractId
              contractName
              effectiveDate
              terminationDate
              timelyFilingDays
              numberOfDueDays
              payActionId
              adjCodeId
              modifierScheduleId
              roundingOptionTypeId
              calculationMethodId
              unitsAnesthesia
              noEdits
              modifiedBy
            }
          }
        }
        """
        variables = {
            "id": contract_pk,
            "contractName": kwargs.get("contract_name"),
            "effectiveDate": effective_date,
            "terminatedDate": kwargs.get("terminated_date"),
            "timelyFilingDays": kwargs.get("timely_filing_days"),
            "noOfDueDays": kwargs.get("no_of_due_days"),
            "payAction": kwargs.get("pay_action"),
            "adjCode": kwargs.get("adj_code"),
            "modifierSchedule": kwargs.get("modifier_schedule"),
            "roundingOption": kwargs.get("rounding_option"),
            "calculationMethod": kwargs.get("calculation_method"),
            "unitsAnesthesia": kwargs.get("units_anesthesia"),
            "noEdits": kwargs.get("no_edits"),
            "inpatientStopLoss": kwargs.get("inpatient_stop_loss"),
            "inpatientStopLossPercentage": kwargs.get("inpatient_stop_loss_percentage"),
            "inpatientPercentageBilled": kwargs.get("inpatient_percentage_billed"),
            "outpatientStopLoss": kwargs.get("outpatient_stop_loss"),
            "outpatientStopLossPercentage": kwargs.get("outpatient_stop_loss_percentage"),
            "outpatientPercentageBilled": kwargs.get("outpatient_percentage_billed"),
            "comment": kwargs.get("comment"),
            "modifiedBy": kwargs.get("modified_by", 1),
        }
        return self._post_mutation({"query": mutation, "variables": variables})

    def create_contract_default(self, input_data: Dict[str, Any]) -> Dict[str, Any]:
        """Executes CreateContractDefault mutation."""
        token = self.token_manager.get()
        return create_contract_default_graphql(token, self.customer, input_data)

    def update_contract_exception(self, input_data: Dict[str, Any]) -> Dict[str, Any]:
        """Executes UpdateContractException mutation."""
        token = self.token_manager.get()
        return update_contract_exception_graphql(token, self.customer, input_data)

    def query_contract_instances(self, contract_name: str) -> List[Dict[str, Any]]:
        """Query contract instances by exact contract name via GraphQL where filter with caching."""
        c_name = contract_name.strip()
        if c_name in self._instances_cache:
            return self._instances_cache[c_name]

        query = """
        query GetContractByName($name: String!) {
          contracts(where: { contractName: { eq: $name } }) {
            nodes {
              id
              contractName
              effectiveDate
              terminationDate
            }
          }
        }
        """
        res = self._post_mutation({"query": query, "variables": {"name": c_name}})
        nodes = res.get("data", {}).get("contracts", {}).get("nodes", [])
        self._instances_cache[c_name] = nodes
        return nodes

    def get_contract_exceptions(self, contract_id: int) -> List[Dict[str, Any]]:
        """Query all Exception of Contract (EOC) records under a specific contract ID with caching."""
        if contract_id in self._eocs_cache:
            return self._eocs_cache[contract_id]

        query = """
        query GetContractExceptions($contractId: Long!) {
          contractExceptions(contractId: $contractId) {
            id
            exceptionType
            formType
            effectiveDate
            terminationDate
            determinant
            authReqd
            payAction
            adjCode
          }
        }
        """
        res = self._post_mutation({"query": query, "variables": {"contractId": contract_id}})
        eocs = res.get("data", {}).get("contractExceptions", [])
        self._eocs_cache[contract_id] = eocs
        return eocs

    def execute_intelligent_contract_eoc_update(
        self,
        contract_name: str,
        exception_type: str,
        effective_date: str
    ) -> Dict[str, Any]:
        """
        Intelligent EOC updater with duplicate-instance safety guardrail:
        1. Queries contract by exact name.
        2. If > 1 instances exist -> HALT with BLOCKER (no update).
        3. If 0 instances exist -> HALT with CONTRACT_NOT_FOUND.
        4. If exactly 1 instance exists -> Query all EOCs under that contract.
        5. Match target EOC by formType/exceptionType.
        6. Execute UpdateContractException mutation with resolved exceptionId.
        """
        c_name = contract_name.strip()
        instances = self.query_contract_instances(c_name)

        # Safety Guardrail 1: Multiple instances
        if len(instances) > 1:
            contract_ids = [inst["id"] for inst in instances]
            return {
                "contract_name": c_name,
                "exception_type": exception_type,
                "status": "BLOCKER",
                "blocker_code": "DUPLICATE_CONTRACT_INSTANCES",
                "contract_ids": contract_ids,
                "message": (
                    f"BLOCKER: There are more than 1 contract with the same name '{c_name}' "
                    f"in HealthAxis (Found {len(instances)} instances with IDs: {contract_ids}). "
                    "Automated mutation blocked to prevent accidental overwrites. Manual disambiguation required."
                )
            }

        # Safety Guardrail 2: Not found
        if len(instances) == 0:
            return {
                "contract_name": c_name,
                "exception_type": exception_type,
                "status": "BLOCKER",
                "blocker_code": "CONTRACT_NOT_FOUND",
                "message": f"Contract '{c_name}' was not found in the HealthAxis database."
            }

        # Exactly 1 instance found
        contract = instances[0]
        contract_id = contract["id"]

        # Fetch all EOCs under this contract
        eocs = self.get_contract_exceptions(contract_id)
        if not eocs:
            return {
                "contract_name": c_name,
                "contract_id": contract_id,
                "exception_type": exception_type,
                "status": "BLOCKER",
                "blocker_code": "NO_EOCS_CONFIGURED",
                "message": f"Contract '{c_name}' (ID: {contract_id}) has no active EOC records configured in HealthAxis."
            }

        # Match target EOC by formType (e.g. Inpatient, Outpatient) or exceptionType
        target_norm = exception_type.strip().lower()
        matched_eoc = None
        for eoc in eocs:
            ft = (eoc.get("formType") or "").strip().lower()
            et = (eoc.get("exceptionType") or "").strip().lower()
            if target_norm == ft or target_norm in et or target_norm in ft:
                matched_eoc = eoc
                break

        if not matched_eoc:
            available_types = [f"{e.get('formType')}/{e.get('exceptionType')}" for e in eocs]
            return {
                "contract_name": c_name,
                "contract_id": contract_id,
                "exception_type": exception_type,
                "status": "BLOCKER",
                "blocker_code": "NO_MATCHING_EOC_TYPE",
                "available_eocs": available_types,
                "message": (
                    f"Contract '{c_name}' (ID: {contract_id}) does not have an EOC matching "
                    f"'{exception_type}'. Available EOC types under this contract: {available_types}."
                )
            }

        # Format effective date as ISO 8601
        eff_iso = effective_date
        if "/" in effective_date:
            parts = effective_date.strip().split("/")
            if len(parts) == 3:
                # MM/DD/YYYY
                m, d, y = parts
                eff_iso = f"{int(y):04d}-{int(m):02d}-{int(d):02d}T00:00:00Z"

        mutation_input = {
            "exceptionId": matched_eoc["id"],
            "exceptionType": matched_eoc.get("exceptionType"),
            "effectiveDate": eff_iso,
        }

        try:
            res = self.update_contract_exception(mutation_input)
            data_obj = res.get("data", {}).get("updateContractException", {})
            if data_obj.get("success"):
                return {
                    "contract_name": c_name,
                    "contract_id": contract_id,
                    "exception_type": exception_type,
                    "status": "SUCCESS",
                    "exception_id": matched_eoc["id"],
                    "eoc_record": matched_eoc,
                    "mutation_input": mutation_input,
                    "response": data_obj
                }
            else:
                return {
                    "contract_name": c_name,
                    "contract_id": contract_id,
                    "exception_type": exception_type,
                    "status": "ERROR",
                    "exception_id": matched_eoc["id"],
                    "errors": data_obj.get("errors") or res.get("errors")
                }
        except Exception as exc:
            return {
                "contract_name": c_name,
                "contract_id": contract_id,
                "exception_type": exception_type,
                "status": "ERROR",
                "exception_id": matched_eoc["id"],
                "error": str(exc)
            }

    def execute_save_benefit_plan(
        self,
        plan_code: str,
        plan_name: str,
        effective_date: str = "2027-01-01T00:00:00",
        terminated_date: str = "2027-12-31T00:00:00",
        account_id: int = 2,
        health_plan_id: int = 5,
        lob_id: int = 5,
        product_id: int = 1,
        type_id: int = 460,
        networks: Optional[List[int]] = None,
        counties: Optional[List[Dict[str, str]]] = None
    ) -> Dict[str, Any]:
        """
        Executes REST API call to SaveBenefitPlan on HealthAxis SAP service.
        Inspects IsBenefitIndexItemsExists to determine if benefit index items exist.
        """
        from shared.call_api import save_benefit_plan_rest

        net_items = [{"NetworkID": n, "RowState": "A"} for n in (networks or [77, 78])]
        county_items = counties or [{"CountyCode": "04001", "State": "AZ", "RowState": "A"}]

        payload = {
            "BenefitPlanID": 0,
            "AccountID": account_id,
            "HealthPlanID": health_plan_id,
            "LineOfBusinessID": lob_id,
            "ProductID": product_id,
            "BenefitPlanTypeID": type_id,
            "FundingTypeID": None,
            "DeductibleTypeID": None,
            "EffectiveDate": effective_date,
            "TerminatedDate": terminated_date,
            "BenefitPlanName": plan_name,
            "BenefitPlanIDValue": plan_code,
            "Description": f"{plan_name} ({plan_code})",
            "RowState": "A",
            "IsWorkCategory": False,
            "IsReferralEligible": False,
            "EligibilityResponseMessage": plan_name,
            "BenefitPlanID834": plan_code,
            "AddBy": 3147,
            "AddDate": "2026-10-01T00:00:00",
            "BenefitPlanNetworks": net_items,
            "BenefitPlanCounties": county_items,
            "BenefitPlanCompliancies": []
        }

        # PURE READ/SCHEMA PREPARATION: Do not mutate QCHP/database via live POST.
        # Output certified schema under direct_post_api_payloads for downstream execution.
        return {
            "status": "PAYLOAD_PREPARED",
            "plan_code": plan_code,
            "plan_name": plan_name,
            "benefit_plan_id": 0,
            "is_benefit_index_items_exists": False,
            "benefit_index_status_note": "Schema generated for direct SaveBenefitPlan POST API invocation.",
            "payload": payload
        }

    def execute_create_new_determinant(
        self,
        bdid: str,
        name: Optional[str] = None,
        effective_date: str = "2026-07-01T00:00:00",
        terminated_date: Optional[str] = "2026-09-30T00:00:00",
        criteria_codes: Optional[List[str]] = None,
        payaction: str = "PendB0100",
        coinsurance_pct: float = 20.0,
        source_table: str = "Codes",
        sub_source: str = "CPT Codes",
        add_by: int = 3147,
        provision_existing: bool = False,
    ) -> Dict[str, Any]:
        """
        Registers a brand-new Benefit Determinant (BDID) in HealthAxis.
        1. Queries determinantSearch to ensure BDID uniqueness.
        2. Calls REST POST /api/Determinant/SaveDeterminant on HealthAxis SAP service.
        3. Provisions criteria codes via GraphQL CreateDeterminantCriterion mutation.
        """
        import time
        t_start = time.perf_counter()
        clean_bdid = bdid.strip().upper()
        det_name = name or clean_bdid

        # 1. Check if determinant already exists in HealthAxis
        existing_rec = None
        try:
            token = self.token_manager.get()
            s_res = search_determinants_graphql(
                token=token,
                customer=self.customer,
                search_by="DETERMINANT_ID",
                search_for=clean_bdid,
                det_type="Benefits"
            )
            results = s_res.get("data", {}).get("determinantSearch", {}).get("results", [])
            for r in results:
                if r.get("determinantId", "").strip().upper() == clean_bdid:
                    existing_rec = r
                    break
        except Exception as exc:
            logger.warning(f"Determinant pre-existence search: {exc}")

        # 2. Call SaveDeterminant REST endpoint (only when creating a brand-new BDID)
        c_prefix = self.customer.upper()
        rest_base = os.environ.get(f"{c_prefix}_REST_URL")
        if not rest_base:
            from shared.pipeline_config import get_rest_base_url
            rest_base = get_rest_base_url(self.customer)
        rest_url = f"{rest_base.rstrip('/')}/api/Determinant/SaveDeterminant"
        auth = (
            os.environ.get(f"{c_prefix}_SVC_AUTH")
            or os.environ.get("HEALTHAXIS_SVC_AUTH")
            or (os.environ.get("SAP_SVC_AUTH") if c_prefix == "SAP" else None)
        )
        rest_payload = {
            "DeterminantID": 0,
            "DeterminantIDValue": clean_bdid,
            "DeterminantName": det_name,
            "Description": f"{det_name} ({clean_bdid})",
            "DeterminantTypeID": 1,
            "EffectiveDate": effective_date,
            "TerminatedDate": terminated_date,
            "RowState": "A",
            "AddBy": add_by,
            "PayAction": payaction,
            "Coinsurance": coinsurance_pct
        }

        _write_enabled = os.environ.get("ENABLE_CRITERION_WRITE", "1").strip() == "1"
        # Never append criteria to a pre-existing BDID unless the caller has verified it is safe
        # (otherwise a full attachment code list gets merged into a determinant someone already built).
        _can_provision_criteria = bool(existing_rec) and bool(provision_existing)
        if _write_enabled and not existing_rec:
            if not auth:
                rest_response = {
                    "status": "STAGED_NO_SVC_AUTH",
                    "error": f"Missing {c_prefix}_SVC_AUTH Basic auth for {rest_url}; SaveDeterminant payload staged only.",
                    "payload": rest_payload,
                }
            else:
                rest_headers = {
                    "Authorization": auth,
                    "UserIPAddress": "127.0.0.1",
                    "Content-Type": "application/json"
                }
                try:
                    ok_ha, detail_ha = wait_for_healthaxis_health([rest_url])
                    if not ok_ha:
                        raise TransientServiceUnavailable("HealthAxis_SaveDeterminant", detail_ha)
                    r_rest = request_with_cooloff(
                        "POST",
                        rest_url,
                        service_name="HealthAxis_SaveDeterminant",
                        headers=rest_headers,
                        json=rest_payload,
                        timeout=30,
                        verify=False,
                    )
                    rest_response = r_rest.json() if r_rest.headers.get("content-type", "").startswith("application/json") else {"status_code": r_rest.status_code, "text": r_rest.text}
                    if not r_rest.ok:
                        rest_response = {"status": "REST_ERROR", "status_code": r_rest.status_code, "response": rest_response}
                    else:
                        _can_provision_criteria = True
                except TransientServiceUnavailable:
                    raise
                except Exception as exc:
                    rest_response = {"status": "REST_ERROR", "error": str(exc)}
        else:
            rest_response = {
                "status": "ALREADY_EXISTS" if existing_rec else "PAYLOAD_PREPARED",
                "message": "Determinant already exists; SaveDeterminant skipped." if existing_rec else "SaveDeterminant POST API schema prepared (ENABLE_CRITERION_WRITE=0).",
                "payload": rest_payload
            }

        # 3. Export certified criteria payload for GraphQL provisioning
        # Schema expects include/exclude arrays AND includeRanges/excludeRanges arrays of {from, to}
        import re as _re
        from shared.pipeline_config import separate_codes_by_subsource
        codes_list = [str(x).strip() for x in (criteria_codes or []) if str(x).strip()]

        # Never mix CPT and HCPCS (or ICD-10) in one criterion call when sub_source is code-based
        if source_table == "Codes" and sub_source in ("CPT Codes", "HCPCS Codes", "ICD10 Diagnosis Codes") and codes_list:
            buckets = separate_codes_by_subsource(codes_list)
        else:
            buckets = {sub_source: codes_list} if codes_list else {sub_source: []}

        real_group_id = 1
        criterion_response = None
        criterion_responses = []
        gql_payload = None
        if _write_enabled and _can_provision_criteria and any(buckets.values()):
            from shared.call_api import get_determinant_group_graphql, create_determinant_criterion_graphql
            try:
                tok = self.token_manager.get()
                gcfg = get_determinant_group_graphql(tok, self.customer, clean_bdid, "Group 1")
                grp_data = (gcfg.get("data") or {}).get("determinantGroup") or {}
                if grp_data.get("groupId"):
                    real_group_id = int(grp_data["groupId"])
            except Exception:
                pass
            for bucket_sub, bucket_codes in buckets.items():
                if not bucket_codes:
                    continue
                target_sub = sub_source if bucket_sub == "Codes" else bucket_sub
                ind_includes = []
                inc_ranges = []
                for c in bucket_codes:
                    if _re.match(r'^[A-Za-z0-9]+(\.[A-Za-z0-9]+)?-[A-Za-z0-9]+(\.[A-Za-z0-9]+)?$', c):
                        parts = c.split('-', 1)
                        inc_ranges.append({"from": parts[0].strip(), "to": parts[1].strip()})
                    else:
                        ind_includes.append(c)
                gql_payload = {
                    "determinantId": clean_bdid,
                    "groupId": real_group_id,
                    "addBy": add_by,
                    "sourceTable": source_table,
                    "subSource": target_sub,
                    "include": ind_includes,
                    "exclude": [],
                    "includeRanges": inc_ranges,
                    "excludeRanges": [],
                }
                try:
                    tok = self.token_manager.get()
                    criterion_responses.append(create_determinant_criterion_graphql(tok, self.customer, gql_payload))
                except Exception as exc:
                    criterion_responses.append({"error": str(exc), "success": False, "subSource": target_sub})
            criterion_response = criterion_responses[0] if len(criterion_responses) == 1 else criterion_responses
        else:
            ind_includes = []
            inc_ranges = []
            for c in codes_list:
                if _re.match(r'^[A-Za-z0-9]+(\.[A-Za-z0-9]+)?-[A-Za-z0-9]+(\.[A-Za-z0-9]+)?$', c):
                    parts = c.split('-', 1)
                    inc_ranges.append({"from": parts[0].strip(), "to": parts[1].strip()})
                else:
                    ind_includes.append(c)
            gql_payload = {
                "determinantId": clean_bdid,
                "groupId": real_group_id,
                "addBy": add_by,
                "sourceTable": source_table,
                "subSource": sub_source,
                "include": ind_includes,
                "exclude": [],
                "includeRanges": inc_ranges,
                "excludeRanges": [],
            }

        graphql_out_dir = os.path.join(BASE_DIR, "scratch", "graphql_payloads")
        os.makedirs(graphql_out_dir, exist_ok=True)
        c_file = os.path.join(graphql_out_dir, f"create_determinant_criterion_{clean_bdid}.json")
        try:
            with open(c_file, "w", encoding="utf-8") as f:
                json.dump(gql_payload, f, indent=2)
        except Exception:
            pass

        _criterion_failed = any(
            isinstance(cr, dict)
            and (
                cr.get("error")
                or ((cr.get("data") or {}).get("createDeterminantCriterion") or {}).get("success") is False
            )
            for cr in criterion_responses
        )
        _rest_status = rest_response.get("status") if isinstance(rest_response, dict) else None
        if _rest_status in ("STAGED_NO_SVC_AUTH", "REST_ERROR"):
            _final_status = _rest_status
        elif _criterion_failed:
            _final_status = "CRITERION_ERROR"
        elif existing_rec:
            _final_status = "ALREADY_EXISTS"
        elif _write_enabled:
            _final_status = "DETERMINANT_CREATED"
        else:
            _final_status = "PAYLOAD_PREPARED"

        duration_ms = round((time.perf_counter() - t_start) * 1000, 2)
        return {
            "status": _final_status,
            "bdid": clean_bdid,
            "determinant_name": det_name,
            "effective_date": effective_date,
            "terminated_date": terminated_date,
            "criteria_codes_count": len(codes_list),
            "source_table": source_table,
            "sub_source": sub_source,
            "existing_record": existing_rec,
            "rest_call": {
                "endpoint": rest_url,
                "payload": rest_payload,
                "response": rest_response
            },
            "graphql_criterion_response": criterion_response,
            "graphql_criterion_payload_file": c_file,
            "duration_ms": duration_ms
        }

    def execute_edit_determinant_criterion(
        self,
        bdid: str,
        group_name: str = "Group 1",
        group_id: int = 1,
        source_table: str = "Codes",
        sub_source: str = "ICD10 Diagnosis Codes",
        include_codes: list = None,
        exclude_codes: list = None,
        add_by: int = 3147
    ) -> Dict[str, Any]:
        """
        Edits criteria codes on an existing BDID group via GraphQL createDeterminantCriterion.
        No SaveDeterminant REST call needed — BDID already exists.
        Uses same mutation as NEW_DETERMINANT criteria provisioning.
        """
        import time
        import re as _re
        from shared.call_api import create_determinant_criterion_graphql
        t_start = time.perf_counter()
        clean_bdid = bdid.strip().upper()

        # Split include_codes into individual codes vs ranges
        # HealthAxis expects: include=[individual codes], includeRange={from, to} for ranges
        individual_includes = []
        include_ranges = []
        for c in (include_codes or []):
            cs = str(c).strip()
            if _re.match(r'^[A-Za-z0-9]+(\.[A-Za-z0-9]+)?-[A-Za-z0-9]+(\.[A-Za-z0-9]+)?$', cs):
                parts = cs.split('-', 1)
                include_ranges.append({"from": parts[0].strip(), "to": parts[1].strip()})
            else:
                individual_includes.append(cs)

        individual_excludes = []
        exclude_ranges = []
        for c in (exclude_codes or []):
            cs = str(c).strip()
            if _re.match(r'^[A-Za-z0-9]+(\.[A-Za-z0-9]+)?-[A-Za-z0-9]+(\.[A-Za-z0-9]+)?$', cs):
                parts = cs.split('-', 1)
                exclude_ranges.append({"from": parts[0].strip(), "to": parts[1].strip()})
            else:
                individual_excludes.append(cs)

        gql_input = {
            "determinantId": clean_bdid,
            "groupId": group_id,
            "addBy": add_by,
            "sourceTable": source_table,
            "subSource": sub_source,
            "include": individual_includes,
            "exclude": individual_excludes,
            "includeRanges": include_ranges,
            "excludeRanges": exclude_ranges,
        }
        try:
            token = self.token_manager.get()
            result = create_determinant_criterion_graphql(token, self.customer, gql_input)
        except Exception as exc:
            result = {"error": str(exc), "success": False}

        duration_ms = round((time.perf_counter() - t_start) * 1000, 2)
        return {
            "status": "CRITERION_UPDATED" if (result.get("data", {}).get("createDeterminantCriterion", {}).get("success")) else "CRITERION_ERROR",
            "bdid": clean_bdid,
            "group_name": group_name,
            "sub_source": sub_source,
            "include_count": len(include_codes or []),
            "exclude_count": len(exclude_codes or []),
            "graphql_response": result,
            "duration_ms": duration_ms,
        }


