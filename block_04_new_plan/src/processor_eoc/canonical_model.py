"""
canonical_model.py
==================
Canonical Benefit Rule Intermediate Representation and Audit Models.
Enforces the mandatory source-of-truth hierarchy, occurrence-aware composite keys,
and multi-state validation classifications.
"""

from dataclasses import dataclass, field, asdict
from enum import Enum
from typing import Optional, Any, Dict, List


class MappingStatus(str, Enum):
    VERIFIED = "VERIFIED"
    REJECTED = "REJECTED"
    UNRESOLVED = "UNRESOLVED"
    NOT_APPLICABLE = "NOT_APPLICABLE"


class VerificationStatus(str, Enum):
    VERIFIED = "VERIFIED"
    REJECTED = "REJECTED"
    UNRESOLVED = "UNRESOLVED"
    NOT_APPLICABLE = "NOT_APPLICABLE"


class ChangeClassification(str, Enum):
    EXPECTED_CHANGE = "EXPECTED_CHANGE"
    EXPECTED_PRESERVATION = "EXPECTED_PRESERVATION"
    UNSUPPORTED_CHANGE = "UNSUPPORTED_CHANGE"
    UNSUPPORTED_CARRY_FORWARD = "UNSUPPORTED_CARRY_FORWARD"
    MAPPING_ERROR = "MAPPING_ERROR"
    SCHEMA_ERROR = "SCHEMA_ERROR"
    CONDITIONAL_RULE_LOSS = "CONDITIONAL_RULE_LOSS"
    SOURCE_CONFLICT = "SOURCE_CONFLICT"
    UNRESOLVED = "UNRESOLVED"
    NOT_APPLICABLE = "NOT_APPLICABLE"


class AuthStatus(str, Enum):
    YES = "YES"
    NO = "NO"
    CONDITIONAL = "CONDITIONAL"
    UNKNOWN = "UNKNOWN"


class ValidationResult(str, Enum):
    PASS = "PASS"
    FAIL = "FAIL"
    UNRESOLVED = "UNRESOLVED"


class Severity(str, Enum):
    INFO = "INFO"
    WARNING = "WARNING"
    ERROR = "ERROR"


@dataclass
class BenefitRuleCanonical:
    plan_year: int
    contract_id: str
    plan_id: str
    sheet: str
    row_idx: int
    bd_id: str
    det_name: str
    det_occurrence: int
    grid_pbp_sec: str
    resolved_pbp_sec: str
    matched_eoc_service: str
    network: str
    coverage_status: str
    share_type: str
    amount: str
    from_interval: Optional[int] = None
    to_interval: Optional[int] = None
    quantity_basis: str = ""
    auth_status: str = AuthStatus.UNKNOWN.value
    auth_condition: str = ""
    ref_status: str = AuthStatus.UNKNOWN.value
    ref_condition: str = ""
    deductible: str = "No"
    moop: str = "No"
    source_document: str = ""
    source_citation: str = ""
    source_evidence: str = ""
    mapping_method: str = ""
    mapping_status: str = MappingStatus.UNRESOLVED.value
    verification_status: str = VerificationStatus.UNRESOLVED.value
    change_classification: str = ChangeClassification.UNRESOLVED.value
    validation_result: str = ValidationResult.UNRESOLVED.value
    severity: str = Severity.INFO.value
    failure_reason: str = ""
    recommended_resolution: str = ""
    notes: str = ""


@dataclass
class AuditRecord:
    sheet: str
    bd_id: str
    det_name: str
    occurrence_key: str
    field_name: str
    previous_year_value: str
    generated_target_year_value: str
    expected_value: str
    change_classification: str
    mapping_method: str
    mapping_status: str
    verification_status: str
    source_document: str
    source_citation: str
    source_evidence: str
    pbp_section: str
    rule_condition: str
    validation_result: str
    severity: str
    failure_reason: str
    recommended_resolution: str

    def to_dict(self) -> Dict[str, Any]:
        return asdict(self)


def build_occurrence_key(sheet: str, bd_id: str, det_name: str, from_val: Any, to_val: Any, network: str = "PAR", sec: str = "") -> str:
    """Builds a stable composite identity key for occurrence-aware reconciliation."""
    f_str = str(from_val).strip() if from_val is not None and str(from_val).strip() != "" else "0"
    t_str = str(to_val).strip() if to_val is not None and str(to_val).strip() != "" else "999"
    sec_str = str(sec).strip().upper() if sec is not None else ""
    return f"{sheet}|{bd_id}|{det_name}|sec={sec_str}|days={f_str}-{t_str}|net={network}"
