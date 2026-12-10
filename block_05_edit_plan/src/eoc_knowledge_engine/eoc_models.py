"""
src/eoc_knowledge_engine/eoc_models.py
======================================
Authoritative Domain Models for Comprehensive Evidence of Coverage (EOC) Information Extraction.

Decomposes 200+ page EOC legal documents into fine-grained, structured rule facets:
1. Cost-Share Facets (amount, share type, unit scope)
2. Conditional Waivers (e.g. "waived if admitted to hospital")
3. Prior Authorization Rules & Clinical Conditions
4. Referral Requirements & Network Caveats
5. Non-Covered Exclusions / Carve-Outs (e.g. "non-transport not covered")
6. Narrative Policy Blocks (Emergency protections, SSBCI, MOOP, paramedic services)
"""

from typing import List, Dict, Optional, Any
from dataclasses import dataclass, field
from enum import Enum


class CostShareType(str, Enum):
    COPAYMENT = "Copayment"
    COINSURANCE = "Coinsurance"
    NO_COST = "No Cost"
    DEDUCTIBLE = "Deductible"
    ALLOWANCE = "Allowance"
    UNKNOWN = "Unknown"


class NarrativePolicyTopic(str, Enum):
    MOOP = "MOOP"
    EMERGENCY_CARE = "EMERGENCY_CARE"
    PARAMEDIC_EN_ROUTE = "PARAMEDIC_EN_ROUTE"
    POST_STABILIZATION = "POST_STABILIZATION"
    URGENT_CARE = "URGENT_CARE"
    SSBCI_SUPPLEMENTAL = "SSBCI_SUPPLEMENTAL"
    OUT_OF_NETWORK = "OUT_OF_NETWORK"
    GENERAL_EXCLUSION = "GENERAL_EXCLUSION"


@dataclass
class CostShareFacet:
    amount: str
    share_type: CostShareType
    unit_scope: str  # e.g. "per one-way trip", "per day", "per visit", "per item", "per month"
    raw_statement: str


@dataclass
class ConditionalWaiverFacet:
    trigger_condition: str  # e.g. "admitted to hospital within 24 hours", "preventive screening"
    waived_benefit: str     # e.g. "copayment", "coinsurance", "deductible"
    raw_statement: str


@dataclass
class PriorAuthFacet:
    is_required: bool
    condition: str          # e.g. "for non-emergency transportation", "for elective inpatient surgery"
    raw_statement: str


@dataclass
class ReferralFacet:
    is_required: bool
    condition: str          # e.g. "from your primary care physician", "for specialist care"
    raw_statement: str


@dataclass
class CarveOutFacet:
    is_non_covered: bool
    excluded_item: str      # e.g. "non-transport services", "transportation back to US from abroad"
    raw_statement: str


@dataclass
class NarrativePolicyBlock:
    chapter: str
    section_num: str
    section_title: str
    paragraph_idx: int
    topic: NarrativePolicyTopic
    full_text: str
    citation: str


@dataclass
class StepTherapyFacet:
    is_subject_to_step_therapy: bool
    categories: List[str]
    formulary_url: Optional[str]
    raw_statement: str


@dataclass
class RebatableDrugFacet:
    is_rebatable: bool
    coinsurance_cap_rule: str
    raw_statement: str


@dataclass
class InsulinCapFacet:
    max_amount: str
    unit_scope: str
    delivery_system: str
    raw_statement: str


@dataclass
class PricingMethodologyFacet:
    pharmacy_cost_basis: str
    physician_fee_basis: str
    raw_statement: str


@dataclass
class StructuredBenefitBlock:
    heading: str
    table_idx: int
    row_idx: int
    citation: str
    full_service_description: str
    full_cost_description: str
    
    # Decomposed Rule Facets
    cost_shares: List[CostShareFacet] = field(default_factory=list)
    waivers: List[ConditionalWaiverFacet] = field(default_factory=list)
    prior_auth: Optional[PriorAuthFacet] = None
    referrals: Optional[ReferralFacet] = None
    carve_outs: List[CarveOutFacet] = field(default_factory=list)
    
    # Medicare Part B Specialized Facets
    step_therapy: Optional[StepTherapyFacet] = None
    rebatable_drug: Optional[RebatableDrugFacet] = None
    insulin_cap: Optional[InsulinCapFacet] = None
    pricing_methodology: Optional[PricingMethodologyFacet] = None
    clinical_sub_categories: List[str] = field(default_factory=list)

    # Linked Narrative Policies
    linked_narrative_policies: List[NarrativePolicyBlock] = field(default_factory=list)


@dataclass
class ComprehensiveEOCManifest:
    contract_id: str
    plan_id: str
    plan_year: str
    source_file: str
    moop_in_network: Optional[str]
    moop_combined: Optional[str]
    moop_citation: str
    otc_allowance: Optional[str]
    otc_periodicity: Optional[str]
    benefit_blocks: List[StructuredBenefitBlock] = field(default_factory=list)
    narrative_blocks: List[NarrativePolicyBlock] = field(default_factory=list)
    general_exclusions: List[Dict[str, Any]] = field(default_factory=list)
