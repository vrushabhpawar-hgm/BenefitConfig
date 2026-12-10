"""
src/eoc_knowledge_engine/universal_eoc_engine.py
================================================
Universal Dynamic EOC Semantic Knowledge Engine.

Works universally across all CMS EOC benefits (Medical, Diagnostic,
Supplemental, Dental, DME, Surgical, and Therapies) without custom branches.

Decomposes any EOC service block into an authoritative Universal Benefit Schema:
1. Pricing Tiers: sub-service qualifiers, amounts, share types, unit bases
2. Conditional Waivers: triggers and waived costs
3. Prior Authorization & Referral Rules: requirement flag and governing condition
4. Exclusions / Carve-Outs: explicit non-covered services
5. Prerequisites / Utilization Management: step therapy, homebound, clinical criteria
"""

import re
from typing import List, Dict, Any, Optional
from dataclasses import dataclass, field
import docx


@dataclass
class UniversalPricingTier:
    sub_service_qualifier: str  # e.g. "ground ambulance", "air ambulance", "insulin in pump", "chemotherapy"
    amount: str                # e.g. "240", "20", "35", "0"
    share_type: str            # "Copayment", "Coinsurance", "No Cost"
    unit_basis: str            # "per one-way trip", "per one-month supply", "per day", "per visit"
    raw_statement: str


@dataclass
class UniversalBenefitFacetManifest:
    service_heading: str
    citation: str
    pricing_tiers: List[UniversalPricingTier] = field(default_factory=list)
    waivers: List[Dict[str, str]] = field(default_factory=list)
    prior_auth: Dict[str, Any] = field(default_factory=dict)
    referrals: Dict[str, Any] = field(default_factory=dict)
    carve_outs: List[str] = field(default_factory=list)
    prerequisites: List[str] = field(default_factory=list)
    raw_service_text: str = ""
    raw_cost_text: str = ""


class UniversalEOCSemanticEngine:
    """
    Universal semantic extractor that dynamically parses any EOC benefit row
    using generalized linguistic, numerical, and grammatical patterns.
    Fully data-driven extraction across all benefit categories.
    """

    def parse_benefit_block(self, heading: str, service_text: str, cost_text: str, citation: str) -> UniversalBenefitFacetManifest:
        combined_text = f"{service_text}\n{cost_text}"
        
        # 1. Dynamic Extraction of All Pricing Tiers with Qualifiers & Unit Scopes
        pricing_tiers = self._extract_dynamic_pricing_tiers(cost_text)
        
        # 2. Dynamic Extraction of Conditional Waivers
        waivers = self._extract_dynamic_waivers(cost_text)
        
        # 3. Dynamic Extraction of Prior Authorization & Conditions
        prior_auth = self._extract_dynamic_auth(combined_text)
        
        # 4. Dynamic Extraction of Referral Rules
        referrals = self._extract_dynamic_referrals(combined_text)
        
        # 5. Dynamic Extraction of Non-Covered Carve-Outs
        carve_outs = self._extract_dynamic_carve_outs(combined_text)
        
        # 6. Dynamic Extraction of Clinical Prerequisites & Utilization Management
        prerequisites = self._extract_dynamic_prerequisites(service_text)

        return UniversalBenefitFacetManifest(
            service_heading=heading,
            citation=citation,
            pricing_tiers=pricing_tiers,
            waivers=waivers,
            prior_auth=prior_auth,
            referrals=referrals,
            carve_outs=carve_outs,
            prerequisites=prerequisites,
            raw_service_text=service_text,
            raw_cost_text=cost_text,
        )

    def _extract_dynamic_pricing_tiers(self, text: str) -> List[UniversalPricingTier]:
        """Dynamically identifies all cost-sharing rates, their clinical qualifiers, and unit bases."""
        tiers = []
        if not text:
            return tiers

        # Normalize text and split into logical clauses
        normalized = text.replace(chr(8217), "'").replace(chr(8216), "'").replace("`", "'")
        clauses = [c.strip() for c in re.split(r'(?<=[.!?\n])\s+', normalized) if c.strip()]

        for clause in clauses:
            cl_lower = clause.lower()

            # Zero cost condition
            if any(term in cl_lower for term in ["no coinsurance, copayment", "no cost", "$0 copay", "there is no coinsurance"]):
                qualifier = self._extract_clause_subject(clause)
                unit = self._extract_unit_basis(cl_lower)
                tiers.append(UniversalPricingTier(
                    sub_service_qualifier=qualifier or "Routine / Preventive",
                    amount="0",
                    share_type="No Cost",
                    unit_basis=unit,
                    raw_statement=clause
                ))
                continue

            # Dollar copayment extraction
            for m in re.finditer(r'\$\s*([0-9,]+(?:\.\d{2})?)', clause):
                amt = m.group(1).replace(",", "")
                # Skip MOOP / macro threshold values
                if float(amt) < 1500:
                    qualifier = self._extract_clause_subject(clause)
                    unit = self._extract_unit_basis(cl_lower)
                    tiers.append(UniversalPricingTier(
                        sub_service_qualifier=qualifier or "Standard Service",
                        amount=amt,
                        share_type="Copayment",
                        unit_basis=unit,
                        raw_statement=clause
                    ))

            # Percentage coinsurance extraction
            for m in re.finditer(r'([0-9]+(?:\.\d+)?)\s*%', clause):
                pct = m.group(1)
                qualifier = self._extract_clause_subject(clause)
                unit = self._extract_unit_basis(cl_lower)
                tiers.append(UniversalPricingTier(
                    sub_service_qualifier=qualifier or "Standard Service",
                    amount=pct,
                    share_type="Coinsurance",
                    unit_basis=unit,
                    raw_statement=clause
                ))

        return tiers

    @staticmethod
    def _extract_clause_subject(clause: str) -> str:
        """Extracts the clinical qualifier or subject of the clause dynamically."""
        # Check for introductory clauses like "For chemotherapy:", "For insulin:", "For air ambulance:"
        m_intro = re.match(r'^(?:For\s+)?([^:\,\.]+):', clause)
        if m_intro:
            return m_intro.group(1).strip()
        
        # Check for "for Medicare-covered <concept>"
        m_for = re.search(r'for\s+(?:Medicare-covered\s+)?([a-zA-Z\s\-]{3,35})(?:\s+services|\s+drugs|\s+treatment)?', clause, re.I)
        if m_for:
            subj = m_for.group(1).strip()
            if not any(w in subj.lower() for w in ["the total cost", "a total of", "each", "these"]):
                return subj
        return "General Service"

    @staticmethod
    def _extract_unit_basis(text_lower: str) -> str:
        """Extracts the encounter, temporal, or quantity basis dynamically."""
        unit_patterns = [
            (r'one[\-_]way\s+trip', 'per one-way trip'),
            (r'round\s+trip', 'per round trip'),
            (r'one[\-_]month[\'s]?\s+supply', 'per one-month supply'),
            (r'3[\-_]month[\'s]?\s+supply', 'per three-month supply'),
            (r'per\s+day', 'per day'),
            (r'days\s+\d+[\-\s]+\d+', 'per day interval'),
            (r'per\s+visit', 'per visit'),
            (r'per\s+stay|per\s+admission', 'per admission/stay'),
            (r'per\s+month|each\s+month', 'per month'),
            (r'per\s+calendar\s+year|each\s+year|annual', 'per year'),
            (r'per\s+treatment|each\s+treatment', 'per treatment'),
        ]
        for pattern, label in unit_patterns:
            if re.search(pattern, text_lower):
                return label
        return "per encounter"

    @staticmethod
    def _extract_dynamic_waivers(text: str) -> List[Dict[str, str]]:
        """Dynamically identifies any conditional cost waiver in the text."""
        waivers = []
        normalized = text.replace(chr(8217), "'").replace(chr(8216), "'")
        for sent in re.split(r'(?<=[.!?\n])\s+', normalized):
            low = sent.lower()
            if any(term in low for term in ["waived", "don't have to pay", "do not have to pay", "no additional charge"]):
                m_if = re.search(r'if\s+([^,\.]+)', sent, re.I)
                condition = m_if.group(1).strip() if m_if else "Specified clinical condition"
                waivers.append({
                    "trigger_condition": condition,
                    "statement": sent.strip()
                })
        return waivers

    @staticmethod
    def _extract_dynamic_auth(text: str) -> Dict[str, Any]:
        """Dynamically extracts prior authorization requirements and governing scopes."""
        normalized = text.replace(chr(8217), "'")
        for sent in re.split(r'(?<=[.!?\n])\s+', normalized):
            low = sent.lower()
            if "prior authorization" in low or "authorization is required" in low or "authorization may be required" in low:
                is_mandatory = "is required" in low or "must be authorized" in low
                # Determine scope dynamically
                m_for = re.search(r'(?:required|prior authorization)\s+for\s+([^,\.]+)', sent, re.I)
                scope = m_for.group(1).strip() if m_for else "All applicable services"
                return {
                    "required": True,
                    "is_mandatory": is_mandatory,
                    "scope": scope,
                    "statement": sent.strip()
                }
        return {"required": False, "is_mandatory": False, "scope": "", "statement": ""}

    @staticmethod
    def _extract_dynamic_referrals(text: str) -> Dict[str, Any]:
        """Dynamically extracts referral requirements and scopes."""
        for sent in re.split(r'(?<=[.!?\n])\s+', text):
            low = sent.lower()
            if "referral is required" in low or "referral may be required" in low:
                is_mandatory = "is required" in low
                m_for = re.search(r'referral\s+(?:is required|may be required)?\s*(?:for\s+([^,\.]+))?', sent, re.I)
                scope = m_for.group(1).strip() if m_for and m_for.group(1) else "Specialist or facility services"
                return {
                    "required": True,
                    "is_mandatory": is_mandatory,
                    "scope": scope,
                    "statement": sent.strip()
                }
        return {"required": False, "is_mandatory": False, "scope": "", "statement": ""}

    @staticmethod
    def _extract_dynamic_carve_outs(text: str) -> List[str]:
        """Dynamically extracts any non-covered exclusion or carve-out within the benefit block."""
        carve_outs = []
        for sent in re.split(r'(?<=[.!?\n])\s+', text):
            low = sent.lower()
            if "not covered" in low or "are not covered" in low:
                carve_outs.append(sent.strip())
        return carve_outs

    @staticmethod
    def _extract_dynamic_prerequisites(text: str) -> List[str]:
        """Dynamically extracts utilization management rules (step therapy, clinical prerequisites)."""
        prereqs = []
        for sent in re.split(r'(?<=[.!?\n])\s+', text):
            low = sent.lower()
            if any(term in low for term in ["step therapy", "homebound", "must have part a", "prior to", "eligible for"]):
                prereqs.append(sent.strip())
        return prereqs
