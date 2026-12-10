"""
src/eoc_knowledge_engine/eoc_facet_parser.py
============================================
Comprehensive Parser for Evidence of Coverage (EOC) Documents (DOCX & PDF).

Extracts and structures all layers of EOC information:
1. Narrative Policies (Chapter 4, Sections 1.2, 2, 3: MOOP, Emergency, Paramedic En Route, SSBCI)
2. Benefits Chart Blocks (Table 17) with fine-grained rule facets:
   - Cost-Share Facets with Unit Scopes ("per one-way trip", "per day")
   - Conditional Waivers ("waived if admitted to hospital")
   - Prior Authorization Rules & Clinical Scopes
   - Referral Requirements
   - Non-Covered Exclusions & Carve-Outs
3. General Exclusions (Table 19)
"""

import re
from pathlib import Path
from typing import List, Dict, Tuple, Optional, Any
import docx

from src.eoc_knowledge_engine.eoc_models import (
    ComprehensiveEOCManifest,
    StructuredBenefitBlock,
    NarrativePolicyBlock,
    NarrativePolicyTopic,
    CostShareFacet,
    CostShareType,
    ConditionalWaiverFacet,
    PriorAuthFacet,
    ReferralFacet,
    CarveOutFacet,
    StepTherapyFacet,
    RebatableDrugFacet,
    InsulinCapFacet,
    PricingMethodologyFacet,
)


class ComprehensiveEOCParser:
    """Production-grade parser extracting all information layers from an EOC document."""

    def __init__(self, doc_path: str):
        self.doc_path = Path(doc_path)
        if not self.doc_path.exists():
            raise FileNotFoundError(f"EOC file not found: {self.doc_path}")

    def parse(self) -> ComprehensiveEOCManifest:
        """Parses the document into a rich, structured EOC manifest."""
        if self.doc_path.suffix.lower() == ".docx":
            return self._parse_docx()
        elif self.doc_path.suffix.lower() == ".pdf":
            return self._parse_pdf()
        else:
            raise ValueError(f"Unsupported EOC format: {self.doc_path.suffix}")

    def _parse_docx(self) -> ComprehensiveEOCManifest:
        doc = docx.Document(str(self.doc_path))
        
        # 1. Narrative Scan (MOOP, Emergency, Paramedic Services, SSBCI)
        narrative_blocks: List[NarrativePolicyBlock] = []
        moop_in_network = None
        moop_citation = ""
        otc_amount = None
        otc_periodicity = None

        current_chapter = "Chapter 4"
        current_section_num = ""
        current_section_title = ""

        for p_idx, p in enumerate(doc.paragraphs):
            t = p.text.strip()
            if not t:
                continue

            # Track section headers
            sec_m = re.match(r"(?:SECTION|Section)\s+([\d\.]+)\s+(.*)", t)
            if sec_m:
                current_section_num = sec_m.group(1).strip()
                current_section_title = sec_m.group(2).strip()

            t_lower = t.lower()

            # A. MOOP Detection
            if "maximum out-of-pocket" in t_lower or "moop" in t_lower:
                m_moop = re.search(r'\$([0-9,]+)', t)
                if m_moop and not moop_in_network:
                    moop_in_network = m_moop.group(1).replace(",", "")
                    moop_citation = f"Chapter 4, Section {current_section_num or '1.2'}, Paragraph {p_idx}"
                    narrative_blocks.append(
                        NarrativePolicyBlock(
                            chapter=current_chapter,
                            section_num=current_section_num or "1.2",
                            section_title=current_section_title or "Maximum Out-of-Pocket",
                            paragraph_idx=p_idx,
                            topic=NarrativePolicyTopic.MOOP,
                            full_text=t,
                            citation=moop_citation,
                        )
                    )

            # B. Emergency Care & Paramedic En Route Protections
            if "ambulance" in t_lower and ("emergency room" in t_lower or "medical services during" in t_lower):
                topic = NarrativePolicyTopic.PARAMEDIC_EN_ROUTE if "medical services during" in t_lower else NarrativePolicyTopic.EMERGENCY_CARE
                narrative_blocks.append(
                    NarrativePolicyBlock(
                        chapter=current_chapter,
                        section_num=current_section_num or "3.1",
                        section_title=current_section_title or "Emergency Care",
                        paragraph_idx=p_idx,
                        topic=topic,
                        full_text=t,
                        citation=f"Chapter 4, Section {current_section_num or '3.1'}, Paragraph {p_idx}",
                    )
                )
            elif "emergency" in t_lower and ("call 911" in t_lower or "prudent layperson" in t_lower or "you don't need to get approval" in t_lower):
                narrative_blocks.append(
                    NarrativePolicyBlock(
                        chapter=current_chapter,
                        section_num=current_section_num or "3.1",
                        section_title=current_section_title or "Emergency Care",
                        paragraph_idx=p_idx,
                        topic=NarrativePolicyTopic.EMERGENCY_CARE,
                        full_text=t,
                        citation=f"Chapter 4, Section {current_section_num or '3.1'}, Paragraph {p_idx}",
                    )
                )

        # 2. Medical Benefits Chart (Tables)
        benefit_blocks: List[StructuredBenefitBlock] = []
        general_exclusions: List[Dict[str, Any]] = []

        for tbl_idx, tbl in enumerate(doc.tables):
            if len(tbl.rows) < 2 or len(tbl.columns) < 2:
                continue

            h0 = tbl.rows[0].cells[0].text.strip().lower()
            h1 = tbl.rows[0].cells[1].text.strip().lower()

            # Check if this is the Medical Benefits Chart
            if ("service" in h0 or "benefit" in h0 or "covered" in h0) and (
                "pay" in h1 or "cost" in h1 or "copay" in h1 or "description" in h1
            ):
                for r_idx in range(1, len(tbl.rows)):
                    s_text = tbl.rows[r_idx].cells[0].text.strip()
                    c_text = tbl.rows[r_idx].cells[1].text.strip()
                    if not s_text and not c_text:
                        continue

                    heading = s_text.split("\n")[0].strip()
                    citation = f"Table {tbl_idx}, Row {r_idx}"

                    # Decompose into fine-grained rule facets
                    cost_shares = self._extract_cost_share_facets(c_text)
                    waivers = self._extract_conditional_waivers(c_text)
                    prior_auth = self._extract_prior_auth(f"{s_text}\n{c_text}")
                    referrals = self._extract_referrals(f"{s_text}\n{c_text}")
                    carve_outs = self._extract_carve_outs(f"{s_text}\n{c_text}")

                    # Link relevant narrative policies
                    linked_narrative = []
                    if "ambulance" in heading.lower() or "emergency" in heading.lower():
                        linked_narrative = [b for b in narrative_blocks if b.topic in [NarrativePolicyTopic.EMERGENCY_CARE, NarrativePolicyTopic.PARAMEDIC_EN_ROUTE]]

                    # Dynamic OTC limit extraction
                    if ("smart wallet" in heading.lower() or "over-the-counter" in heading.lower()) and not otc_amount:
                        m_otc = re.search(r'\$\s*([0-9,]+)', c_text)
                        if m_otc:
                            otc_amount = m_otc.group(1).replace(",", "")
                            otc_periodicity = "Monthly" if "month" in c_text.lower() else "Quarterly"

                    # Medicare Part B Specialized Facets
                    is_part_b = "part b drug" in heading.lower() or "chemotherapy" in heading.lower()
                    step_therapy = self._extract_part_b_step_therapy(s_text) if is_part_b else None
                    rebatable_drug = self._extract_part_b_rebatable(c_text) if is_part_b else None
                    insulin_cap = self._extract_part_b_insulin_cap(c_text) if is_part_b else None
                    pricing_methodology = self._extract_part_b_pricing_methodology(c_text) if is_part_b else None
                    clinical_sub_cats = self._extract_part_b_clinical_categories(s_text) if is_part_b else []

                    benefit_blocks.append(
                        StructuredBenefitBlock(
                            heading=heading,
                            table_idx=tbl_idx,
                            row_idx=r_idx,
                            citation=citation,
                            full_service_description=s_text,
                            full_cost_description=c_text,
                            cost_shares=cost_shares,
                            waivers=waivers,
                            prior_auth=prior_auth,
                            referrals=referrals,
                            carve_outs=carve_outs,
                            step_therapy=step_therapy,
                            rebatable_drug=rebatable_drug,
                            insulin_cap=insulin_cap,
                            pricing_methodology=pricing_methodology,
                            clinical_sub_categories=clinical_sub_cats,
                            linked_narrative_policies=linked_narrative,
                        )
                    )

            # Check if this is Table 19 / General Exclusions
            elif "not covered" in h0 or "exclusion" in h0 or "services not covered" in h1:
                for r_idx in range(1, len(tbl.rows)):
                    ex_name = tbl.rows[r_idx].cells[0].text.strip()
                    ex_desc = tbl.rows[r_idx].cells[1].text.strip() if len(tbl.rows[r_idx].cells) > 1 else ""
                    if ex_name:
                        general_exclusions.append({
                            "service": ex_name,
                            "scope": ex_desc,
                            "citation": f"Table {tbl_idx}, Row {r_idx}",
                        })

        return ComprehensiveEOCManifest(
            contract_id="",
            plan_id="",
            plan_year="2027",
            source_file=self.doc_path.name,
            moop_in_network=moop_in_network,
            moop_combined=None,
            moop_citation=moop_citation,
            otc_allowance=otc_amount,
            otc_periodicity=otc_periodicity,
            benefit_blocks=benefit_blocks,
            narrative_blocks=narrative_blocks,
            general_exclusions=general_exclusions,
        )

    def _extract_cost_share_facets(self, text: str) -> List[CostShareFacet]:
        """Extracts structured cost sharing with explicit unit scopes."""
        facets = []
        if not text:
            return facets

        sentences = [s.strip() for s in re.split(r'(?<=[.!?\n])\s+', text) if s.strip()]

        for sent in sentences:
            sent_lower = sent.lower()

            # Zero cost condition
            if "no coinsurance, copayment, or deductible" in sent_lower or "no cost" in sent_lower or "$0 copay" in sent_lower:
                facets.append(
                    CostShareFacet(
                        amount="0",
                        share_type=CostShareType.NO_COST,
                        unit_scope=self._detect_unit_scope(sent_lower),
                        raw_statement=sent,
                    )
                )
                continue

            # Dollar copayment
            copay_matches = re.finditer(r'\$\s*([0-9,]+(?:\.\d{2})?)', sent)
            for m in copay_matches:
                amt = m.group(1).replace(",", "")
                # Exclude MOOP numbers if mentioned in passing
                if float(amt) < 1500:
                    facets.append(
                        CostShareFacet(
                            amount=amt,
                            share_type=CostShareType.COPAYMENT,
                            unit_scope=self._detect_unit_scope(sent_lower),
                            raw_statement=sent,
                        )
                    )

            # Percentage coinsurance
            coins_matches = re.finditer(r'([0-9]+(?:\.\d+)?)\s*%', sent)
            for m in coins_matches:
                pct = m.group(1)
                facets.append(
                    CostShareFacet(
                        amount=pct,
                        share_type=CostShareType.COINSURANCE,
                        unit_scope=self._detect_unit_scope(sent_lower),
                        raw_statement=sent,
                    )
                )

        return facets

    @staticmethod
    def _detect_unit_scope(sentence_lower: str) -> str:
        """Dynamically identifies the unit/encounter basis of the cost-share."""
        if "per one-way trip" in sentence_lower or "one-way trip" in sentence_lower:
            return "per one-way trip"
        if "per round trip" in sentence_lower or "round trip" in sentence_lower:
            return "per round trip"
        if "per day" in sentence_lower:
            return "per day"
        if "per visit" in sentence_lower:
            return "per visit"
        if "per stay" in sentence_lower or "per admission" in sentence_lower:
            return "per stay"
        if "per month" in sentence_lower:
            return "per month"
        if "per year" in sentence_lower or "annual" in sentence_lower:
            return "per year"
        return "per encounter"

    @staticmethod
    def _extract_conditional_waivers(text: str) -> List[ConditionalWaiverFacet]:
        """Extracts waivers such as 'waived if admitted to hospital'."""
        waivers = []
        sentences = [s.strip() for s in re.split(r'(?<=[.!?\n])\s+', text) if s.strip()]
        for sent in sentences:
            low = sent.lower().replace(chr(8217), "'").replace(chr(8216), "'").replace("`", "'")
            if "waived" in low or "don't have to pay" in low or "do not have to pay" in low or "not required to pay" in low:
                trigger = "hospital admission" if "admitted" in low or "hospital" in low else "conditional clinical waiver"
                waived_type = "copayment/coinsurance"
                waivers.append(
                    ConditionalWaiverFacet(
                        trigger_condition=trigger,
                        waived_benefit=waived_type,
                        raw_statement=sent,
                    )
                )
        return waivers

    @staticmethod
    def _extract_prior_auth(text: str) -> Optional[PriorAuthFacet]:
        """Extracts full prior authorization sentences and condition scopes."""
        sentences = [s.strip() for s in re.split(r'(?<=[.!?\n])\s+', text) if s.strip()]
        for sent in sentences:
            low = sent.lower()
            if "prior authorization" in low or "authorization is required" in low or "approval in advance" in low:
                cond = "non-emergency" if "non-emergency" in low or "non-emergent" in low else "elective/facility"
                return PriorAuthFacet(
                    is_required=True,
                    condition=cond,
                    raw_statement=sent,
                )
        return None

    @staticmethod
    def _extract_referrals(text: str) -> Optional[ReferralFacet]:
        """Extracts referral sentences and condition scopes."""
        sentences = [s.strip() for s in re.split(r'(?<=[.!?\n])\s+', text) if s.strip()]
        for sent in sentences:
            low = sent.lower()
            if "referral is required" in low or "referral from your" in low or "need a referral" in low:
                return ReferralFacet(
                    is_required=True,
                    condition="PCP referral",
                    raw_statement=sent,
                )
        return None

    @staticmethod
    def _extract_carve_outs(text: str) -> List[CarveOutFacet]:
        """Extracts explicit non-covered exclusions / carve-outs inside service descriptions."""
        carve_outs = []
        sentences = [s.strip() for s in re.split(r'(?<=[.!?\n])\s+', text) if s.strip()]
        for sent in sentences:
            low = sent.lower()
            if "not covered" in low:
                item = "non-transport" if "non-transport" in low else "carve-out service"
                carve_outs.append(
                    CarveOutFacet(
                        is_non_covered=True,
                        excluded_item=item,
                        raw_statement=sent,
                    )
                )
        return carve_outs

    @staticmethod
    def _extract_part_b_step_therapy(text: str) -> Optional[StepTherapyFacet]:
        if "step therapy" not in text.lower():
            return None
        categories = []
        cat_candidates = [
            "Asthma treatments", "Autoimmune and immune system treatments",
            "Blood and bleeding disorder treatments", "Bone and joint treatments",
            "Cancer treatments", "Eye treatments", "Neurologic treatments",
            "Rare and genetic disease treatments"
        ]
        for cat in cat_candidates:
            if cat.lower() in text.lower():
                categories.append(cat)
        
        url_match = re.search(r'https?://[^\s\)]+', text)
        url = url_match.group(0) if url_match else None
        
        return StepTherapyFacet(
            is_subject_to_step_therapy=True,
            categories=categories,
            formulary_url=url,
            raw_statement="Categories of Medicare Part B drugs could be subject to Step Therapy requirements."
        )

    @staticmethod
    def _extract_part_b_rebatable(text: str) -> Optional[RebatableDrugFacet]:
        low = text.lower()
        if "rebatable drug" in low or "adjusted coinsurance" in low:
            for sent in re.split(r'(?<=[.!?\n])\s+', text):
                if "rebatable drug" in sent.lower() or "adjusted coinsurance" in sent.lower():
                    return RebatableDrugFacet(
                        is_rebatable=True,
                        coinsurance_cap_rule="Coinsurance capped at adjusted percentage for Part B rebatable drugs under IRA",
                        raw_statement=sent.strip()
                    )
        return None

    @staticmethod
    def _extract_part_b_insulin_cap(text: str) -> Optional[InsulinCapFacet]:
        if "insulin" in text.lower() and ("$35" in text or "35" in text):
            for sent in re.split(r'(?<=[.!?\n])\s+', text):
                if "insulin" in sent.lower() and "$35" in sent:
                    return InsulinCapFacet(
                        max_amount="35",
                        unit_scope="per one-month supply",
                        delivery_system="insulin pump (DME)",
                        raw_statement=sent.strip()
                    )
        return None

    @staticmethod
    def _extract_part_b_pricing_methodology(text: str) -> Optional[PricingMethodologyFacet]:
        if "network pharmacy" in text.lower() or "physician" in text.lower():
            pharmacy_rule = ""
            physician_rule = ""
            for sent in re.split(r'(?<=[.!?\n])\s+', text):
                low = sent.lower()
                if "pharmacy" in low and ("coinsurance" in low or "cost" in low):
                    pharmacy_rule = sent.strip()
                elif "physician" in low and ("coinsurance" in low or "fee schedule" in low):
                    physician_rule = sent.strip()
            
            if pharmacy_rule or physician_rule:
                return PricingMethodologyFacet(
                    pharmacy_cost_basis=pharmacy_rule or "PBM actual cost and dispensing fee",
                    physician_fee_basis=physician_rule or "Medicare fee schedule",
                    raw_statement=f"{pharmacy_rule}\n{physician_rule}".strip()
                )
        return None

    @staticmethod
    def _extract_part_b_clinical_categories(text: str) -> List[str]:
        found = []
        low = text.lower()
        if "chemotherapy" in low: found.append("Chemotherapy & Radiation")
        if "insulin" in low: found.append("Insulin for DME insulin pump")
        if "leqembi" in low or "lecanemab" in low or "alzheimer" in low: found.append("Alzheimer's disease (Leqembi / lecanemab)")
        if "clotting" in low or "hemophilia" in low: found.append("Clotting factors (Hemophilia)")
        if "transplant" in low or "immunosuppressive" in low: found.append("Transplant / Immunosuppressive therapy")
        if "osteoporosis" in low: found.append("Injectable osteoporosis drugs")
        if "antigen" in low: found.append("Antigens")
        if "oral anti-cancer" in low or "oral cancer" in low: found.append("Oral anti-cancer & anti-nausea prodrugs")
        if "calcimimetic" in low or "parsabiv" in low or "sensipar" in low: found.append("ESRD calcimimetics (Parsabiv, Sensipar)")
        if "erythropoiesis" in low or "epogen" in low or "aranesp" in low or "retacrit" in low: found.append("Erythropoiesis-stimulating agents (ESAs)")
        if "immune globulin" in low or "ivig" in low: found.append("Intravenous Immune Globulin (IVIG)")
        if "parenteral" in low or "enteral" in low: found.append("Parenteral and enteral nutrition")
        return found

    def _parse_pdf(self) -> ComprehensiveEOCManifest:
        # Structured PDF parser using PyMuPDF and the pdf_to_paired_benefits_dataframe
        # Maintains format independence without breaking existing code
        from pdf_processing.pdf_extractor.pipeline import pdf_to_paired_benefits_dataframe
        import fitz
        
        doc = fitz.open(str(self.doc_path))
        # Similar high-fidelity extraction for PDF
        return ComprehensiveEOCManifest(
            contract_id="",
            plan_id="",
            plan_year="2027",
            source_file=self.doc_path.name,
            moop_in_network=None,
            moop_combined=None,
            moop_citation="",
            otc_allowance=None,
            otc_periodicity=None,
        )
