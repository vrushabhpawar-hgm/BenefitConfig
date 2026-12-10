"""
shared/modifier_glossary.py
===========================
Authoritative Medicare Advantage CMS Modifier Glossary & Policy Disambiguation.

Categorizes CMS healthcare billing modifiers used in Medicare Advantage benefit grids,
defining their clinical meanings, statutory triggers, EOC search keywords, and cost-share
reconciliation behaviors.

Authoritative References:
- CMS Claims Processing Manual (Pub. 100-04), Chapters 12, 13, 15, 18, 32.
- CMS Medicare Benefit Policy Manual (Pub. 100-02), Chapter 15.
- Medicare National Coverage Determinations (NCDs) & Local Coverage Determinations (LCDs).
"""

from typing import Dict, List, Optional, Tuple, Any
from dataclasses import dataclass
import re


@dataclass
class ModifierDefinition:
    code: str
    name: str
    category: str
    description: str
    clinical_trigger: str
    eoc_keywords: List[str]
    cost_share_behavior: str  # "INHERIT_BASE" | "CHECK_EOC_EXCEPTION_THEN_INHERIT" | "STATUTORY_PRESERVATION"
    cms_manual_reference: str


MODIFIER_GLOSSARY: Dict[str, ModifierDefinition] = {
    # -------------------------------------------------------------------------
    # 1. Clinical Policy & Medical Necessity Extensions
    # -------------------------------------------------------------------------
    "KX": ModifierDefinition(
        code="KX",
        name="Requirements Specified in Medical Policy Have Been Met",
        category="CLINICAL_POLICY_EXTENSION",
        description=(
            "Attests that services meet specific medical necessity criteria and documentation "
            "requirements specified in Medicare policy. In Medicare Advantage benefit grids, "
            "it represents coverage beyond initial session caps (e.g. Cardiac Rehab visits 37-72, "
            "Pulmonary Rehab visits 37-72, Acupuncture for chronic low back pain visits 13-20, "
            "or physical/occupational/speech therapy threshold exceptions)."
        ),
        clinical_trigger=(
            "Triggered when a member exhausts initial covered sessions (e.g. 36 cardiac rehab visits) "
            "and qualifies for additional sessions under documented medical necessity."
        ),
        eoc_keywords=[
            "if you qualify", "more sessions", "additional sessions", "spread out",
            "medical necessity", "qualifying criteria", "extended sessions"
        ],
        cost_share_behavior="INHERIT_BASE",
        cms_manual_reference="CMS Pub 100-02, Ch. 15, §232 (Cardiac Rehab); CMS Pub 100-04, Ch. 5, §10.2",
    ),

    # -------------------------------------------------------------------------
    # 2. Preventive to Diagnostic Conversions
    # -------------------------------------------------------------------------
    "PT": ModifierDefinition(
        code="PT",
        name="Colorectal Screening Converted to Diagnostic / Other Procedure",
        category="PREVENTIVE_TO_DIAGNOSTIC",
        description=(
            "Appended to a screening colorectal cancer exam (colonoscopy, sigmoidoscopy) that "
            "resulted in a biopsy, excision, or polyp removal, converting an otherwise $0 preventive "
            "service into a diagnostic procedure. Under ACA and Medicare rules, member cost sharing "
            "may be waived or subject to diagnostic cost-sharing depending on plan year & carrier policy."
        ),
        clinical_trigger=(
            "Triggered when a physician identifies and removes a polyp or abnormal tissue during "
            "a routine screening colonoscopy."
        ),
        eoc_keywords=[
            "polyp", "biopsy", "removes a polyp", "other tissue", "diagnostic exam",
            "removal of tissue", "colorectal cancer screening", "screening becomes"
        ],
        cost_share_behavior="CHECK_EOC_EXCEPTION_THEN_INHERIT",
        cms_manual_reference="CMS Pub 100-04, Ch. 18, §60.1; Section 4104 of the Affordable Care Act",
    ),

    "33": ModifierDefinition(
        code="33",
        name="Preventive Services Mandated Under Section 2713 of Public Health Service Act",
        category="PREVENTIVE_ACA_MANDATE",
        description=(
            "Indicates a service is a preventive service furnished pursuant to ACA mandates "
            "requiring $0 cost-sharing (no copayment, deductible, or coinsurance). Appended to "
            "non-standard codes that qualify for statutory $0 preventive coverage."
        ),
        clinical_trigger="Triggered for any USPSTF Grade A or B preventive service.",
        eoc_keywords=["preventive", "zero cost", "no coinsurance", "no copayment", "$0"],
        cost_share_behavior="CHECK_EOC_EXCEPTION_THEN_INHERIT",
        cms_manual_reference="CMS Pub 100-04, Ch. 18, §1.2; Section 2713 PHS Act",
    ),

    # -------------------------------------------------------------------------
    # 3. Component Splits (Professional vs. Technical)
    # -------------------------------------------------------------------------
    "26": ModifierDefinition(
        code="26",
        name="Professional Component",
        category="COMPONENT_SPLIT",
        description=(
            "Identifies the physician's professional component of a diagnostic, radiology, or "
            "laboratory service (interpretation, report, physician oversight), excluding the "
            "facility/technical component (equipment, supplies, technician staff)."
        ),
        clinical_trigger="Triggered when billing physician interpretation separately from facility fees.",
        eoc_keywords=[
            "professional fee", "physician services", "doctor fee", "interpretation",
            "professional component"
        ],
        cost_share_behavior="CHECK_EOC_EXCEPTION_THEN_INHERIT",
        cms_manual_reference="CMS Pub 100-04, Ch. 13, §20.1 (Radiology); Ch. 23",
    ),

    "TC": ModifierDefinition(
        code="TC",
        name="Technical Component",
        category="COMPONENT_SPLIT",
        description=(
            "Identifies the facility/technical component of a diagnostic or radiology procedure, "
            "covering equipment, facility overhead, imaging supplies, and technical staff."
        ),
        clinical_trigger="Triggered when a facility bills equipment and technical overhead separately.",
        eoc_keywords=[
            "facility fee", "technical component", "hospital outpatient", "equipment"
        ],
        cost_share_behavior="CHECK_EOC_EXCEPTION_THEN_INHERIT",
        cms_manual_reference="CMS Pub 100-04, Ch. 13, §20.1",
    ),

    # -------------------------------------------------------------------------
    # 4. Telehealth & Modality Modifiers
    # -------------------------------------------------------------------------
    "95": ModifierDefinition(
        code="95",
        name="Synchronous Telemedicine via Audio/Video Telecom System",
        category="TELEHEALTH_MODALITY",
        description=(
            "Indicates a real-time, two-way interactive audio and video encounter furnished "
            "via telehealth. In grid determinants (e.g. TELEHEALTH_TELEMED_DENY_POS_11_MOD_95), "
            "it may also intersect with Place of Service (POS) operational claims validation."
        ),
        clinical_trigger="Triggered when an evaluation or management visit is conducted via synchronous video.",
        eoc_keywords=["telehealth", "telemedicine", "virtual visit", "audio and video"],
        cost_share_behavior="CHECK_EOC_EXCEPTION_THEN_INHERIT",
        cms_manual_reference="CMS Pub 100-04, Ch. 12, §190 (Telehealth Services)",
    ),

    # -------------------------------------------------------------------------
    # 5. Ambulance Origin & Destination Modifiers
    # -------------------------------------------------------------------------
    "HH": ModifierDefinition(
        code="HH",
        name="Ambulance Trip Origin: Hospital, Destination: Hospital",
        category="AMBULANCE_ORIGIN_DESTINATION",
        description=(
            "Ambulance two-letter modifier indicating an inter-facility transfer from one hospital (H) "
            "to another hospital (H) (e.g. transfer for higher level of specialized cardiac/trauma care)."
        ),
        clinical_trigger="Triggered during inpatient or emergency inter-hospital patient transfers.",
        eoc_keywords=["transfer between hospitals", "ambulance services", "inter-facility transfer", "admitted to the hospital"],
        cost_share_behavior="CHECK_EOC_EXCEPTION_THEN_INHERIT",
        cms_manual_reference="CMS Pub 100-04, Ch. 15, §30 (Ambulance Fee Schedule)",
    ),

    # -------------------------------------------------------------------------
    # 6. Specialty Specific Modifiers
    # -------------------------------------------------------------------------
    "AB": ModifierDefinition(
        code="AB",
        name="Audiology Diagnostic Evaluation",
        category="SPECIALTY_DIAGNOSTIC",
        description=(
            "Specific audiology modifier indicating a direct diagnostic hearing or balance evaluation "
            "performed by a qualified audiologist."
        ),
        clinical_trigger="Triggered during diagnostic hearing and balance examinations.",
        eoc_keywords=["hearing exam", "diagnostic hearing", "audiologist", "balance exam"],
        cost_share_behavior="INHERIT_BASE",
        cms_manual_reference="CMS Pub 100-04, Ch. 12, §30 (Audiology Services)",
    ),

    # -------------------------------------------------------------------------
    # 7. Statutory Exclusion & Operational Billing Codes
    # -------------------------------------------------------------------------
    "GY": ModifierDefinition(
        code="GY",
        name="Item or Service Statutorily Excluded",
        category="STATUTORY_EXCLUSION",
        description=(
            "Notice of statutory exclusion; item or service does not meet the definition of any Medicare "
            "benefit. Used to generate a denial for claims submission to secondary payer."
        ),
        clinical_trigger="Billed when a service is statutorily non-covered by traditional Medicare.",
        eoc_keywords=["statutorily excluded", "not covered", "exclusions"],
        cost_share_behavior="STATUTORY_PRESERVATION",
        cms_manual_reference="CMS Pub 100-04, Ch. 1, §60",
    ),

    "GZ": ModifierDefinition(
        code="GZ",
        name="Item or Service Expected to be Denied as Not Reasonable and Necessary",
        category="STATUTORY_EXCLUSION",
        description=(
            "Indicates the provider expects a medical necessity denial and no Advance Beneficiary "
            "Notice (ABN) was signed by the beneficiary."
        ),
        clinical_trigger="Billed when service is not medically necessary and no ABN exists.",
        eoc_keywords=["not medically necessary", "denial"],
        cost_share_behavior="STATUTORY_PRESERVATION",
        cms_manual_reference="CMS Pub 100-04, Ch. 1, §60",
    ),

    "59": ModifierDefinition(
        code="59",
        name="Distinct Procedural Service",
        category="UNBUNDLING_MODIFIER",
        description=(
            "Identifies procedures/services, other than E/M, not normally reported together, but "
            "appropriate under the circumstances (independent encounter, different anatomical site)."
        ),
        clinical_trigger="Used to unbundle services that are clinically separate and distinct.",
        eoc_keywords=[],
        cost_share_behavior="INHERIT_BASE",
        cms_manual_reference="CMS Pub 100-04, Ch. 23; NCCI Policy Manual",
    ),
}


def parse_modifier_from_determinant(det_str: str) -> Tuple[str, Optional[str], Optional[ModifierDefinition]]:
    """
    Parses a determinant string (e.g. 'CARDIAC_REHAB_OFF_1_MOD_KX' or 'DIAG_COLONOSCOPY_MOD_PT')
    and extracts:
      1. clean_base_det: 'CARDIAC_REHAB_OFF_1'
      2. mod_code: 'KX'
      3. mod_info: ModifierDefinition or None

    Handles variations:
      - 'CARDIAC_REHAB_OFF_1_MOD_KX' -> ('CARDIAC_REHAB_OFF_1', 'KX')
      - 'ACUPUNCTURE_PROCEDURES_MOD_KX_1' -> ('ACUPUNCTURE_PROCEDURES_1', 'KX')
      - 'COLONOSCOPY MOD 33' -> ('COLONOSCOPY', '33')
    """
    s = str(det_str or "").strip()
    match = re.search(r'[_ ]MOD[ _]([A-Z0-9]{2,3})(?:[ _](\d+))?', s, re.I)
    if not match:
        return s, None, None

    mod_code = match.group(1).upper()
    trailing_suffix = f"_{match.group(2)}" if match.group(2) else ""

    # Strip the modifier chunk from the string to get the base determinant name
    clean_base = re.sub(r'[_ ]MOD[ _][A-Z0-9]{2,3}(?:[ _]\d+)?', trailing_suffix, s, flags=re.I).strip(" _")
    mod_info = MODIFIER_GLOSSARY.get(mod_code)

    return clean_base, mod_code, mod_info


def inspect_eoc_for_modifier_exception(mod_info: ModifierDefinition, eoc_snippet: str) -> Optional[Dict[str, Any]]:
    """
    Scans retrieved EOC benefit text to detect if the plan document explicitly states
    a separate, specific cost-sharing rule for this modifier's clinical condition.
    """
    if not mod_info or not mod_info.eoc_keywords or not eoc_snippet:
        return None

    text_lower = eoc_snippet.lower()
    matching_keywords = [kw for kw in mod_info.eoc_keywords if kw in text_lower]
    if not matching_keywords:
        return None

    # Check for zero cost-sharing / waiver language (handles ASCII and curly apostrophes)
    zero_waiver = bool(re.search(
        r"no coinsurance|no copay|you pay nothing|\$0|cost-sharing is waived|don[\'’`\s\?]?t have to pay|do not have to pay|no additional charge",
        text_lower,
        re.I
    ))

    # Check for explicit dollar or percentage
    dollar_matches = re.findall(r'\$\s*(\d+(?:\.\d{2})?)', text_lower)
    pct_matches = re.findall(r'(\d+)\s*%', text_lower)

    return {
        "modifier": mod_info.code,
        "matched_keywords": matching_keywords,
        "is_waived_zero_cost": zero_waiver,
        "found_dollars": dollar_matches,
        "found_percentages": pct_matches,
        "context_excerpt": eoc_snippet[:300]
    }
