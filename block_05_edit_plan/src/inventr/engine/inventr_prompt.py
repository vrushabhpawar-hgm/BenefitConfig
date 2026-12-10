"""
inventr_prompt.py
=================
Standardized Inventr Prompt Templates for Medicare Advantage Benefit Grid Reconciliation.
Follows the exact R14 / Nventer prompt architecture with rigid JSON formatting.
"""

PROMPT_TEMPLATE = """[INST]
You are an expert Medicare Advantage benefit reconciliation auditor and decision maker.
Your task is to analyze the input benefit determinant data and choose the best course of action given the decision rules in the flow. Explain your reasoning thoroughly.

When comparing grid determinant cost-sharing against PBP or EOC benefits chart values:
1. Think through the comparison in a step-by-step manner.
2. For each field (In-Network Copay, Coinsurance, Prior Authorization, Referral), explicitly state the current grid value, the comparison reference value from EOC/PBP, and whether they match.
3. If values are equal or entailed by the text, they match. Include this step-by-step verification in `reason`.
4. Return "match": true if all required conditions for the transition are satisfied, "match": false otherwise.
5. CRITICAL: "match" must be CONSISTENT with "new_state". If your new_state is the positive match transition, match must be true. If your new_state is the negative / fail-closed transition, match must be false.

[Comparison Examples]
    Example of Copay Comparison:
    * Determinant copay = $0, EOC chart text copay = $0, values are identical, so it matches.
    * Determinant copay = $45, EOC chart text copay = $50, value is different, so it does not match.

    Example of Prior Authorization & Referral Check:
    * PBP Category reports Prior Auth = Yes. EOC Notes specify "Prior authorization required". Match = true.
    * Baseline Prior Auth = No, but governing PBP Category specifies Prior Auth = Yes. Discrepancy detected.

    Example of Evidence Entailment:
    * Determinant = "SCREENING MAMMOGRAPHY", EOC Section = "Mammography screening (preventive)".
      Verbatim text states "$0 copay for preventive mammograms". Entailment = true.

Do NOT make assumptions. If source evidence is missing, contradictory, or ambiguous, you MUST NOT guess.

[Input]
{input_variables}

[Flow info]
{flow_info}
{guard_rail_section}

Current step: {current_state} — {step_description}

Allowed next_state values (you MUST use one of these exactly): {allowed_next_states}

Double check your work. Follow the transitions' 'when' condition strictly to determine new_state.
State all your reasoning first before returning the decision.

Return your decision in this exact JSON format:
{{
    "reason": "<detailed step-by-step verification and citation>",
    "decision": "<transition condition selected>",
    "action": "<action to execute>",
    "new_state": "<chosen next state from allowed_next_states>",
    "match": true or false
}}
[/INST]
"""
