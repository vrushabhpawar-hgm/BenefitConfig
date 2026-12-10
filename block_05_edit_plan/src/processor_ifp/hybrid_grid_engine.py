"""
hybrid_grid_engine.py
=====================
THE BEST-IN-CLASS HYBRID BENEFIT GRID ENGINE FOR HARBOR HEALTH ACA IFP PLANS.

Combines:
1. Occurrence-Aware LLM Inference (Two-Way Semantic Interpretation):
   - Dynamically extracts nuanced cost-shares, copays, coinsurance, and plan year changes.
   - Dynamically extracts clinical and benefit limits (e.g., "35 visits per benefit period",
     "1 pair every 12 months", "1 hearing aid every 36 months").
   - Semantic interpretation of footnotes and client review directives.
   
2. Deterministic Actuarial & Regulatory Guardrails:
   - ACA Actuarial Value & CSR rules (AI/AN $0 Cost Share, CSR 73/87/94, Preventive 2713).
   - HealthAxis platform constraints: Not Covered -> Co-insurance 0, Member Responsible = Yes.
   - Gated Referral Architecture: HMO -> 112 Yes (Col 64); Open Access -> 0 Yes.
   - Prior Authorization Thresholds: 120 In-Network (17 DME @ $2k, 103 clinical @ $0); 388 Non-PAR @ $0.
   - Stacking governance: Stacking = 'Yes' when Amount > 0; None when Amount == 0.
   - Universal 56 constant columns across all 438 canonical rows.
   - 3-Network topology (HHIFPTX_PAR, HHTX_NONPAR, HHIFPFHTX_PAR).
"""

import os
import sys
import json
import shutil
from pathlib import Path
from typing import Dict, List, Any, Optional, Tuple
import openpyxl

PROJECT_ROOT = Path(__file__).resolve().parent.parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))
if str(PROJECT_ROOT / "src") not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT / "src"))

from src.processor_ifp.unified_grid_engine import UnifiedBenefitGridEngine
from src.processor_ifp.llm_occurrence_agent import LLMOccurrenceAgent

DOWNLOADS_DIR = Path(r"C:\Users\HP\Downloads")
TEMPLATE_PATH = DOWNLOADS_DIR / "Harbor_Health_Silver_5AS_Grid_JenCreated.xlsx"
CACHE_DIR = PROJECT_ROOT / "data/outputs/harbor_health"


class HybridBenefitGridEngine:
    def __init__(self):
        self.unified_engine = UnifiedBenefitGridEngine()
        
        # Load canonical template structure (headers & universal columns)
        wb_tmpl = openpyxl.load_workbook(TEMPLATE_PATH, data_only=True)
        ws_tmpl = wb_tmpl['HHIFPTX_PAR']
        self.headers = [ws_tmpl.cell(row=10, column=c).value for c in range(1, 65)]
        self.h_idx = {h: i + 1 for i, h in enumerate(self.headers)}

    def generate_hybrid_grid(self, plan_query: str, output_path: Path) -> Path:
        """
        Executes the Hybrid Generation Engine:
        Unified Profile & Regulatory Guardrails + LLM Occurrence Agent for dynamic limits & semantics.
        """
        profile = self.unified_engine.resolve_plan_profile(plan_query)
        p_code = profile['plan_code']
        p_name = profile['plan_name']
        
        print(f"\n[Hybrid Engine] Reconciling Plan: {p_name} ({p_code})")
        print(f"  Schedule Sheet: {profile['sheet']} | Col {profile['col']}")
        print(f"  Deductible: ${profile['mem_ded']:,} Ind / ${profile['fam_ded']:,} Fam")
        print(f"  MOOP:       ${profile['mem_moop']:,} Ind / ${profile['fam_moop']:,} Fam")
        print(f"  PCP:        {profile['PCP'][0]} {profile['PCP'][1]}")
        print(f"  Specialist: {profile['SPECIALIST'][0]} {profile['SPECIALIST'][1]}")
        print(f"  Referral:   {profile['is_referral']}")
        
        # Initialize Occurrence-Aware LLM Agent
        llm_agent = LLMOccurrenceAgent(p_code, p_name, cache_dir=str(CACHE_DIR))
        
        # Load template
        wb_dst = openpyxl.load_workbook(TEMPLATE_PATH)
        
        # Reconcile across all 3 network tabs
        for sname in ['HHIFPTX_PAR', 'HHTX_NONPAR', 'HHIFPFHTX_PAR']:
            ws_dst = wb_dst[sname]
            
            # Update Metadata Header (Rows 1-10)
            ws_dst.cell(1, 3).value = f"{p_code}- {p_name}"
            ws_dst.cell(6, 4).value = profile['mem_ded']
            ws_dst.cell(6, 5).value = profile['fam_ded']
            ws_dst.cell(7, 4).value = profile['mem_moop']
            ws_dst.cell(7, 5).value = profile['fam_moop']
            
            for r in range(11, 449):
                did = ws_dst.cell(r, self.h_idx['DETERMINANT ID']).value
                ord_v = ws_dst.cell(r, self.h_idx['Order']).value
                
                # Plan and Network Identifiers
                ws_dst.cell(r, self.h_idx['Plan Code']).value = p_code
                ws_dst.cell(r, self.h_idx['Plan Name']).value = p_name
                ws_dst.cell(r, self.h_idx['Network']).value = sname
                
                # -------------------------------------------------------------
                # 1. LLM DYNAMIC BENEFIT LIMIT INJECTION
                # -------------------------------------------------------------
                llm_entry = llm_agent.cache.get(did, {})
                llm_occs = llm_entry.get('occurrences', [])
                llm_occ = next((o for o in llm_occs if o.get('order') == ord_v), llm_occs[0] if llm_occs else None)
                
                if llm_occ and llm_occ.get('primary_limit_value') is not None:
                    ws_dst.cell(r, self.h_idx['Primary Limit Value']).value = llm_occ.get('primary_limit_value')
                    ws_dst.cell(r, self.h_idx['Primary Limit Type']).value = llm_occ.get('primary_limit_type') or 'Visits'
                    ws_dst.cell(r, self.h_idx['Primary Limit Value Per Value']).value = llm_occ.get('primary_limit_per_value') or 1
                    ws_dst.cell(r, self.h_idx['Primary Limit Value Per Type']).value = llm_occ.get('primary_limit_per_type') or 'Benefit Period'
                
                # -------------------------------------------------------------
                # 2. DETERMINISTIC ACTUARIAL ARCHETYPE COST-SHARE
                # -------------------------------------------------------------
                arch = self.unified_engine.classify_archetype(did)
                if arch == 'NOT_COVERED':
                    st, amt = 'Co-insurance', 0
                elif did == 'OPIOID_TREATMENT_SVCS_1':
                    if profile['PCP'][0] == 'Co-insurance' or ord_v == 1:
                        st, amt = 'Co-insurance', 0
                    else:
                        st, amt = 'Co-payment', 0
                elif arch == 'PREVENTIVE_ZERO':
                    if did in ['OB_GYN_ROUTINE_COM', 'SDOH_RISK_ASSESSMENT_G0136_PCP', 'SDOH_RISK_ASSESSMENT_G0136_SPEC']:
                        if profile['PCP'][0] == 'Co-insurance':
                            st, amt = 'Co-insurance', 0
                        else:
                            st, amt = 'Co-payment', 0
                    else:
                        st, amt = 'Co-insurance', 0
                elif arch == 'PCP_OFFICE':
                    st, amt = profile['PCP']
                elif arch == 'SPECIALIST_EVAL':
                    st, amt = profile['SPECIALIST']
                elif arch == 'EXPRESS_CARE':
                    st, amt = profile['EXPRESS_CARE']
                elif arch == 'URGENT_CARE':
                    st, amt = profile['URGENT_CARE']
                elif arch == 'THERAPY':
                    st, amt = profile['THERAPY']
                elif arch == 'AMBULANCE':
                    st, amt = profile['AMBULANCE']
                elif arch == 'ENTERAL':
                    st, amt = profile['ENTERAL']
                elif arch == 'PROC_FREESTANDING':
                    st, amt = profile['FREESTANDING_PROC']
                else: # PROCEDURE_INPATIENT_DIAGNOSTIC
                    st, amt = profile['INPATIENT_PROC']
                    
                ws_dst.cell(r, self.h_idx['Share Type']).value = st
                ws_dst.cell(r, self.h_idx['Amount ($)']).value = amt
                
                # Deductible applicability
                if profile['mem_ded'] == 0:
                    ws_dst.cell(r, self.h_idx['Applies to Plan Deductible']).value = None
                else:
                    if did in self.unified_engine.deductible_yes_dids:
                        ws_dst.cell(r, self.h_idx['Applies to Plan Deductible']).value = 'Yes'
                    else:
                        ws_dst.cell(r, self.h_idx['Applies to Plan Deductible']).value = None
                        
                # Stacking Rule: Yes when Amount > 0; None when Amount == 0
                status = ws_dst.cell(r, self.h_idx['Status']).value
                if status == 'Covered' and amt > 0:
                    ws_dst.cell(r, self.h_idx['Copay Stacking']).value = 'Yes'
                    ws_dst.cell(r, self.h_idx['Coinsurance Stacking']).value = 'Yes'
                else:
                    ws_dst.cell(r, self.h_idx['Copay Stacking']).value = None
                    ws_dst.cell(r, self.h_idx['Coinsurance Stacking']).value = None
                    
                # Referral Rule: HMO -> 112 Yes; Open Access -> 0 Yes
                if profile['is_referral'] and did in self.unified_engine.hmo_referral_dids:
                    ws_dst.cell(r, self.h_idx['IsReferral']).value = 'Yes'
                else:
                    ws_dst.cell(r, self.h_idx['IsReferral']).value = None

        # Freeze Panes at Row 10
        for sname in ['HHIFPTX_PAR', 'HHTX_NONPAR', 'HHIFPFHTX_PAR']:
            wb_dst[sname].freeze_panes = 'A11'

        wb_dst.save(output_path)
        print(f"[Done] Saved Hybrid Grid to: {output_path}")
        return output_path

if __name__ == "__main__":
    engine = HybridBenefitGridEngine()
    test_plan = "Silver_5AS"
    out_file = DOWNLOADS_DIR / f"Harbor_Health_{test_plan}_Hybrid_2027_Grid.xlsx"
    engine.generate_hybrid_grid(test_plan, out_file)
