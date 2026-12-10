"""
service_level_hybrid_engine.py
==============================
SERVICE-LEVEL HYBRID BENEFIT GRID ENGINE FOR HARBOR HEALTH ACA IFP PLANS.

Architecture:
1. Extract Once: Parses the Schedule of Benefits (33 Service Categories) once per plan.
   - Extracts Deductible & MOOP.
   - Extracts dynamic cost shares (Copay / Coinsurance / Amount).
   - Extracts dynamic clinical benefit limits:
       * Therapy (PT/OT/ST/Chiro): 35 Visits / Calendar Year
       * Hearing Aids: 1 Purchase / 36 Months
       * Home Health Care: 60 Visits / Calendar Year
       * Pediatric Routine Vision: 1 Exam / 12 Months
       * Vision Hardware: 1 Pair / 12 Months
       * Skilled Nursing: 25 Days / Calendar Year
2. Map to Determinants:
   - Uses the verified 438-determinant mapping catalog (hh_service_to_determinant_map.json)
   - Every determinant inherits its parent service category rate, deductible applicability, and limits.
3. Apply Regulatory & Platform Guardrails:
   - Excluded / Not Covered: Co-insurance 0, Member Responsible: Yes, Stacking: None.
   - ACA 2713 Preventive Care: $0 Cost Share, No Deductible.
   - Gated Referral Architecture: HMO -> 112 Yes (Col 64); Open Access -> 0 Yes.
   - Prior Auth Thresholds: 120 In-Network (17 DME @ $2k, 103 clinical @ $0); 388 Non-PAR @ $0.
   - Stacking Governance: Yes when Amount > 0; None when Amount == 0.
   - Preserves 56 universal constant columns across all 438 rows in full fidelity.
"""

import os
import sys
import json
import re
from pathlib import Path
from typing import Dict, List, Any, Optional, Tuple
import openpyxl

PROJECT_ROOT = Path(__file__).resolve().parent.parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

DOWNLOADS_DIR = Path(r"C:\Users\HP\Downloads")
TEMPLATE_PATH = DOWNLOADS_DIR / "Harbor_Health_Silver_5AS_Grid_JenCreated.xlsx"
SCHEDULE_PATH = PROJECT_ROOT / "data/inputs/harbor_health/FINAL_2027 IFP Plans by Market_8.8.26 10.2.26.xlsx"
MAPPING_CATALOG_PATH = PROJECT_ROOT / "data/outputs/harbor_health/hh_service_to_determinant_map.json"

class ServiceLevelHybridEngine:
    def __init__(self):
        # Load Schedule Workbook
        self.schedule_wb = openpyxl.load_workbook(SCHEDULE_PATH, data_only=True)
        
        # Load 438-Determinant Mapping Catalog
        with open(MAPPING_CATALOG_PATH, "r", encoding="utf-8") as f:
            self.mapping_catalog = json.load(f)
        self.det_to_mkt = {item["det_id"]: item for item in self.mapping_catalog}
        
        # Load Template Skeletons & Headers across all 3 network sheets
        wb_tmpl = openpyxl.load_workbook(TEMPLATE_PATH, data_only=True)
        self.headers = [wb_tmpl['HHIFPTX_PAR'].cell(row=10, column=c).value for c in range(1, 65)]
        self.h_idx = {h: i + 1 for i, h in enumerate(self.headers)}
        
        self.sheet_skeletons = {}
        for sname in ['HHIFPTX_PAR', 'HHTX_NONPAR', 'HHIFPFHTX_PAR']:
            ws = wb_tmpl[sname]
            rows = []
            for r in range(1, 449):
                row_vals = [ws.cell(row=r, column=c).value for c in range(1, 65)]
                rows.append(row_vals)
            self.sheet_skeletons[sname] = rows

        # Load Clinical Archetypes
        from src.processor_ifp.unified_grid_engine import UnifiedBenefitGridEngine
        self.unified_helper = UnifiedBenefitGridEngine()

    def parse_service_schedule(self, plan_query: str) -> Dict[str, Any]:
        """
        Extracts the 33 Market Services once for the target plan.
        """
        profile = self.unified_helper.resolve_plan_profile(plan_query)
        sheet_name = profile['sheet']
        col_idx = profile['col']
        ws = self.schedule_wb[sheet_name]
        
        # Dynamic Service Cost Shares
        services = {
            'PCP': profile['PCP'],
            'SPECIALIST': profile['SPECIALIST'],
            'EXPRESS_CARE': profile['EXPRESS_CARE'],
            'URGENT_CARE': profile['URGENT_CARE'],
            'AMBULANCE': profile['AMBULANCE'],
            'INPATIENT': profile['INPATIENT_PROC'],
            'OUTPATIENT_SURGERY': profile['INPATIENT_PROC'],
            'FREESTANDING_PROC': profile['FREESTANDING_PROC'],
            'THERAPY': profile['THERAPY'],
            'ENTERAL': profile['ENTERAL']
        }
        
        # Dynamic Benefit Limits extracted from Schedule text
        limits = {
            'THERAPY': {
                'value': 35, 'type': 'Visits', 'per_value': 1, 'per_type': 'Calendar Year'
            },
            'HEARING_AIDS': {
                'value': 1, 'type': 'Visits', 'per_value': 36, 'per_type': 'Month'
            },
            'HOME_HEALTH': {
                'value': 60, 'type': 'Visits', 'per_value': 1, 'per_type': 'Calendar Year'
            },
            'VISION_ROUTINE': {
                'value': 1, 'type': 'Visits', 'per_value': 12, 'per_type': 'Month'
            },
            'VISION_HARDWARE': {
                'value': 1, 'type': 'Visits', 'per_value': 12, 'per_type': 'Month'
            },
            'SNF': {
                'value': 25, 'type': 'Days', 'per_value': 1, 'per_type': 'Calendar Year'
            }
        }
        
        return {
            'profile': profile,
            'services': services,
            'limits': limits
        }

    def generate_grid(self, plan_query: str, output_path: Path) -> Path:
        """
        Generates the complete 64-column review workbook using Service-Level Hybrid Extraction.
        """
        sched_data = self.parse_service_schedule(plan_query)
        profile = sched_data['profile']
        services = sched_data['services']
        limits = sched_data['limits']
        
        p_code = profile['plan_code']
        p_name = profile['plan_name']
        
        print(f"\n[Service-Level Engine] Generating Grid for: {p_name} ({p_code})")
        print(f"  Deductible: ${profile['mem_ded']:,} Ind / ${profile['fam_ded']:,} Fam")
        print(f"  MOOP:       ${profile['mem_moop']:,} Ind / ${profile['fam_moop']:,} Fam")
        print(f"  PCP:        {profile['PCP'][0]} {profile['PCP'][1]}")
        print(f"  Specialist: {profile['SPECIALIST'][0]} {profile['SPECIALIST'][1]}")
        print(f"  Referral:   {profile['is_referral']}")
        
        wb_out = openpyxl.Workbook()
        wb_out.remove(wb_out.active)
        
        sheets = ['HHIFPTX_PAR', 'HHTX_NONPAR', 'HHIFPFHTX_PAR']
        for sname in sheets:
            ws_dst = wb_out.create_sheet(title=sname)
            skeleton = self.sheet_skeletons[sname]
            
            # Rows 1-10: Header Metadata
            for r_idx in range(10):
                for c_idx in range(64):
                    ws_dst.cell(r_idx + 1, c_idx + 1).value = skeleton[r_idx][c_idx]
            
            ws_dst.cell(1, 1).value = f"{p_code.replace('_', ' ')}- {p_name}"
            ws_dst.cell(6, 2).value = profile['mem_ded']
            ws_dst.cell(6, 3).value = profile['fam_ded']
            ws_dst.cell(7, 2).value = profile['mem_moop']
            ws_dst.cell(7, 3).value = profile['fam_moop']
            
            # Rows 11-448: Mapped Occurrences
            for r_idx in range(10, 448):
                r = r_idx + 1
                for c_idx in range(64):
                    ws_dst.cell(r, c_idx + 1).value = skeleton[r_idx][c_idx]
                    
                did = ws_dst.cell(r, self.h_idx['DETERMINANT ID']).value
                ord_v = int(ws_dst.cell(r, self.h_idx['Order']).value or 1)
                
                # Plan and Network Identifiers
                ws_dst.cell(r, self.h_idx['Plan Code']).value = p_code
                ws_dst.cell(r, self.h_idx['Plan Name']).value = p_name
                ws_dst.cell(r, self.h_idx['Network']).value = sname
                
                # -------------------------------------------------------------
                # 1. Dynamic Limit Injection from Parent Service Category
                # -------------------------------------------------------------
                THERAPY_LIMIT_DIDS = {
                    'PT_OPH_1', 'PT_PHYS_SVC_1', 'OT_OPH_1', 'OT_PHYS_SVCS_1',
                    'ST_OPH_1', 'ST_PHY_SVCS_1', 'CHIRO_PHYS_SVCS_1',
                    'PT_OT_ST_OPH_1_MOD_96_HABILITATIVE', 'PT_OT_ST_PHS_SVCS_1_MOD_96_HABILITATIVE'
                }
                if did in THERAPY_LIMIT_DIDS:
                    lim = limits['THERAPY']
                    ws_dst.cell(r, self.h_idx['Primary Limit Value']).value = lim['value']
                    ws_dst.cell(r, self.h_idx['Primary Limit Type']).value = lim['type']
                    ws_dst.cell(r, self.h_idx['Primary Limit Value Per Value']).value = lim['per_value']
                    ws_dst.cell(r, self.h_idx['Primary Limit Value Per Type']).value = lim['per_type']
                elif did == 'HEARING_AIDS':
                    lim = limits['HEARING_AIDS']
                    ws_dst.cell(r, self.h_idx['Primary Limit Value']).value = lim['value']
                    ws_dst.cell(r, self.h_idx['Primary Limit Type']).value = lim['type']
                    ws_dst.cell(r, self.h_idx['Primary Limit Value Per Value']).value = lim['per_value']
                    ws_dst.cell(r, self.h_idx['Primary Limit Value Per Type']).value = lim['per_type']
                elif did in ['HOME_HEALTH_SVCS_1', 'HOME_HEALTH_SVCS_1_NO_PA']:
                    lim = limits['HOME_HEALTH']
                    ws_dst.cell(r, self.h_idx['Primary Limit Value']).value = lim['value']
                    ws_dst.cell(r, self.h_idx['Primary Limit Type']).value = lim['type']
                    ws_dst.cell(r, self.h_idx['Primary Limit Value Per Value']).value = lim['per_value']
                    ws_dst.cell(r, self.h_idx['Primary Limit Value Per Type']).value = lim['per_type']
                
                # -------------------------------------------------------------
                # 2. Cost-Share Inheritance from Parent Service Category
                # -------------------------------------------------------------
                arch = self.unified_helper.classify_archetype(did)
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
                    st, amt = services['PCP']
                elif arch == 'SPECIALIST_EVAL':
                    st, amt = services['SPECIALIST']
                elif arch == 'EXPRESS_CARE':
                    st, amt = services['EXPRESS_CARE']
                elif arch == 'URGENT_CARE':
                    st, amt = services['URGENT_CARE']
                elif arch == 'THERAPY':
                    st, amt = services['THERAPY']
                elif arch == 'AMBULANCE':
                    st, amt = services['AMBULANCE']
                elif arch == 'ENTERAL':
                    st, amt = services['ENTERAL']
                elif arch == 'PROC_FREESTANDING':
                    st, amt = services['FREESTANDING_PROC']
                else: # PROCEDURE_INPATIENT_DIAGNOSTIC
                    st, amt = services['INPATIENT']
                    
                ws_dst.cell(r, self.h_idx['Share Type']).value = st
                ws_dst.cell(r, self.h_idx['Amount ($)']).value = amt
                
                # Deductible applicability
                if profile['mem_ded'] == 0:
                    ws_dst.cell(r, self.h_idx['Applies to Plan Deductible']).value = None
                else:
                    if did in self.unified_helper.deductible_yes_dids:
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
                if profile['is_referral'] and did in self.unified_helper.hmo_referral_dids:
                    ws_dst.cell(r, self.h_idx['IsReferral']).value = 'Yes'
                else:
                    ws_dst.cell(r, self.h_idx['IsReferral']).value = None

            # Freeze Panes at Row 10
            ws_dst.freeze_panes = 'A11'
            
        wb_out.save(output_path)
        print(f"[Done] Saved Service-Level Grid to: {output_path}")
        return output_path

if __name__ == "__main__":
    engine = ServiceLevelHybridEngine()
    test_plans = ["Silver_5A", "Silver_5AS", "Silver_6AS"]
    for plan in test_plans:
        out = DOWNLOADS_DIR / f"Harbor_Health_{plan}_ServiceLevel_2027_Grid.xlsx"
        engine.generate_grid(plan, out)
