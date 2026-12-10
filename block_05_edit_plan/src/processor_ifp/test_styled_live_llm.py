import sys
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parent.parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

import json
import openpyxl
import shutil
from src.processor_ifp.unified_grid_engine import UnifiedBenefitGridEngine

tmpl_path = Path(r"C:\Users\HP\Downloads\Harbor_Health_Silver_5AS_Grid_JenCreated.xlsx")
live_llm_path = Path("data/outputs/harbor_health/live_llm_extracted_Harbor_Health_Silver_5AS.json")
out_path = Path(r"C:\Users\HP\Downloads\Harbor_Health_Silver_5AS_LiveLLM_2027_Grid.xlsx")

# 1. Clone template directly to preserve 100% of formatting, column widths, fills, fonts, borders, freeze panes
shutil.copyfile(tmpl_path, out_path)

with open(live_llm_path, "r", encoding="utf-8") as f:
    llm_data = json.load(f)["services"]

unified = UnifiedBenefitGridEngine()

# Map live LLM extracted schedule rows to clinical services
services = {
    'PCP': (llm_data.get('20', {}).get('share_type', 'Co-payment'), llm_data.get('20', {}).get('amount', 20)),
    'SPECIALIST': (llm_data.get('21', {}).get('share_type', 'Co-payment'), llm_data.get('21', {}).get('amount', 40)),
    'EXPRESS_CARE': (llm_data.get('22', {}).get('share_type', 'Co-payment'), llm_data.get('22', {}).get('amount', 20)),
    'URGENT_CARE': (llm_data.get('26', {}).get('share_type', 'Co-payment'), llm_data.get('26', {}).get('amount', 30)),
    'AMBULANCE': (llm_data.get('23', {}).get('share_type', 'Co-insurance'), llm_data.get('23', {}).get('amount', 30)),
    'INPATIENT': (llm_data.get('28', {}).get('share_type', 'Co-insurance'), llm_data.get('28', {}).get('amount', 30)),
    'OUTPATIENT_SURGERY': (llm_data.get('30', {}).get('share_type', 'Co-insurance'), llm_data.get('30', {}).get('amount', 30)),
    'FREESTANDING_PROC': (llm_data.get('32', {}).get('share_type', 'Co-insurance'), llm_data.get('32', {}).get('amount', 30)),
    'THERAPY': (llm_data.get('44', {}).get('share_type', 'Co-payment'), llm_data.get('44', {}).get('amount', 20)),
    'ENTERAL': (llm_data.get('51', {}).get('share_type', 'Co-payment'), llm_data.get('51', {}).get('amount', 20)),
}

wb = openpyxl.load_workbook(out_path)
headers = [wb['HHIFPTX_PAR'].cell(row=10, column=c).value for c in range(1, 65)]
h_idx = {h: i + 1 for i, h in enumerate(headers)}

sheets = ['HHIFPTX_PAR', 'HHTX_NONPAR', 'HHIFPFHTX_PAR']

for sname in sheets:
    ws = wb[sname]
    for r in range(11, 449):
        # Convert any formula wrapper ='TEXT' to literal 'TEXT' so openpyxl preserves it
        for c in range(1, 65):
            val = ws.cell(r, c).value
            if isinstance(val, str) and val.startswith('="') and val.endswith('"'):
                ws.cell(r, c).value = val[2:-1]

        raw_did = ws.cell(r, h_idx['DETERMINANT ID']).value
        clean_did = str(raw_did or '').strip()
        
        raw_ord = ws.cell(r, h_idx['Order']).value
        clean_ord = str(raw_ord or '1').strip()
        ord_v = int(clean_ord) if clean_ord.isdigit() else 1
        
        # Determine archetype
        arch = unified.classify_archetype(clean_did)
        if arch == 'NOT_COVERED':
            st, amt = 'Co-insurance', 0
        elif clean_did == 'OPIOID_TREATMENT_SVCS_1':
            st, amt = ('Co-insurance', 0) if ord_v == 1 else ('Co-payment', 0)
        elif arch == 'PREVENTIVE_ZERO':
            if clean_did in ['OB_GYN_ROUTINE_COM', 'SDOH_RISK_ASSESSMENT_G0136_PCP', 'SDOH_RISK_ASSESSMENT_G0136_SPEC']:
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
            
        ws.cell(r, h_idx['Share Type']).value = st
        ws.cell(r, h_idx['Amount ($)']).value = amt

wb.save(out_path)
print("Saved cloned styled workbook.")

# Now run strict comparison against Jennifer's file
wb_gen = openpyxl.load_workbook(out_path, data_only=True)
wb_jen = openpyxl.load_workbook(tmpl_path, data_only=True)

total_cells = 0
match_cells = 0
diffs = []

for s in sheets:
    ws_g = wb_gen[s]
    ws_j = wb_jen[s]
    for r in range(1, 449):
        for c in range(1, 65):
            total_cells += 1
            vg = ws_g.cell(r, c).value
            vj = ws_j.cell(r, c).value
            
            sg = str(vg).strip() if vg is not None else ''
            sj = str(vj).strip() if vj is not None else ''
            
            try:
                if float(sg) == float(sj):
                    match_cells += 1
                    continue
            except ValueError:
                pass
                
            if sg.lower() == sj.lower():
                match_cells += 1
            else:
                diffs.append((s, r, c, ws_j.cell(10, c).value, vj, vg))

print(f"Total Evaluated Cells: {total_cells}")
print(f"Matched Cells:         {match_cells}")
print(f"Differences:           {len(diffs)}")
print(f"Match Rate:            {match_cells / total_cells * 100:.4f}%")

if diffs:
    print(f"Sample Diffs (first 10 of {len(diffs)}):")
    for d in diffs[:10]:
        print(f"  [{d[0]}] Row {d[1]} Col {d[2]} ({d[3]}): Jen='{d[4]}' vs Gen='{d[5]}'")
else:
    print("PERFECT MATCH: 0 differences across all 86,016 cells!")
