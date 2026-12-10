import openpyxl
import pandas as pd

wb_app = openpyxl.load_workbook(r'C:\Users\HP\Downloads\Approved_Harbor_Health_Gold_1A_HH_Review_11_5_26 Updates from HAX.xlsx', data_only=True)
ws_app = wb_app['HHIFPTX_PAR']

df_base = pd.read_csv(r'C:\Users\HP\Downloads\IFP101.xls', sep='\t', encoding='utf-16le')
df_base.columns = [c.replace('=', '').replace('"', '').strip() for c in df_base.columns]
for col in ['Network', 'Determinant ID', 'Order', 'Amount', 'ShareType', 'Claim Form Type']:
    if col in df_base.columns:
        df_base[col] = df_base[col].astype(str).str.replace('=', '').str.replace('"', '').str.strip()

base_par = df_base[df_base['Network'] == 'HHIFPTX_PAR']

mismatches = [
    'GENETIC_TEST_LABS_PCP_NO_PA', 'GENETIC_TEST_LABS_PCP_PA', 'GENETIC_TEST_LABS_SPEC_NO_PA',
    'GENETIC_TEST_LABS_SPEC_PA', 'GENETIC_TEST_LABS_TIER', 'GENETIC_TEST_LABS_TIER_NO_PA',
    'INFERT_LAB_RAD_COM_TIER', 'KINDBODY_DRUGS', 'LABS_INDEPENDENT_1_PA_TIER',
    'LABS_INDEPENDENT_1_TIER', 'MENTAL_HEALTH_OPH_1', 'PRENATAL_POSTNATAL_CARE_COM',
    'RADIOLOGY_DIAG_PROC_NO_PA_TIER', 'RADIOLOGY_DIAG_PROC_PA_TIER', 'RADIOLOGY_IN_FACILITY_MOD_26_PCP',
    'SPEC_SURG_SVCS_NO_PA_TIER', 'SPEC_SURG_SVCS_PA_TIER', 'SUPP_VISION_EYEWEAR_1',
    'SURGERY_ASC_FACILITY_1_NO_PA_TIER', 'SURGERY_ASC_FACILITY_1_TIER', 'TMJ_LAB_RAD_COM_TIER',
    'ULTRASOUND_PRENATAL_SVCS', 'URGENT_CARE_PHYS_SVCS', 'ALLERGY_TEST_SPEC_COM'
]

print('=== INSPECTING APPROVED VALUES vs BASELINE IFP101 VALUES ===')
for r in range(11, ws_app.max_row + 1):
    did = ws_app.cell(r, 5).value
    if did in mismatches:
        ord_v = ws_app.cell(r, 27).value
        claim = ws_app.cell(r, 36).value
        st = ws_app.cell(r, 28).value
        amt = ws_app.cell(r, 32).value
        
        b_match = base_par[(base_par['Determinant ID'] == did) & (base_par['Order'] == str(ord_v))]
        b_amt = b_match['Amount'].values[0] if len(b_match) > 0 else 'NOT_IN_BASE'
        b_st = b_match['ShareType'].values[0] if len(b_match) > 0 else 'NOT_IN_BASE'
        b_claim = b_match['Claim Form Type'].values[0] if len(b_match) > 0 else 'NOT_IN_BASE'
        print(f'{did:<35} (Ord {ord_v}, Claim {claim}): Approved=[{st}, ${amt}] | Base=[{b_st}, ${b_amt}, Claim={b_claim}]')
