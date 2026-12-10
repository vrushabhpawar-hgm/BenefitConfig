import pandas as pd
import openpyxl

# Load baseline for Silver 6x / Silver 6A
b_path = 'data/inputs/harbor_health/archive_baselines/BenefitIndexItem_Result11_12_2026 (9).xls'
df_base = pd.read_csv(b_path, sep='\t', encoding='utf-16le')
cols = [c.replace('=', '').replace('"', '').strip() for c in df_base.columns]
df_base.columns = cols
for c in df_base.columns:
    df_base[c] = df_base[c].astype(str).str.replace('=', '').str.replace('"', '').str.strip()

par_base = df_base[df_base['Network'] == 'HHIFPTX_PAR']
print(f'Baseline PAR rows: {len(par_base)}')
print('Plan Code in baseline:', par_base['Plan Code'].unique())
print('Plan Name in baseline:', par_base['Plan Name'].unique())

# Sample some rows that were highlighted in the grid
sample_dids = [
    'ALLERGY_TEST_SPEC_COM',
    'AMBULANCE_AIR_MILEAGE_1',
    'AMBULANCE_EMERGENT_AIR',
    'AMBULANCE_EMERGENT_GROUND',
    'GENETIC_TEST_LABS_NO_PA',
    'PT_OT_ST_INITIAL_EVALUATION_PHYS_SVCS_1',
    'OPIOID_TREATMENT_SVCS_1'
]

print('\n--- BASELINE VALUES FOR SAMPLE HIGHLIGHTED DIDS ---')
for did in sample_dids:
    rows = par_base[par_base['Determinant ID'] == did]
    if len(rows) > 0:
        for idx, r in rows.iterrows():
            print(f"DID: {did} (Order: {r.get('Order')})")
            print(f"  Plan Code: {r.get('Plan Code')}, Plan Name: {r.get('Plan Name')}")
            print(f"  ShareType: {r.get('ShareType')}, Amount: {r.get('Amount')}")
            print(f"  From: {r.get('From')}, To: {r.get('To')}")
            print(f"  Is Deductible: {r.get('Is Deductible')}, AuthRequired: {r.get('AuthRequired')}")
            print(f"  Is Ref Required: {r.get('Is Ref Required')}, Is Referral: {r.get('IsReferral')}")
            print(f"  Quantity Basis: {r.get('Quantity Basis')}, System Order: {r.get('System Order')}")
            print(f"  CopayStacking: {r.get('CopayStacking')}, CoinsuranceStacking: {r.get('CoinsuranceStacking')}")
            print(f"  Limit: {r.get('Limit')}, LimitType: {r.get('LimitType')}")
    else:
        print(f"DID: {did} NOT FOUND in baseline!")
