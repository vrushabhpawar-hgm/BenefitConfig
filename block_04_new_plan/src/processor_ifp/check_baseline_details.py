import pandas as pd

b_path = 'data/inputs/harbor_health/archive_baselines/BenefitIndexItem_Result11_12_2026 (9).xls'
df_base = pd.read_csv(b_path, sep='\t', encoding='utf-16le')
cols = [c.replace('=', '').replace('"', '').strip() for c in df_base.columns]
df_base.columns = cols
for c in df_base.columns:
    df_base[c] = df_base[c].astype(str).str.replace('=', '').str.replace('"', '').str.strip()

par_base = df_base[df_base['Network'] == 'HHIFPTX_PAR']

check_dids = ['DIAG_PROC_TEST_OPH_1', 'SURGERY_ASC_FACILITY_1_TIER', 'GENETIC_TEST_LABS_NO_PA', 'KINDBODY_DRUGS', 'RADIOLOGY_IN_FACILITY_MOD_26_PCP']
for did in check_dids:
    row = par_base[par_base['Determinant ID'] == did]
    print(f'=== DID: {did} (Found {len(row)} rows in baseline) ===')
    if len(row) > 0:
        for idx, r in row.iterrows():
            print(f"  ShareType={r.get('ShareType')}, Amount={r.get('Amount')}, Limit={r.get('Limit')}, QtyBasis={r.get('Quantity Basis')}, SysOrder={r.get('System Order')}, RefReq={r.get('Is Ref Required')}")
