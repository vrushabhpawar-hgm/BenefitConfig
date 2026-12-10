import pandas as pd
b_path = 'data/inputs/harbor_health/archive_baselines/BenefitIndexItem_Result11_12_2026 (9).xls'
df_base = pd.read_csv(b_path, sep='\t', encoding='utf-16le')
cols = [c.replace('=', '').replace('"', '').strip() for c in df_base.columns]
df_base.columns = cols
for c in df_base.columns:
    df_base[c] = df_base[c].astype(str).str.replace('=', '').str.replace('"', '').str.strip()

par_base = df_base[df_base['Network'] == 'HHIFPTX_PAR']
row = par_base[par_base['Determinant ID'] == 'GENETIC_TEST_LABS']
for idx, r in row.iterrows():
    print('GENETIC_TEST_LABS baseline: QtyBasis=', repr(r.get('Quantity Basis')), 'SysOrder=', repr(r.get('System Order')), 'CopayStack=', repr(r.get('CopayStacking')), 'CoinsStack=', repr(r.get('CoinsuranceStacking')))
