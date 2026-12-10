import pandas as pd

df_101 = pd.read_csv(r"C:\Users\HP\Downloads\IFP101.xls", sep="\t", encoding="utf-16le")
df_101.columns = [c.replace("=", "").replace('"', "").strip() for c in df_101.columns]

test_dids = [
    'ALLERGY_TEST_PCP_COM',
    'ALLERGY_TEST_SPEC_COM',
    'GENETIC_TEST_LABS_PCP_NO_PA',
    'GENETIC_TEST_LABS_SPEC_NO_PA',
    'LABS_OFFICE_SPEC_1',
    'BARIATRIC_SURGERY_SPEC_COM',
    'CHEMO_SVCS_1'
]

cols_to_show = ['Determinant ID', 'Network', 'Order', 'Amount', 'ShareType', 'Is Deductible', 'AuthRequired', 'Is Ref Required', 'CoPay Statcking', 'CoInsurance Stacking']

for did in test_dids:
    sub = df_101[df_101['Determinant ID'].str.contains(did, case=False, na=False)]
    if not sub.empty:
        print(f"\n=== Baseline IFP101 for {did} ===")
        print(sub[cols_to_show].head(2).to_string())
    else:
        print(f"\n=== Baseline IFP101 for {did}: NOT FOUND IN BASELINE! ===")
