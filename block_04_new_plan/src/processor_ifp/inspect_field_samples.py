import pandas as pd

df = pd.read_excel('data/outputs/harbor_health/Harbor_Health_2027_Grid_Mismatch_Report.xlsx', sheet_name='All Discrepancies', header=2)
for f in [
    'Coinsurance Stacking', 'Copay Stacking', 'Determinant Name', 'IsReferral',
    'Amount ($)', 'Authorization Amount ($)', 'Authorization Required (Y/N)',
    'Member Responsible (Y/N)', 'Claim Form Type', 'Share Type'
]:
    sub = df[df['Field Name'] == f]
    print(f'=== Field: {f} (Total: {len(sub)}) ===')
    samples = sub[['Approved Value', 'Generated Value']].drop_duplicates().head(5)
    for _, r in samples.iterrows():
        print(f'   Approved: "{r["Approved Value"]}" | Generated: "{r["Generated Value"]}"')
