import pandas as pd
f = r'C:\Users\HP\Downloads\modular_pipeline\modular_pipeline\data\outputs\harbor_health\Harbor_Health_2027_Grid_Mismatch_Report.xlsx'
df = pd.read_excel(f, sheet_name='All Discrepancies', header=2)

for p in ['Gold_1AS', 'Silver_4A']:
    print(f'================ {p} ================')
    sub = df[df['Plan Code'] == p]
    for field in ['Deductible', 'From', 'Coinsurance Stacking', 'Authorization Required (Y/N)']:
        sub_f = sub[sub['Field Name'] == field]
        if len(sub_f) > 0:
            print(f'--- Field: {field} (Count: {len(sub_f)}) ---')
            for i in range(min(5, len(sub_f))):
                r = sub_f.iloc[i]
                print(f"  {r['Determinant ID']} | {r['Network']} (Ord {r['Order']}): App={repr(r['Approved Value'])} vs Gen={repr(r['Generated Value'])}")
