import openpyxl
import pandas as pd

for p in ['Harbor_Health_Gold_1A_2027_Grid.xlsx', 'Harbor_Health_Gold_1AS_2027_Grid.xlsx', 'Harbor_Health_Silver_4A_2027_Grid.xlsx']:
    wb = openpyxl.load_workbook(f'data/outputs/harbor_health/{p}', data_only=True)
    print(f"=== {p} ===")
    print(f"Total Networks Generated: {len(wb.sheetnames)}")
    print(f"Networks: {wb.sheetnames}")
    for s in wb.sheetnames:
        ws = wb[s]
        print(f"  Tab: {s:20} -> {ws.max_row - 10} occurrences (Rows 11 to {ws.max_row})")

print("\n=== UNIFIED BENEFIT INDEX EXPORTS ===")
for u in ['Gold_1A_Harbor_Health_Harbor_Health_Gold_1A_2027_Benefit_Index.xlsx', 'Gold_1AS_Harbor_Health_Harbor_Health_Gold_1AS_2027_Benefit_Index.xlsx', 'Silver_4A_Harbor_Health_Silver_4A_2027_Benefit_Index.xlsx']:
    try:
        df = pd.read_excel(f'data/outputs/harbor_health/{u}')
        print(f"{u}: Total Rows={len(df)}, Networks in export={df['Network'].unique().tolist()}")
    except Exception as e:
        print(f"{u}: Error: {e}")
