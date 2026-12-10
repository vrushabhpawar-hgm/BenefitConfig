import openpyxl

wb = openpyxl.load_workbook(r'data/inputs/harbor_health/FINAL_2027 IFP Plans by Market_8.8.26 10.2.26.xlsx', data_only=True)
print('Searching 2027 Schedule workbook across all sheets...')

keywords = ['prior auth', 'authorization', 'auth amount', '2000', '2,000', 'threshold', 'referral']
hits = []

for sname in wb.sheetnames:
    ws = wb[sname]
    for r in range(1, ws.max_row + 1):
        for c in range(1, ws.max_column + 1):
            val = ws.cell(r, c).value
            if val is not None:
                s_val = str(val).strip()
                s_lower = s_val.lower()
                for k in keywords:
                    if k in s_lower:
                        hits.append((sname, r, c, k, s_val[:120].replace('\n', ' ')))
                        break

print(f'Total matches found: {len(hits)}')
for h in hits:
    print(f'  Sheet [{h[0]}] Row {h[1]} Col {h[2]} (matched "{h[3]}"): {h[4]}')
