import openpyxl
from pathlib import Path

fpath = Path(r"C:\Users\HP\Downloads\Harbor_Health_Silver_4AS_2027_Grid_Verified.xlsx")
wb = openpyxl.load_workbook(fpath, data_only=True)

print("=" * 80)
print(f"DEEP INSPECTION OF SME-REVIEWED FILE: {fpath.name}")
print("=" * 80)
print("Sheet Names:", wb.sheetnames)

for sname in wb.sheetnames:
    ws = wb[sname]
    print(f"\n--- SHEET: {sname} (Rows: {ws.max_row}, Cols: {ws.max_column}) ---")
    
    # 1. Header Metadata (Rows 1-7)
    for r in range(1, 8):
        vals = [ws.cell(r, c).value for c in range(1, 6)]
        while vals and vals[-1] is None:
            vals.pop()
        if vals:
            print(f"  Row {r:2d}: {vals}")
            
    # Row 10 headers
    headers = [ws.cell(10, c).value for c in range(1, ws.max_column + 1)]
    h_map = {h: i + 1 for i, h in enumerate(headers) if h}
    
    # Check Key Metrics across Rows 11-448
    if 'DETERMINANT ID' in h_map:
        did_col = h_map['DETERMINANT ID']
        total_rows = sum(1 for r in range(11, ws.max_row + 1) if ws.cell(r, did_col).value)
        print(f"  Total Determinant Rows (Rows 11+): {total_rows}")
        
        # Check IsReferral
        if 'IsReferral' in h_map:
            ref_col = h_map['IsReferral']
            ref_yes = sum(1 for r in range(11, ws.max_row + 1) if ws.cell(r, ref_col).value == 'Yes')
            print(f"  IsReferral (Col {ref_col}) == Yes count: {ref_yes}")
            
        # Check MOOP
        if 'Applies to Plan MOOP' in h_map:
            moop_col = h_map['Applies to Plan MOOP']
            moop_yes = sum(1 for r in range(11, ws.max_row + 1) if ws.cell(r, moop_col).value == 'Yes')
            print(f"  Applies to Plan MOOP (Col {moop_col}) == Yes count: {moop_yes}")
            
        # Check Deductible
        if 'Applies to Plan Deductible' in h_map:
            ded_col = h_map['Applies to Plan Deductible']
            ded_yes = sum(1 for r in range(11, ws.max_row + 1) if ws.cell(r, ded_col).value == 'Yes')
            print(f"  Applies to Plan Deductible (Col {ded_col}) == Yes count: {ded_yes}")
            
        # Check Authorizations
        if 'Authorization Required (Y/N)' in h_map:
            auth_col = h_map['Authorization Required (Y/N)']
            auth_yes = sum(1 for r in range(11, ws.max_row + 1) if ws.cell(r, auth_col).value == 'Yes')
            print(f"  Authorization Required (Col {auth_col}) == Yes count: {auth_yes}")
            
        # Check Share Types & Amounts
        if 'Share Type' in h_map and 'Amount ($)' in h_map:
            st_col = h_map['Share Type']
            amt_col = h_map['Amount ($)']
            st_dist = {}
            for r in range(11, ws.max_row + 1):
                st = ws.cell(r, st_col).value
                amt = ws.cell(r, amt_col).value
                pair = (st, amt)
                st_dist[pair] = st_dist.get(pair, 0) + 1
            print(f"  Unique Cost-Shares Distribution (Top 10):")
            for pair, cnt in sorted(st_dist.items(), key=lambda x: -x[1])[:10]:
                print(f"    {str(pair):<30s}: {cnt} rows")

        # Check Stacking
        if 'Copay Stacking' in h_map and 'Coinsurance Stacking' in h_map:
            cp_col = h_map['Copay Stacking']
            ci_col = h_map['Coinsurance Stacking']
            cp_yes = sum(1 for r in range(11, ws.max_row + 1) if ws.cell(r, cp_col).value == 'Yes')
            ci_yes = sum(1 for r in range(11, ws.max_row + 1) if ws.cell(r, ci_col).value == 'Yes')
            print(f"  Copay Stacking Yes: {cp_yes} | Coinsurance Stacking Yes: {ci_yes}")
