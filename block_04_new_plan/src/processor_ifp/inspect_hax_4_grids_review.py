import openpyxl
from pathlib import Path

fpath = Path(r"C:\Users\HP\Downloads\HAX_Silver5A,6A,5AS,6AS_Grid_Harbor_Review_Workbook_11.16.26.xlsx")
wb = openpyxl.load_workbook(fpath, data_only=True)

print("=" * 80)
print("INSPECTING JENNIFER'S 4-GRID HARBOR REVIEW WORKBOOK (11.16.26)")
print("=" * 80)

# 1. Summary Sheet
ws_sum = wb['Summary']
print("\n--- SHEET: Summary ---")
for r in range(1, 35):
    row_vals = [ws_sum.cell(r, c).value for c in range(1, 10)]
    if any(row_vals):
        # Filter None trailing
        while row_vals and row_vals[-1] is None:
            row_vals.pop()
        print(f"Row {r:2d}: {row_vals}")

# 2. Plan Sheets Overview
for sname in ['All 4 Plan Grids', 'Silver_5A', 'Silver_5AS', 'Silver_6A', 'Silver_6AS']:
    ws = wb[sname]
    print(f"\n--- SHEET: {sname} (Rows: {ws.max_row}, Cols: {ws.max_column}) ---")
    for r in range(1, 12):
        row_vals = [ws.cell(r, c).value for c in range(1, 8)]
        if any(row_vals):
            while row_vals and row_vals[-1] is None:
                row_vals.pop()
            print(f"Row {r:2d}: {row_vals}")
