import openpyxl
from pathlib import Path

fpath = Path(r"C:\Users\HP\Downloads\Harbor_Health_Silver_4AS_2027_Grid_Verified.xlsx")
wb = openpyxl.load_workbook(fpath, data_only=False)

ws_par = wb['HHIFPTX_PAR']

print("=" * 80)
print("INSPECTING HIGHLIGHTS, COMMENTS & EXTRA COLUMNS IN SILVER 4AS VERIFIED")
print("=" * 80)

# Check extra columns in Row 10
headers = [ws_par.cell(10, c).value for c in range(1, ws_par.max_column + 1)]
print(f"Total Columns: {ws_par.max_column}")
for c in range(60, ws_par.max_column + 1):
    print(f"  Col {c:2d}: {ws_par.cell(10, c).value}")

# Check for cell fills / highlights
colored_cells = []
commented_cells = []

for r in range(1, ws_par.max_row + 1):
    for c in range(1, ws_par.max_column + 1):
        cell = ws_par.cell(r, c)
        if cell.comment:
            commented_cells.append((r, c, cell.comment.text))
        if cell.fill and cell.fill.start_color and cell.fill.start_color.rgb:
            rgb = str(cell.fill.start_color.rgb)
            if rgb not in ['00000000', 'FFFFFFFF', 'None']:
                colored_cells.append((r, c, rgb, cell.value))

print(f"\nTotal Colored/Highlighted Cells: {len(colored_cells)}")
color_dist = {}
for r, c, rgb, val in colored_cells:
    color_dist[rgb] = color_dist.get(rgb, 0) + 1
print("Color Distribution:", color_dist)

# Show sample non-header colored cells (Rows 11+)
data_colored = [(r, c, rgb, val) for r, c, rgb, val in colored_cells if r >= 11]
print(f"Data Rows Colored Cells (Rows 11+): {len(data_colored)}")
for r, c, rgb, val in data_colored[:15]:
    did = ws_par.cell(r, 1).value
    col_name = ws_par.cell(10, c).value
    print(f"  Row {r:3d} | Col {c:2d} ({col_name}) | RGB: {rgb} | Val: {val} | DID: {did}")

print(f"\nTotal Commented Cells: {len(commented_cells)}")
for r, c, text in commented_cells[:10]:
    print(f"  Row {r:3d} | Col {c:2d} | Comment: {text}")
