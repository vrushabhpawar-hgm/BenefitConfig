import openpyxl

p = r'C:\Users\HP\Downloads\Harbor_Health_Silver_6A_2027_Grid.xlsx'
wb = openpyxl.load_workbook(p, data_only=False)
ws = wb['HHIFPTX_PAR']

print('--- SHEET DIMENSIONS ---')
print(f'Max row: {ws.max_row}, Max col: {ws.max_column}')

# Check headers at row 10
headers = [ws.cell(10, c).value for c in range(1, ws.max_column + 1)]
print('\n--- HEADERS AT ROW 10 ---')
for idx, h in enumerate(headers, 1):
    if h:
        print(f'Col {idx:2d}: {h}')

# Collect all unique fill colors across all cells
fills = {}
font_colors = {}
for r in range(1, ws.max_row + 1):
    for c in range(1, ws.max_column + 1):
        cell = ws.cell(r, c)
        fill = cell.fill
        if fill and fill.fill_type:
            c_val = getattr(fill.start_color, 'rgb', None) or getattr(fill.start_color, 'theme', None) or getattr(fill.start_color, 'indexed', None)
            fills[str(c_val)] = fills.get(str(c_val), 0) + 1
        if cell.font and cell.font.color:
            f_val = getattr(cell.font.color, 'rgb', None) or getattr(cell.font.color, 'theme', None) or getattr(cell.font.color, 'indexed', None)
            font_colors[str(f_val)] = font_colors.get(str(f_val), 0) + 1

print('\n--- ALL UNIQUE FILL COLORS (value: count) ---')
for k, v in fills.items():
    print(f'  Fill {k}: {v} cells')

print('\n--- ALL UNIQUE FONT COLORS (value: count) ---')
for k, v in font_colors.items():
    print(f'  Font {k}: {v} cells')

# Check conditional formatting
print('\n--- CONDITIONAL FORMATTING ---')
if ws.conditional_formatting:
    for cf in ws.conditional_formatting:
        print(f'  Range: {cf.sqref}, Rules: {len(cf.rules)}')
        for r in cf.rules:
            print(f'    Type: {r.type}, Dxf: {r.dxf}')
else:
    print('  No conditional formatting found.')

# Check comments in cells
print('\n--- COMMENTS ---')
comments = []
for r in range(1, ws.max_row + 1):
    for c in range(1, ws.max_column + 1):
        cell = ws.cell(r, c)
        if cell.comment:
            comments.append((r, c, cell.comment.text))
print(f'Found {len(comments)} comments.')
for r, c, txt in comments[:10]:
    print(f'  Cell ({r},{c}): {txt}')
