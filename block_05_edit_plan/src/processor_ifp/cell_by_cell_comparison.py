import openpyxl
from collections import defaultdict

p_sme = r'C:\Users\HP\Downloads\Harbor_Health_Silver_6A_SME_Reviewed_Peach_Highlights.xlsx'
p_gen = r'C:\Users\HP\Downloads\Harbor_Health_Silver_6A_2027_Grid.xlsx'

print(f"Loading SME workbook: {p_sme}")
wb_sme = openpyxl.load_workbook(p_sme, data_only=True)

print(f"Loading Generated workbook: {p_gen}")
wb_gen = openpyxl.load_workbook(p_gen, data_only=True)

ws_sme = wb_sme['HHIFPTX_PAR']
ws_gen = wb_gen['HHIFPTX_PAR']

max_r = max(ws_sme.max_row, ws_gen.max_row)
max_c = max(ws_sme.max_column, ws_gen.max_column)

print(f"\nSheet: HHIFPTX_PAR")
print(f"SME Dimensions      : {ws_sme.max_row} rows x {ws_sme.max_column} cols")
print(f"Generated Dimensions: {ws_gen.max_row} rows x {ws_gen.max_column} cols")
print(f"Evaluation Range    : Rows 1 to {max_r}, Cols 1 to {max_c}")
total_cells = max_r * max_c
print(f"Total Cells to Audit: {total_cells:,} cells")

headers = [ws_gen.cell(10, c).value or f"Col_{c}" for c in range(1, max_c + 1)]

def normalize_val(val):
    if val is None:
        return ""
    s = str(val).strip()
    if s in ["None", "nan", "NULL", "-"]:
        return ""
    # Try converting numeric floats
    try:
        f = float(s)
        # If integer equivalent, format as integer
        if f.is_integer():
            return str(int(f))
        return str(f)
    except:
        return s

matches = 0
diffs = []
diff_by_col = defaultdict(int)

for r in range(1, max_r + 1):
    for c in range(1, max_c + 1):
        v_s = normalize_val(ws_sme.cell(r, c).value)
        v_g = normalize_val(ws_gen.cell(r, c).value)
        
        col_name = headers[c-1] if c <= len(headers) else f"Col_{c}"
        
        if v_s == v_g:
            matches += 1
        else:
            diffs.append({
                'row': r,
                'col_idx': c,
                'col_name': col_name,
                'did': str(ws_gen.cell(r, 4).value or ws_sme.cell(r, 4).value or ''),
                'sme_val': ws_sme.cell(r, c).value,
                'gen_val': ws_gen.cell(r, c).value
            })
            diff_by_col[col_name] += 1

match_pct = (matches / total_cells) * 100

print("\n" + "=" * 80)
print("CELL-BY-CELL RECONCILIATION SUMMARY (ALL 448 ROWS x 67 COLUMNS)")
print("=" * 80)
print(f"Total Evaluated Cells : {total_cells:,}")
print(f"Exact Cell Matches    : {matches:,} / {total_cells:,} ({match_pct:.2f}%)")
print(f"Total Discrepancies   : {len(diffs):,}")

if diffs:
    print("\n--- DISCREPANCY BREAKDOWN BY COLUMN ---")
    for cn, cnt in sorted(diff_by_col.items(), key=lambda x: -x[1]):
        print(f"  {cn:<35}: {cnt:4d} differences")
        
    print("\n--- SAMPLE DISCREPANCIES (FIRST 15) ---")
    for d in diffs[:15]:
        print(f"  Row {d['row']:3d}, Col {d['col_idx']:2d} ({d['col_name']:<25}) | DID: {d['did']:<30} | SME: {str(d['sme_val']):<15} | GEN: {str(d['gen_val'])}")
else:
    print("\nSUCCESS: 100.0% PERFECT MATCH ACROSS ALL CELLS!")

# Export detailed discrepancy report if any
wb_report = openpyxl.Workbook()
ws_rep = wb_report.active
ws_rep.title = "Cell Match Summary"

ws_rep.append(["Metric", "Value"])
ws_rep.append(["Total Evaluated Cells", total_cells])
ws_rep.append(["Exact Matches", matches])
ws_rep.append(["Discrepancies", len(diffs)])
ws_rep.append(["Match Percentage", f"{match_pct:.2f}%"])

if diffs:
    ws_diff = wb_report.create_sheet("Cell Discrepancies")
    ws_diff.append(["Row", "Col Index", "Col Name", "Determinant ID", "SME Value", "Generated Value"])
    for d in diffs:
        ws_diff.append([d['row'], d['col_idx'], d['col_name'], d['did'], str(d['sme_val']), str(d['gen_val'])])

out_rep = r"C:\Users\HP\Downloads\Harbor_Health_Silver_6A_Full_Cell_by_Cell_Audit.xlsx"
wb_report.save(out_rep)
print(f"\nSaved detailed cell-by-cell audit report to: {out_rep}")
