import openpyxl
from pathlib import Path

downloads = Path(r"C:\Users\HP\Downloads")

f_gen = downloads / "Harbor_Health_Silver_4AS_2027_Grid.xlsx"
f_sme = downloads / "Harbor_Health_Silver_4AS_2027_Grid_Verified.xlsx"

print("=" * 80)
print(f"COMPARING GENERATED ({f_gen.name}) vs SME REVIEWED ({f_sme.name})")
print("=" * 80)

wb_gen = openpyxl.load_workbook(f_gen, data_only=True)
wb_sme = openpyxl.load_workbook(f_sme, data_only=True)

for sname in ['HHIFPTX_PAR', 'HHTX_NONPAR', 'HHIFPFHTX_PAR']:
    if sname not in wb_gen.sheetnames or sname not in wb_sme.sheetnames:
        print(f"Sheet {sname} not in both!")
        continue
    ws_g = wb_gen[sname]
    ws_s = wb_sme[sname]
    
    print(f"\n--- SHEET: {sname} ---")
    
    # Compare headers in Row 10
    headers_g = [ws_g.cell(10, c).value for c in range(1, ws_g.max_column + 1)]
    headers_s = [ws_s.cell(10, c).value for c in range(1, ws_s.max_column + 1)]
    
    # Map by header name to handle column shifts
    h_idx_g = {h: i + 1 for i, h in enumerate(headers_g) if h}
    h_idx_s = {h: i + 1 for i, h in enumerate(headers_s) if h}
    
    common_headers = [h for h in h_idx_s if h in h_idx_g]
    print(f"Headers count: Gen={len(h_idx_g)}, SME={len(h_idx_s)}, Common={len(common_headers)}")
    
    # Check Header rows 1-7
    for r in range(1, 8):
        for c in range(1, 5):
            vg = ws_g.cell(r, c).value
            vs = ws_s.cell(r, c).value
            vg_str = str(vg or '').strip()
            vs_str = str(vs or '').strip()
            if vg_str and vs_str:
                try:
                    if float(vg_str) == float(vs_str):
                        vg_str = vs_str
                except ValueError:
                    pass
            if vg_str != vs_str:
                print(f"  Header Diff Row {r:2d} Col {c:2d}: Gen='{vg}' vs SME='{vs}'")
                
    # Check Data rows 11-448
    diffs_by_col = {}
    diff_samples = []
    
    for r in range(11, 449):
        did = str(ws_s.cell(r, h_idx_s.get('DETERMINANT ID', 1)).value or '').strip(' ="')
        for h in common_headers:
            cg = h_idx_g[h]
            cs = h_idx_s[h]
            vg = ws_g.cell(r, cg).value
            vs = ws_s.cell(r, cs).value
            
            vg_str = str(vg).strip() if vg is not None else None
            vs_str = str(vs).strip() if vs is not None else None
            if vg_str and vs_str:
                try:
                    if float(vg_str) == float(vs_str):
                        vg_str = vs_str
                except ValueError:
                    pass
                    
            if vg_str != vs_str:
                diffs_by_col[h] = diffs_by_col.get(h, 0) + 1
                if len(diff_samples) < 25:
                    diff_samples.append((r, did, h, vg, vs))
                    
    print(f"\nDifferences summary across rows 11-448:")
    for h, cnt in sorted(diffs_by_col.items(), key=lambda x: -x[1]):
        print(f"  Col '{h}': {cnt} differences")
        
    print("\nSample Differences (First 15):")
    for r, did, h, vg, vs in diff_samples[:15]:
        print(f"  Row {r:3d} [{did:<35s}] | Col '{h}': Gen='{vg}' -> SME='{vs}'")
