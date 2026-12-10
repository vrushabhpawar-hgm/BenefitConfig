import openpyxl
from pathlib import Path

downloads = Path(r"C:\Users\HP\Downloads")
f_gen = downloads / "Harbor_Health_Silver_4AS_2027_Grid.xlsx"
f_sme = downloads / "Harbor_Health_Silver_4AS_2027_Grid_Verified.xlsx"

wb_g = openpyxl.load_workbook(f_gen, data_only=True)
wb_s = openpyxl.load_workbook(f_sme, data_only=True)

ws_g = wb_g['HHIFPTX_PAR']
ws_s = wb_s['HHIFPTX_PAR']

h_g = {ws_g.cell(10, c).value: c for c in range(1, ws_g.max_column + 1) if ws_g.cell(10, c).value}
h_s = {ws_s.cell(10, c).value: c for c in range(1, ws_s.max_column + 1) if ws_s.cell(10, c).value}

common = [h for h in h_s if h in h_g]

diffs = {}
for r in range(11, 449):
    did = ws_s.cell(r, 1).value
    for h in common:
        vg = ws_g.cell(r, h_g[h]).value
        vs = ws_s.cell(r, h_s[h]).value
        
        # normalize
        if vg is not None and vs is not None:
            try:
                if float(str(vg)) == float(str(vs)):
                    continue
            except ValueError:
                pass
        if str(vg or '').strip() != str(vs or '').strip():
            diffs[h] = diffs.get(h, []) + [(r, did, vg, vs)]

print("Total columns with real differences:", len(diffs))
for h, lst in diffs.items():
    print(f"Column '{h}': {len(lst)} diffs")
    for r, did, vg, vs in lst[:5]:
        print(f"  Row {r:3d} [{did}]: Gen='{vg}' -> SME='{vs}'")
