import openpyxl

wb_g = openpyxl.load_workbook(r'C:\Users\HP\Downloads\Harbor_Health_Silver_5AS_2027_Grid.xlsx', data_only=True)
wb_j = openpyxl.load_workbook(r'C:\Users\HP\Downloads\Harbor_Health_Silver_5AS_Grid_JenCreated.xlsx', data_only=True)

sheets = ['HHIFPTX_PAR', 'HHTX_NONPAR', 'HHIFPFHTX_PAR']

for s in sheets:
    ws_g = wb_g[s]
    ws_j = wb_j[s]
    headers = [ws_g.cell(10, c).value for c in range(1, 65)]
    for r in range(11, ws_g.max_row+1):
        did = ws_g.cell(r, 1).value
        for c in range(1, 65):
            vg = ws_g.cell(r, c).value
            vj = ws_j.cell(r, c).value
            if str(vg).strip() != str(vj).strip():
                print(f"[{s}] Row {r} [{did}] Col {c} ({headers[c-1]}): Gen='{vg}' vs Jen='{vj}'")
