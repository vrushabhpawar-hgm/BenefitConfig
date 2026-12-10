import openpyxl

wb_s4 = openpyxl.load_workbook(r'C:\Users\HP\Downloads\Approved_Harbor_Health_Silver_4A_Grid_11_8_26.xlsx', data_only=True)
ws_s4 = wb_s4['HHIFPTX_PAR']
h_s4 = [ws_s4.cell(10, c).value for c in range(1, ws_s4.max_column + 1)]
did_col_s4 = h_s4.index('DETERMINANT ID') + 1
ref_col_s4 = [idx for idx, h in enumerate(h_s4, 1) if h == 'IsReferral'][0]

wb_s6 = openpyxl.load_workbook(r'data\outputs\harbor_health\Harbor_Health_Silver_6x_2027_Grid.xlsx', data_only=True)
ws_s6 = wb_s6['HHIFPTX_PAR']
h_s6 = [ws_s6.cell(10, c).value for c in range(1, ws_s6.max_column + 1)]
did_col_s6 = h_s6.index('DETERMINANT ID') + 1
ref_col_s6 = [idx for idx, h in enumerate(h_s6, 1) if h == 'IsReferral'][0]

s4_yes = set()
for r in range(11, ws_s4.max_row + 1):
    if ws_s4.cell(r, ref_col_s4).value == 'Yes':
        s4_yes.add(ws_s4.cell(r, did_col_s4).value)

s6_yes = set()
for r in range(11, ws_s6.max_row + 1):
    if ws_s6.cell(r, ref_col_s6).value == 'Yes':
        s6_yes.add(ws_s6.cell(r, did_col_s6).value)

missing_in_s6 = s4_yes - s6_yes
print(f'S4 Yes DIDs: {len(s4_yes)}')
print(f'S6 Yes DIDs: {len(s6_yes)}')
print(f'DIDs where Referral is Yes in S4 but missing in S6: {len(missing_in_s4 := s4_yes - s6_yes)}')
for d in sorted(missing_in_s4):
    print('  Missing Referral:', d)
