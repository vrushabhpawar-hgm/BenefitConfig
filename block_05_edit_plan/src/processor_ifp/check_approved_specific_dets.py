import openpyxl

app_path = r"C:\Users\HP\Downloads\Approved_Harbor_Health_Gold_1A_HH_Review_11_5_26 Updates from HAX.xlsx"
wb_app = openpyxl.load_workbook(app_path, data_only=True)
ws_app = wb_app["HHIFPTX_PAR"]

headers = [str(ws_app.cell(1, c).value or '').strip() for c in range(1, ws_app.max_column + 1)]
did_idx = headers.index("DETERMINANT ID") + 1

for r in range(2, ws_app.max_row + 1):
    did = str(ws_app.cell(r, did_idx).value or '').strip()
    if any(k in did for k in ['ALLERGY_TEST_PCP_COM', 'GENETIC_TEST_LABS_PCP', 'LABS_OFFICE_SPEC_1', 'BARIATRIC_SURGERY_SPEC_COM', 'CHEMO_SVCS_1']):
        row_vals = {headers[c-1]: ws_app.cell(r, c).value for c in range(1, ws_app.max_column + 1) if ws_app.cell(r, c).value is not None}
        print(f"\nApproved Row {r} for {did} (Order {row_vals.get('Order')}):")
        print(f"  Share Type: {row_vals.get('Share Type')}, Amount: {row_vals.get('Amount ($)')}, Ded: {row_vals.get('Applies to Plan Deductible')}")
        print(f"  Copay Stack: {row_vals.get('Copay Stacking')}, Coinsurance Stack: {row_vals.get('Coinsurance Stacking')}")
        print(f"  Auth: {row_vals.get('Authorization Required (Y/N)')}, Ref: {row_vals.get('Is Referral Required')}, IsRef: {row_vals.get('IsReferral')}")
