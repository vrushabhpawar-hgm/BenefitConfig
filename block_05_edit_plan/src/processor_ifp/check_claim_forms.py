import openpyxl

def analyze_claim_form_correlation(plan_code, app_path, gen_path):
    wb_app = openpyxl.load_workbook(app_path, data_only=True)
    wb_gen = openpyxl.load_workbook(gen_path, data_only=True)
    ws_app = wb_app['HHIFPTX_PAR']
    ws_gen = wb_gen['HHIFPTX_PAR']
    
    h_app = 10
    cmap_app = {str(ws_app.cell(h_app, c).value or '').strip(): c for c in range(1, ws_app.max_column+1)}
    cmap_gen = {str(ws_gen.cell(10, c).value or '').strip(): c for c in range(1, ws_gen.max_column+1)}
    
    mismatches_by_claim = {}
    
    for r in range(11, ws_app.max_row+1):
        did = str(ws_app.cell(r, cmap_app['DETERMINANT ID']).value or '').strip()
        if not did: continue
        ord_v = int(ws_app.cell(r, cmap_app['Order']).value or 1)
        claim = str(ws_app.cell(r, cmap_app['Claim Form Type']).value or '').strip()
        
        amt_app = float(ws_app.cell(r, cmap_app['Amount ($)']).value or 0.0)
        st_app = str(ws_app.cell(r, cmap_app['Share Type']).value or '').strip()
        
        for r_g in range(11, ws_gen.max_row+1):
            did_g = str(ws_gen.cell(r_g, cmap_gen['DETERMINANT ID']).value or '').strip()
            ord_g = int(ws_gen.cell(r_g, cmap_gen['Order']).value or 1)
            if did == did_g and ord_v == ord_g:
                amt_gen = float(ws_gen.cell(r_g, cmap_gen['Amount ($)']).value or 0.0)
                st_gen = str(ws_gen.cell(r_g, cmap_gen['Share Type']).value or '').strip()
                claim_gen = str(ws_gen.cell(r_g, cmap_gen['Claim Form Type']).value or '').strip()
                
                is_amt_diff = (amt_app != amt_gen)
                is_st_diff = (st_app.upper() != st_gen.upper())
                
                if is_amt_diff or is_st_diff:
                    if claim not in mismatches_by_claim:
                        mismatches_by_claim[claim] = []
                    mismatches_by_claim[claim].append({
                        'did': did,
                        'order': ord_v,
                        'claim_app': claim,
                        'claim_gen': claim_gen,
                        'app': f'{st_app} {amt_app}',
                        'gen': f'{st_gen} {amt_gen}',
                        'amt_diff': is_amt_diff,
                        'st_diff': is_st_diff
                    })
                break
                
    print(f'=== CLAIM FORM CORRELATION FOR {plan_code} ===')
    for claim, items in mismatches_by_claim.items():
        print(f'Claim Form Type: \"{claim}\" -> {len(items)} mismatches')
        for it in items[:6]:
            print(f'   {it["did"]:35} (Ord {it["order"]}) | Approved={it["app"]:22} | Generated={it["gen"]:22}')
        if len(items) > 6:
            print(f'   ... and {len(items)-6} more')

analyze_claim_form_correlation('Gold_1AS', r'C:\Users\HP\Downloads\Approved_Harbor_Health_Gold_1AS_Grid_HH_Review_11_8_26_Corrections needed.xlsx', r'C:\Users\HP\Downloads\modular_pipeline\modular_pipeline\data\outputs\harbor_health\Harbor_Health_Gold_1AS_2027_Grid.xlsx')
analyze_claim_form_correlation('Gold_1A', r'C:\Users\HP\Downloads\Approved_Harbor_Health_Gold_1A_HH_Review_11_5_26 Updates from HAX.xlsx', r'C:\Users\HP\Downloads\modular_pipeline\modular_pipeline\data\outputs\harbor_health\Harbor_Health_Gold_1A_2027_Grid.xlsx')
analyze_claim_form_correlation('Silver_4A', r'C:\Users\HP\Downloads\Approved_Harbor_Health_Silver_4A_Grid_11_8_26.xlsx', r'C:\Users\HP\Downloads\modular_pipeline\modular_pipeline\data\outputs\harbor_health\Harbor_Health_Silver_4A_2027_Grid.xlsx')
