import os
import re
import json
import openpyxl
from pathlib import Path

# Paths
APPROVED_G1A = r"C:\Users\HP\Downloads\Approved_Harbor_Health_Gold_1A_HH_Review_11_5_26 Updates from HAX.xlsx"
APPROVED_G1AS = r"C:\Users\HP\Downloads\Approved_Harbor_Health_Gold_1AS_Grid_HH_Review_11_8_26_Corrections needed.xlsx"
APPROVED_S4A = r"C:\Users\HP\Downloads\Approved_Harbor_Health_Silver_4A_Grid_11_8_26.xlsx"
MARKET_SCHEDULE = r"data/inputs/harbor_health/FINAL_2027 IFP Plans by Market_8.8.26 10.2.26.xlsx"

def parse_approved_grids():
    files = {
        'Gold 1A': APPROVED_G1A,
        'Gold 1AS': APPROVED_G1AS,
        'Silver 4A': APPROVED_S4A
    }
    
    all_dets = {}
    
    for plan_name, path in files.items():
        wb = openpyxl.load_workbook(path, data_only=True)
        ws = wb['HHIFPTX_PAR']
        
        # find header row
        hrow = None
        for r in range(8, 15):
            vals = [ws.cell(r, c).value for c in range(1, 30)]
            if any(v and 'DETERMINANT ID' in str(v).upper() for v in vals):
                hrow = r
                break
                
        cols = {}
        for c in range(1, ws.max_column + 1):
            v = ws.cell(hrow, c).value
            if v:
                cols[str(v).strip().upper()] = c
                
        print(f"[{plan_name}] Header at row {hrow}")
        
        det_id_c = cols['DETERMINANT ID']
        name_c = cols.get('DETERMINANT NAME')
        st_c = cols.get('SHARE TYPE')
        amt_c = [cols[k] for k in cols if 'AMOUNT' in k and 'AUTH' not in k and 'OUT OF POCKET' not in k and 'DEDUCTIBLE' not in k and 'MAX' not in k and 'REFERRAL' not in k][0]
        stat_c = cols.get('STATUS')
        lim_v_c = cols.get('PRIMARY LIMIT VALUE')
        lim_t_c = cols.get('PRIMARY LIMIT TYPE')
        lim_pv_c = cols.get('PRIMARY LIMIT VALUE PER VALUE')
        lim_pt_c = cols.get('PRIMARY LIMIT VALUE PER TYPE')
        sec_lim_v_c = cols.get('SECONDARY LIMIT VALUE') or cols.get('SECONDARY LIMIT VALUE ')
        sec_lim_t_c = cols.get('SECONDARY LIMIT TYPE')
        ded_c = cols.get('APPLIES TO PLAN DEDUCTIBLE')
        moop_c = cols.get('APPLIES TO PLAN MOOP')
        pa_c = cols.get('AUTHORIZATION REQUIRED (Y/N)')
        ref_c = cols.get('ISREFERRAL') or cols.get('IS REFERRAL REQUIRED')
        claim_c = cols.get('CLAIM FORM TYPE')
        
        count = 0
        for r in range(hrow + 1, ws.max_row + 1):
            did = ws.cell(r, det_id_c).value
            if not did: continue
            did = str(did).strip()
            count += 1
            
            dname = ws.cell(r, name_c).value if name_c else ''
            st = ws.cell(r, st_c).value if st_c else ''
            amt = ws.cell(r, amt_c).value if amt_c else ''
            status = ws.cell(r, stat_c).value if stat_c else ''
            lim_v = ws.cell(r, lim_v_c).value if lim_v_c else None
            lim_t = ws.cell(r, lim_t_c).value if lim_t_c else None
            lim_pv = ws.cell(r, lim_pv_c).value if lim_pv_c else None
            lim_pt = ws.cell(r, lim_pt_c).value if lim_pt_c else None
            sec_lim_v = ws.cell(r, sec_lim_v_c).value if sec_lim_v_c else None
            sec_lim_t = ws.cell(r, sec_lim_t_c).value if sec_lim_t_c else None
            ded = ws.cell(r, ded_c).value if ded_c else ''
            moop = ws.cell(r, moop_c).value if moop_c else ''
            pa = ws.cell(r, pa_c).value if pa_c else ''
            ref = ws.cell(r, ref_c).value if ref_c else ''
            claim = ws.cell(r, claim_c).value if claim_c else ''
            
            if did not in all_dets:
                all_dets[did] = {
                    'det_id': did,
                    'name': str(dname or '').strip(),
                    'claim_form': str(claim or '').strip(),
                    'plans': {}
                }
            all_dets[did]['plans'][plan_name] = {
                'share_type': str(st or '').strip(),
                'amount': amt,
                'status': str(status or '').strip(),
                'lim_val': lim_v,
                'lim_type': str(lim_t or '').strip() if lim_t else None,
                'lim_per_val': lim_pv,
                'lim_per_type': str(lim_pt or '').strip() if lim_pt else None,
                'sec_lim_val': sec_lim_v,
                'sec_lim_type': str(sec_lim_t or '').strip() if sec_lim_t else None,
                'ded': str(ded or '').strip(),
                'moop': str(moop or '').strip(),
                'pa': str(pa or '').strip(),
                'ref': str(ref or '').strip()
            }
        print(f"[{plan_name}] parsed {count} rows. Total unique DIDs: {len(all_dets)}")
        
    return all_dets

def parse_market_schedule():
    wb = openpyxl.load_workbook(MARKET_SCHEDULE, data_only=True)
    ws = wb['Austin CT']
    
    # Col 2 is Gold 1A (Harbor Health G1)
    # Col 11 is Gold 1AS (Harbor Health G1S)
    # Col 8 is Silver 4A (Harbor Health S4)
    services = {}
    for r in range(16, 67):
        svc_raw = ws.cell(r, 1).value
        if not svc_raw: continue
        svc_raw = str(svc_raw).strip()
        lines = [line.strip() for line in svc_raw.splitlines() if line.strip()]
        svc_name = lines[0]
        notes = " | ".join(lines[1:]) if len(lines) > 1 else ""
        
        g1_val = ws.cell(r, 2).value
        g1s_val = ws.cell(r, 11).value
        s4_val = ws.cell(r, 8).value
        
        services[r] = {
            'row': r,
            'service_name': svc_name,
            'notes': notes,
            'full_text': svc_raw,
            'Gold 1A': g1_val,
            'Gold 1AS': g1s_val,
            'Silver 4A': s4_val
        }
    return services

if __name__ == '__main__':
    approved = parse_approved_grids()
    sched = parse_market_schedule()
    print(f"\nLoaded {len(approved)} approved determinants and {len(sched)} Austin CT schedule services.")
    
    # Save parsed dump to inspect
    with open('data/outputs/harbor_health/approved_dets_dump.json', 'w') as f:
        json.dump(approved, f, indent=2, default=str)
    with open('data/outputs/harbor_health/austin_ct_services.json', 'w') as f:
        json.dump(sched, f, indent=2, default=str)
    print("Saved inspection JSONs successfully.")
