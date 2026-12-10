import openpyxl
from collections import defaultdict

files = {
    'S5A': r'C:\Users\HP\Downloads\Harbor_Health_Silver_5A_Grid_JenCreated.xlsx',
    'S5AS': r'C:\Users\HP\Downloads\Harbor_Health_Silver_5AS_Grid_JenCreated.xlsx',
    'S6AS': r'C:\Users\HP\Downloads\Harbor_Health_Silver_6AS_Grid_JenCreated.xlsx'
}
wbs = {k: openpyxl.load_workbook(v, data_only=True) for k, v in files.items()}

# In Jen's grids:
# Col 24 = Share Type
# Col 28 = Amount ($)
# Col 3 = Applies to Plan Deductible

dids_summary = {}

ws_5a = wbs['S5A']['HHIFPTX_PAR']
ws_5as = wbs['S5AS']['HHIFPTX_PAR']
ws_6as = wbs['S6AS']['HHIFPTX_PAR']

for r in range(11, 449):
    did = ws_5a.cell(r, 1).value
    claim = ws_5a.cell(r, 32).value
    ord_v = ws_5a.cell(r, 23).value
    
    st_5a, amt_5a = ws_5a.cell(r, 24).value, ws_5a.cell(r, 28).value
    st_5as, amt_5as = ws_5as.cell(r, 24).value, ws_5as.cell(r, 28).value
    st_6as, amt_6as = ws_6as.cell(r, 24).value, ws_6as.cell(r, 28).value
    
    key = (did, ord_v, claim)
    dids_summary[key] = {
        'S5A': (st_5a, amt_5a),
        'S5AS': (st_5as, amt_5as),
        'S6AS': (st_6as, amt_6as)
    }

# Check categories of cost shares
cost_patterns = defaultdict(list)
for key, plans in dids_summary.items():
    pat = (plans['S5A'], plans['S5AS'], plans['S6AS'])
    cost_patterns[pat].append(key[0])

print(f"Total unique cost-share patterns across all 438 rows: {len(cost_patterns)}")
print("=" * 80)
for pat, did_list in sorted(cost_patterns.items(), key=lambda x: len(x[1]), reverse=True):
    u_dids = sorted(list(set(did_list)))
    print(f"\nPattern: S5A={pat[0]} | S5AS={pat[1]} | S6AS={pat[2]} -> {len(did_list)} rows ({len(u_dids)} DIDs)")
    print(f"  Sample DIDs ({len(u_dids)}): {', '.join(u_dids[:8])}")
