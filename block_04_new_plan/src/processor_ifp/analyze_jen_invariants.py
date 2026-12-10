import openpyxl
from collections import defaultdict

files = {
    'S5A': r'C:\Users\HP\Downloads\Harbor_Health_Silver_5A_Grid_JenCreated.xlsx',
    'S5AS': r'C:\Users\HP\Downloads\Harbor_Health_Silver_5AS_Grid_JenCreated.xlsx',
    'S6AS': r'C:\Users\HP\Downloads\Harbor_Health_Silver_6AS_Grid_JenCreated.xlsx'
}
wbs = {k: openpyxl.load_workbook(v, data_only=True) for k, v in files.items()}

sheets = ['HHIFPTX_PAR', 'HHTX_NONPAR', 'HHIFPFHTX_PAR']

headers = [wbs['S5A']['HHIFPTX_PAR'].cell(10, c).value for c in range(1, 65)]

# Compare every column across the 3 plans for PAR tab
col_diff_counts = defaultdict(int)

def norm(v):
    if v is None: return ''
    v_str = str(v).strip()
    try:
        f = float(v_str)
        if f.is_integer(): return str(int(f))
        return str(f)
    except:
        return v_str

for s in sheets:
    for r in range(11, 449):
        did = wbs['S5A'][s].cell(r, 1).value
        for c in range(1, 65):
            h = headers[c-1]
            v_5a = norm(wbs['S5A'][s].cell(r, c).value)
            v_5as = norm(wbs['S5AS'][s].cell(r, c).value)
            v_6as = norm(wbs['S6AS'][s].cell(r, c).value)
            
            if not (v_5a == v_5as == v_6as):
                col_diff_counts[h] += 1

print("=" * 80)
print("COLUMNS THAT DIFFER ACROSS THE 3 JENNIFER PLANS (S5A vs S5AS vs S6AS):")
print("=" * 80)
for col, cnt in sorted(col_diff_counts.items(), key=lambda x: x[1], reverse=True):
    print(f"Column '{col}' -> {cnt} cells differ across plans")

print("\n" + "=" * 80)
print("COLUMNS THAT ARE 100% IDENTICAL ACROSS ALL 3 PLANS (UNIVERSAL CONSTANTS):")
print("=" * 80)
identical_cols = [h for h in headers if col_diff_counts[h] == 0]
for idx, h in enumerate(identical_cols):
    print(f"[{idx+1}] {h}")
