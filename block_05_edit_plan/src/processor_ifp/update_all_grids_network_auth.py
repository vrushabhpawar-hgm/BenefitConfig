import os, sys, time, shutil, openpyxl
from pathlib import Path
from collections import Counter

PROJECT_ROOT = Path(__file__).resolve().parent.parent.parent
sys.path.insert(0, str(PROJECT_ROOT))

from src.processor_ifp.grid_generation_agent import HarborHealthGridGeneratorAgent

plans = [
    ("Silver_4xs", "Harbor Health Silver 4xs", str(PROJECT_ROOT / "data/inputs/harbor_health/archive_baselines/BenefitIndexItem_Result11_12_2026 (17).xls")),
    ("Silver_2x", "Harbor Health Silver 2x", str(PROJECT_ROOT / "data/inputs/harbor_health/archive_baselines/BenefitIndexItem_Result11_12_2026 (5).xls")),
    ("Gold_3x", "Harbor Health Gold 3x", str(PROJECT_ROOT / "data/inputs/harbor_health/archive_baselines/BenefitIndexItem_Result11_12_2026 (3).xls")),
    ("Silver_1xs", "Harbor Health Silver 1xs", str(PROJECT_ROOT / "data/inputs/harbor_health/archive_baselines/BenefitIndexItem_Result11_12_2026 (14).xls")),
    ("Silver 6A", "Harbor Health Silver 6A", str(PROJECT_ROOT / "data/inputs/harbor_health/archive_baselines/BenefitIndexItem_Result11_12_2026 (9).xls"))
]

agent = HarborHealthGridGeneratorAgent()

print("=" * 80)
print("RE-GENERATING GRIDS WITH NETWORK-LEVEL AUTH DIRECTIVES (PAR: 120, NONPAR: 388)")
print("=" * 80)

for pcode, pname, bpath in plans:
    t0 = time.time()
    out_path, idx_path = agent.generate_grid_for_plan(pcode, pname, bpath)
    clean_pcode = pcode.replace(' ', '_')
    dl_grid = rf"C:\Users\HP\Downloads\Harbor_Health_{clean_pcode}_2027_Grid.xlsx"
    shutil.copy2(out_path, dl_grid)
    
    # Audit auth counts on regenerated file
    wb = openpyxl.load_workbook(dl_grid, data_only=True)
    res_str = []
    for sname in ['HHIFPTX_PAR', 'HHTX_NONPAR', 'HHIFPFHTX_PAR']:
        ws = wb[sname]
        auth_col = [c for c in range(1, ws.max_column+1) if 'AUTHORIZATION' in str(ws.cell(10, c).value or '').upper() and ('REQUIRED' in str(ws.cell(10, c).value or '').upper() or 'Y/N' in str(ws.cell(10, c).value or '').upper())][0]
        cnts = Counter(str(ws.cell(r, auth_col).value or '').strip() for r in range(11, ws.max_row+1))
        res_str.append(f"{sname}: Yes={cnts['Yes']}, No={cnts['No']}")
    print(f"Generated {pcode} in {time.time()-t0:.1f}s -> {' | '.join(res_str)}")

print("\nAll 5 grids successfully updated and deployed to Downloads!")
