import openpyxl
from pathlib import Path

downloads = Path(r"C:\Users\HP\Downloads")

# 1. Load Jennifer References
jen_hmo_wb = openpyxl.load_workbook(downloads / "Harbor_Health_Silver_5A_Grid_JenCreated.xlsx", data_only=True)
jen_epo_wb = openpyxl.load_workbook(downloads / "Harbor_Health_Silver_5AS_Grid_JenCreated.xlsx", data_only=True)

test_plans = [
    ("Silver_2x", downloads / "Harbor_Health_Silver_2x_2027_Grid.xlsx", jen_hmo_wb, "HMO"),
    ("Gold_3x",   downloads / "Harbor_Health_Gold_3x_2027_Grid.xlsx",   jen_hmo_wb, "HMO"),
    ("Silver_1xs", downloads / "Harbor_Health_Silver_1xs_2027_Grid.xlsx", jen_epo_wb, "EPO"),
    ("Silver_4xs", downloads / "Harbor_Health_Silver_4xs_2027_Grid.xlsx", jen_epo_wb, "EPO"),
]

print("=" * 100)
print("COLD HARD PROOF: AUDITING REFERRALS & PRIOR AUTH ACROSS THE 4 PLANS VS JENNIFER")
print("=" * 100)

for p_code, p_path, bench_wb, model_type in test_plans:
    test_wb = openpyxl.load_workbook(p_path, data_only=True)
    
    print(f"\n>>> AUDITING {p_code} [{model_type}] (File: {p_path.name})")
    
    for tab in ["HHIFPTX_PAR", "HHTX_NONPAR", "HHIFPFHTX_PAR"]:
        ws_test = test_wb[tab]
        ws_bench = bench_wb[tab]
        
        # Count referral in Col 64
        test_ref_yes = sum(1 for r in range(11, 449) if str(ws_test.cell(r, 64).value).strip().lower() == "yes")
        bench_ref_yes = sum(1 for r in range(11, 449) if str(ws_bench.cell(r, 64).value).strip().lower() == "yes")
        
        # Count auth in Col 33
        test_auth_yes = sum(1 for r in range(11, 449) if str(ws_test.cell(r, 33).value).strip().lower() == "yes")
        bench_auth_yes = sum(1 for r in range(11, 449) if str(ws_bench.cell(r, 33).value).strip().lower() == "yes")
        
        # Count auth 2k vs 0 in Col 35
        test_auth_2k = sum(1 for r in range(11, 449) if str(ws_test.cell(r, 33).value).strip().lower() == "yes" and float(ws_test.cell(r, 35).value or -1) == 2000.0)
        test_auth_0 = sum(1 for r in range(11, 449) if str(ws_test.cell(r, 33).value).strip().lower() == "yes" and float(ws_test.cell(r, 35).value or -1) == 0.0)
        
        bench_auth_2k = sum(1 for r in range(11, 449) if str(ws_bench.cell(r, 33).value).strip().lower() == "yes" and float(ws_bench.cell(r, 35).value or -1) == 2000.0)
        bench_auth_0 = sum(1 for r in range(11, 449) if str(ws_bench.cell(r, 33).value).strip().lower() == "yes" and float(ws_bench.cell(r, 35).value or -1) == 0.0)
        
        ref_match = (test_ref_yes == bench_ref_yes)
        auth_match = (test_auth_yes == bench_auth_yes and test_auth_2k == bench_auth_2k and test_auth_0 == bench_auth_0)
        
        ref_status = "PERFECT MATCH" if ref_match else "MISMATCH"
        auth_status = "PERFECT MATCH" if auth_match else "MISMATCH"
        
        print(f"  Tab {tab:<14}:")
        print(f"    Col 64 (IsReferral = Yes) : Test={test_ref_yes:>3} | Bench={bench_ref_yes:>3} -> {ref_status}")
        print(f"    Col 33 (Auth Req = Yes)   : Test={test_auth_yes:>3} | Bench={bench_auth_yes:>3} -> {auth_status}")
        print(f"    Col 35 ($2k DME / $0 Clin): Test=($2k:{test_auth_2k}, $0:{test_auth_0}) | Bench=($2k:{bench_auth_2k}, $0:{bench_auth_0})")
