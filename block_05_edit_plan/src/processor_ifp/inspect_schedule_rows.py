import pandas as pd

schedule_path = r"data/inputs/harbor_health/FINAL_2027 IFP Plans by Market_8.8.26 10.2.26.xlsx"
df_sched = pd.read_excel(schedule_path, sheet_name="Austin CT", header=None)

for idx, r in df_sched.iterrows():
    # Excel 1-based row index is idx + 1
    label = str(r[0]) if pd.notna(r[0]) else ""
    g1 = str(r[1]) if pd.notna(r[1]) else ""
    g1s = str(r[10]) if pd.notna(r[10]) else ""
    s4 = str(r[7]) if pd.notna(r[7]) else ""
    if label.strip():
        # Clean newlines for display
        lbl = label.replace("\n", " ")[:60]
        print(f"Excel Row {idx+1:2d} (df idx {idx:2d}): {lbl:60s} | G1: {g1[:20]:20s} | G1S: {g1s[:20]:20s} | S4: {s4[:20]:20s}")
