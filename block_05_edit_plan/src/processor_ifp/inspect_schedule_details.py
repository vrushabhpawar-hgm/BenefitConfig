import pandas as pd
from pathlib import Path

schedule_path = r"data/inputs/harbor_health/FINAL_2027 IFP Plans by Market_8.8.26 10.2.26.xlsx"
df_sched = pd.read_excel(schedule_path, sheet_name="Austin CT")
print("Austin CT shape:", df_sched.shape)
print("Austin CT columns:", df_sched.columns.tolist()[:10])

# Let's inspect rows 6 to 50
for idx, row in df_sched.iloc[6:35].iterrows():
    vals = [str(v) if pd.notna(v) else "" for v in row.values[:10]]
    if any(vals):
        print(f"Row {idx}: {vals[:6]}")
