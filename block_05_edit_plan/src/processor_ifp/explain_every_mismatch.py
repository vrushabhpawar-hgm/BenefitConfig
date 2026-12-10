import json
from collections import defaultdict

with open('data/outputs/harbor_health/diffs_keyed_detailed.json', 'r') as f:
    diffs = json.load(f)

for col_name, items in diffs.items():
    print(f"\n================================================================================")
    print(f"COLUMN: {col_name} (Total Mismatches: {len(items)})")
    print(f"================================================================================")
    
    # Group by (gen_val, jen_val)
    val_groups = defaultdict(list)
    for it in items:
        val_groups[(str(it['gen_val']), str(it['jen_val']))].append(it['did'])
        
    for (gv, jv), dids in sorted(val_groups.items(), key=lambda x: len(x[1]), reverse=True):
        unique_dids = sorted(list(set(dids)))
        print(f"\n* Gen: '{gv}'  vs  Jen: '{jv}' | Count: {len(dids)} rows across sheets ({len(unique_dids)} unique DIDs)")
        if len(unique_dids) <= 10:
            print(f"  DIDs: {', '.join(unique_dids)}")
        else:
            print(f"  Sample DIDs ({len(unique_dids)} total): {', '.join(unique_dids[:10])} ...")
