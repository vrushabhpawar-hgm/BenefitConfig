import json

with open('data/outputs/harbor_health/diffs_detailed.json', 'r') as f:
    diffs = json.load(f)

for col in ['ROW_DID_ALIGNMENT', 'Primary Limit Value', 'Primary Limit Value Per Type', 'Frequency', 'Member Responsible (Y/N)', 'Quantity Basis', 'From', 'To', 'Share Type', 'Copay Stacking']:
    if col in diffs:
        items = diffs[col]
        print(f"\n==================== {col} ({len(items)} diffs) ====================")
        # Sample unique DIDs
        by_did = {}
        for item in items:
            did = item.get('did') or f"{item.get('gen_did')} vs {item.get('jen_did')}"
            key = (did, str(item.get('gen_val')), str(item.get('jen_val')))
            by_did[key] = item
            
        print(f"Unique (DID, GenVal, JenVal) variants: {len(by_did)}")
        for i, (k, item) in enumerate(list(by_did.items())[:10]):
            print(f"  [{i+1}] DID: {k[0]} | Sheet: {item.get('sheet')} | Row: {item.get('row')}")
            print(f"       Gen: \"{item.get('gen_val')}\"  vs  Jen: \"{item.get('jen_val')}\"")
