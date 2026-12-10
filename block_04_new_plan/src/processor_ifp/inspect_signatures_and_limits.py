import json
import openpyxl

with open('data/outputs/harbor_health/approved_dets_dump.json') as f:
    dets = json.load(f)

with open('data/outputs/harbor_health/austin_ct_services.json') as f:
    sched = json.load(f)

print("=== Determinants with limits in Approved Grid ===")
limit_groups = {}
for did, info in dets.items():
    g1 = info['plans'].get('Gold 1A', {})
    lim_v = g1.get('lim_val')
    lim_t = g1.get('lim_type')
    lim_pv = g1.get('lim_per_val')
    lim_pt = g1.get('lim_per_type')
    
    if lim_v:
        key = f"{lim_v} {lim_t} per {lim_pv} {lim_pt}"
        if key not in limit_groups:
            limit_groups[key] = []
        limit_groups[key].append((did, info['name']))

for k, group in sorted(limit_groups.items()):
    print(f"\nLimit: {k} (Count: {len(group)})")
    for did, name in group[:5]:
        print(f"  {did} | {name}")
    if len(group) > 5:
        print(f"  ... and {len(group)-5} more")

print("\n=== Cost Share Signatures across (Gold 1A, Gold 1AS, Silver 4A) ===")
cs_signatures = {}
for did, info in dets.items():
    g1 = info['plans'].get('Gold 1A', {})
    g1s = info['plans'].get('Gold 1AS', {})
    s4 = info['plans'].get('Silver 4A', {})
    
    sig = (
        f"G1A: {g1.get('share_type')} {g1.get('amount')} (stat: {g1.get('status')})",
        f"G1AS: {g1s.get('share_type')} {g1s.get('amount')}",
        f"S4A: {s4.get('share_type')} {s4.get('amount')}"
    )
    if sig not in cs_signatures:
        cs_signatures[sig] = []
    cs_signatures[sig].append((did, info['name']))

print(f"\nTotal distinct cost share signatures: {len(cs_signatures)}")
for sig, group in sorted(cs_signatures.items(), key=lambda x: -len(x[1])):
    print(f"\nSignature: {sig[0]} | {sig[1]} | {sig[2]} (Count: {len(group)})")
    for did, name in group[:3]:
        print(f"  {did} | {name}")
    if len(group) > 3:
        print(f"  ... and {len(group)-3} more")
