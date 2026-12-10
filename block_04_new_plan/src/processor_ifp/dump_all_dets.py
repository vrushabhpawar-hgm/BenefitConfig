import json

with open('data/outputs/harbor_health/approved_dets_dump.json') as f:
    dets = json.load(f)

lines = []
for i, (did, info) in enumerate(sorted(dets.items()), 1):
    g1 = info['plans'].get('Gold 1A', {})
    g1s = info['plans'].get('Gold 1AS', {})
    s4 = info['plans'].get('Silver 4A', {})
    
    cs_str = f"G1A: {g1.get('share_type')} {g1.get('amount')} | G1AS: {g1s.get('share_type')} {g1s.get('amount')} | S4A: {s4.get('share_type')} {s4.get('amount')}"
    lim = f"Lim: {g1.get('lim_val')} {g1.get('lim_type')}" if g1.get('lim_val') else "No Lim"
    lines.append(f"{i:3d}. {did:<45} | {info['name']:<40} | {cs_str} | {lim} | Stat: {g1.get('status')}")

with open('data/outputs/harbor_health/all_332_dets_detailed.txt', 'w') as f:
    f.write("\n".join(lines))

print(f"Wrote {len(lines)} determinants to data/outputs/harbor_health/all_332_dets_detailed.txt")
