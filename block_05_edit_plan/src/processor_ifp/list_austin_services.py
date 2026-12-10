import json
import openpyxl

with open('data/outputs/harbor_health/approved_dets_dump.json') as f:
    dets = json.load(f)

with open('data/outputs/harbor_health/austin_ct_services.json') as f:
    sched = json.load(f)

# Let's inspect all 47 Austin CT services and their details
print("=== Austin CT Schedule Services ===")
for r_str, s in sched.items():
    r = int(r_str)
    print(f"Row {r:2d}: {s['service_name']:<45} | G1A: {str(s['Gold 1A'])[:15]:<15} | G1AS: {str(s['Gold 1AS'])[:15]:<15} | S4A: {str(s['Silver 4A'])[:15]:<15}")
