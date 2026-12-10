import json
import re
import openpyxl

with open('data/outputs/harbor_health/approved_dets_dump.json') as f:
    dets = json.load(f)

with open('data/outputs/harbor_health/austin_ct_services.json') as f:
    sched = json.load(f)

# Rules for matching:
# 1. Determinants with specific limits:
#    - 35 visits / Calendar Year:
#      - If "HABILITATIVE" or "MOD_96" in DID -> Row 40 (Habilitative Services)
#      - Else (PT, OT, ST, CHIRO, CARDIAC, PULMONARY) -> Row 41 (Rehabilitative Services)
#    - 60 visits / Calendar Year (HOME_HEALTH) -> Row 51 (Home Health Care)
#    - 25 days / Calendar Year (SNF_ADMIT) -> Row 25 (Inpatient Admissions)
#    - 36 month / purchase (HEARING_AIDS) -> Row 50 (Hearing Aids)
#    - 30 days / month (ENTERNAL) -> Row 48 (Enteral Nutrition)
#    - 1 exam / 12 month (VISION_PEDIATRIC_ROUTINE, REFRACTION PEDS) -> Row 65 (Pediatric Routine Vision Exam)
#    - 1 eyewear / 12 month (VISION_EYEWEAR) -> Row 66 (Hardware)
#    - 10000 Dollars / Lifetime (TRANSPLANT) -> Row 56 (Organ & Tissue Transplants)
#    - Diabetic shoes/inserts (DIABETIC_SHOES, DIABETIC_INSERTS) -> Row 46 (Diabetic Management Services)
#    - SDOH Risk Assessment (SDOH) -> Row 16 (Preventive) or Row 17 (PCP) depending on provider

mapping_results = {}

for did, info in dets.items():
    g1 = info['plans'].get('Gold 1A', {})
    g1s = info['plans'].get('Gold 1AS', {})
    s4 = info['plans'].get('Silver 4A', {})
    
    name = info['name'].upper()
    did_u = did.upper()
    claim = info.get('claim_form', '').upper()
    
    st_g1 = g1.get('share_type')
    amt_g1 = g1.get('amount')
    status_g1 = g1.get('status')
    
    st_g1s = g1s.get('share_type')
    amt_g1s = g1s.get('amount')
    
    st_s4 = s4.get('share_type')
    amt_s4 = s4.get('amount')
    
    lim_v = g1.get('lim_val')
    lim_t = g1.get('lim_type')
    
    target_row = None
    target_svc = None
    rule_applied = None

    # Status check: Not covered
    if status_g1 == 'Not Covered':
        # Even if not covered, it belongs to a clinical category in the schedule or plan design
        if 'ACUPUNCTURE' in did_u:
            target_row = 41 # Excluded therapy / alternative medicine
            target_svc = "Rehabilitative Services - Outpatient (Non-Covered: Acupuncture)"
            rule_applied = "Acupuncture excluded benefit"
        elif 'BARIATRIC' in did_u:
            target_row = 26 # Bariatric surgery excluded
            target_svc = "Outpatient Surgery (Non-Covered: Bariatric Surgery)"
            rule_applied = "Bariatric surgery excluded"
        elif 'DENTAL' in did_u:
            target_row = 45 # Dental excluded routine
            target_svc = "Dental Services - Accident Only (Non-Covered: Routine Dental)"
            rule_applied = "Adult routine dental excluded"
        elif 'INFERT' in did_u or 'IVF' in did_u:
            target_row = 49 # Infertility
            target_svc = "Fertility Preservation (Non-Covered: Infertility Treatment)"
            rule_applied = "Infertility treatment excluded"
        elif 'ROUTINE_FOOT' in did_u or 'PODIATRY' in did_u:
            target_row = 18 # Specialist podiatry routine
            target_svc = "Specialist (Non-Covered: Routine Foot Care)"
            rule_applied = "Routine foot care excluded"
        elif 'WEIGHT' in did_u or 'FITNESS' in did_u:
            target_row = 16 # Preventive / wellness non-covered
            target_svc = "Preventive Care (Non-Covered: Weight Loss Programs)"
            rule_applied = "Weight loss programs excluded"
        else:
            target_row = 27 # General non-covered surgical / major medical
            target_svc = f"Major Medical (Non-Covered: {info['name']})"
            rule_applied = "Non-covered major medical benefit"

    # Specific Limits:
    elif lim_v == 35 or '35' in str(lim_v):
        if 'HABILITATIVE' in did_u or 'MOD_96' in did_u:
            target_row = 40
            target_svc = sched['40']['service_name']
            rule_applied = "35 visits limit + Habilitative token -> Row 40"
        else:
            target_row = 41
            target_svc = sched['41']['service_name']
            rule_applied = "35 visits limit + Rehab/Therapy -> Row 41"
            
    elif lim_v == 60 or '60' in str(lim_v) or 'HOME_HEALTH' in did_u:
        target_row = 51
        target_svc = sched['51']['service_name']
        rule_applied = "60 visits limit / Home Health -> Row 51"
        
    elif 'SNF' in did_u:
        target_row = 25
        target_svc = sched['51']['service_name'] if 'HOME' in did_u else sched['25']['service_name']
        rule_applied = "SNF / Inpatient limit 25 days -> Row 25"
        
    elif 'HEARING_AIDS' in did_u:
        target_row = 50
        target_svc = sched['50']['service_name']
        rule_applied = "Hearing Aid 36-month limit -> Row 50"
        
    elif 'ENTERNAL' in did_u or 'ENTERAL' in did_u:
        target_row = 48
        target_svc = sched['48']['service_name']
        rule_applied = "Enteral nutrition 30-day supply -> Row 48"
        
    elif 'VISION_PEDIATRIC_ROUTINE' in did_u or 'REFRACTION' in did_u and 'PEDS' in did_u:
        target_row = 65
        target_svc = sched['65']['service_name']
        rule_applied = "Pediatric routine refraction exam 12-month limit -> Row 65"
        
    elif 'VISION_EYEWEAR' in did_u or 'HARDWARE' in did_u:
        target_row = 66
        target_svc = sched['66']['service_name']
        rule_applied = "Eyewear hardware 12-month limit -> Row 66"
        
    elif 'ORGAN_TISSUE_TRANSPLANT' in did_u or 'TRANSPLANT' in did_u:
        target_row = 56
        target_svc = sched['56']['service_name']
        rule_applied = "Transplant lodging $10,000 limit -> Row 56"
        
    elif 'DIABETIC_SHOES' in did_u or 'DIABETIC_INSERTS' in did_u or 'DIABETIC' in did_u:
        target_row = 46
        target_svc = sched['46']['service_name']
        rule_applied = "Diabetic management / footwear limit -> Row 46"

    # Specific services by DID & Signature:
    elif 'AMBULANCE' in did_u:
        target_row = 20
        target_svc = sched['20']['service_name']
        rule_applied = "Ambulance emergency & non-emergency -> Row 20"
        
    elif 'EMERGENCY_ROOM' in did_u or 'ER_' in did_u:
        target_row = 21
        target_svc = sched['21']['service_name']
        rule_applied = "Emergency Room -> Row 21"
        
    elif 'URGENT_CARE' in did_u:
        if 'EXPRESS' in did_u:
            target_row = 22
            target_svc = sched['22']['service_name']
            rule_applied = "Harbor Health Express Care -> Row 22"
        else:
            target_row = 23
            target_svc = sched['23']['service_name']
            rule_applied = "Urgent Care -> Row 23"
            
    elif 'HH_EXPRESS' in did_u:
        target_row = 22
        target_svc = sched['22']['service_name']
        rule_applied = "Harbor Health Express Care -> Row 22"

    elif 'GENETIC_TEST' in did_u:
        # Check if Preferred Lab (Row 31) vs Network Lab (Row 32)
        if 'PREF' in did_u or amt_g1s == 25: # or coinsurance tier
            target_row = 31
            target_svc = sched['31']['service_name']
            rule_applied = "Genetic Testing Preferred Lab -> Row 31"
        else:
            target_row = 32
            target_svc = sched['32']['service_name']
            rule_applied = "Genetic Testing Network Lab -> Row 32"

    # Scopic procedures
    elif 'SCOPIC' in did_u or 'COLONOSCOPY' in did_u or 'ENDOSCOPY' in did_u:
        if 'OPH' in did_u or 'HOSP' in did_u:
            target_row = 62
            target_svc = sched['62']['service_name']
            rule_applied = "Scopic Outpatient OPH -> Row 62"
        else:
            target_row = 61
            target_svc = sched['61']['service_name']
            rule_applied = "Scopic Outpatient ASC -> Row 61"

    # Surgical procedures (ASC vs OPH)
    elif 'SURGERY' in did_u or 'SURG' in did_u or 'ANES' in did_u:
        if 'ORAL' in did_u or 'MAXILLOFACIAL' in did_u:
            target_row = 55
            target_svc = sched['55']['service_name']
            rule_applied = "Oral Surgery -> Row 55"
        elif 'RECONSTRUCT' in did_u or 'MASTECTOMY' in did_u:
            target_row = 60
            target_svc = sched['60']['service_name']
            rule_applied = "Reconstructive Surgery -> Row 60"
        elif 'ASC' in did_u or amt_g1 == 40:
            target_row = 26
            target_svc = sched['26']['service_name']
            rule_applied = "Outpatient Surgery ASC -> Row 26"
        elif 'OPH' in did_u or 'FACILITY' in did_u:
            target_row = 27
            target_svc = sched['27']['service_name']
            rule_applied = "Outpatient Surgery OPH -> Row 27"
        else:
            target_row = 26 if amt_g1 == 40 else 27
            target_svc = sched[str(target_row)]['service_name']
            rule_applied = f"Surgery base rate -> Row {target_row}"

    # Advanced Imaging vs Diagnostic vs X-ray
    elif 'ADVANCED_IMAGING' in did_u or 'MRI' in did_u or 'CT_SCAN' in did_u or 'PET' in did_u:
        if 'OPH' in did_u or 'HOSP' in did_u:
            target_row = 30
            target_svc = sched['30']['service_name']
            rule_applied = "Advanced Imaging OPH -> Row 30"
        else:
            target_row = 29
            target_svc = sched['29']['service_name']
            rule_applied = "Advanced Imaging Freestanding -> Row 29"

    elif 'XRAY' in did_u or 'X_RAY' in did_u or 'ULTRASOUND' in did_u:
        if 'OPH' in did_u or 'HOSP' in did_u:
            target_row = 38
            target_svc = sched['38']['service_name']
            rule_applied = "X-ray & Ultrasound OPH -> Row 38"
        else:
            target_row = 37
            target_svc = sched['37']['service_name']
            rule_applied = "X-ray & Ultrasound Freestanding -> Row 37"

    elif 'DIAGNOSTIC' in did_u or 'DIAG_' in did_u:
        if 'OPH' in did_u or 'HOSP' in did_u:
            target_row = 36
            target_svc = sched['36']['service_name']
            rule_applied = "Diagnostic Testing OPH -> Row 36"
        else:
            target_row = 35
            target_svc = sched['35']['service_name']
            rule_applied = "Diagnostic Testing Freestanding -> Row 35"

    elif 'LAB' in did_u or 'PATHOLOGY' in did_u or 'BLOOD' in did_u:
        if amt_g1 == 40 or 'PREF' in did_u:
            target_row = 33
            target_svc = sched['33']['service_name']
            rule_applied = "Preferred Lab -> Row 33"
        else:
            target_row = 34
            target_svc = sched['34']['service_name']
            rule_applied = "Network Lab -> Row 34"

    # Therapeutic treatments (chemo, dialysis, radiation, infusion)
    elif any(k in did_u for k in ['CHEMO', 'DIALYSIS', 'RADIATION', 'INFUSION', 'THERAPEUTIC']):
        target_row = 63
        target_svc = sched['63']['service_name']
        rule_applied = "Therapeutic Treatments Outpatient -> Row 63"

    # Outpatient Pharmaceutical Products
    elif 'INJECTABLE' in did_u or 'PHARM' in did_u or 'DRUG' in did_u or 'MEDICATION' in did_u or 'INJ_' in did_u:
        target_row = 58
        target_svc = sched['58']['service_name']
        rule_applied = "Pharmaceutical Products Outpatient -> Row 58"

    # DME / Prosthetics / Orthotics
    elif 'ORTHOTIC' in did_u:
        target_row = 57
        target_svc = sched['57']['service_name']
        rule_applied = "Orthotics -> Row 57"
    elif 'PROSTHETIC' in did_u:
        target_row = 59
        target_svc = sched['59']['service_name']
        rule_applied = "Prosthetics -> Row 59"
    elif 'DME' in did_u or 'EQUIPMENT' in did_u or 'SUPPLIES' in did_u:
        target_row = 47
        target_svc = sched['47']['service_name']
        rule_applied = "DME & Supplies -> Row 47"

    # Inpatient Admissions
    elif 'INPATIENT' in did_u or 'IP_' in did_u or 'ACUTE' in did_u:
        target_row = 25
        target_svc = sched['25']['service_name']
        rule_applied = "Inpatient Admissions -> Row 25"

    # Mental Health Outpatient vs Office Visit
    elif 'MENTAL' in did_u or 'BEHAVIORAL' in did_u or 'PSYCH' in did_u or 'SUBSTANCE' in did_u or 'OPIOID' in did_u or 'ABA' in did_u:
        if any(k in did_u for k in ['IOP', 'PHP', 'ECT', 'FACILITY']):
            target_row = 54
            target_svc = sched['54']['service_name']
            rule_applied = "Outpatient Mental Health (IOP/PHP/ECT) -> Row 54"
        else:
            target_row = 19
            target_svc = sched['19']['service_name']
            rule_applied = "Mental Health Office Visit -> Row 19"

    # Hospice
    elif 'HOSPICE' in did_u:
        target_row = 52
        target_svc = sched['52']['service_name']
        rule_applied = "Home Hospice Care -> Row 52"

    # Maternity
    elif 'MATERNITY' in did_u or 'DELIVERY' in did_u or 'POSTPARTUM' in did_u or 'PRENATAL' in did_u or 'OB_' in did_u or 'OBGYN' in did_u:
        target_row = 53
        target_svc = sched['53']['service_name']
        rule_applied = "Maternity Care -> Row 53"

    # Brain injury
    elif 'BRAIN' in did_u or 'COGNITIVE' in did_u:
        target_row = 43
        target_svc = sched['43']['service_name']
        rule_applied = "Acquired Brain Injury -> Row 43"

    # Primary Care Physician vs Specialist Office Visits
    elif 'PCP' in did_u or 'PRIMARY' in did_u:
        if amt_g1 == 0 and amt_g1s == 0 and amt_s4 == 0 and ('PREV' in did_u or 'WELL' in did_u or 'SCREEN' in did_u):
            target_row = 16
            target_svc = sched['16']['service_name']
            rule_applied = "$0 preventive PCP visit -> Row 16"
        else:
            target_row = 17
            target_svc = sched['17']['service_name']
            rule_applied = "Primary Care Physician Visit -> Row 17"

    elif 'SPEC' in did_u or amt_g1s == 60:
        target_row = 18
        target_svc = sched['18']['service_name']
        rule_applied = "Specialist Office Visit ($60 copay G1AS) -> Row 18"

    elif amt_g1 == 0 and amt_g1s == 0 and amt_s4 == 0:
        target_row = 16
        target_svc = sched['16']['service_name']
        rule_applied = "$0 preventive service -> Row 16"

    else:
        # Fallback to major medical
        target_row = 27
        target_svc = sched['27']['service_name']
        rule_applied = "General major medical outpatient -> Row 27"

    mapping_results[did] = {
        'det_id': did,
        'name': info['name'],
        'claim_form': claim,
        'status_g1a': status_g1,
        'g1a_share': f"{st_g1} {amt_g1}",
        'g1as_share': f"{st_g1s} {amt_g1s}",
        's4a_share': f"{st_s4} {amt_s4}",
        'lim_val': lim_v,
        'lim_type': lim_t,
        'target_row': target_row,
        'target_service': target_svc,
        'rule_applied': rule_applied
    }

# Check coverage across Austin CT service rows
row_counts = {}
for r_str in sched:
    row_counts[int(r_str)] = 0

for did, m in mapping_results.items():
    r = m['target_row']
    if r in row_counts:
        row_counts[r] += 1
    else:
        print(f"Unknown row: {r}")

print("\n=== Determinant Count per Austin CT Service Row ===")
unmapped_rows = []
for r, count in sorted(row_counts.items()):
    svc = sched[str(r)]['service_name']
    print(f"Row {r:2d}: {svc:<45} -> {count:3d} determinants")
    if count == 0:
        unmapped_rows.append((r, svc))

print(f"\nTotal determinants mapped: {len(mapping_results)}")
print(f"Total Austin CT service rows with 0 determinants: {len(unmapped_rows)}")
if unmapped_rows:
    print("Empty rows:")
    for r, svc in unmapped_rows:
        print(f"  Row {r}: {svc}")
