import openpyxl, re

wb = openpyxl.load_workbook(r'data/inputs/harbor_health/FINAL_2027 IFP Plans by Market_8.8.26 10.2.26.xlsx', data_only=True)
ws = wb['Austin CT']

def parse_schedule_cell(cell_val):
    if cell_val is None:
        return None, None
    s = str(cell_val).strip()
    if not s or s.lower() in ['none', 'nan', '-', 'null']:
        return None, None
    if s in ['0', '$0', '0.0', '0%']:
        return 'Co-insurance', 0.0

    # Decimal float check first (e.g. 0.2 -> 20% Co-insurance, 0.3 -> 30% Co-insurance)
    try:
        f = float(s)
        if f <= 1.0:
            return 'Co-insurance', float(round(f * 100))
        else:
            return 'Co-payment', float(f)
    except:
        pass
        
    m_base = re.search(r'Base benefit Cost Share\s*[-=]\s*(\d+)%', s, re.IGNORECASE)
    if m_base:
        return 'Co-insurance', float(m_base.group(1))
        
    m_copay = re.search(r'^\$?(\d+)(?:\s*(?:copay|per visit|up to.*|per 30-day.*))?$', s, re.IGNORECASE)
    if m_copay and '%' not in s and 'day' not in s:
        return 'Co-payment', float(m_copay.group(1))
        
    m_coins = re.search(r'(\d+)%', s)
    if m_coins:
        return 'Co-insurance', float(m_coins.group(1))

    return None, None

for r in range(16, 67):
    row_lbl = ws.cell(r, 1).value
    val = ws.cell(r, 10).value
    st, amt = parse_schedule_cell(val)
    if row_lbl or val is not None:
        print(f'Row {r:2d} | ST={str(st):12s} | Amt={str(amt):5s} | Raw: {str(val)[:45]}')
