# Builds the v3.21 scenarios (Athena re-QA of v3.20, Fix 95/100, 11 Dec 2026: F3 and observation 1).
# Inputs only; expected values live in check_v321.py. Run via work/gst-tests/run_all.sh (recalculated at 2 Dec 2026).
# Every value is typed into the shipped cell as it is (dd/mm/yyyy date format): openpyxl keeps the cell's style.
import os, sys, datetime as dt
sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
OUT = os.environ['GST_RUN'] + '/ath/in/'
from build_v310 import load
os.makedirs(OUT, exist_ok=True)
D = dt.datetime
T = 'Taxable (GST)'
SALE = [dict(A=D(2026, 8, 3), E=1100, F=T)]                       # Q1 sale $1,100: G1 1,100, 1A 100, net GST 100
def save(name, inc=SALE, bas=None):
    wb = load(); i = wb['Income']
    for k, row in enumerate(inc):
        for c, val in row.items(): i[f'{c}{5 + k}'] = val
    for c, val in (bas or {}).items(): wb['BAS Summary'][c] = val
    wb.save(OUT + name + '.xlsx')
LODGED = D(2026, 10, 20)
# F3: Athena FY9 / FY10, a real early (voluntary) payment before the quarter
save('v21_paid_0630', bas={'B17': LODGED, 'B18': D(2026, 6, 30)})
save('v21_paid_0625', bas={'B17': LODGED, 'B18': D(2026, 6, 25)})
save('v21_paid_0630_only', bas={'B18': D(2026, 6, 30)})                           # paid early, not yet lodged
# Lodged on keeps the FY floor (Athena FY1, FY2, FY12)
save('v21_lodged_0630', bas={'B17': D(2026, 6, 30)})
save('v21_lodged_0630_2359', bas={'B17': D(2026, 6, 30, 23, 59)})
save('v21_both_0630', bas={'B17': D(2026, 6, 30), 'B18': D(2026, 6, 30)})
# Bounds, one input at a time, Q1 sale
BOUNDS = {
    'l_0701': {'B17': D(2026, 7, 1)},                     # Lodged on floor: first valid day
    'l_2036': {'B17': D(2036, 12, 31)},                   # Lodged on validation ceiling (formulas have no ceiling)
    'l_2037': {'B17': D(2037, 1, 1)},                     # beyond the validation ceiling: formulas still count it
    'l_2029': {'B17': D(2029, 1, 15)},                    # Athena FY8, very late real lodgement
    'p_2019': {'B17': LODGED, 'B18': D(2019, 12, 31)},    # Paid on floor - 1 day: flagged
    'p_2019_2359': {'B17': LODGED, 'B18': D(2019, 12, 31, 23, 59)},
    'p_2020': {'B17': LODGED, 'B18': D(2020, 1, 1)},      # Paid on floor: counts
    'p_2036': {'B17': LODGED, 'B18': D(2036, 12, 31)},    # Paid on validation ceiling
    'p_2037': {'B17': LODGED, 'B18': D(2037, 1, 1)},
    'p_true': {'B17': LODGED, 'B18': True},               # TRUE (LibreOffice: 1) still flagged
    'p_false': {'B17': LODGED, 'B18': False},
    'p_zero': {'B17': LODGED, 'B18': 0},
    'p_small': {'B17': LODGED, 'B18': 5},                 # a stray small number: 5 Jan 1900
    'p_text': {'B17': LODGED, 'B18': 'not yet'},          # Athena F2 still flagged
}
for k, bas in BOUNDS.items(): save(f'v21_{k}', bas=bas)
# Early payment and the pre-2020 bound in each Paid on cell
for q in 'BCDE':
    save(f'v21_early_{q}18', bas={f'{q}18': D(2026, 6, 25)})
    save(f'v21_pre2020_{q}18', bas={f'{q}18': D(2019, 12, 31)})
# All four quarters owe GST (net 100/200/300/400), each lodged on time and paid early on 25 Jun 2026
ALL4 = [dict(A=D(2026, 8, 3), E=1100, F=T), dict(A=D(2026, 11, 3), E=2200, F=T),
        dict(A=D(2027, 2, 3), E=3300, F=T), dict(A=D(2027, 5, 3), E=4400, F=T)]
LODGE4 = {'B17': D(2026, 10, 20), 'C17': D(2027, 2, 20), 'D17': D(2027, 4, 20), 'E17': D(2027, 7, 20)}
save('v21_all4_early', inc=ALL4, bas={**LODGE4, **{f'{q}18': D(2026, 6, 25) for q in 'BCDE'}})
save('v21_all4_pre2020', inc=ALL4, bas={**LODGE4, **{f'{q}18': D(2019, 12, 31) for q in 'BCDE'}})
print('built', len([f for f in os.listdir(OUT) if f.startswith('v21_')]), 'v21 files')
