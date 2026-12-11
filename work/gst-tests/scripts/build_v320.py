# Builds the v3.20 scenarios (Athena QA of v3.19, Fix 88/100, 10 Dec 2026: F1, F2 and observations 1 and 3).
# Inputs only; expected values live in check_v320.py. Run via work/gst-tests/run_all.sh (recalculated at 2 Dec 2026).
# Every bad value is typed into the shipped cell as it is (dd/mm/yyyy date format, date validation): openpyxl keeps
# the cell's style when a value is assigned, and check_v320 confirms the format in each input file.
import os, sys, datetime as dt
sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
OUT = os.environ['GST_RUN'] + '/ath/in/'
from build_v310 import load
os.makedirs(OUT, exist_ok=True)
D = dt.datetime
T, GF = 'Taxable (GST)', 'GST-free'
SALE = [dict(A=D(2026, 8, 3), E=1100, F=T)]                       # Q1 sale $1,100: G1 1,100, 1A 100, net GST 100
def save(name, inc=SALE, bas=None):
    wb = load(); i = wb['Income']
    for k, row in enumerate(inc):
        for c, val in row.items(): i[f'{c}{5 + k}'] = val
    for c, val in (bas or {}).items(): wb['BAS Summary'][c] = val
    wb.save(OUT + name + '.xlsx')
LODGED = D(2026, 10, 20)
save('v20_f1', bas={'B17': 'yesterday'})                                         # Athena F1
save('v20_f2', bas={'B17': LODGED, 'B18': 'not yet'})                            # Athena F2
for cell in ('B17', 'C17', 'D17', 'E17', 'B18', 'C18', 'D18', 'E18'):
    save(f'v20_txt_{cell}', bas={cell: 'yesterday'})
    save(f'v20_true_{cell}', bas={cell: True})
    save(f'v20_early_{cell}', bas={cell: D(2026, 6, 30)})                        # a real date, but before FY2026-27
    save(f'v20_date_{cell}', bas={cell: LODGED})                                 # control: a real date
save('v20_all_dates', bas={c: LODGED for c in ('B17', 'C17', 'D17', 'E17', 'B18', 'C18', 'D18', 'E18')})
save('v20_err_B18', bas={'B17': LODGED, 'B18': '#N/A'})                          # error value: v3.9 path unchanged
save('v20_80pc', inc=[dict(A=D(2026, 11, 15), E=60000, F=GF)])                   # obs 1: exactly 80%
save('v20_80pc_under', inc=[dict(A=D(2026, 11, 15), E=59999, F=GF)])
print('built', len([f for f in os.listdir(OUT) if f.startswith('v20_')]), 'v20 files')
