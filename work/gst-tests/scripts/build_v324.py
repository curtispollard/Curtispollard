# Builds the v3.24 scenarios (Tax & Compliance BAS due-date check, 17 Dec 2026: Q2 2026-27 is due Tue 2 Mar 2027).
# Inputs only; expected values live in check_v324.py. run_all.sh recalculates every file in v24/in at six fixed "today"
# dates: 2 Dec 2026, 8 Feb 2027 (22 days before 2 Mar), 9 Feb 2027 (21 days before), 1 Mar 2027 (WA Labour Day),
# 2 Mar 2027 (the due date) and 3 Mar 2027 (the day after). Values are typed into the shipped cells as they are.
import os, sys, datetime as dt
sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
OUT = os.environ['GST_RUN'] + '/v24/in/'
from build_v310 import load
os.makedirs(OUT, exist_ok=True)
D = dt.datetime
T = 'Taxable (GST)'
INC = [dict(A=D(2026, 8, 3), E=1100, F=T), dict(A=D(2026, 11, 3), E=2200, F=T)]   # Q1 G1 1,100 / 1A 100; Q2 G1 2,200 / 1A 200
Q1_DONE = {'B17': D(2026, 10, 20), 'B18': D(2026, 10, 20)}                          # Q1 lodged and paid on time
def save(name, bas=None, inc=INC):
    wb = load(); i = wb['Income']
    for k, row in enumerate(inc):
        for c, val in row.items(): i[f'{c}{5 + k}'] = val
    for c, val in (bas or {}).items(): wb['BAS Summary'][c] = val
    wb.save(OUT + name + '.xlsx')
save('v24_q2_none', Q1_DONE)                                          # Q2 neither lodged nor paid
save('v24_q2_pnl', {**Q1_DONE, 'C18': D(2027, 2, 20)})                # Q2 paid 20 Feb 2027, not lodged
save('v24_q2_lnp', {**Q1_DONE, 'C17': D(2027, 2, 20)})                # Q2 lodged 20 Feb 2027, not paid
save('v24_q2_both', {**Q1_DONE, 'C17': D(2027, 2, 20), 'C18': D(2027, 2, 20)})   # Q2 done: Cover moves on to Q3
save('v24_blank', inc=[])                                             # blank file: due dates still shown
print('built', len([f for f in os.listdir(OUT) if f.startswith('v24_')]), 'v24 files')
