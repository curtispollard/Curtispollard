# Builds the v3.23 scenarios (Athena final QA of v3.22, Fix 97/100, 13 Dec 2026: observations 1 and 2).
# Inputs only; expected values live in check_v323.py. run_all.sh recalculates every file in v23/in at three fixed
# "today" dates: 28 Oct 2026 (the Q1 due date itself), 29 Oct 2026 (the day after) and 1 Sep 2027 (every quarter past
# due). Every value is typed into the shipped cell as it is (openpyxl keeps the cell's dd/mm/yyyy style).
import os, sys, datetime as dt
sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
OUT = os.environ['GST_RUN'] + '/v23/in/'
from build_v310 import load
os.makedirs(OUT, exist_ok=True)
D = dt.datetime
T, GI, GF = 'Taxable (GST)', 'GST included', 'GST-free'
SALE = [dict(A=D(2026, 8, 3), E=1100, F=T)]                       # Q1 sale $1,100: G1 1,100, 1A 100, net GST 100
PAID, LODGED = D(2026, 6, 30), D(2026, 10, 20)                      # both real, and on or before every recalc date
def save(name, inc=SALE, bas=None, exp=(), settings=None):
    wb = load(); i, e = wb['Income'], wb['Expenses']
    for k, row in enumerate(inc):
        for c, val in row.items(): i[f'{c}{5 + k}'] = val
    for k, row in enumerate(exp):
        for c, val in row.items(): e[f'{c}{5 + k}'] = val
    for c, val in (bas or {}).items(): wb['BAS Summary'][c] = val
    for c, val in (settings or {}).items(): wb['Settings'][c] = val
    wb.save(OUT + name + '.xlsx')
# Obs 1: the four Q1 states side by side (one rule for paid and unpaid)
save('v23_neither')                                                 # no Lodged on, no Paid on (Athena NEITHER)
save('v23_pnl', bas={'B18': PAID})                                  # paid, not lodged (Athena PNL)
save('v23_lnp', bas={'B17': LODGED})                                # lodged, not paid
save('v23_both', bas={'B17': LODGED, 'B18': PAID})                  # lodged and paid
# Edges of the count
save('v23_noentries', inc=[])                                       # empty file: "No entries" rule, not counted
save('v23_notreg', settings={'C6': 'No'})                           # not registered: no BAS
save('v23_gstfree', inc=[dict(A=D(2026, 8, 3), E=550, F=GF)])       # G1 550, 1A 0: a BAS is still due
save('v23_refund', inc=[], exp=[dict(A=D(2026, 8, 10), D='Materials & stock', E=220, F=GI, I='Yes')])   # 1B 20 only
save('v23_badpaid_text', bas={'B18': 'not yet'})                    # bad Paid on: counted once (bad cell), not twice
save('v23_badpaid_2019', bas={'B18': D(2019, 12, 31)})              # Paid on before the 1 Jan 2020 floor
save('v23_badlodged_true', bas={'B17': True, 'B18': PAID})          # bad Lodged on: counted once
# Obs 2: C33 names the cause
save('v23_mixed', inc=SALE + [dict(E=550, F=T)])                    # Q1 not lodged + a row with no date ("Add a date")
save('v23_reg_bad', settings={'C6': 'Y'})                           # Settings message keeps priority
Q2 = SALE + [dict(A=D(2026, 11, 3), E=2200, F=T)]
save('v23_two_late', inc=Q2)                                        # Q1 and Q2, no dates
save('v23_q2_late', inc=Q2, bas={'B17': LODGED, 'B18': PAID})       # Q1 done, Q2 no dates
ALL4 = [dict(A=D(2026, 8, 3), E=1100, F=T), dict(A=D(2026, 11, 3), E=2200, F=T),
        dict(A=D(2027, 2, 3), E=3300, F=T), dict(A=D(2027, 5, 3), E=4400, F=T)]
save('v23_all4_none', inc=ALL4)                                     # all four owe GST, no dates
print('built', len([f for f in os.listdir(OUT) if f.startswith('v23_')]), 'v23 files')
