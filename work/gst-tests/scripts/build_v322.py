# Builds the v3.22 scenarios (Athena re-QA of v3.21, Fix 97/100, 12 Dec 2026: observation 1, paid but not lodged).
# Inputs only; expected values live in check_v322.py. run_all.sh recalculates every file in v22/in at six fixed
# "today" dates (1, 20, 28 and 29 Oct 2026, 2 Dec 2026, 1 Sep 2027) so each status is seen before, on and after the
# due date. Every value is typed into the shipped cell as it is (openpyxl keeps the cell's dd/mm/yyyy style).
import os, sys, datetime as dt
sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
OUT = os.environ['GST_RUN'] + '/v22/in/'
from build_v310 import load
os.makedirs(OUT, exist_ok=True)
D = dt.datetime
T, GI = 'Taxable (GST)', 'GST included'
SALE = [dict(A=D(2026, 8, 3), E=1100, F=T)]                       # Q1 sale $1,100: G1 1,100, 1A 100, net GST 100
PAID, LODGED = D(2026, 6, 30), D(2026, 10, 1)                       # both real, and on or before every recalc date
def save(name, inc=SALE, bas=None, exp=(), settings=None):
    wb = load(); i, e = wb['Income'], wb['Expenses']
    for k, row in enumerate(inc):
        for c, val in row.items(): i[f'{c}{5 + k}'] = val
    for k, row in enumerate(exp):
        for c, val in row.items(): e[f'{c}{5 + k}'] = val
    for c, val in (bas or {}).items(): wb['BAS Summary'][c] = val
    for c, val in (settings or {}).items(): wb['Settings'][c] = val
    wb.save(OUT + name + '.xlsx')
# The four combined Q1 states
save('v22_pnl', bas={'B18': PAID})                                  # paid, not lodged (Athena BP6)
save('v22_lnp', bas={'B17': LODGED})                                # lodged, not paid (must be unchanged)
save('v22_both', bas={'B17': LODGED, 'B18': PAID})                  # both dates
save('v22_neither')                                                 # neither date
# Edges of the new count
save('v22_pnl_noentries', inc=[], bas={'B18': PAID})                # no entries: status names it, not counted
save('v22_pnl_notreg', bas={'B18': PAID}, settings={'C6': 'No'})    # not registered: no BAS, not counted
save('v22_pnl_textlodged', bas={'B17': 'yesterday', 'B18': PAID})   # bad Lodged on: counted once, not twice
save('v22_pnl_truelodged', bas={'B17': True, 'B18': PAID})
save('v22_pnl_prefy_lodged', bas={'B17': D(2026, 6, 30), 'B18': PAID})   # Athena FY12: both 30 Jun 2026
save('v22_pnl_refund', inc=[], bas={'B18': D(2026, 10, 1)},         # refund quarter (1B only), refund received
     exp=[dict(A=D(2026, 8, 10), D='Materials & stock', E=220, F=GI, I='Yes')])
# Earlier F1 / F2 / F3 cases, re-run on v3.22
save('v22_f1', bas={'B17': 'yesterday'})
save('v22_f2', bas={'B17': D(2026, 10, 20), 'B18': 'not yet'})
save('v22_f3', bas={'B17': D(2026, 10, 20), 'B18': PAID})
# Q2 paid early, before its due date (Q1 lodged and paid)
Q2 = SALE + [dict(A=D(2026, 11, 3), E=2200, F=T)]
save('v22_q2_pnl', inc=Q2, bas={'B17': LODGED, 'B18': PAID, 'C18': D(2026, 11, 25)})
# All four quarters owe GST (100/200/300/400); one quarter at a time paid but not lodged, the rest lodged and paid
ALL4 = [dict(A=D(2026, 8, 3), E=1100, F=T), dict(A=D(2026, 11, 3), E=2200, F=T),
        dict(A=D(2027, 2, 3), E=3300, F=T), dict(A=D(2027, 5, 3), E=4400, F=T)]
LODGE4 = {'B17': D(2026, 10, 20), 'C17': D(2027, 2, 20), 'D17': D(2027, 4, 20), 'E17': D(2027, 7, 20)}
PAY4 = {f'{q}18': D(2026, 6, 25) for q in 'BCDE'}
for q in 'BCDE':
    save(f'v22_all4_pnl_{q}', inc=ALL4, bas={**{k: x for k, x in LODGE4.items() if k != f'{q}17'}, **PAY4})
save('v22_all4_pnl', inc=ALL4, bas=PAY4)                            # all four paid, none lodged
print('built', len([f for f in os.listdir(OUT) if f.startswith('v22_')]), 'v22 files')
