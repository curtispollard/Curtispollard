# Builds the v3.19 scenarios (Athena QA of v3.18, Pass 96, optional polish item 2: a blank file's Cover "Next due").
# Inputs only; expected values live in check_v319.py. Run via work/gst-tests/run_all.sh (recalculated at 2 Dec 2026).
import os, sys, datetime as dt
sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
OUT = os.environ['GST_RUN'] + '/ath/in/'
from build_v310 import load
os.makedirs(OUT, exist_ok=True)
D = dt.datetime
GI, T = 'GST included', 'Taxable (GST)'
def save(name, exp=(), inc=(), settings=None, bas=None):
    wb = load(); e, i = wb['Expenses'], wb['Income']
    for k, row in enumerate(exp):
        for c, val in row.items(): e[f'{c}{5 + k}'] = val
    for k, row in enumerate(inc):
        for c, val in row.items(): i[f'{c}{5 + k}'] = val
    for c, val in (settings or {}).items(): wb['Settings'][c] = val
    for c, val in (bas or {}).items(): wb['BAS Summary'][c] = val
    wb.save(OUT + name + '.xlsx')
save('v19_blank')                                                                    # as a buyer receives it
save('v19_blank_notreg', settings={'C6': 'No'})                                      # not registered comes first
save('v19_one_sale', inc=[dict(A=D(2026, 8, 3), E=1100, F=T)])                      # Q1 sale, Q1 not lodged
save('v19_one_purchase', exp=[dict(A=D(2026, 9, 1), D='Materials & stock', E=220, F=GI, I='Yes')])
save('v19_note_only', inc=[dict(K='started using the tracker')])                     # any input counts as data
save('v19_q1_lodged_only', bas={'B17': D(2026, 10, 20), 'B18': D(2026, 10, 20)})     # no entries, Q1 lodged and paid
save('v19_q1_lodged_unpaid_sale', inc=[dict(A=D(2026, 8, 3), E=1100, F=T)], bas={'B17': D(2026, 10, 20)})
print('built', sorted(f for f in os.listdir(OUT) if f.startswith('v19_')))
