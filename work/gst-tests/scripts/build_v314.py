# Builds the v3.14 scenarios (Tax & Compliance independent audit of v3.13, Pass 95/100, 7 Dec 2026: F1 G2/G3
# split, F2 G10/G11 in the claim quarter, F3 the $1,000 tax invoice rule). Inputs only; expected values live in
# check_v314.py. F3 is text on Start Here and Rules & Sources, read from the tracker itself (no scenario).
# No error values are pasted, so the e39 formula-error scan needs no whitelist. Run via work/gst-tests/run_all.sh.
import os, sys, datetime as dt
sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
OUT = os.environ['GST_RUN'] + '/ath/in/'
from build_v310 import load
os.makedirs(OUT, exist_ok=True)
D = dt.datetime
T, GF, EX, NR = 'Taxable (GST)', 'GST-free', 'Export (GST-free)', 'Not reportable'
def save(name, inc=(), exp=()):
    wb = load(); i, e = wb['Income'], wb['Expenses']
    for k, row in enumerate(inc):
        for c, val in row.items(): i[f'{c}{5 + k}'] = val
    for k, row in enumerate(exp):
        for c, val in row.items(): e[f'{c}{5 + k}'] = val
    wb.save(OUT + name + '.xlsx')
# F1: G2 / G3 split
save('v14_g2g3_q1', inc=[dict(A=D(2026, 7, 10), E=1100, F=T), dict(A=D(2026, 8, 15), E=2200, F=EX),
                         dict(A=D(2026, 8, 20), E=550, F=GF)])
save('v14_g2g3_mixed', inc=[dict(A=D(2026, 11, 5), E=3300, F=EX), dict(A=D(2026, 11, 25), E=-330, F=EX),
                            dict(A=D(2026, 11, 10), E=-110, F=EX, L='Yes'), dict(A=D(2027, 2, 10), E=440, F=GF),
                            dict(A=D(2027, 2, 12), E=5000, F=NR), dict(A=D(2027, 5, 1), E=880, F=EX),
                            dict(A=D(2027, 5, 2), E=660, F=GF)])
# F2: G10 / G11 in the claim quarter (column P)
LATE = dict(A=D(2026, 9, 25), D='Materials & stock', E=1100, F='GST included', I='Yes', O=D(2026, 10, 20))
save('v14_late_noncap', exp=[LATE])
save('v14_late_cap', exp=[dict(A=D(2027, 3, 10), D='Tools & equipment', E=5500, F='GST included', H='Yes', I='Yes',
                               O=D(2027, 5, 5)),
                          dict(A=D(2027, 3, 12), D='Materials & stock', E=220, F='GST included', I='Yes')])
save('v14_late_half', exp=[dict(A=D(2026, 9, 28), D='Phone & internet', E=440, F='GST included', G=0.5, I='Yes',
                                O=D(2026, 11, 3))])
save('v14_late_nextfy', exp=[dict(A=D(2027, 6, 20), D='Materials & stock', E=330, F='GST included', I='Yes',
                                  O=D(2027, 7, 15))])
print('built', sorted(f for f in os.listdir(OUT) if f.startswith('v14_')))
