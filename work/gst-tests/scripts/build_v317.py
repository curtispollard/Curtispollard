# Builds the v3.17 scenarios (single-user licence and "Licensed to" field, Curtis approved 9 Dec 2026; v3.16 sign-off
# polish P2: negative G10/G11 flagged in Checks). Inputs only; expected values live in check_v317.py.
# The "Licensed to" cell is Start Here C4 (v3.17). On an older tracker that cell is an empty, unused cell, so writing to
# it changes nothing there and the v3.17 checks fail as they should. No error values are pasted.
# Run via work/gst-tests/run_all.sh.
import os, sys, datetime as dt
sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
OUT = os.environ['GST_RUN'] + '/ath/in/'
from build_v310 import load
os.makedirs(OUT, exist_ok=True)
D = dt.datetime
GI = 'GST included'
NAME_CELL = 'C4'
def save(name, exp, licensed_to=None, method=None):
    wb = load(); e = wb['Expenses']
    if method is not None: wb['Settings']['C23'] = method   # v3.18 BAS reporting method (empty, unused cell before)
    for k, row in enumerate(exp):
        for c, val in row.items(): e[f'{c}{5 + k}'] = val
    if licensed_to is not None: wb['Start Here'][NAME_CELL] = licensed_to
    wb.save(OUT + name + '.xlsx')
# L: the v3.16 year-end mix (check_v316 G5) with the "Licensed to" field blank, filled, padded and spaces only
MIX = [dict(A=D(2026, 8, 20), D='Materials & stock', E=1100, F=GI, I='Yes', O=D(2026, 10, 15)),
       dict(A=D(2027, 2, 10), D='Materials & stock', E=550, F=GI, I='No'),
       dict(A=D(2026, 9, 5), D='Materials & stock', E=330, F=GI, I='Yes'),
       dict(A=D(2026, 9, 6), D='Materials & stock', E=66, F=GI),
       dict(A=D(2026, 11, 3), D='Tools & equipment', E=2200, F=GI, H='Yes', I='Yes', O=D(2027, 1, 10))]
save('v17_lic_blank', MIX)
save('v17_lic_named', MIX, 'Sam Lee Landscaping')
save('v17_lic_padded', MIX, '   Saltbush Garden Care  ')
save('v17_lic_spaces', MIX, '    ')
# N1: earlier-quarter supplier credit note alone in Q2 (Athena break test B8 / Tax & Compliance HW3 without the $550):
#     $2,200 bought 5 Sep 2026 (Q1) with its tax invoice; credit note -$440 on 10 Dec 2026, S = Yes
# v3.18: a negative G10/G11 is counted only on full reporting, so N1 and N2 pick it (Simpler BAS cases: build_v318.py)
save('v17_neg_g11', [dict(A=D(2026, 9, 5), D='Materials & stock', E=2200, F=GI, I='Yes'),
                     dict(A=D(2026, 12, 10), D='Materials & stock', E=-440, F=GI, I='Yes', S='Yes')], method='Full reporting')
# N2: capital: $3,300 tool bought 5 Nov 2026 (Q2) with its invoice; credit note -$1,100 on 20 Jan 2027 (Q3), S = Yes
save('v17_neg_g10', [dict(A=D(2026, 11, 5), D='Tools & equipment', E=3300, F=GI, H='Yes', I='Yes'),
                     dict(A=D(2027, 1, 20), D='Tools & equipment', E=-1100, F=GI, H='Yes', I='Yes', S='Yes')], method='Full reporting')
print('built', sorted(f for f in os.listdir(OUT) if f.startswith('v17_')))
