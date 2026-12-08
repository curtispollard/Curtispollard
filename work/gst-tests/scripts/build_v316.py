# Builds the v3.16 scenarios (Athena QA of v3.15, Fix 92: G10/G11 leave out held-back purchases, as 1B does).
# Inputs only; expected values live in check_v316.py. A held-back purchase is entered twice, as two snapshots of
# the same file: "_lodge" as it stood when that quarter's BAS was lodged (tax invoice not yet held), and "_inv"
# after the invoice arrived (I = Yes, O = date received). Each BAS takes its figures from the snapshot of its own
# lodging, so the purchase is counted twice if it appears in the first snapshot's G10/G11 and again in the second.
# No error values are pasted. Run via work/gst-tests/run_all.sh.
import os, sys, datetime as dt
sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
OUT = os.environ['GST_RUN'] + '/ath/in/'
from build_v310 import load
os.makedirs(OUT, exist_ok=True)
D = dt.datetime
GI = 'GST included'
def save(name, exp):
    wb = load(); e = wb['Expenses']
    for k, row in enumerate(exp):
        for c, val in row.items(): e[f'{c}{5 + k}'] = val
    wb.save(OUT + name + '.xlsx')
# G1: $1,100 materials bought 20 Aug 2026 (Q1), no tax invoice when Q1 is lodged; invoice received 15 Oct 2026 (Q2)
LATE = dict(A=D(2026, 8, 20), D='Materials & stock', E=1100, F=GI)
save('v16_late_lodge', [LATE])
save('v16_late_inv', [dict(LATE, I='Yes', O=D(2026, 10, 15))])
# G2: $550 materials bought 10 Feb 2027 (Q3), no tax invoice all year
save('v16_held_all_year', [dict(A=D(2027, 2, 10), D='Materials & stock', E=550, F=GI, I='No')])
# G3: normal $330 purchase of 5 Sep 2026 (Q1) with its tax invoice; control $66 (under $82.50, no invoice needed)
save('v16_normal', [dict(A=D(2026, 9, 5), D='Materials & stock', E=330, F=GI, I='Yes'),
                    dict(A=D(2026, 9, 6), D='Materials & stock', E=66, F=GI)])
# G4: capital $2,200 tool bought 3 Nov 2026 (Q2), no invoice when Q2 is lodged; invoice received 10 Jan 2027 (Q3)
CAP = dict(A=D(2026, 11, 3), D='Tools & equipment', E=2200, F=GI, H='Yes')
save('v16_cap_lodge', [CAP])
save('v16_cap_inv', [dict(CAP, I='Yes', O=D(2027, 1, 10))])
# G5: all of the above in one file (end of year: G1 and G4 invoices received, G2 still held back)
save('v16_mixed', [dict(LATE, I='Yes', O=D(2026, 10, 15)),
                   dict(A=D(2027, 2, 10), D='Materials & stock', E=550, F=GI, I='No'),
                   dict(A=D(2026, 9, 5), D='Materials & stock', E=330, F=GI, I='Yes'),
                   dict(A=D(2026, 9, 6), D='Materials & stock', E=66, F=GI),
                   dict(CAP, I='Yes', O=D(2027, 1, 10))])
print('built', sorted(f for f in os.listdir(OUT) if f.startswith('v16_')))
