# Builds the v3.18 scenarios (Athena QA of v3.17, Pass 95, polish Q1-Q2). Inputs only; expected values live in
# check_v318.py. The BAS reporting method is Settings C23 (v3.18, default "Simpler BAS"); on an older tracker that cell
# is empty and unused, so writing to it changes nothing there and the v3.18 checks fail as they should.
# Run via work/gst-tests/run_all.sh.
import os, sys, datetime as dt
sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
OUT = os.environ['GST_RUN'] + '/ath/in/'
from build_v310 import load
os.makedirs(OUT, exist_ok=True)
D = dt.datetime
GI, T = 'GST included', 'Taxable (GST)'
METHOD_CELL = 'C23'
def save(name, exp=(), inc=(), method=None, licensed_to=None):
    wb = load(); e, i = wb['Expenses'], wb['Income']
    for k, row in enumerate(exp):
        for c, val in row.items(): e[f'{c}{5 + k}'] = val
    for k, row in enumerate(inc):
        for c, val in row.items(): i[f'{c}{5 + k}'] = val
    if method is not None: wb['Settings'][METHOD_CELL] = method
    if licensed_to is not None: wb['Start Here']['C4'] = licensed_to
    wb.save(OUT + name + '.xlsx')
# C: a clean, valid year for a small landscaper: sales in Q1 and Q2; a $2,200 Q1 purchase with its tax invoice; in Q2 a
#    $110 phone bill and a -$440 supplier credit note for the Q1 purchase (S = Yes), so G11 Q2 = 110 - 440 = -330.
#    Nothing to fix: on Simpler BAS, 0 issues; on full reporting the negative G11 is flagged (1 issue).
CLEAN_INC = [dict(A=D(2026, 7, 20), E=3300, F=T), dict(A=D(2026, 8, 14), E=1650, F=T),
             dict(A=D(2026, 10, 22), E=2750, F=T), dict(A=D(2026, 12, 3), E=1100, F=T)]
CLEAN_EXP = [dict(A=D(2026, 9, 5), D='Materials & stock', E=2200, F=GI, I='Yes'),
             dict(A=D(2026, 11, 2), D='Phone & internet', E=110, F=GI, I='Yes'),
             dict(A=D(2026, 12, 10), D='Materials & stock', E=-440, F=GI, I='Yes', S='Yes')]
save('v18_clean_default', CLEAN_EXP, CLEAN_INC)                       # shipped default (Simpler BAS)
save('v18_clean_simpler', CLEAN_EXP, CLEAN_INC, 'Simpler BAS')
save('v18_clean_full', CLEAN_EXP, CLEAN_INC, 'Full reporting')
save('v18_clean_blank', CLEAN_EXP, CLEAN_INC, '')                     # cleared: treated as full reporting, to be safe
# N: check_v317 N2 (capital credit note -$1,100 alone in Q3, G10 Q3 negative) on each method
N2 = [dict(A=D(2026, 11, 5), D='Tools & equipment', E=3300, F=GI, H='Yes', I='Yes'),
      dict(A=D(2027, 1, 20), D='Tools & equipment', E=-1100, F=GI, H='Yes', I='Yes', S='Yes')]
save('v18_neg_g10_simpler', N2, method='Simpler BAS')
save('v18_neg_g10_full', N2, method='Full reporting')
# B: same-quarter supplier credit note alone in Q2 (S = No): 1B Q2 negative, still counted on Simpler BAS
save('v18_neg_1b_simpler', [dict(A=D(2026, 11, 10), D='Materials & stock', E=-440, F=GI, I='Yes', S='No')],
     method='Simpler BAS')
# W: "Licensed to" holding only whitespace other than spaces, and a name padded with it
save('v18_lic_tab', licensed_to='\t')
save('v18_lic_nbsp', licensed_to=' ')
save('v18_lic_mixed', licensed_to='  \t  ')
save('v18_lic_named_ws', licensed_to=' \tJo Brown Plumbing  ')
print('built', sorted(f for f in os.listdir(OUT) if f.startswith('v18_')))
