# v3.10 from v3.9: D1 (Athena QA v3.9) - an error value in the turnover inputs
# (Settings C4:C7, Settings C46:C57, BAS Summary B26) is counted in Checks, and the
# $75,000 turnover watch shows a retype message instead of #N/A.
# Athena's tested two-cell fix (B29 + D25) plus the A29 label. No other calculation changes.
# Paths are relative to the repo, so this re-runs from a clean checkout:
#   python3 work/gst-v34/scripts/make_v310.py
import copy, os, openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
DIR = os.path.normpath(os.path.join(HERE, '..', '..', 'store-assets', 'for-curtis')) + os.sep
SRC = DIR + 'Sole-Trader GST & BAS Tracker FY2026-27 v3.9.xlsx'
DST = os.environ.get('GST_V310_OUT') or DIR + 'Sole-Trader GST & BAS Tracker FY2026-27 v3.10.xlsx'
wb = openpyxl.load_workbook(SRC)
sb, cv, ss, sr = (wb[n] for n in ('BAS Summary', 'Cover', 'Start Here', 'Rules & Sources'))
def clone_style(dst, src): dst._style = copy.copy(src._style)
def rep(s, old, new, n, ctx):
    assert s.count(old) == n, (ctx, old, s.count(old))
    return s.replace(old, new)

# ---- D1: count error values in the turnover and Settings inputs (Athena's verified fix)
B29_OLD = ('=SUMPRODUCT(--ISERROR(Income!$A$5:$F$504))+SUMPRODUCT(--ISERROR(Income!$K$5:$L$504))'
           '+SUMPRODUCT(--ISERROR(Expenses!$A$5:$I$504))+SUMPRODUCT(--ISERROR(Expenses!$N$5:$O$504))'
           '+SUMPRODUCT(--ISERROR(Expenses!$Q$5:$Q$504))+SUMPRODUCT(--ISERROR(Expenses!$S$5:$S$504))'
           '+SUMPRODUCT(--ISERROR($B$17:$E$18))')
assert sb['B29'].value == B29_OLD, sb['B29'].value
sb['B29'] = (B29_OLD + '+SUMPRODUCT(--ISERROR(Settings!$C$4:$C$7))'
             '+SUMPRODUCT(--ISERROR(Settings!$C$46:$C$57))+ISERROR($B$26)')
d25 = sb['D25'].value
assert d25.startswith('=IF(OR(B25>=GST_THRESHOLD'), d25
sb['D25'] = ('=IFERROR(' + d25[1:] + ',"Retype the sales figures: an error value is in Settings rows 46–57 '
             'or the projected turnover")')
sb['A29'] = rep(sb['A29'].value, 'in Income, Expenses or Lodged on / Paid on: retype them',
                'in Income, Expenses, Lodged on / Paid on or Settings: retype them', 1, 'A29')

# ---- versions
cv['B7'] = rep(cv['B7'].value, 'v3.9', 'v3.10', 1, 'Cover B7')
for c in ('B3', 'B50'):
    ss[c] = rep(ss[c].value, 'Version 3.9', 'Version 3.10', 1, c)
sr['A24'] = rep(sr['A24'].value, 'Version 3.9', 'Version 3.10', 1, 'A24')

# ---- version history (one new row) + test log (one new row), rebuilt from row 29 as in v3.9
old = {rr: (sr[f'A{rr}'].value, sr[f'B{rr}'].value, sr[f'F{rr}'].value) for rr in range(30, sr.max_row + 1)}
hist_old, tests_old, mode = [], [], 'hist'
for rr in range(30, sr.max_row + 1):
    a, b, fd = old[rr]
    if a is None and b is None: mode = 'gap'; continue
    if a == 'Test case': mode = 'tests'; continue
    (hist_old if mode == 'hist' else tests_old).append((a, b, fd))
assert hist_old[0][0] == '3.9' and tests_old[-1][0] == 'Random', (hist_old[0], tests_old[-1])
for rng in list(sr.merged_cells.ranges):
    if rng.min_row >= 29: sr.unmerge_cells(str(rng))
for rr in range(29, sr.max_row + 1):
    for c in 'ABCDEF':
        sr[f'{c}{rr}'].value = None; clone_style(sr[f'{c}{rr}'], sr['A28'])
    sr.row_dimensions[rr].height = None
def header(r, a, b, f):
    for c in 'ABCDEF': clone_style(sr[f'{c}{r}'], sr['A4'])
    sr[f'A{r}'] = a; sr[f'B{r}'] = b; sr[f'F{r}'] = f; sr.merge_cells(f'B{r}:E{r}')
def body(r, a, b, f):
    for c in 'ABCDEF': clone_style(sr[f'{c}{r}'], sr[f'{c}5'])
    sr[f'A{r}'] = a; sr[f'B{r}'] = b; sr[f'F{r}'] = f
    sr.merge_cells(f'B{r}:E{r}'); sr.row_dimensions[r].height = 30 if len(b) < 120 else 40
D4 = '4 December 2026'
hist = [('3.10', 'An error value (#N/A, #VALUE!…) in the Settings inputs, the monthly sales figures or the projected turnover is now counted in Checks, and the $75,000 turnover watch shows a retype message instead of an error.', D4)] + hist_old
tests = tests_old[:-1] + [
    ('D1 1–5', 'Error value in Settings C57, in projected turnover B26 and in Settings C4: each counted once in Checks and the turnover watch shows the retype message; a clean file still reads 0 and "All clear"; every BAS label unchanged.', 'PASS'),
    tests_old[-1],
]
r = 29
header(r, 'Version', 'What changed', 'Date'); r += 1
for v, t, fd in hist: body(r, v, t, fd); r += 1
r += 1
header(r, 'Test case', 'v3.10 test log: hand-worked result (all PASS, recalculated 4 Dec 2026)', 'Result'); r += 1
for c, t, fd in tests: body(r, c, t, fd); r += 1

wb.calculation.fullCalcOnLoad = True
wb.save(DST)
print('saved', DST)
