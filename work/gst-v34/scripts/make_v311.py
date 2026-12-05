# v3.11 from v3.10 (Athena QA v3.10, 5 Dec 2026):
#  R3  Settings C46:C57 (sales before 1 Jul 2026) get decimal validation with a Stop alert, and
#      text in those cells (e.g. a pasted "12,000") is counted in Checks (B29) and named in the
#      turnover watch (D25) instead of being silently ignored by the SUMIFS.
#  N12 B29's Settings term skips C6 (Registered for GST?), which B33 already counts through GST_REG,
#      so one bad C6 cell is one issue, not two.
#  N9  Cover F12's error message now reads "Check Settings and the Lodged on / Paid on dates".
# No BAS label calculation changes. Paths are relative to the repo:
#   python3 work/gst-v34/scripts/make_v311.py
import copy, os, openpyxl
from openpyxl.worksheet.datavalidation import DataValidation

HERE = os.path.dirname(os.path.abspath(__file__))
DIR = os.path.normpath(os.path.join(HERE, '..', '..', 'store-assets', 'for-curtis')) + os.sep
SRC = DIR + 'Sole-Trader GST & BAS Tracker FY2026-27 v3.10.xlsx'
DST = os.environ.get('GST_V311_OUT') or DIR + 'Sole-Trader GST & BAS Tracker FY2026-27 v3.11.xlsx'
wb = openpyxl.load_workbook(SRC)
sb, cv, ss, sr = (wb[n] for n in ('BAS Summary', 'Cover', 'Start Here', 'Rules & Sources'))
def clone_style(dst, src): dst._style = copy.copy(src._style)
def rep(s, old, new, n, ctx):
    assert s.count(old) == n, (ctx, old, s.count(old))
    return s.replace(old, new)

st = wb['Settings']
TXT = 'SUMPRODUCT(--ISTEXT(Settings!$C$46:$C$57))'

# ---- N12 + R3: B29 counts C4, C5, C7 singly (C6 is counted by B33's GST_REG term) and text in C46:C57
B29_OLD = ('=SUMPRODUCT(--ISERROR(Income!$A$5:$F$504))+SUMPRODUCT(--ISERROR(Income!$K$5:$L$504))'
           '+SUMPRODUCT(--ISERROR(Expenses!$A$5:$I$504))+SUMPRODUCT(--ISERROR(Expenses!$N$5:$O$504))'
           '+SUMPRODUCT(--ISERROR(Expenses!$Q$5:$Q$504))+SUMPRODUCT(--ISERROR(Expenses!$S$5:$S$504))'
           '+SUMPRODUCT(--ISERROR($B$17:$E$18))+SUMPRODUCT(--ISERROR(Settings!$C$4:$C$7))'
           '+SUMPRODUCT(--ISERROR(Settings!$C$46:$C$57))+ISERROR($B$26)')
assert sb['B29'].value == B29_OLD, sb['B29'].value
sb['B29'] = rep(B29_OLD, '+SUMPRODUCT(--ISERROR(Settings!$C$4:$C$7))',
                '+ISERROR(Settings!$C$4)+ISERROR(Settings!$C$5)+ISERROR(Settings!$C$7)', 1, 'B29') + '+' + TXT
sb['A29'] = rep(sb['A29'].value, 'in Income, Expenses, Lodged on / Paid on or Settings: retype them',
                'in Income, Expenses, Lodged on / Paid on or Settings, or text instead of a number in Settings rows 46–57: retype them',
                1, 'A29')

# ---- R3: the turnover watch names text in Settings rows 46–57 (the error-value message keeps priority)
D25_ERR = ',"Retype the sales figures: an error value is in Settings rows 46–57 or the projected turnover")'
d25 = sb['D25'].value
assert d25.startswith('=IFERROR(IF(OR(B25>=GST_THRESHOLD') and d25.endswith(D25_ERR), d25
inner = d25[len('=IFERROR('):-len(D25_ERR)]
sb['D25'] = ('=IFERROR(IF(SUMPRODUCT(--ISERROR(Settings!$C$46:$C$57))+ISERROR($B$26)>0,NA(),IF(' + TXT + '>0,'
             '"Retype the sales figures: text, not a number, is in Settings rows 46–57",' + inner + '))' + D25_ERR)

# ---- R3: decimal validation with a Stop alert on Settings C46:C57 (same bounds as Income amounts)
assert not any('C46' in str(dv.sqref) for dv in st.data_validations.dataValidation)
dv = DataValidation(type='decimal', operator='between', formula1='-10000000', formula2='10000000',
                    allow_blank=True, showErrorMessage=True, errorStyle='stop', errorTitle='Number only',
                    error='Enter the month\'s sales as a number in dollars, for example 12000. '
                          'Text (including a pasted "12,000" that stays as text) is not counted and is flagged in the Checks.')
dv.add('C46:C57'); st.add_data_validation(dv)

# ---- N9: Cover F12 error message also points at Settings
OLD_F12 = ',"Check the Lodged on and Paid on dates on BAS Summary")'
f12 = cv['F12'].value
assert f12.endswith(OLD_F12) and f12.count(OLD_F12) == 1, f12[-120:]
cv['F12'] = f12[:-len(OLD_F12)] + ',"Check Settings and the Lodged on / Paid on dates")'

# ---- versions
cv['B7'] = rep(cv['B7'].value, 'v3.10', 'v3.11', 1, 'Cover B7')
for c in ('B3', 'B50'):
    ss[c] = rep(ss[c].value, 'Version 3.10', 'Version 3.11', 1, c)
sr['A24'] = rep(sr['A24'].value, 'Version 3.10', 'Version 3.11', 1, 'A24')

# ---- version history (one new row) + test log (one new row), rebuilt from row 29 as in v3.10
old = {rr: (sr[f'A{rr}'].value, sr[f'B{rr}'].value, sr[f'F{rr}'].value) for rr in range(30, sr.max_row + 1)}
hist_old, tests_old, mode = [], [], 'hist'
for rr in range(30, sr.max_row + 1):
    a, b, fd = old[rr]
    if a is None and b is None: mode = 'gap'; continue
    if a == 'Test case': mode = 'tests'; continue
    (hist_old if mode == 'hist' else tests_old).append((a, b, fd))
assert hist_old[0][0] == '3.10' and tests_old[-1][0] == 'Random', (hist_old[0], tests_old[-1])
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
D5 = '5 December 2026'
hist = [('3.11', 'Sales before 1 Jul 2026 (Settings rows 46–57) now accept numbers only, and text pasted there is counted in Checks and named in the turnover watch instead of being left out quietly. A bad "Registered for GST?" cell counts as one issue, not two. The cover\'s error message now points to Settings as well as the Lodged on / Paid on dates.', D5)] + hist_old
tests = tests_old[:-1] + [
    ('V11 1–11', 'Text "12,000" in Settings C50: 1 issue, not "All clear", turnover watch names the text; S1 plus the same text: every BAS label unchanged, 2 issues; text in C46 and C57: 2; an error plus text: 2, error message first; number 12,000 in C52: 0 issues, turnover 12,000; 61,000: "Over 80%"; error in C5, C6 or C7 alone: 1 issue each; C6 error: cover reads "Check Settings and the Lodged on / Paid on dates"; Stop alert on C46:C57.', 'PASS'),
    tests_old[-1],
]
r = 29
header(r, 'Version', 'What changed', 'Date'); r += 1
for v, t, fd in hist: body(r, v, t, fd); r += 1
r += 1
header(r, 'Test case', 'v3.11 test log: hand-worked result (all PASS, recalculated 5 Dec 2026)', 'Result'); r += 1
for c, t, fd in tests: body(r, c, t, fd); r += 1

wb.calculation.fullCalcOnLoad = True
wb.save(DST)
print('saved', DST)
