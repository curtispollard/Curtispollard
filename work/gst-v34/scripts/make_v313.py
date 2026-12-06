# v3.13 from v3.12 (Athena QA v3.12, 6 Dec 2026):
#  Apps  Start Here (new bullet, row 9) and the Cover note say the tracker is made for Microsoft Excel and Google
#        Sheets, and that LibreOffice and Apple Numbers are not supported (Athena section 5 ruling).
#  N15   A negative number in projected GST turnover (BAS Summary B26), e.g. a pasted -80,000 that the Stop alert
#        never sees, is counted in Checks (B29) and named in the turnover watch (D25). Projected turnover cannot
#        be below zero. Sign sweep of every other amount input: Income E (refunds), Expenses E (supplier credit
#        notes) and Expenses Q (minus sign optional) are valid as negatives; Expenses G already flags < 0%;
#        Settings C46:C57 keeps negatives (a month's net sales after refunds, the same netting Income H gives
#        B25). No other change needed (see the build note).
#  N16   Settings C7 (Accounting basis) other than Cash or Accrual (text, blank or TRUE/FALSE) is counted in Total
#        issues (B33) as one issue and named in C33, like C6. An error value in C7 stays counted once, in B29.
#  N17   D25 says "text or TRUE/FALSE, not a number" (it said "text" for a pasted TRUE/FALSE too).
# No BAS label calculation changes. Paths are relative to the repo:
#   python3 work/gst-v34/scripts/make_v313.py
import copy, os, openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
DIR = os.path.normpath(os.path.join(HERE, '..', '..', 'store-assets', 'for-curtis')) + os.sep
SRC = DIR + 'Sole-Trader GST & BAS Tracker FY2026-27 v3.12.xlsx'
DST = os.environ.get('GST_V313_OUT') or DIR + 'Sole-Trader GST & BAS Tracker FY2026-27 v3.13.xlsx'
wb = openpyxl.load_workbook(SRC)
sb, cv, ss, sr = (wb[n] for n in ('BAS Summary', 'Cover', 'Start Here', 'Rules & Sources'))
def clone_style(dst, src): dst._style = copy.copy(src._style)
def rep(s, old, new, n, ctx):
    assert s.count(old) == n, (ctx, old, s.count(old))
    return s.replace(old, new)

TXT = 'SUMPRODUCT(--ISTEXT(Settings!$C$46:$C$57))'
LOG = '+'.join(f'ISLOGICAL(Settings!$C${r})' for r in range(46, 58))
BAD_S = f'({TXT}+{LOG})'                      # text or TRUE/FALSE in Settings C46:C57
BAD_B = '(ISTEXT($B$26)+ISLOGICAL($B$26))'     # text or TRUE/FALSE in projected turnover
NEG_B = 'IF(ISNUMBER($B$26),--($B$26<0),0)'    # N15: negative number in projected turnover (0 for text/error)
ERRS = 'SUMPRODUCT(--ISERROR(Settings!$C$46:$C$57))+ISERROR($B$26)'
AT = '"At or over $75,000: see the registration rule below (GST Act s23-5, s25-1)"'
STATUS = ('IF(OR(B25>=GST_THRESHOLD,N(B26)>=GST_THRESHOLD),' + AT + ',IF(MAX(B25,N(B26))>=0.8*GST_THRESHOLD,'
          '"Over 80% of $75,000","Under $75,000 on the figures entered"))')
PREFIX = ('IF(OR(B25>=GST_THRESHOLD,N(B26)>=GST_THRESHOLD),' + AT + '&". ",'
          'IF(MAX(B25,N(B26))>=0.8*GST_THRESHOLD,"Over 80% of $75,000. ",""))')
D25_ERR = ',"Retype the sales figures: an error value is in Settings rows 46–57 or the projected turnover")'

# ---- prove the v3.12 D25 is exactly the formula we rebuild (so only the intended parts change)
RETYPE_312 = ('"Retype the sales figures: text, not a number, is in "&IF(' + BAD_S + '>0,"Settings rows 46–57","")'
              '&IF(AND(' + BAD_S + '>0,' + BAD_B + '>0)," and ","")&IF(' + BAD_B + '>0,"the projected turnover (B26)","")')
D25_312 = ('=IFERROR(IF(' + ERRS + '>0,NA(),IF(' + BAD_S + '+' + BAD_B + '>0,' + PREFIX + '&' + RETYPE_312 + ','
           + STATUS + '))' + D25_ERR)
assert sb['D25'].value == D25_312, 'v3.12 D25 differs from the rebuilt formula'

# ---- N15 + N17: turnover watch
RETYPE = ('"Retype the sales figures: "&IF(' + BAD_S + '+' + BAD_B + '>0,"text or TRUE/FALSE, not a number, is in "'
          '&IF(' + BAD_S + '>0,"Settings rows 46–57","")&IF(AND(' + BAD_S + '>0,' + BAD_B + '>0)," and ","")'
          '&IF(' + BAD_B + '>0,"the projected turnover (B26)",""),"")'
          '&IF(AND(' + BAD_S + '>0,' + NEG_B + '>0),", and ","")'
          '&IF(' + NEG_B + '>0,"the projected turnover (B26) is negative; enter 0 or more","")')
sb['D25'] = ('=IFERROR(IF(' + ERRS + '>0,NA(),IF(' + BAD_S + '+' + BAD_B + '+' + NEG_B + '>0,' + PREFIX + '&' + RETYPE
             + ',' + STATUS + '))' + D25_ERR)
assert len(sb['D25'].value) < 8000, len(sb['D25'].value)

# ---- N15: Checks B29 counts a negative projected turnover
b29 = sb['B29'].value
assert b29.endswith('+ISLOGICAL(Settings!$C$57)') and '$B$26<0' not in b29, b29[-80:]
sb['B29'] = b29 + '+' + NEG_B
sb['A29'] = rep(sb['A29'].value, 'or the projected turnover (B26): retype them',
                'or the projected turnover (B26), or a projected turnover below zero: retype them', 1, 'A29')

# ---- N16: Settings C7 off the list (an error value is already counted in B29, so it counts 0 here)
GSTBAD = 'IF(ISERROR(GST_REG),1,IF(OR(GST_REG="Yes",GST_REG="No"),0,1))'
C7BAD = 'IF(ISERROR(Settings!$C$7),0,IF(OR(Settings!$C$7="Cash",Settings!$C$7="Accrual"),0,1))'
assert sb['B33'].value == '=SUM(B29:B32)+B35+B37+' + GSTBAD, sb['B33'].value
sb['B33'] = '=SUM(B29:B32)+B35+B37+' + GSTBAD + '+' + C7BAD
assert sb['C33'].value == ('=IF(B33=0,"All clear",IF(' + GSTBAD + '=0,"Rows need attention: see the tabs",'
                           '"Settings: Registered for GST? must be Yes or No"))'), sb['C33'].value
sb['C33'] = ('=IF(B33=0,"All clear",IF(' + GSTBAD + '=0,IF(' + C7BAD + '=0,"Rows need attention: see the tabs",'
             '"Settings: Accounting basis must be Cash or Accrual"),"Settings: Registered for GST? must be Yes or No"))')

# ---- N15: Stop alert message on B26 names the sign rule as well as the type
dvs = [d for d in sb.data_validations.dataValidation if str(d.sqref) == 'B26']
assert len(dvs) == 1 and dvs[0].formula1 == '0' and dvs[0].formula2 == '10000000'
dvs[0].error = ('Enter your projected GST turnover as a number of $0 or more, for example 80000. Text (including a '
                'pasted "80,000" that stays as text), TRUE/FALSE or a pasted minus figure is flagged in the Checks.')

# ---- Supported apps (required before listing)
APPS = 'Made for Microsoft Excel and Google Sheets. LibreOffice and Apple Numbers are not supported.'
assert ss['B9'].value is None and ss['B8'].value.startswith('•  Flags common entry mistakes')
clone_style(ss['B9'], ss['B8']); ss['B9'] = '•  ' + APPS
ss['B8'] = rep(ss['B8'].value, "amounts that aren't numbers,", "amounts that aren't numbers, a projected turnover below zero,", 1, 'Start Here B8')
assert cv['B17'].value == 'A record-keeping and calculation tool for your own use. We are not a registered tax or BAS agent.'
cv['B17'] = cv['B17'].value + ' ' + APPS

# ---- versions
cv['B7'] = rep(cv['B7'].value, 'v3.12', 'v3.13', 1, 'Cover B7')
for c in ('B3', 'B50'):
    ss[c] = rep(ss[c].value, 'Version 3.12', 'Version 3.13', 1, c)
sr['A24'] = rep(sr['A24'].value, 'Version 3.12', 'Version 3.13', 1, 'A24')

# ---- version history (one new row) + test log (one new row), rebuilt from row 29 as in v3.12
old = {rr: (sr[f'A{rr}'].value, sr[f'B{rr}'].value, sr[f'F{rr}'].value) for rr in range(30, sr.max_row + 1)}
hist_old, tests_old, mode = [], [], 'hist'
for rr in range(30, sr.max_row + 1):
    a, b, fd = old[rr]
    if a is None and b is None: mode = 'gap'; continue
    if a == 'Test case': mode = 'tests'; continue
    (hist_old if mode == 'hist' else tests_old).append((a, b, fd))
assert hist_old[0][0] == '3.12' and tests_old[-1][0] == 'Random', (hist_old[0], tests_old[-1])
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
D6 = '6 December 2026'
hist = [('3.13', 'States the supported apps (Microsoft Excel and Google Sheets). A negative projected GST turnover is counted in Checks and named in the turnover watch. An accounting basis other than Cash or Accrual is counted in Checks. The retype message says "text or TRUE/FALSE".', D6)] + hist_old
tests = tests_old[:-1] + [
    ('V13 1–17', 'Projected turnover -80,000 or -0.01 (pasted number): 1 issue, named in the turnover watch; 0: All clear; -80,000 beside 80,000 of sales: "At or over $75,000" then the retype message; accounting basis "Maybe", blank or TRUE: 1 issue, "Accounting basis must be Cash or Accrual"; Accrual: All clear; TRUE in projected turnover or Settings rows 46–57: message says "text or TRUE/FALSE"; refunds, supplier credit notes and a minus invoice GST stay valid.', 'PASS'),
    tests_old[-1],
]
r = 29
header(r, 'Version', 'What changed', 'Date'); r += 1
for v, t, fd in hist: body(r, v, t, fd); r += 1
r += 1
header(r, 'Test case', 'v3.13 test log: hand-worked result (all PASS, recalculated 6 Dec 2026)', 'Result'); r += 1
for c, t, fd in tests: body(r, c, t, fd); r += 1

wb.calculation.fullCalcOnLoad = True
wb.save(DST)
print('saved', DST)
