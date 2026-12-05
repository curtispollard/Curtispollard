# v3.12 from v3.11 (Athena QA v3.11, 5 Dec 2026):
#  R3b Projected GST turnover (BAS Summary B26) gets decimal validation with a Stop alert (0 to 10,000,000,
#      blank allowed), and text or TRUE/FALSE in B26 is counted in Checks (B29) and named in the turnover
#      watch (D25), so a pasted "80,000" can no longer read as "Under $75,000" and "All clear".
#  N13 D25 no longer hides the threshold status behind the retype message: when text sits beside figures at or
#      over $75,000 (or over 80%), it shows the status first, then the retype message.
#  N14 A pasted TRUE/FALSE in Settings C46:C57 or B26 is counted as an issue. Counted cell by cell with
#      ISLOGICAL (LibreOffice only sees a logical through the cell format, which an array ISLOGICAL loses).
#  Class sweep (every number-entry input cell): Income E, Expenses E, G and Q already flag text ("Amount is
#      not a number", "Business use must be 0% to 100%", "Invoice GST is not a number"); they now also flag a
#      pasted TRUE/FALSE in every spreadsheet app (LibreOffice treats a logical as the number 1), and the row's
#      GST, ex-GST and G10/G11 figures stay blank. Date, list and free-text input cells were reviewed: no
#      change needed (see the build note).
# No BAS label calculation changes for any number, text or blank input. Paths are relative to the repo:
#   python3 work/gst-v34/scripts/make_v312.py
import copy, os, re, openpyxl
from openpyxl.worksheet.datavalidation import DataValidation

HERE = os.path.dirname(os.path.abspath(__file__))
DIR = os.path.normpath(os.path.join(HERE, '..', '..', 'store-assets', 'for-curtis')) + os.sep
SRC = DIR + 'Sole-Trader GST & BAS Tracker FY2026-27 v3.11.xlsx'
DST = os.environ.get('GST_V312_OUT') or DIR + 'Sole-Trader GST & BAS Tracker FY2026-27 v3.12.xlsx'
wb = openpyxl.load_workbook(SRC)
sb, cv, ss, sr = (wb[n] for n in ('BAS Summary', 'Cover', 'Start Here', 'Rules & Sources'))
inc, exp = wb['Income'], wb['Expenses']
def clone_style(dst, src): dst._style = copy.copy(src._style)
def rep(s, old, new, n, ctx):
    assert s.count(old) == n, (ctx, old, s.count(old))
    return s.replace(old, new)

TXT = 'SUMPRODUCT(--ISTEXT(Settings!$C$46:$C$57))'
LOG = '+'.join(f'ISLOGICAL(Settings!$C${r})' for r in range(46, 58))
BAD_S = f'({TXT}+{LOG})'                      # text or TRUE/FALSE in Settings C46:C57
BAD_B = '(ISTEXT($B$26)+ISLOGICAL($B$26))'     # text or TRUE/FALSE in projected turnover

# ---- R3b + N14: B29 counts text/logicals in B26 and logicals in C46:C57 (text in C46:C57 already counted)
b29 = sb['B29'].value
assert b29.endswith('+ISERROR($B$26)+' + TXT) and 'ISLOGICAL' not in b29, b29[-160:]
sb['B29'] = b29 + '+ISTEXT($B$26)+ISLOGICAL($B$26)+' + LOG
sb['A29'] = rep(sb['A29'].value, 'or text instead of a number in Settings rows 46–57: retype them',
                'or text or TRUE/FALSE instead of a number in Settings rows 46–57 or the projected turnover (B26): retype them',
                1, 'A29')

# ---- R3b + N13 + N14: turnover watch
D25_ERR = ',"Retype the sales figures: an error value is in Settings rows 46–57 or the projected turnover")'
D25_OLD = ('=IFERROR(IF(SUMPRODUCT(--ISERROR(Settings!$C$46:$C$57))+ISERROR($B$26)>0,NA(),IF(' + TXT + '>0,'
           '"Retype the sales figures: text, not a number, is in Settings rows 46–57",')
d25 = sb['D25'].value
assert d25.startswith(D25_OLD) and d25.endswith('))' + D25_ERR), d25
status = d25[len(D25_OLD):-len('))' + D25_ERR)]   # the At or over / Over 80% / Under chain, unchanged
assert status.startswith('IF(OR(B25>=GST_THRESHOLD,N(B26)>=GST_THRESHOLD),"At or over $75,000') and status.count('IF(') == 2, status
AT = '"At or over $75,000: see the registration rule below (GST Act s23-5, s25-1)"'
assert AT in status
# Text present: show the status the numeric figures already reach (at or over, or over 80%), then the retype
# message. With Settings text only, the retype message is word for word the v3.11 one.
RETYPE = ('"Retype the sales figures: text, not a number, is in "&IF(' + BAD_S + '>0,"Settings rows 46–57","")'
          '&IF(AND(' + BAD_S + '>0,' + BAD_B + '>0)," and ","")&IF(' + BAD_B + '>0,"the projected turnover (B26)","")')
WITH_TEXT = ('IF(OR(B25>=GST_THRESHOLD,N(B26)>=GST_THRESHOLD),' + AT + '&". ",'
             'IF(MAX(B25,N(B26))>=0.8*GST_THRESHOLD,"Over 80% of $75,000. ",""))&' + RETYPE)
sb['D25'] = ('=IFERROR(IF(SUMPRODUCT(--ISERROR(Settings!$C$46:$C$57))+ISERROR($B$26)>0,NA(),IF(' + BAD_S + '+' + BAD_B
             + '>0,' + WITH_TEXT + ',' + status + '))' + D25_ERR)

# ---- R3b: decimal validation with a Stop alert on projected turnover B26
assert not any('B26' in str(dv.sqref) for dv in sb.data_validations.dataValidation)
dv = DataValidation(type='decimal', operator='between', formula1='0', formula2='10000000',
                    allow_blank=True, showErrorMessage=True, errorStyle='stop', errorTitle='Number only',
                    error='Enter your projected GST turnover as a number in dollars, for example 80000. '
                          'Text (including a pasted "80,000" that stays as text) is not counted and is flagged in the Checks.')
dv.add('B26'); sb.add_data_validation(dv)

# ---- Class sweep: a pasted TRUE/FALSE in a number-entry row cell is flagged like text in every app
def sweep(ws, cols, ins):
    n = 0
    for r in range(5, 505):
        for c in cols:
            f = ws[f'{c}{r}'].value
            assert isinstance(f, str) and f.startswith('=') and 'ISLOGICAL' not in f, (ws.title, c, r)
            for x in ins:
                old = f'NOT(ISNUMBER({x}{r}))'
                k = f.count(old); n += k
                f = f.replace(old, f'OR(NOT(ISNUMBER({x}{r})),ISLOGICAL({x}{r}))')
            ws[f'{c}{r}'] = f
    return n
# Expected replacements per row, counted from v3.11 row 5 (asserted so a changed formula cannot slip through)
per_row_inc = sum(inc[f'{c}5'].value.count('NOT(ISNUMBER(E5))') for c in 'GHJ')
per_row_exp = sum(exp[f'{c}5'].value.count(f'NOT(ISNUMBER({x}5))') for c in 'JKMR' for x in 'EGQ')
assert per_row_inc == 3 and per_row_exp >= 7, (per_row_inc, per_row_exp)
assert sweep(inc, 'GHJ', 'E') == 500 * per_row_inc
assert sweep(exp, 'JKMR', 'EGQ') == 500 * per_row_exp

# ---- versions
cv['B7'] = rep(cv['B7'].value, 'v3.11', 'v3.12', 1, 'Cover B7')
for c in ('B3', 'B50'):
    ss[c] = rep(ss[c].value, 'Version 3.11', 'Version 3.12', 1, c)
sr['A24'] = rep(sr['A24'].value, 'Version 3.11', 'Version 3.12', 1, 'A24')

# ---- version history (one new row) + test log (one new row), rebuilt from row 29 as in v3.11
old = {rr: (sr[f'A{rr}'].value, sr[f'B{rr}'].value, sr[f'F{rr}'].value) for rr in range(30, sr.max_row + 1)}
hist_old, tests_old, mode = [], [], 'hist'
for rr in range(30, sr.max_row + 1):
    a, b, fd = old[rr]
    if a is None and b is None: mode = 'gap'; continue
    if a == 'Test case': mode = 'tests'; continue
    (hist_old if mode == 'hist' else tests_old).append((a, b, fd))
assert hist_old[0][0] == '3.11' and tests_old[-1][0] == 'Random', (hist_old[0], tests_old[-1])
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
hist = [('3.12', 'Projected GST turnover now accepts numbers only, and text or TRUE/FALSE there (or TRUE/FALSE in Settings rows 46–57) is counted in Checks instead of reading as $0. When text sits beside figures at or over $75,000, the turnover watch shows the registration warning as well as the retype message. A TRUE/FALSE pasted into an amount, business-use % or invoice GST cell is flagged like text.', D5)] + hist_old
tests = tests_old[:-1] + [
    ('V12 1–14', 'Projected turnover typed as text "80,000" or "5,000": 1 issue, not "All clear", retype message names the projected turnover; 80,000 as a number: "At or over $75,000", 0 issues; blank: unchanged; text in Settings C50 with 80,000 in C52: "At or over $75,000" first, then the retype message; 61,000 plus text: "Over 80%" then retype; TRUE in Settings C50, in projected turnover, or in an amount, business-use % or invoice GST cell: flagged; Stop alert on projected turnover.', 'PASS'),
    tests_old[-1],
]
r = 29
header(r, 'Version', 'What changed', 'Date'); r += 1
for v, t, fd in hist: body(r, v, t, fd); r += 1
r += 1
header(r, 'Test case', 'v3.12 test log: hand-worked result (all PASS, recalculated 5 Dec 2026)', 'Result'); r += 1
for c, t, fd in tests: body(r, c, t, fd); r += 1

wb.calculation.fullCalcOnLoad = True
wb.save(DST)
print('saved', DST)
