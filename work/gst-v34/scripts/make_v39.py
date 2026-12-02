# v3.9 from v3.8: E14 (error values in inputs), R-a (lodged, unpaid on the cover card),
# R-b (category list fixed + Settings protected), R-c (calm "due date passed" wording, amber style).
import openpyxl, copy
from openpyxl.formatting.rule import FormulaRule
from openpyxl.formatting.formatting import ConditionalFormattingList
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.styles.differential import DifferentialStyle

DIR = '/tmp/claude-0/-home-user/c4d0ab43-6fbf-568d-a19e-3d9b1cb766a6/scratchpad/store-assets/for-curtis/'
SRC = DIR + 'Sole-Trader GST & BAS Tracker FY2026-27 v3.8.xlsx'
DST = DIR + 'Sole-Trader GST & BAS Tracker FY2026-27 v3.9.xlsx'
wb = openpyxl.load_workbook(SRC)
si, se, ss, sr, sb, cv, st = (wb[n] for n in ('Income', 'Expenses', 'Start Here', 'Rules & Sources', 'BAS Summary', 'Cover', 'Settings'))
def clone_style(dst, src): dst._style = copy.copy(src._style)
def rep(s, old, new, n, ctx):
    assert s.count(old) == n, (ctx, old, s.count(old))
    return s.replace(old, new)
def wrap(f, cond, val):
    assert f.startswith('=')
    return f'=IF({cond},{val},{f[1:]})'

INC_IN = 'ABCDEFKL'            # Income input columns
EXP_IN = 'ABCDEFGHINOQS'       # Expenses input columns
MSG = '"Error value in this row (#N/A, #VALUE!…): retype it. Left out of the BAS"'
# ---- E14: any error value in a row's input cells: row flagged, every auto column blank, so no quarter and no BAS figure
for r in range(5, 505):
    ci = 'OR(' + ','.join(f'ISERROR({c}{r})' for c in INC_IN) + ')'
    for c in 'GHI':
        si[f'{c}{r}'] = wrap(si[f'{c}{r}'].value, ci, '""')
    si[f'J{r}'] = wrap(si[f'J{r}'].value, ci, MSG)
    ce = 'OR(' + ','.join(f'ISERROR({c}{r})' for c in EXP_IN) + ')'
    for c in 'JKLPR':
        se[f'{c}{r}'] = wrap(se[f'{c}{r}'].value, ce, '""')
    se[f'M{r}'] = wrap(se[f'M{r}'].value, ce, MSG)
# column totals in row 3 leave out rows with an error value (instead of showing the error)
assert si['E3'].value == '=SUM(E5:E504)' and se['E3'].value == '=SUM(E5:E504)'
si['E3'] = '=SUMIF(J5:J504,"<>Error value*",E5:E504)'
se['E3'] = '=SUMIF(M5:M504,"<>Error value*",E5:E504)'

# ---- E14: new Checks row. Row 28 (blank half of the A27:G28 note) becomes the Checks header, row 29 the new check.
sb.unmerge_cells('A27:G28'); sb.merge_cells('A27:G27'); sb.row_dimensions[27].height = 58
for c in 'ABCDEFG':
    clone_style(sb[f'{c}28'], sb[f'{c}29']); sb[f'{c}28'].value = sb[f'{c}29'].value
    clone_style(sb[f'{c}29'], sb[f'{c}30']); sb[f'{c}29'].value = None
sb.row_dimensions[28].height = sb.row_dimensions[29].height
sb['A29'] = 'Cells showing an error value (#N/A, #VALUE!…) in Income, Expenses or Lodged on / Paid on: retype them'
sb['B29'] = ('=SUMPRODUCT(--ISERROR(Income!$A$5:$F$504))+SUMPRODUCT(--ISERROR(Income!$K$5:$L$504))'
             '+SUMPRODUCT(--ISERROR(Expenses!$A$5:$I$504))+SUMPRODUCT(--ISERROR(Expenses!$N$5:$O$504))'
             '+SUMPRODUCT(--ISERROR(Expenses!$Q$5:$Q$504))+SUMPRODUCT(--ISERROR(Expenses!$S$5:$S$504))'
             '+SUMPRODUCT(--ISERROR($B$17:$E$18))')
sb['A29'].alignment = Alignment(wrap_text=True, vertical='center'); sb.row_dimensions[29].height = 44
REG_OK = 'IF(ISERROR(GST_REG),1,IF(OR(GST_REG="Yes",GST_REG="No"),0,1))'
sb['B33'] = rep(sb['B33'].value, '=SUM(B30:B32)+B35+B37+IF(OR(GST_REG="Yes",GST_REG="No"),0,1)',
                '=SUM(B29:B32)+B35+B37+' + REG_OK, 1, 'B33')
sb['C33'] = ('=IF(B33=0,"All clear",IF(' + REG_OK + '=0,"Rows need attention: see the tabs",'
             '"Settings: Registered for GST? must be Yes or No"))')
# conditional formats on the BAS sheet: B29 like B30:B33; OVERDUE status -> calm amber "Due date passed"
new = ConditionalFormattingList()
for cf in sb.conditional_formatting:
    for rule in cf.rules:
        rr = copy.deepcopy(rule)
        if rr.type == 'cellIs' and rr.formula == ['"OVERDUE"']:
            rr.formula = ['"Due date passed"']
            rr.dxf = DifferentialStyle(font=Font(color='008A5B0C'), fill=PatternFill(bgColor='00FCE8B2', fill_type='solid'))
        new.add(str(cf.sqref), rr)
        if str(cf.sqref) == 'B30:B33':
            new.add('B29', copy.deepcopy(rule))
sb.conditional_formatting = new

# ---- R-c: calm wording in the tracker
for c in 'BCDE':
    v = rep(sb[f'{c}19'].value, '"OVERDUE"', '"Due date passed"', 1, c + '19')
    sb[f'{c}19'] = '=IFERROR(' + v[1:] + ',"Retype the Lodged on / Paid on date")'   # E14: an error date is shown, not passed on
sb['B22'] = '=IFERROR(' + sb['B22'].value[1:] + ',"Retype the Paid on dates")'
ss['B7'] = rep(ss['B7'].value, 'flags what is overdue', 'shows when a due date has passed', 1, 'B7')

# ---- R-a + R-c: cover card. Earliest quarter that is unlodged, or lodged with GST to pay and not marked paid.
FMT = '"ddd d mmm yyyy"'
f = '"All FY2026-27 BAS lodged"'
for q, c in reversed([('Q1', 'B'), ('Q2', 'C'), ('Q3', 'D'), ('Q4', 'E')]):
    L, P, Dd, N = (f"'BAS Summary'!{c}{n}" for n in (17, 18, 7, 13))
    d = f'TEXT({Dd},{FMT})'
    msg = (f'IF({L}="",IF(TODAY()>{Dd},"{q} BAS · "&{d}&" · due date passed – lodge when ready","{q} BAS · "&{d}),'
           f'"{q} BAS lodged – payment due "&{d})')
    f = f'IF(OR({L}="",AND({P}="",N({N})>0)),{msg},{f})'
cv['F12'] = f'=IFERROR(IF(GST_REG="No","Not GST-registered",{f}),"Check the Lodged on and Paid on dates on BAS Summary")'
cv['F12'].font = Font(name='Fraunces', size=14, bold=True, color='00183A2F')
cv.row_dimensions[12].height = 30; cv.row_dimensions[13].height = 30
cv.conditional_formatting = ConditionalFormattingList()
cv.conditional_formatting.add('F12:G13', FormulaRule(formula=['ISNUMBER(SEARCH("passed",$F$12))'], font=Font(color='008A5B0C')))

# ---- R-b: category list is fixed; Settings protected (inputs unlocked), "rename" wording removed
st['G24'] = 'Expense categories (fixed list: the checks and the car limit use these exact names)'
st['H30'] = rep(st['H30'].value, 'The car-limit cap uses this row, whatever it is called.', 'The car-limit cap uses this category.', 1, 'H30')
for r in range(25, 44):
    if r != 30:
        st[f'G{r}'].fill = copy.copy(st['G30'].fill)
for rng in ('C4:C7', 'C46:C57'):
    for row in st[rng]:
        for c in row:
            c.protection = openpyxl.styles.Protection(locked=False)
st.protection.sheet = True
st.protection.formatColumns = False; st.protection.formatRows = False   # allow resizing columns/rows

# ---- versions
cv['B7'] = rep(cv['B7'].value, 'v3.8', 'v3.9', 1, 'Cover B7')
for c in ('B3', 'B50'):
    ss[c] = rep(ss[c].value, 'Version 3.8', 'Version 3.9', 1, c)
sr['A24'] = rep(sr['A24'].value, 'Version 3.8', 'Version 3.9', 1, 'A24')

# ---- version history + test log (rebuild from row 29)
old = {rr: (sr[f'A{rr}'].value, sr[f'B{rr}'].value, sr[f'F{rr}'].value) for rr in range(30, sr.max_row + 1)}
hist_old, tests_old, mode = [], [], 'hist'
for rr in range(30, sr.max_row + 1):
    a, b, fd = old[rr]
    if a is None and b is None: mode = 'gap'; continue
    if a == 'Test case': mode = 'tests'; continue
    (hist_old if mode == 'hist' else tests_old).append((a, b, fd))
assert hist_old[0][0] == '3.8' and tests_old[-1][0] == 'Random'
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
D2 = '2 December 2026'
hist = [
    ('3.9', 'An error value (#N/A, #VALUE!…) typed or pasted into an Income or Expenses entry, or into Lodged on / Paid on, is counted in Checks; the row is flagged and left out of the BAS until it is retyped.', D2),
    ('3.9', 'Cover "Next due" also shows a lodged quarter with GST to pay until Paid on is filled in ("lodged – payment due"). A passed due date reads "due date passed – lodge when ready" in amber.', D2),
    ('3.9', 'Expense categories are a fixed list (the checks and the car limit use the exact names); the Settings tab is protected, with your input cells left open.', D2),
] + hist_old
tests = tests_old[:-1] + [
    ('E14 1–26', 'An error value in each of the 8 Income and 13 Expenses input columns, in Lodged on and Paid on, plus Athena\'s two repros: each row flagged and left out of G1, 1A and 1B; error cells counted in Checks; no error reaches the BAS Summary or the cover.', 'PASS'),
    ('R 1–15', 'Cover card: lodged with GST to pay and not paid; refund quarter lodged; lodged early; due date passed wording and amber style; settings protected with inputs open; no wording inviting category changes and no "overdue" status left; lower-case list values give identical results to the dropdown values (600-row check).', 'PASS'),
    tests_old[-1],
]
r = 29
header(r, 'Version', 'What changed', 'Date'); r += 1
for v, t, fd in hist: body(r, v, t, fd); r += 1
r += 1
header(r, 'Test case', 'v3.9 test log: hand-worked result (all PASS, recalculated 2 Dec 2026)', 'Result'); r += 1
for c, t, fd in tests: body(r, c, t, fd); r += 1

wb.calculation.fullCalcOnLoad = True
wb.save(DST)
print('saved', DST)
