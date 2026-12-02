# v3.8 from v3.7.1 (branding kept): E12 strict lists + formula flags; E13 Cover NEXT DUE uses TODAY().
import openpyxl, copy
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Font

DIR = '/tmp/claude-0/-home-user/c4d0ab43-6fbf-568d-a19e-3d9b1cb766a6/scratchpad/store-assets/for-curtis/'
SRC = DIR + 'Sole-Trader GST & BAS Tracker FY2026-27 v3.7.1.xlsx'
DST = DIR + 'Sole-Trader GST & BAS Tracker FY2026-27 v3.8.xlsx'

wb = openpyxl.load_workbook(SRC)
si, se, ss, sr, sb, cv, st = (wb[n] for n in ('Income', 'Expenses', 'Start Here', 'Rules & Sources', 'BAS Summary', 'Cover', 'Settings'))
def clone_style(dst, src): dst._style = copy.copy(src._style)
def rep(s, old, new, n, ctx):
    assert s.count(old) == n, (ctx, old, s.count(old))
    return s.replace(old, new)

# ---- E12 (1) Income J: unrecognised treatment / L value flagged ("Pick*" is counted by BAS B31)
for r in range(5, 505):
    old = f'IF(F{r}="","Pick GST treatment",'
    new = (old + f'IF(SUMPRODUCT(--(Settings!$G$5:$G$9=F{r}))=0,"Pick GST treatment from the list",'
           f'IF(AND(L{r}<>"",L{r}<>"Yes",L{r}<>"No"),"Pick Yes or No in column L",')
    v = rep(si[f'J{r}'].value, old, new, 1, ('J', r))
    si[f'J{r}'] = v + '))'
# ---- E12 (2) Expenses M: unrecognised status / category / Yes-No values flagged
for r in range(5, 505):
    old = f'IF(F{r}="","Pick GST status",'
    new = (old + f'IF(SUMPRODUCT(--(Settings!$H$5:$H$8=F{r}))=0,"Pick GST status from the list",'
           f'IF(AND(D{r}<>"",SUMPRODUCT(--(Settings!$G$25:$G$43=D{r}))=0),"Pick a category from the list",'
           f'IF(OR(AND(H{r}<>"",H{r}<>"Yes",H{r}<>"No"),AND(I{r}<>"",I{r}<>"Yes",I{r}<>"No"),AND(S{r}<>"",S{r}<>"Yes",S{r}<>"No")),"Pick Yes or No in columns H, I and S",')
    v = rep(se[f'M{r}'].value, old, new, 1, ('M', r))
    se[f'M{r}'] = v + ')))'
# ---- E12 (3) BAS 1A/1B: flagged rows stay out
PICK = ',Expenses!$M$5:$M$504,"<>Pick*"'
for col in 'BCDE':
    f11 = sb[f'{col}11'].value
    sb[f'{col}11'] = rep(f11, ',Expenses!$M$5:$M$504,"<>Earlier-quarter*")', ',Expenses!$M$5:$M$504,"<>Earlier-quarter*"' + PICK + ')', 1, col + '11')
    f12 = sb[f'{col}12'].value
    sb[f'{col}12'] = rep(f12, ',Expenses!$M$5:$M$504,"<>Earlier-quarter*")-', ',Expenses!$M$5:$M$504,"<>Earlier-quarter*"' + PICK + ')-', 1, col + '12')
# ---- E12 (5) Registered for GST? must be Yes or No
sb['B33'] = rep(sb['B33'].value, '=SUM(B30:B32)+B35+B37', '=SUM(B30:B32)+B35+B37+IF(OR(GST_REG="Yes",GST_REG="No"),0,1)', 1, 'B33')
sb['C33'] = ('=IF(B33=0,"All clear",IF(OR(GST_REG="Yes",GST_REG="No"),"Rows need attention: see the tabs",'
             '"Settings: Registered for GST? must be Yes or No"))')
sb['A31'] = 'Rows missing a date, or with a GST treatment, category or Yes/No not from the list'
# ---- E12 (4) strict validation (Stop alert) on every list cell
LIST_CELLS = {('Income', 'F5:F504'), ('Income', 'L5:L504'), ('Expenses', 'D5:D504'), ('Expenses', 'F5:F504'),
              ('Expenses', 'H5:H504'), ('Expenses', 'I5:I504'), ('Expenses', 'S5:S504'), ('Settings', 'C6'), ('Settings', 'C7')}
done = set()
for ws in wb:
    for d in ws.data_validations.dataValidation:
        key = (ws.title, str(d.sqref))
        if key in LIST_CELLS:
            assert d.type == 'list'
            d.showErrorMessage = True; d.errorStyle = 'stop'
            d.errorTitle = 'Pick from the list'
            d.error = 'Choose a value from the dropdown list. Typed or pasted values that are not on the list are flagged in the Checks.'
            done.add(key)
assert done == LIST_CELLS, LIST_CELLS - done
# Start Here B8 copy (Athena's copy note ties to E12)
ss['B8'] = rep(ss['B8'].value, 'a missing GST treatment,', 'a missing or unrecognised GST treatment or category,', 1, 'B8')

# ---- E13 Cover NEXT DUE: Athena's formula; the upcoming branch also skips quarters already lodged
Q = [('Q1', 'B'), ('Q2', 'C'), ('Q3', 'D'), ('Q4', 'E')]
f = '"All FY2026-27 BAS lodged"'
for q, c in reversed(Q):
    f = f"IF(AND('BAS Summary'!{c}17=\"\",TODAY()<='BAS Summary'!{c}7),\"{q} BAS · \"&TEXT('BAS Summary'!{c}7,\"ddd d mmm yyyy\"),{f})"
for q, c in reversed(Q):
    f = f"IF(AND('BAS Summary'!{c}17=\"\",TODAY()>'BAS Summary'!{c}7),\"OVERDUE: {q} BAS · \"&TEXT('BAS Summary'!{c}7,\"ddd d mmm yyyy\"),{f})"
cv['F12'] = f'=IF(GST_REG="No","Not GST-registered",{f})'
cv.conditional_formatting.add('F12:G13', FormulaRule(formula=['LEFT($F$12,7)="OVERDUE"'], font=Font(color='00B3261E', bold=True)))

# ---- versions
cv['B7'] = rep(cv['B7'].value, 'v3.7.1', 'v3.8', 1, 'Cover B7')
for c in ('B3', 'B50'):
    ss[c] = rep(ss[c].value, 'Version 3.7', 'Version 3.8', 1, c)
sr['A24'] = rep(sr['A24'].value, 'Version 3.7', 'Version 3.8', 1, 'A24')

# ---- version history + test log (rebuild from row 29)
old = {rr: (sr[f'A{rr}'].value, sr[f'B{rr}'].value) for rr in range(30, sr.max_row + 1)}
hist_old, tests_old, mode = [], [], 'hist'
for rr in range(30, sr.max_row + 1):
    a, b = old[rr]
    if a is None and b is None: mode = 'gap'; continue
    if a == 'Test case': mode = 'tests'; continue
    (hist_old if mode == 'hist' else tests_old).append((a, b))
assert hist_old[0][0] == '3.7' and tests_old[-1][0] == 'Random'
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
hist = [
    ('3.8', 'GST treatment, category, Yes/No columns and "Registered for GST?" now reject anything not on the list. A typed or pasted value that is not on the list is flagged in Checks, and a flagged purchase is left out of 1A and 1B.'),
    ('3.8', 'Cover "Next due" now uses today\'s date: a past, unlodged quarter shows as OVERDUE; otherwise the next unlodged quarter due on or after today.'),
    ('3.7.1', 'Branding only: Cover tab, logo and brand colours on headings. Formulas identical to 3.7.'),
] + hist_old
tests = tests_old[:-1] + [
    ('E12 1–12', 'Free text and pasted values: "Taxable", "Taxable (GST) " (trailing space), "Tax*", L = "Y", category "Car" on an $85,000 car (flagged, left out of 1B: no $1,374.27 overclaim), "GST incl", invoice "Y", S = "y", "Registered for GST?" = "Y" (flagged in Checks); lowercase list values still accepted; Stop alert on all 9 list ranges.'),
    ('E13 1–8', 'Cover "Next due" at 2 Dec 2026, 1 Mar 2027 and 2 Mar 2027: Q1 overdue; Q2 due Mon 1 Mar 2027 shown on the day; Q2 overdue on 2 Mar; quarters lodged early skipped; not registered; all lodged.'),
    ('QA 1–2', 'Athena independent QA scenarios (cold use Q1/Q2 and the E12 free-text cases): hand-worked figures match.'),
    tests_old[-1],
]
r = 29
header(r, 'Version', 'What changed', 'Date'); r += 1
for v, t in hist: body(r, v, t, '2 December 2026' if v in ('3.8', '3.7.1', '3.7') else '1 December 2026'); r += 1
r += 1
header(r, 'Test case', 'v3.8 test log: hand-worked result (all PASS, recalculated 2 Dec 2026)', 'Result'); r += 1
for c, t in tests: body(r, c, t, 'PASS'); r += 1

wb.calculation.fullCalcOnLoad = True
wb.save(DST)
print('saved', DST)
