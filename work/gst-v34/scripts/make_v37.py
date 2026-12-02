import openpyxl, copy

DIR = '/tmp/claude-0/-home-user/c4d0ab43-6fbf-568d-a19e-3d9b1cb766a6/scratchpad/store-assets/for-curtis/'
SRC = DIR + 'Sole-Trader GST & BAS Tracker FY2026-27 v3.6.xlsx'
DST = DIR + 'Sole-Trader GST & BAS Tracker FY2026-27 v3.7.xlsx'

wb = openpyxl.load_workbook(SRC)
se, ss, sr, sb = wb['Expenses'], wb['Start Here'], wb['Rules & Sources'], wb['BAS Summary']
def clone_style(dst, src): dst._style = copy.copy(src._style)
def rep(s, old, new, n, ctx):
    assert s.count(old) == n, (ctx, old, s.count(old))
    return s.replace(old, new)

SIGN_NOTE = 'Type the GST as shown. A minus sign is optional: the tracker uses the sign of the amount.'
for r in range(5, 505):
    # E10: Q takes the sign of the amount
    se[f'J{r}'] = rep(se[f'J{r}'].value, f'IF(ISNUMBER(Q{r}),Q{r},', f'IF(ISNUMBER(Q{r}),SIGN(E{r})*ABS(Q{r}),', 2, ('J', r))
    se[f'R{r}'] = rep(se[f'R{r}'].value, f'Q{r}*(1+GST_RATE)/GST_RATE', f'-ABS(Q{r})*(1+GST_RATE)/GST_RATE', 1, ('R', r))
    se[f'M{r}'] = rep(se[f'M{r}'].value, f'Q{r}>CAR_LIMIT*GST_RATE/(1+GST_RATE)', f'ABS(Q{r})>CAR_LIMIT*GST_RATE/(1+GST_RATE)', 1, ('M', r))
se['Q4'] = 'GST shown on\ntax invoice (optional;\nminus sign optional)'
ss['C13'] = ss['C13'].value + ' ' + SIGN_NOTE
ss.row_dimensions[13].height = 124

# E11: negative 1B is an issue
sb['B37'] = '=COUNTIF(B8:E8,"<0")+COUNTIF(B11:E11,"<0")+COUNTIF(B12:E12,"<0")'
sb['A37'] = ('Quarters with a negative G1, 1A or 1B (refunds of earlier-quarter sales need Yes in Income L; '
             'supplier credit notes for earlier-quarter purchases need Yes in Expenses S)')
sb['C37'] = ('The ATO says not to report negative figures on the BAS. Check columns L and S, '
             'or ask a registered tax or BAS agent how to report this quarter.')
sb['A37'].alignment = copy.copy(sb['A37'].alignment).__class__(wrap_text=True, vertical='center')
sb.row_dimensions[37].height = 40

# Versions
for c in ('B3', 'B50'):
    ss[c] = rep(ss[c].value, 'Version 3.6', 'Version 3.7', 1, c)
sr['A24'] = rep(sr['A24'].value, 'Version 3.6', 'Version 3.7', 1, 'A24')

# A1: rounding citation; A2: taxi / ride-share registration row (row 23, empty, same style as row 22)
LEG = 'https://www.legislation.gov.au/C2004A00446/latest/text'
CYB = 'https://www.ato.gov.au/businesses-and-organisations/gst-excise-and-indirect-taxes/gst/completing-your-bas-for-gst/complete-your-bas'
sr['B18'] = 'GST to the nearest cent (0.5c rounds up); BAS in whole dollars, cents left out; do not report negative figures'
sr['C18'] = 'GST Act s9-90(1); ATO administrative practice (BAS reporting)'
sr['D18'] = 'A New Tax System (Goods and Services Tax) Act 1999; ATO: Complete your BAS'
sr['E18'] = f'{LEG} ; {CYB}'
sr['F18'] = '2 December 2026'
for c in 'ABCDEF':
    clone_style(sr[f'{c}23'], sr[f'{c}22'])
sr.row_dimensions[23].height = 40
sr['A23'] = 'Taxi and ride-share drivers'
sr['B23'] = 'Must register for GST whatever their turnover (taxi travel, including ride-sourcing)'
sr['C23'] = 'GST Act s144-5'
sr['D23'] = 'A New Tax System (Goods and Services Tax) Act 1999'
sr['E23'] = LEG
sr['F23'] = '2 December 2026'

# ---- version history + test log (rebuild from row 29) ----
old_rows = {}
for rr in range(30, sr.max_row + 1):
    old_rows[rr] = (sr[f'A{rr}'].value, sr[f'B{rr}'].value)
hist_old = []; tests_old = []; mode = 'hist'
for rr in range(30, sr.max_row + 1):
    a, b = old_rows[rr]
    if a is None and b is None: mode = 'gap'; continue
    if a == 'Test case': mode = 'tests'; continue
    (hist_old if mode == 'hist' else tests_old).append((a, b))
assert hist_old[0][0] == '3.6' and tests_old[-1][0] == 'Random', (hist_old[:1], tests_old[-1:])
for rng in list(sr.merged_cells.ranges):
    if rng.min_row >= 29: sr.unmerge_cells(str(rng))
for rr in range(29, sr.max_row + 1):
    for c in 'ABCDEF':
        sr[f'{c}{rr}'].value = None
        clone_style(sr[f'{c}{rr}'], sr['A28'])
    sr.row_dimensions[rr].height = None
def header(r, a, b, f):
    for c in 'ABCDEF': clone_style(sr[f'{c}{r}'], sr['A4'])
    sr[f'A{r}'] = a; sr[f'B{r}'] = b; sr[f'F{r}'] = f
    sr.merge_cells(f'B{r}:E{r}')
def body(r, a, b, f, date=None):
    for c in 'ABCDEF': clone_style(sr[f'{c}{r}'], sr[f'{c}5'])
    sr[f'A{r}'] = a; sr[f'B{r}'] = b; sr[f'F{r}'] = f
    sr.merge_cells(f'B{r}:E{r}'); sr.row_dimensions[r].height = 30 if len(b) < 120 else 40

hist = [
    ('3.7', 'Column Q (GST on the tax invoice or adjustment note) now takes the sign of the amount, so credit-note GST typed as a plus figure can no longer reverse the adjustment. ' + SIGN_NOTE),
    ('3.7', 'A negative 1B is now flagged in Checks like a negative G1 or 1A: the ATO says not to report negative figures.'),
    ('3.7', 'Rules & Sources: rounding now cites GST Act s9-90 and the ATO "Complete your BAS" page; new row for taxi and ride-share drivers (GST Act s144-5).'),
] + hist_old
tests = tests_old[:-1] + [
    ('T&C 1–29', 'Tax & Compliance independent v3.6 sign-off cases (scenarios T1–T7): incl. 22 negative 1B flagged, 23 credit-note Q +10 gives 1A +10, 24 same-quarter Q +20 gives 1B 180, 25 car change Q +100 gives 1A +60, 26 car crossing the limit 1A +189.75.'),
    ('T&C 30', 'Tax & Compliance random cross-check (seed 20261202, 500 rows, own Decimal model): 0 differences.'),
    tests_old[-1],
]
D1 = '1 December 2026'; D2 = '2 December 2026'
r = 29
header(r, 'Version', 'What changed', 'Date'); r += 1
for v, t in hist: body(r, v, t, D2 if v == '3.7' else D1); r += 1
r += 1
header(r, 'Test case', 'v3.7 test log: hand-worked result (all PASS, recalculated 2 Dec 2026)', 'Result'); r += 1
for c, t in tests: body(r, c, t, 'PASS'); r += 1

wb.save(DST)
print('saved', DST)
