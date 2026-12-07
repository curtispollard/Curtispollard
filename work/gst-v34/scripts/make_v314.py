# v3.14 from v3.13 (Tax & Compliance independent audit of v3.13, Pass 95/100, 7 Dec 2026):
#  F1  G2/G3 split. BAS Summary row 9 (B9:E9) still totals GST-free sales and exports inside G1 for checking
#      (the simpler-BAS view G1, 1A, 1B is unchanged). Full reporters now also see G2 (Income F = "Export
#      (GST-free)") and G3 (Income F = "GST-free") separately, in a new "Full reporting only" block at rows
#      43-45, with a note that G2 is the free-on-board (FOB) value of exports. The block is added below the
#      BAS-entry rows, and the "About this workbook" text moves from A43:G45 to A47:G49, so no existing cell
#      moves: inserting rows inside the main table would shift every BAS Summary reference from row 10 down.
#  F2  G10/G11 (B15:E16) pick the quarter from Expenses column P (the quarter the GST credit is claimed, which
#      moves later when a tax invoice arrives after the quarter was lodged), as 1B does, instead of column L
#      (purchase date), so a purchase and its credit sit in the same quarter. One-line note in G15 and G16.
#  F3  The $1,000 tax invoice rule: Start Here B24 and a new Rules & Sources row 24 (a tax invoice with a total
#      of $1,000 or more must also show the buyer's identity or ABN). Rules & Sources rows from 24 move down 1.
# Paths are relative to the repo:
#   python3 work/gst-v34/scripts/make_v314.py
import copy, os, openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
DIR = os.path.normpath(os.path.join(HERE, '..', '..', 'store-assets', 'for-curtis')) + os.sep
SRC = DIR + 'Sole-Trader GST & BAS Tracker FY2026-27 v3.13.xlsx'
DST = os.environ.get('GST_V314_OUT') or DIR + 'Sole-Trader GST & BAS Tracker FY2026-27 v3.14.xlsx'
wb = openpyxl.load_workbook(SRC)
sb, cv, ss, sr = (wb[n] for n in ('BAS Summary', 'Cover', 'Start Here', 'Rules & Sources'))
def clone_style(dst, src): dst._style = copy.copy(src._style)
def rep(s, old, new, n, ctx):
    assert s.count(old) == n, (ctx, old, s.count(old))
    return s.replace(old, new)
Q = 'BCDE'

# ---- F1: G2 / G3 block (rows 43-45); disclaimer moves A43:G45 -> A47:G49
def inc(col, treat):
    return (f'=SUMIFS(Income!$E$5:$E$504,Income!$I$5:$I$504,{col}$5,Income!$F$5:$F$504,"{treat}",'
            f'Income!$L$5:$L$504,"<>Yes")')
for c in Q:   # prove row 9 is exactly G2 + G3 (so the split adds up to the checking line, which stays)
    assert sb[f'{c}9'].value == inc(c, 'GST-free') + '+' + inc(c, 'Export (GST-free)')[1:], c
DISC = sb['A43'].value
assert DISC.startswith('About this workbook.') and 'A43:G45' in {str(r) for r in sb.merged_cells.ranges}
for r in range(44, 50):
    assert all(sb[f'{c}{r}'].value is None for c in 'ABCDEFG'), r
sb.unmerge_cells('A43:G45')
disc_style = copy.copy(sb['A43']._style)
for r in (43, 44, 45):
    for c in 'ABCDEFG': sb[f'{c}{r}'].value = None
for c in 'ABCDEFG':
    clone_style(sb[f'{c}47'], sb[f'{c}43'] if c != 'A' else sb['A43'])
sb['A47'] = rep(DISC, '(with G10 and G11 for reference)', '(with G2, G3, G10 and G11 for reference)', 1, 'disclaimer')
sb['A47']._style = disc_style
sb.merge_cells('A47:G49')
for c in 'ABCDEFG':   # rows 43-45 take the table styles (header like A38, figures like rows 15-16)
    clone_style(sb[f'{c}43'], sb[f'{c}38'])
    clone_style(sb[f'{c}44'], sb[f'{c}15']); clone_style(sb[f'{c}45'], sb[f'{c}16'])
sb['A43'] = 'Full reporting only: GST-free sales split for G2 and G3 (both already inside G1 and in row 9)'
sb['A44'] = 'G2  Export sales (full reporting only)'
sb['A45'] = 'G3  Other GST-free sales (full reporting only)'
for c in Q:
    sb[f'{c}44'] = inc(c, 'Export (GST-free)')
    sb[f'{c}45'] = inc(c, 'GST-free')
sb['F44'] = '=SUM(B44:E44)'; sb['F45'] = '=SUM(B45:E45)'
sb['G44'] = ('Sales marked "Export (GST-free)". G2 is the free-on-board (FOB) value of exports: if an export '
             'amount includes overseas freight or insurance, check the FOB value with the ATO or your BAS agent')
sb['G45'] = 'Sales marked "GST-free" (not exports). G2 + G3 = row 9'
sb['A9'] = rep(sb['A9'].value, 'of which GST-free and exports', 'of which GST-free and exports (G2 + G3)', 1, 'A9')
assert sb['G9'].value == 'Already inside G1. Shown for checking'
sb['G9'] = 'Already inside G1. Shown for checking. Full reporting: split into G2 and G3 in rows 44–45'

# ---- F2: G10/G11 quarter = claim quarter (Expenses P), as 1B
for c in Q:
    for r, h in ((15, '"Yes"'), (16, '"<>Yes"')):
        old = f'=SUMIFS(Expenses!$R$5:$R$504,Expenses!$L$5:$L$504,{c}$5,Expenses!$H$5:$H$504,{h})'
        assert sb[f'{c}{r}'].value == old, (c, r, sb[f'{c}{r}'].value)
        sb[f'{c}{r}'] = old.replace('Expenses!$L$5:$L$504', 'Expenses!$P$5:$P$504')
NOTE = ' Quarter: the one the GST credit is claimed in (Expenses column P), so a purchase with a late tax invoice sits with its credit.'
sb['G15'] = sb['G15'].value + '.' + NOTE
sb['G16'] = sb['G16'].value + '.' + NOTE

# ---- F3: $1,000 tax invoice rule
B24 = '☐  Tax invoices kept for every purchase over $82.50 (incl. GST) you claim GST on.'
assert ss['B24'].value == B24, ss['B24'].value
ss['B24'] = B24 + " A tax invoice of $1,000 or more (incl. GST) must also show the buyer's identity or ABN."
al = copy.copy(ss['B24'].alignment); al.wrap_text = True; al.vertical = 'top'
ss['B24'].alignment = al; ss.merge_cells('B24:H24'); ss.row_dimensions[24].height = 30
INV = ('Tax invoice of $1,000 or more',
       "A tax invoice with a total price of $1,000 or more (incl. GST) must also show the buyer's identity or ABN",
       'GST Act s29-70(1); GSTR 2013/1', 'ATO: Tax invoices',
       'https://www.ato.gov.au/businesses-and-organisations/gst-excise-and-indirect-taxes/gst/tax-invoices',
       '7 December 2026')

# Rules & Sources: read the edition line, disclaimer, history and test log, then rewrite from row 24 down
assert sr['A23'].value == 'Taxi and ride-share drivers' and sr['A24'].value.startswith('Edition: Version 3.13')
EDITION, DISC_R = sr['A24'].value, sr['A25'].value
st_ed, st_disc = copy.copy(sr['A24']._style), copy.copy(sr['A25']._style)
old = {rr: (sr[f'A{rr}'].value, sr[f'B{rr}'].value, sr[f'F{rr}'].value) for rr in range(30, sr.max_row + 1)}
hist_old, tests_old, mode = [], [], 'hist'
for rr in range(30, sr.max_row + 1):
    a, b, fd = old[rr]
    if a is None and b is None: mode = 'gap'; continue
    if a == 'Test case': mode = 'tests'; continue
    (hist_old if mode == 'hist' else tests_old).append((a, b, fd))
assert hist_old[0][0] == '3.13' and tests_old[-1][0] == 'Random', (hist_old[0], tests_old[-1])
for rng in list(sr.merged_cells.ranges):
    if rng.min_row >= 24: sr.unmerge_cells(str(rng))
for rr in range(24, sr.max_row + 2):
    for c in 'ABCDEF':
        sr[f'{c}{rr}'].value = None; clone_style(sr[f'{c}{rr}'], sr['A28'])
    sr.row_dimensions[rr].height = None
for c, val in zip('ABCDEF', INV):     # new rule row, same format as the rows above
    clone_style(sr[f'{c}24'], sr[f'{c}23']); sr[f'{c}24'] = val
sr.row_dimensions[24].height = sr.row_dimensions[23].height
sr['A25'] = rep(EDITION, 'Version 3.13', 'Version 3.14', 1, 'edition'); sr['A25']._style = st_ed
sr['A26'] = rep(DISC_R, '(with G10 and G11 for reference)', '(with G2, G3, G10 and G11 for reference)', 1, 'R disc')
sr['A26']._style = st_disc; sr.merge_cells('A26:F28')
def header(r, a, b, f):
    for c in 'ABCDEF': clone_style(sr[f'{c}{r}'], sr['A4'])
    sr[f'A{r}'] = a; sr[f'B{r}'] = b; sr[f'F{r}'] = f; sr.merge_cells(f'B{r}:E{r}')
def body(r, a, b, f):
    for c in 'ABCDEF': clone_style(sr[f'{c}{r}'], sr[f'{c}5'])
    sr[f'A{r}'] = a; sr[f'B{r}'] = b; sr[f'F{r}'] = f
    sr.merge_cells(f'B{r}:E{r}'); sr.row_dimensions[r].height = 30 if len(b) < 120 else 40
D7 = '7 December 2026'
hist = [('3.14', 'Full reporters see G2 (exports; G2 is the free-on-board value) and G3 (other GST-free sales) separately. G10 and G11 use the quarter the GST credit is claimed in, so a purchase with a late tax invoice sits with its credit. New rule: a tax invoice of $1,000 or more must also show the buyer\'s identity or ABN.', D7)] + hist_old
assert tests_old[0][0] == '1–47'
tests_old[0] = (tests_old[0][0], rep(tests_old[0][1], 'Case 28 Q1 G11 = 3,405.36 (business share).',
                'Case 28 Q1 G11 = 2,965.36 (business share; since v3.14 the late-invoice purchase sits in Q2 with its credit).', 1, 'log 28'),
                tests_old[0][2])
tests = tests_old[:-1] + [
    ('V14 1–8', 'Export 2,200 + GST-free 550 + taxable 1,100 in Q1: G2 2,200, G3 550, row 9 2,750, G1 3,850; exports and GST-free in different quarters with a same-quarter refund and an earlier-quarter refund (L = Yes); a $1,100 purchase of 25 Sep with its tax invoice received 20 Oct: G11 and 1B both in Q2; capital and 50% business-use late-invoice cases; invoice received after 30 Jun 2027: out of this year\'s G11 and 1B; $1,000 tax invoice rule on Start Here and Rules & Sources.', 'PASS'),
    tests_old[-1],
]
r = 30
header(r, 'Version', 'What changed', 'Date'); r += 1
for v, t, fd in hist: body(r, v, t, fd); r += 1
r += 1
header(r, 'Test case', 'v3.14 test log: hand-worked result (all PASS, recalculated 7 Dec 2026)', 'Result'); r += 1
for c, t, fd in tests: body(r, c, t, fd); r += 1

# ---- disclaimer on Start Here, "good to know" line, versions
ss['B47'] = rep(ss['B47'].value, '(with G10 and G11 for reference)', '(with G2, G3, G10 and G11 for reference)', 1, 'SH disc')
ss['B39'] = rep(ss['B39'].value, 'G10 and G11 are shown', 'G2, G3, G10 and G11 are shown', 1, 'B39')
cv['B7'] = rep(cv['B7'].value, 'v3.13', 'v3.14', 1, 'Cover B7')
for c in ('B3', 'B50'):
    ss[c] = rep(ss[c].value, 'Version 3.13', 'Version 3.14', 1, c)

wb.calculation.fullCalcOnLoad = True
wb.save(DST)
print('saved', DST)
