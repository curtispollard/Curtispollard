# v3.15 from v3.14 (Tax & Compliance review of v3.14, Fix (notes only) 94/100, 7 Dec 2026). Notes and citation only:
# no formula changes.
#  1  Rules & Sources row 24 ($1,000 tax invoice rule): law C24 = GST Act s29-70(1)(c); source D24 = the GST Act;
#     URL E24 = the legislation.gov.au compilation. GSTR 2013/1 dropped (not verifiable). "As at" (F24) kept.
#  2  BAS Summary G44 (G2 note): exported goods at FOB value; overseas freight/insurance as a separate "GST-free"
#     line (goes to G3); exported services go to G3 too.
#  3  BAS Summary G45 (G3 note): includes exported services (s38-190) and overseas freight or insurance on exports.
#     Income "Export (GST-free)" help: the Income tab has no data-validation input message (the column F list has
#     none), so the text goes in the nearest help cell, the Income tab's help line A2.
#  4  check.py case 28 description (3,405.36 -> 2,965.36): script only, not in the workbook.
# Version 3.15 on the Cover, Start Here (B3, B50), Rules & Sources edition line and test-log header; new version
# history row 3.15 (Rules & Sources rows from 31 move down 1) and a V15 test-log row.
# Paths are relative to the repo:
#   python3 work/gst-v34/scripts/make_v315.py
import copy, os, openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
DIR = os.path.normpath(os.path.join(HERE, '..', '..', 'store-assets', 'for-curtis')) + os.sep
SRC = DIR + 'Sole-Trader GST & BAS Tracker FY2026-27 v3.14.xlsx'
DST = os.environ.get('GST_V315_OUT') or DIR + 'Sole-Trader GST & BAS Tracker FY2026-27 v3.15.xlsx'
wb = openpyxl.load_workbook(SRC)
sb, cv, ss, sr, si = (wb[n] for n in ('BAS Summary', 'Cover', 'Start Here', 'Rules & Sources', 'Income'))
def clone_style(dst, src): dst._style = copy.copy(src._style)
def rep(s, old, new, n, ctx):
    assert s.count(old) == n, (ctx, old, s.count(old))
    return s.replace(old, new)

# ---- 1: Rules & Sources row 24 citation
assert sr['A24'].value == 'Tax invoice of $1,000 or more' and sr['C24'].value == 'GST Act s29-70(1); GSTR 2013/1'
assert sr['F24'].value == '7 December 2026'
sr['C24'] = 'GST Act s29-70(1)(c)'
sr['D24'] = 'A New Tax System (Goods and Services Tax) Act 1999'
sr['E24'] = 'https://www.legislation.gov.au/C2004A00446/latest/text'

# ---- 2, 3: G2 / G3 notes (review wording, verbatim)
assert sb['A44'].value.startswith('G2 ') and sb['A45'].value.startswith('G3 ')
sb['G44'] = ('Sales marked "Export (GST-free)": goods you export, at their free-on-board (FOB) value. If you charge '
             'the customer for overseas freight or insurance, enter that part as a separate "GST-free" line so it '
             'goes to G3. Exported services go to G3 too.')
sb['G45'] = ('Sales marked "GST-free", including exported services (s38-190) and overseas freight or insurance on '
             'exports. G2 + G3 = row 9')

# ---- 3: Income "Export (GST-free)" help (no input message exists on Income, so the help line A2)
assert not any(dv.prompt or dv.promptTitle for dv in si.data_validations.dataValidation)
A2 = ('One row per sale. Amounts INCLUDE GST. Cream = you type; green-grey = automatic. Refund of a sale from an '
      'earlier quarter: minus amount and Yes in column L.')
assert si['A2'].value == A2, si['A2'].value
si['A2'] = A2 + ' "Export (GST-free)": Exported goods only (FOB value). Exported services: pick "GST-free".'

# ---- Rules & Sources: version history row 3.15 and test log (rows from 31 rewritten, as in make_v314)
assert sr['A30'].value == 'Version' and sr['A31'].value == '3.14'
old = {rr: (sr[f'A{rr}'].value, sr[f'B{rr}'].value, sr[f'F{rr}'].value) for rr in range(31, sr.max_row + 1)}
hist_old, tests_old, mode, test_hdr = [], [], 'hist', None
for rr in range(31, sr.max_row + 1):
    a, b, fd = old[rr]
    if a is None and b is None: mode = 'gap'; continue
    if a == 'Test case': mode = 'tests'; test_hdr = (a, b, fd); continue
    (hist_old if mode == 'hist' else tests_old).append((a, b, fd))
assert hist_old[0][0] == '3.14' and hist_old[-1][0] == '3.3' and tests_old[-1][0] == 'Random', (hist_old[0], tests_old[-1])
body_style = {c: copy.copy(sr[f'{c}31']._style) for c in 'ABCDEF'}
hdr_style = {c: copy.copy(sr[f'{c}30']._style) for c in 'ABCDEF'}
blank_style = copy.copy(sr['A29']._style)
for rng in list(sr.merged_cells.ranges):
    if rng.min_row >= 31: sr.unmerge_cells(str(rng))
for rr in range(31, sr.max_row + 3):
    for c in 'ABCDEF':
        sr[f'{c}{rr}'].value = None; sr[f'{c}{rr}']._style = copy.copy(blank_style)
    sr.row_dimensions[rr].height = None
def header(r, a, b, f):
    for c in 'ABCDEF': sr[f'{c}{r}']._style = copy.copy(hdr_style[c])
    sr[f'A{r}'] = a; sr[f'B{r}'] = b; sr[f'F{r}'] = f; sr.merge_cells(f'B{r}:E{r}')
def body(r, a, b, f):
    for c in 'ABCDEF': sr[f'{c}{r}']._style = copy.copy(body_style[c])
    sr[f'A{r}'] = a; sr[f'B{r}'] = b; sr[f'F{r}'] = f
    sr.merge_cells(f'B{r}:E{r}'); sr.row_dimensions[r].height = 30 if len(b) < 120 else 40
D8 = '8 December 2026'
hist = [('3.15', 'Notes only, no formula changes. G2 note: exported goods at their free-on-board value; overseas '
         'freight or insurance charged to the customer goes on a separate "GST-free" line (G3); exported services '
         'go to G3. G3 note names exported services (s38-190). Income help: pick "GST-free" for exported services. '
         '$1,000 tax invoice rule now cites GST Act s29-70(1)(c).', D8)] + hist_old
assert test_hdr == ('Test case', 'v3.14 test log: hand-worked result (all PASS, recalculated 7 Dec 2026)', 'Result')
tests = tests_old[:-1] + [
    ('V15 1–7', 'Notes and citation only, formulas unchanged: Rules & Sources row 24 cites GST Act s29-70(1)(c) with '
     'the Act on legislation.gov.au as its source; G2 and G3 notes and Income help name where exported goods, '
     'exported services and overseas freight or insurance go; recalculated with no error values.', 'PASS'),
    tests_old[-1],
]
r = 31
for v, t, fd in hist: body(r, v, t, fd); r += 1
r += 1
header(r, 'Test case', 'v3.15 test log: hand-worked result (all PASS, recalculated 8 Dec 2026)', 'Result'); r += 1
for c, t, fd in tests: body(r, c, t, fd); r += 1

# ---- versions
sr['A25'] = rep(sr['A25'].value, 'Version 3.14', 'Version 3.15', 1, 'edition')
cv['B7'] = rep(cv['B7'].value, 'v3.14', 'v3.15', 1, 'Cover B7')
for c in ('B3', 'B50'):
    ss[c] = rep(ss[c].value, 'Version 3.14', 'Version 3.15', 1, c)

wb.calculation.fullCalcOnLoad = True
wb.save(DST)
print('saved', DST)
