# v3.16 from v3.15 (Athena QA of v3.15, Fix 92, 8 Dec 2026):
#  1  Print footer. The footer on the 7 printable tabs (all but the Cover) still said "Version 3.3" (stale since
#     v3.4). It is now written from the VERSION constant below, as are every other shown version string (Cover B7,
#     Start Here B3 and B50, Rules & Sources edition line), so one edit to VERSION bumps them all together.
#  2  G10/G11 (BAS Summary B15:E16) leave out purchases whose GST credit is held back, exactly as 1B does: the
#     same claim-quarter column (Expenses P) and the same Expenses column M "credit claimable" conditions, taken
#     from the 1B formula itself, so a held-back purchase is counted once, in the quarter its credit is claimed,
#     not also in the quarter it was bought. 1B's S <> "Yes" condition is not copied: it only routes earlier-
#     quarter credit notes to 1A instead of 1B (1A uses the same M conditions with S = "Yes"); such a credit note
#     still reduces G10/G11 (v3.6). One-line note added to G15 and G16. 1A and 1B are not changed.
# Version history row 3.16 (Rules & Sources rows from 31 move down 1) and a V16 test-log row.
# Paths are relative to the repo:
#   python3 work/gst-v34/scripts/make_v316.py
import copy, os, re, openpyxl

VERSION, PREV = '3.16', '3.15'
DATE = '8 December 2026'
FOOTER = (f'Version {VERSION} · Rules current to 1 Dec 2026 · Self-use tool, general information only · '
          'Not a registered tax or BAS agent')

HERE = os.path.dirname(os.path.abspath(__file__))
DIR = os.path.normpath(os.path.join(HERE, '..', '..', 'store-assets', 'for-curtis')) + os.sep
SRC = DIR + f'Sole-Trader GST & BAS Tracker FY2026-27 v{PREV}.xlsx'
DST = os.environ.get('GST_V316_OUT') or DIR + f'Sole-Trader GST & BAS Tracker FY2026-27 v{VERSION}.xlsx'
wb = openpyxl.load_workbook(SRC)
sb, cv, ss, sr = (wb[n] for n in ('BAS Summary', 'Cover', 'Start Here', 'Rules & Sources'))
def rep(s, old, new, n, ctx):
    assert s.count(old) == n, (ctx, old, s.count(old))
    return s.replace(old, new)
Q = 'BCDE'

# ---- 1: print footer on every tab that has one (7 tabs; the Cover has none), from VERSION
footed = []
for ws in wb:
    t = ws.oddFooter.center.text
    if t is None: continue
    assert re.fullmatch(r'Version 3\.\d+(\.\d+)? · Rules current to 1 Dec 2026 · Self-use tool, general information '
                        r'only · Not a registered tax or BAS agent', t), (ws.title, t)
    assert not ws.evenFooter.center.text and not ws.firstFooter.center.text, ws.title
    ws.oddFooter.center.text = FOOTER
    footed.append(ws.title)
assert footed == ['Start Here', 'Settings', 'Income', 'Expenses', 'BAS Summary', 'Example', 'Rules & Sources'], footed

# ---- 2: G10/G11 with 1B's claimable conditions
for c in Q:
    f1b = sb[f'{c}12'].value
    m = re.fullmatch(r'=SUMIFS\(Expenses!\$J\$5:\$J\$504,Expenses!\$P\$5:\$P\$504,' + c + r'\$5,'
                     r'Expenses!\$S\$5:\$S\$504,"<>Yes",(?P<cond>(?:Expenses!\$M\$5:\$M\$504,"<>[^"]+",?)+)\)'
                     r'-SUMIFS\(Income!.*', f1b)
    assert m, (c, f1b)
    cond = m.group('cond').rstrip(',')
    assert cond.count('Expenses!$M$5:$M$504') == 5 and '"<>Need tax invoice (over $82.50)"' in cond, cond
    for r, h in ((15, '"Yes"'), (16, '"<>Yes"')):
        old = f'=SUMIFS(Expenses!$R$5:$R$504,Expenses!$P$5:$P$504,{c}$5,Expenses!$H$5:$H$504,{h})'
        assert sb[f'{c}{r}'].value == old, (c, r, sb[f'{c}{r}'].value)
        sb[f'{c}{r}'] = old[:-1] + ',' + cond + ')'
NOTE = (' Held-back purchases (no tax invoice, or a row flagged in Checks) are left out until the credit can be '
        'claimed, as in 1B, so they are counted once.')
for r in (15, 16):
    assert sb[f'G{r}'].value.endswith('so a purchase with a late tax invoice sits with its credit.'), r
    sb[f'G{r}'] = sb[f'G{r}'].value + NOTE

# ---- Rules & Sources: version history row 3.16 and test log (rows from 31 rewritten, as in make_v315)
assert sr['A30'].value == 'Version' and sr['A31'].value == PREV
old = {rr: (sr[f'A{rr}'].value, sr[f'B{rr}'].value, sr[f'F{rr}'].value) for rr in range(31, sr.max_row + 1)}
hist_old, tests_old, mode, test_hdr = [], [], 'hist', None
for rr in range(31, sr.max_row + 1):
    a, b, fd = old[rr]
    if a is None and b is None: mode = 'gap'; continue
    if a == 'Test case': mode = 'tests'; test_hdr = (a, b, fd); continue
    (hist_old if mode == 'hist' else tests_old).append((a, b, fd))
assert hist_old[0][0] == PREV and hist_old[-1][0] == '3.3' and tests_old[-1][0] == 'Random', (hist_old[0], tests_old[-1])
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
hist = [(VERSION, 'G10 and G11 now leave out a purchase whose GST credit is held back (no tax invoice, or a row '
         'flagged in Checks), as 1B does, so a purchase whose tax invoice arrives after its quarter was lodged is '
         'counted once, in the quarter its credit is claimed. 1A and 1B are unchanged. The print footer on every tab '
         f'shows the current version ({VERSION}).', DATE)] + hist_old
# Test-log row 1–47: case 28 changes with fix 2 (the $110 fuel row at 80% with no tax invoice leaves Q1 G11)
assert tests_old[0][0] == '1–47'
tests_old[0] = (tests_old[0][0], rep(tests_old[0][1], 'Case 28 Q1 G11 = 2,965.36 (business share; since v3.14 the '
                'late-invoice purchase sits in Q2 with its credit).', 'Case 28 Q1 G11 = 2,877.36 (business share; since '
                'v3.14 the late-invoice purchase sits in Q2 with its credit; since v3.16 the $110 fuel with no tax '
                'invoice is left out, as in 1B).', 1, 'log 28'), tests_old[0][2])
assert test_hdr == ('Test case', f'v{PREV} test log: hand-worked result (all PASS, recalculated 8 Dec 2026)', 'Result')
tests = tests_old[:-1] + [
    ('V16 1–8', 'A $1,100 purchase of 20 Aug 2026 held back (no tax invoice) while Q1 is lodged, invoice received '
     '15 Oct 2026: G11 0 in Q1 and 1,100 in Q2 with its credit of 100 (counted once, not twice); a $550 purchase held '
     'back all year: in no quarter\'s G10, G11 or 1B; normal $330 (invoice held) and $66 purchases in Q1: G11 396, '
     '1B 36; a $2,200 capital tool of 3 Nov 2026 held back, invoice received 10 Jan 2027: G10 2,200 in Q3 only; 1A '
     f'and 1B unchanged on every earlier case; print footer "Version {VERSION}" on all 7 tabs; no error values.',
     'PASS'),
    tests_old[-1],
]
r = 31
for v, t, fd in hist: body(r, v, t, fd); r += 1
r += 1
header(r, 'Test case', f'v{VERSION} test log: hand-worked result (all PASS, recalculated 8 Dec 2026)', 'Result'); r += 1
for c, t, fd in tests: body(r, c, t, fd); r += 1

# ---- versions (all from VERSION / PREV)
sr['A25'] = rep(sr['A25'].value, f'Version {PREV}', f'Version {VERSION}', 1, 'edition')
cv['B7'] = rep(cv['B7'].value, f'v{PREV}', f'v{VERSION}', 1, 'Cover B7')
for c in ('B3', 'B50'):
    ss[c] = rep(ss[c].value, f'Version {PREV}', f'Version {VERSION}', 1, c)

wb.calculation.fullCalcOnLoad = True
wb.save(DST)
print('saved', DST)
