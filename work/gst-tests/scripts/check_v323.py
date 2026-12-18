# Checks v3.23 (Athena final QA of v3.22, Fix 97/100, 13 Dec 2026: observations 1 and 2) on the files built by
# build_v323.py, each recalculated at three fixed "today" dates. Every expected value is hand-worked, not read back
# from the sheet. Q1 sale $1,100 Taxable on 3 Aug 2026 (G1 1,100, 1A 100, net GST 100), Q1 due Wed 28 Oct 2026,
# Q2 Mon 1 Mar 2027 (v3.24: Tue 2 Mar 2027; no v23 case reaches Q2's date), Q3 Wed 28 Apr 2027, Q4 Wed 28 Jul 2027.
#   Decision (obs 1): one rule for paid and unpaid. A registered quarter with entries (G1 or 1B not 0), no Lodged on
#       date and a Paid on cell that is blank or a real date counts 1 issue once TODAY() is after its due date. On the
#       due date itself (28 Oct 2026) it is not counted; on 29 Oct it is, paid or not. A bad Paid on or Lodged on cell
#       is counted once by the bad-date terms and not again (one bad cell = one issue).
#   S   The four Q1 states on 28 Oct, 29 Oct 2026 and 1 Sep 2027. Neither = paid-not-lodged at every date (0, 1, 1);
#       lodged-not-paid and both = 0. A worse state never scores lower than a milder one.
#   E   Edges: no entries (0), not registered (0), GST-free only (G1 550, 1A 0: 1), refund quarter (1B 20 only: 1),
#       bad Paid on text / 31 Dec 2019 (1, not 2), TRUE in Lodged on with a real Paid on (1, not 2).
#   W   Obs 2, C33 wording: only past-due quarters -> "BAS past due, not lodged: Q1 (see row 19)" ("Q1, Q2" and
#       "Q1, Q2, Q3, Q4" for several); with a row issue too -> "Rows need attention: see the tabs. Also BAS past due,
#       not lodged: Q1"; a bad date cell alone -> "Rows need attention: see the tabs" (unchanged); bad Settings keeps
#       its own message.
#   D   Formulas: only BAS Summary B29 and C33 differ from v3.22, each by exactly the intended change; C33 wraps, row 33
#       28 pt.
#   R/V Version 3.23 on every printed tab and edition line; history row; V23 row; A29 and G19 wording.
#   K/C Every formula cached; no error values in the tracker or in any v23 file at any date.
import openpyxl, os, re, zipfile
import xml.etree.ElementTree as ET
RUN = os.environ['GST_RUN'] + '/v23/'
TRK = os.environ['GST_TRACKER']
HERE = os.path.dirname(os.path.abspath(__file__))
PREV_FILE = os.path.normpath(os.path.join(HERE, '..', '..', 'store-assets', 'for-curtis',
                                          'Sole-Trader GST & BAS Tracker FY2026-27 v3.22.xlsx'))
DATES = ('2026-10-28', '2026-10-29', '2027-09-01')
D0, D1, D2 = DATES
C = {}
def v(d, f, s, c):
    p = f'{RUN}calc_{d}/{f}.xlsx'
    if (d, f) not in C: C[(d, f)] = openpyxl.load_workbook(p, data_only=True) if os.path.exists(p) else None
    return C[(d, f)][s][c].value if C[(d, f)] is not None else '<no file>'
res = []
def case(tag, desc, d, checks):
    bad = []
    for f, s, c, exp in checks:
        got = v(d, f, s, c)
        if isinstance(exp, (int, float)) and not isinstance(exp, bool):
            ok = isinstance(got, (int, float)) and not isinstance(got, bool) and abs(got - exp) < 0.005
        else:
            ok = got == exp
        if not ok: bad.append(f'{d} {f}!{s}!{c} got {got!r} exp {exp!r}')
    res.append((tag, not bad)); print('PASS' if not bad else 'FAIL', tag, desc, bad)
def flag(tag, desc, ok, got=''):
    res.append((tag, bool(ok))); print('PASS' if ok else 'FAIL', tag, desc, '' if ok else got)
B, CV = 'BAS Summary', 'Cover'
CLEAR, ATTN = 'All clear', 'Rows need attention: see the tabs'
REG = 'Settings: Registered for GST? must be Yes or No'
def late(qs): return f'BAS past due, not lodged: {qs} (see row 19)'
def also(qs): return f'{ATTN}. Also BAS past due, not lodged: {qs}'
PASSED, SOON = 'Due date passed', 'Due soon'
PNL_P, PNL_S = 'Paid, not lodged: due date passed', 'Paid, not lodged: due soon'
NOENT = 'No entries: add rows or lodge nil'
def chk(f, status, keep, n, c33):
    return [(f, B, 'B19', status), (f, B, 'B22', keep), (f, B, 'B33', n), (f, B, 'C33', c33)]

# ---- S: the four Q1 states (hand-worked: Q1 G1 1,100, 1A 100, net 100)
#        file          28 Oct 2026 (due day)                 29 Oct 2026                          1 Sep 2027
PLAN = {
    'v23_neither': ((SOON, 100, 0, CLEAR),               (PASSED, 100, 1, late('Q1')),   (PASSED, 100, 1, late('Q1'))),
    'v23_pnl':     ((PNL_S, 0, 0, CLEAR),                (PNL_P, 0, 1, late('Q1')),      (PNL_P, 0, 1, late('Q1'))),
    'v23_lnp':     (('Lodged, not paid', 100, 0, CLEAR), ('Lodged, not paid', 100, 0, CLEAR), ('Lodged, not paid', 100, 0, CLEAR)),
    'v23_both':    (('Paid', 0, 0, CLEAR),               ('Paid', 0, 0, CLEAR),          ('Paid', 0, 0, CLEAR)),
}
for f, rows in PLAN.items():
    for d, (st, keep, n, c33) in zip(DATES, rows):
        case(f'S-{f[4:]}-{d}', f'{f}: today {d}: B19 "{st}", keep aside {keep}, {n} issue(s), C33 "{c33}"', d,
             chk(f, st, keep, n, c33) + [(f, B, 'B8', 1100), (f, B, 'B11', 100), (f, B, 'B13', 100), (f, B, 'B29', n)])
for d in DATES:
    n_ = {f: v(d, f, B, 'B33') for f in PLAN}
    flag(f'S-rank-{d}', f'{d}: neither lodged nor paid scores the same as paid-not-lodged and never lower; lodged-not-paid '
         'and both score 0', n_['v23_neither'] == n_['v23_pnl'] and n_['v23_neither'] >= n_['v23_pnl']
         and n_['v23_lnp'] == n_['v23_both'] == 0, n_)
case('S-cover', 'Neither at 29 Oct 2026: Cover "Q1 BAS · Wed 28 Oct 2026 · due date passed – lodge when ready" (unchanged)',
     D1, [('v23_neither', CV, 'F12', 'Q1 BAS · Wed 28 Oct 2026 · due date passed – lodge when ready')])
case('S-other', 'Neither at 1 Sep 2027: Q2-Q4 have no entries, "No entries: add rows or lodge nil", not counted', D2,
     [('v23_neither', B, f'{q}19', NOENT) for q in 'CDE'])

# ---- E: edges
for d, st in ((D0, SOON), (D1, NOENT), (D2, NOENT)):
    case(f'E-noentries-{d}', f'Empty file at {d}: B19 "{st}", 0 issues, All clear', d, chk('v23_noentries', st, 0, 0, CLEAR))
case('E-notreg', 'Not registered, Q1 sale, no dates, 29 Oct 2026: "Not GST-registered", 0 issues', D1,
     chk('v23_notreg', 'Not GST-registered: no GST to report', 0, 0, CLEAR))
case('E-gstfree-due', 'GST-free sale $550 only, 28 Oct 2026: G1 550, 1A 0, "Due soon", 0 issues', D0,
     chk('v23_gstfree', SOON, 0, 0, CLEAR) + [('v23_gstfree', B, 'B8', 550), ('v23_gstfree', B, 'B11', 0)])
case('E-gstfree', 'GST-free sale $550 only, 29 Oct 2026: a BAS is still due (G1 not 0): 1 issue, keep aside 0', D1,
     chk('v23_gstfree', PASSED, 0, 1, late('Q1')))
case('E-refund', 'Purchase $220 GST incl. only (1B 20, net -20, refund), 29 Oct 2026: 1 issue, keep aside 0', D1,
     chk('v23_refund', PASSED, 0, 1, late('Q1')) + [('v23_refund', B, 'B12', 20), ('v23_refund', B, 'B13', -20),
                                                    ('v23_refund', B, 'B14', 'Refund due')])
for f, what in (('v23_badpaid_text', 'text "not yet"'), ('v23_badpaid_2019', '31 Dec 2019')):
    case(f'E-{f[4:]}-due', f'Paid on {what}, Lodged on blank, 28 Oct 2026: the bad cell only, 1 issue', D0,
         chk(f, SOON, 100, 1, ATTN))
    for d in (D1, D2):
        case(f'E-{f[4:]}-{d}', f'Paid on {what}, Lodged on blank, {d}: 1 issue (the bad cell), not 2; keep aside 100', d,
             chk(f, PASSED, 100, 1, ATTN) + [(f, B, 'B29', 1)])
case('E-badlodged-due', 'Lodged on TRUE, paid 30 Jun 2026, 28 Oct 2026: 1 issue (the bad cell)', D0,
     chk('v23_badlodged_true', PNL_S, 0, 1, ATTN))
case('E-badlodged', 'Lodged on TRUE, paid 30 Jun 2026, 29 Oct 2026: 1 issue, not 2', D1,
     chk('v23_badlodged_true', PNL_P, 0, 1, ATTN) + [('v23_badlodged_true', B, 'B29', 1)])

# ---- W: C33 wording (obs 2)
case('W-mixed-due', 'Q1 sale + a $550 row with no date, 28 Oct 2026: 1 issue (the row), "Rows need attention"', D0,
     chk('v23_mixed', SOON, 100, 1, ATTN) + [('v23_mixed', B, 'B31', 1), ('v23_mixed', B, 'B8', 1100)])
for d in (D1, D2):
    case(f'W-mixed-{d}', f'Same at {d}: 1 row + Q1 not lodged = 2, C33 names both causes', d,
         chk('v23_mixed', PASSED, 100, 2, also('Q1')) + [('v23_mixed', B, 'B31', 1), ('v23_mixed', B, 'B29', 1)])
case('W-reg-due', 'Registered = "Y", 28 Oct 2026: 1 issue, Settings message', D0,
     [('v23_reg_bad', B, 'B33', 1), ('v23_reg_bad', B, 'C33', REG)])
case('W-reg', 'Registered = "Y", 29 Oct 2026: Settings 1 + Q1 not lodged 1 = 2; the Settings message keeps priority', D1,
     [('v23_reg_bad', B, 'B33', 2), ('v23_reg_bad', B, 'B29', 1), ('v23_reg_bad', B, 'C33', REG),
      ('v23_reg_bad', B, 'B19', PASSED)])
#        file             28 Oct 2026          29 Oct 2026                 1 Sep 2027
for f, rows, keep in (
        ('v23_two_late', ((0, CLEAR), (1, late('Q1')), (2, late('Q1, Q2'))), (300, 300, 300)),
        ('v23_q2_late', ((0, CLEAR), (0, CLEAR), (1, late('Q2'))), (200, 200, 200)),
        ('v23_all4_none', ((0, CLEAR), (1, late('Q1')), (4, late('Q1, Q2, Q3, Q4'))), (1000, 1000, 1000))):
    for d, (n, c33), k in zip(DATES, rows, keep):
        case(f'W-{f[4:]}-{d}', f'{f} at {d}: {n} issue(s), keep aside {k}, C33 "{c33}"', d,
             [(f, B, 'B33', n), (f, B, 'B29', n), (f, B, 'C33', c33), (f, B, 'B22', k)])
case('W-q2-status', 'Q1 lodged and paid, Q2 sale $2,200 no dates, 1 Sep 2027: B19 "Paid", C19 "Due date passed", Q3/Q4 '
     '"No entries"', D2, [('v23_q2_late', B, 'B19', 'Paid'), ('v23_q2_late', B, 'C19', PASSED),
                          ('v23_q2_late', B, 'D19', NOENT), ('v23_q2_late', B, 'E19', NOENT)])

# ---- D: formulas against v3.22
wb = openpyxl.load_workbook(TRK)
cached = openpyxl.load_workbook(TRK, data_only=True)
bs, cv, sh, rs = wb[B], wb[CV], wb['Start Here'], wb['Rules & Sources']
prev = openpyxl.load_workbook(PREV_FILE)
def formulas(w):
    return {(ws.title, c.coordinate): c.value for ws in w for row in ws.iter_rows() for c in row
            if isinstance(c.value, str) and c.value.startswith('=')}
fa, fb = formulas(prev), formulas(wb)
changed = sorted(k for k in set(fa) | set(fb) if fa.get(k) != fb.get(k))
flag('D1', f'Formulas ({len(fb)}): only BAS Summary B29 and C33 differ from v3.22', changed == [(B, 'B29'), (B, 'C33')], changed)
P = 'AND(ISNUMBER({q}18),{q}18>=DATE(2020,1,1))'
OLD = ''.join(f'+IFERROR(--AND(GST_REG<>"No",{P.format(q=q)},ISBLANK({q}17),OR({q}8<>0,{q}12<>0),TODAY()>{q}7),0)' for q in 'BCDE')
def term(q):
    return f'IFERROR(--AND(GST_REG<>"No",ISBLANK({q}17),OR(ISBLANK({q}18),{P.format(q=q)}),OR({q}8<>0,{q}12<>0),TODAY()>{q}7),0)'
NEW = ''.join('+' + term(q) for q in 'BCDE')
flag('D2', 'B29 = v3.22 with each quarter\'s "paid" condition replaced by "Paid on blank or a real date"',
     fa[(B, 'B29')].count(OLD) == 1 and fb.get((B, 'B29')) == fa[(B, 'B29')].replace(OLD, NEW), fb.get((B, 'B29'), '')[-500:])
N = '(' + '+'.join(term(q) for q in 'BCDE') + ')'
LIST = 'SUBSTITUTE(TRIM(' + '&'.join(f'IF({term(q)}=1,"Q{n} ","")' for n, q in enumerate('BCDE', 1)) + ')," ",", ")'
A = '"Rows need attention: see the tabs"'
NEWC = (f'IF(B33={N},"BAS past due, not lodged: "&{LIST}&" (see row 19)",'
        f'IF({N}>0,"Rows need attention: see the tabs. Also BAS past due, not lodged: "&{LIST},{A}))')
flag('D3', 'C33 = v3.22 with the rows message replaced by the past-due branch (same per-quarter term as B29); '
     'Settings messages unchanged', fa[(B, 'C33')].count(A) == 1 and fb.get((B, 'C33')) == fa[(B, 'C33')].replace(A, NEWC)
     and len(fb[(B, 'C33')]) < 8192, fb.get((B, 'C33'), '')[:300])
flag('D4', 'C33 wraps (C33:E33 merged) and row 33 is 28 pt (2 lines); row 29 stays 136',
     bs['C33'].alignment.wrap_text and 'C33:E33' in {str(r) for r in bs.merged_cells.ranges}
     and bs.row_dimensions[33].height == 28 and bs.row_dimensions[29].height == 136,
     (bs['C33'].alignment.wrap_text, bs.row_dimensions[33].height))

# ---- R/V: version 3.23 and wording
VER = r'3\.(?:2[3-9])'   # v3.24: 3.23 or later
FOOT = 'Version 3.23 · Rules checked 1–7 Dec 2026 · Self-use tool, general information only · Not a registered tax or BAS agent'
TABS = ('Start Here', 'Settings', 'Income', 'Expenses', 'BAS Summary', 'Example', 'Rules & Sources')
flag('R1', 'Print footer "Version 3.23 · Rules checked 1–7 Dec 2026 · ..." on all 7 printed tabs; Cover has none',
     all(re.fullmatch(re.escape(FOOT).replace('3\\.23', VER).replace('1–7', '1–1?7'), wb[t].oddFooter.center.text or '') for t in TABS)  # v3.24: 3.24, 1–17 Dec
     and cv.oddFooter.center.text is None,
     [wb[t].oddFooter.center.text for t in TABS][:2])
def texts(ws):
    return {c.coordinate: c.value for row in ws.iter_rows() for c in row if isinstance(c.value, str)}
stale = [(s_, c) for s_ in wb.sheetnames for c, t in texts(wb[s_]).items()
         if re.search(r'Version 3\.22\b|· v3\.22\b', t) and not (s_ == 'Rules & Sources' and wb[s_][c].row >= 31)]
flag('V-1', 'Version 3.23 on the Cover, Start Here B3 and last line, Rules & Sources edition and test-log header; no '
     '3.22 left on show',
     re.fullmatch(f'FY2026-27 · 1 Jul 2026 to 30 Jun 2027 · v{VER}', cv['B7'].value) and re.match(f'Version {VER}  ·', sh['B3'].value)  # v3.24: 3.23 or later
     and re.fullmatch(f'FY2026-27 · Version {VER} · Rules checked 1–1?7 December 2026', sh[f'B{sh.max_row}'].value)  # v3.24: 1–17 also
     and re.match(f'Edition: Version {VER}, rules checked 1–1?7 December 2026\\.', rs['A25'].value)  # v3.24
     and any(re.fullmatch(f'v{VER} test log: hand-worked result \\(all PASS, recalculated \\d+ Dec 2026\\)', rs[f'B{r}'].value or '') for r in range(50, 70))  # v3.24
     and not stale, stale)
flag('V-2', 'History: 3.23 (13 December 2026) above 3.22; V23 row before "Random"',
     any(rs[f'A{r}'].value == '3.23' and rs[f'F{r}'].value == '13 December 2026' and rs[f'A{r + 1}'].value == '3.22'
         and 'whether or not it is paid' in rs[f'B{r}'].value and 'BAS past due, not lodged' in rs[f'B{r}'].value for r in range(31, 40))  # v3.24: a newer row may sit above
     and any(str(rs[f'A{r}'].value).startswith('V23 ') for r in range(50, rs.max_row)) and rs[f'A{rs.max_row}'].value == 'Random', rs['B31'].value)  # v3.24: V24 may follow
flag('V-3', 'A29 says a quarter with entries and no Lodged on date after its due date counts, paid or not; G19 says the same',
     'a quarter with entries that has no Lodged on date after its due date, paid or not' in bs['A29'].value
     and 'any quarter with entries and no Lodged on date counts 1 issue in Checks, paid or not' in bs['G19'].value
     and 'paid but has no Lodged on date' not in bs['A29'].value, (bs['A29'].value[-200:], bs['G19'].value))

# ---- K/C: cached values and errors
M = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
missing = total = 0
with zipfile.ZipFile(TRK) as z:
    for n in z.namelist():
        if not n.startswith('xl/worksheets/sheet'): continue
        for c in ET.fromstring(z.read(n)).iter(M + 'c'):
            if c.find(M + 'f') is None: continue
            total += 1; vv = c.find(M + 'v')
            if not (vv is not None and ((vv.text or '') != '' or c.get('t') == 'str')): missing += 1
flag('K1', f'Every formula ({total}) cached; fullCalcOnLoad on; creator Fair Go Admin Co.; cached blank file: 0 issues, '
     'All clear', total > 5000 and missing == 0 and wb.calculation.fullCalcOnLoad and wb.properties.creator == 'Fair Go Admin Co.'
     and cached[CV]['F12'].value == 'No entries yet – add your first sale or purchase to start'
     and cached[B]['B33'].value == 0 and cached[B]['C33'].value == CLEAR, (total, missing, cached[B]['C33'].value))
ERR = ('#REF!', '#VALUE!', '#NAME?', '#DIV/0!', '#N/A', '#NUM!', '#NULL!', 'Err:')
def errs(w): return [(ws.title, c, t) for ws in w for c, t in texts(ws).items() if t.startswith(ERR)]
files = [(d, f) for d in DATES for f in sorted(os.listdir(f'{RUN}calc_{d}')) if f.startswith('v23_')] \
    if all(os.path.isdir(f'{RUN}calc_{d}') for d in DATES) else []
e23 = [(d, f, x) for d, f in files for x in errs(openpyxl.load_workbook(f'{RUN}calc_{d}/{f}', data_only=True))]
flag('C-1', f'Control: {len(files)} recalculated v23 files (16 files x 3 dates = 48), no error values in any, nor in the tracker',
     len(files) == 48 and not e23 and not errs(cached), (len(files), e23[:5]))
print('RESULT', sum(ok for _, ok in res), '/', len(res))
