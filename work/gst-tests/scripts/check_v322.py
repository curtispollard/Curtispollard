# Checks v3.22 (Athena re-QA of v3.21, Fix 97/100, 12 Dec 2026: observation 1, paid but not lodged) on the files
# built by build_v322.py, each recalculated at six fixed "today" dates. Every expected value is hand-worked, not read
# back from the sheet. Q1 sale $1,100 Taxable on 3 Aug 2026 (G1 1,100, 1A 100, net GST 100), Q1 due Wed 28 Oct 2026.
#   P   Paid on 30 Jun 2026, Lodged on blank. Before the due date: 1 Oct (27 days) "Paid, not lodged"; 20 Oct and 28 Oct
#       (the due date itself) "Paid, not lodged: due soon"; 0 issues, Cover "Q1 BAS paid, not lodged · Wed 28 Oct
#       2026". After it: 29 Oct, 2 Dec 2026, 1 Sep 2027 "Paid, not lodged: due date passed", 1 issue, Cover "... · due
#       date passed – lodge when ready". Keep aside 0 throughout (it is paid).
#   U   Unchanged states on the same dates: lodged, not paid ("Lodged, not paid", keep aside 100, 0 issues, Cover
#       "lodged – payment due"); both dates ("Paid", 0, 0, Cover moves on); neither date ("Upcoming", "Due soon",
#       "Due date passed", keep aside 100, 0 issues, Cover "Q1 BAS · ...").
#   E   Edges at 2 Dec 2026: no entries (status names it, 0 issues); not registered (0 issues); Lodged on text, TRUE or
#       30 Jun 2026 with Paid on (1 issue, not 2); a refund quarter (1B only) paid but not lodged (1 issue).
#   F   Earlier F1 (text Lodged on), F2 (text Paid on) and F3 (early payment, lodged) re-run on v3.22: unchanged.
#   Q   Each quarter: Q2 paid before its due date (0 issues) and after it; all four quarters owe GST, one at a time paid
#       but not lodged at 1 Sep 2027 (1 issue, Cover names that quarter); all four paid, none lodged (4 issues).
#   D   Formulas: only B19:E19, B29 and Cover F12 differ from v3.21, each by exactly the intended change; the new
#       B19:E19 labels take the Due date passed / Due soon colours.
#   R/V Version 3.22 on every printed tab and edition line; history row; V22 row; A29 and G19 wording.
#   K/C Every formula cached; no error values in the tracker or in any v22 file at any date.
# v3.23 (Athena final QA of v3.22, obs 1 and 2): past its due date, a quarter with entries and no Lodged on date counts
# 1 issue whether or not it is paid, and C33 names it ('BAS past due, not lodged: Q1 (see row 19)'; several quarters
# 'Q1, Q2, ...'). Changed expectations, each marked 'v3.23': U-none after the due date (0 -> 1 issue); the C33 text of
# every case whose only issues are past-due unlodged quarters; D1/D3 accept the v3.23 B29 and C33; R1/V-1/V-2/V-3
# accept version 3.22 or later and the v3.23 A29 wording. Every count of a paid-not-lodged case is unchanged.
import openpyxl, os, re, zipfile
import xml.etree.ElementTree as ET
RUN = os.environ['GST_RUN'] + '/v22/'
TRK = os.environ['GST_TRACKER']
HERE = os.path.dirname(os.path.abspath(__file__))
PREV_FILE = os.path.normpath(os.path.join(HERE, '..', '..', 'store-assets', 'for-curtis',
                                          'Sole-Trader GST & BAS Tracker FY2026-27 v3.21.xlsx'))
DATES = ('2026-10-01', '2026-10-20', '2026-10-28', '2026-10-29', '2026-12-02', '2027-09-01')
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
PNL, SOON, PASSED = 'Paid, not lodged', 'Paid, not lodged: due soon', 'Paid, not lodged: due date passed'
DUE = {1: 'Wed 28 Oct 2026', 2: 'Tue 2 Mar 2027', 3: 'Wed 28 Apr 2027', 4: 'Wed 28 Jul 2027'}  # v3.24: Q2 due Tue 2 Mar 2027 (Sun 28 Feb, then Mon 1 Mar WA Labour Day; Tax & Compliance check 17 Dec 2026)
def cv_pnl(n, passed): return f'Q{n} BAS paid, not lodged · {DUE[n]}' + (' · due date passed – lodge when ready' if passed else '')
def cv_open(n, passed): return f'Q{n} BAS · {DUE[n]}' + (' · due date passed – lodge when ready' if passed else '')
def cv_lnp(n, passed): return f'Q{n} BAS lodged – payment due {DUE[n]}' + (' · due date passed – pay when ready' if passed else '')
CLEAR, ATTN = 'All clear', 'Rows need attention: see the tabs'
def issues(f, n, late=''):   # v3.23: late = the quarters past due, not lodged, when they are all the issues
    return [(f, B, 'B29', n), (f, B, 'B33', n),
            (f, B, 'C33', CLEAR if n == 0 else f'BAS past due, not lodged: {late} (see row 19)' if late else ATTN)]
def q1(f, status, keep, n, cover, sale=True, late=''):
    out = [(f, B, 'B19', status), (f, B, 'B22', keep), (f, CV, 'F12', cover)] + issues(f, n, late)
    if sale: out += [(f, B, 'B8', 1100), (f, B, 'B11', 100), (f, B, 'B13', 100)]
    return out

# ---- P and U: the four combined states, before, on and after the Q1 due date (Wed 28 Oct 2026)
#  date          paid-not-lodged             neither (no dates)    passed?
PLAN = {'2026-10-01': (PNL, 'Upcoming', False), '2026-10-20': (SOON, 'Due soon', False),
        '2026-10-28': (SOON, 'Due soon', False), '2026-10-29': (PASSED, 'Due date passed', True),
        '2026-12-02': (PASSED, 'Due date passed', True), '2027-09-01': (PASSED, 'Due date passed', True)}
for d, (pnl, none, passed) in PLAN.items():
    case(f'P-{d}', f'Paid 30 Jun 2026, Lodged on blank, today {d}: "{pnl}", keep aside 0, {int(passed)} issue(s), Cover '
         f'"paid, not lodged"{" · due date passed" if passed else ""}', d, q1('v22_pnl', pnl, 0, int(passed), cv_pnl(1, passed), late='Q1' if passed else ''))   # v3.23: C33 names Q1
    case(f'U-lnp-{d}', f'Lodged 1 Oct 2026, not paid, today {d}: "Lodged, not paid", keep aside 100, 0 issues (unchanged)',
         d, q1('v22_lnp', 'Lodged, not paid', 100, 0, cv_lnp(1, passed)))
    nxt = cv_open(2, True) if d == '2027-09-01' else cv_open(2, False)   # 1 Sep 2027: Q2 (no entries) is past due
    case(f'U-both-{d}', f'Lodged 1 Oct and paid 30 Jun 2026, today {d}: "Paid", keep aside 0, 0 issues (unchanged)',
         d, q1('v22_both', 'Paid', 0, 0, nxt))
    case(f'U-none-{d}', f'No Lodged on or Paid on date, today {d}: "{none}", keep aside 100, {int(passed)} issue(s) (v3.23: was 0)',
         d, q1('v22_neither', none, 100, int(passed), cv_open(1, passed), late='Q1' if passed else ''))   # v3.23: counted once past due
# other quarters are untouched by the Q1 dates
case('P-other', 'Paid-not-lodged Q1 at 2 Dec 2026: Q2-Q4 still "Upcoming"', '2026-12-02',
     [('v22_pnl', B, f'{q}19', 'Upcoming') for q in 'CDE'])

# ---- E: edges at 2 Dec 2026 (Q1 past due)
D2 = '2026-12-02'
case('E-noentries', 'No entries, Paid on 30 Jun 2026: status still names it ("due date passed"), 0 issues (no entries '
     'rule), Cover "paid, not lodged"', D2,
     q1('v22_pnl_noentries', PASSED, 0, 0, cv_pnl(1, True), sale=False) + [('v22_pnl_noentries', B, 'B8', 0)])
case('E-notreg', 'Not registered, Paid on 30 Jun 2026: "Not GST-registered", 0 issues, Cover "Not GST-registered"', D2,
     [('v22_pnl_notreg', B, 'B19', 'Not GST-registered: no GST to report'), ('v22_pnl_notreg', B, 'B22', 0),
      ('v22_pnl_notreg', CV, 'F12', 'Not GST-registered')] + issues('v22_pnl_notreg', 0))
for k, what in (('textlodged', 'text "yesterday"'), ('truelodged', 'TRUE'), ('prefy_lodged', '30 Jun 2026 (Athena FY12)')):
    case(f'E-{k}', f'Lodged on {what}, Paid on 30 Jun 2026: "{PASSED}", keep aside 0, 1 issue (the bad Lodged on '
         'cell only, not counted twice)', D2, q1(f'v22_pnl_{k}', PASSED, 0, 1, cv_pnl(1, True)))
f = 'v22_pnl_refund'
case('E-refund', 'Refund quarter (1B 20 only), refund date 1 Oct 2026, Lodged on blank: "Refund due", status '
     f'"{PASSED}", 1 issue, keep aside 0', D2,
     [(f, B, 'B12', 20), (f, B, 'B13', -20), (f, B, 'B14', 'Refund due')] + q1(f, PASSED, 0, 1, cv_pnl(1, True), sale=False, late='Q1'))   # v3.23
case('E-refund-soon', 'Same refund quarter on 20 Oct 2026: "due soon", 0 issues', '2026-10-20',
     q1(f, SOON, 0, 0, cv_pnl(1, False), sale=False))

# ---- F: earlier F1 / F2 / F3 cases unchanged on v3.22
case('F1', 'Text "yesterday" in Lodged on: "Due date passed", keep aside 100, 1 issue, Cover Q1 overdue', D2,
     q1('v22_f1', 'Due date passed', 100, 1, cv_open(1, True)))
case('F2', 'Lodged 20 Oct 2026, text "not yet" in Paid on: "Lodged, not paid", keep aside 100, 1 issue', D2,
     q1('v22_f2', 'Lodged, not paid', 100, 1, cv_lnp(1, True)))
case('F3', 'Lodged 20 Oct 2026, paid early 30 Jun 2026: "Paid", keep aside 0, 0 issues, Cover on to Q2', D2,
     q1('v22_f3', 'Paid', 0, 0, cv_open(2, False)))

# ---- Q: each quarter
f = 'v22_q2_pnl'
case('Q2-before', 'Q1 lodged and paid; Q2 sale $2,200 paid 25 Nov 2026, not lodged, at 2 Dec 2026 (90 days before 2 Mar '
     '2027): C19 "Paid, not lodged", 0 issues, keep aside 0, Cover "Q2 BAS paid, not lodged · Tue 2 Mar 2027"', D2,   # v3.24: Q2 date
     [(f, B, 'B19', 'Paid'), (f, B, 'C19', PNL), (f, B, 'C13', 200), (f, B, 'B22', 0), (f, CV, 'F12', cv_pnl(2, False))]
     + issues(f, 0))
case('Q2-after', 'Same at 1 Sep 2027: C19 "due date passed", 1 issue; Q3/Q4 have no entries', '2027-09-01',
     [(f, B, 'B19', 'Paid'), (f, B, 'C19', PASSED), (f, B, 'D19', 'No entries: add rows or lodge nil'),
      (f, B, 'E19', 'No entries: add rows or lodge nil'), (f, B, 'B22', 0), (f, CV, 'F12', cv_pnl(2, True))] + issues(f, 1, 'Q2'))   # v3.23
for n, q in enumerate('BCDE', 1):
    f = f'v22_all4_pnl_{q}'
    st = {f'{x}19': 'Paid' for x in 'BCDE'}; st[f'{q}19'] = PASSED
    case(f'Q-all4-{q}', f'All 4 quarters owe GST, all paid 25 Jun 2026, all lodged except Q{n}, at 1 Sep 2027: {q}19 '
         f'"{PASSED}", 1 issue, keep aside 0, Cover names Q{n}', '2027-09-01',
         [(f, B, k, x) for k, x in st.items()] + [(f, B, 'B22', 0), (f, CV, 'F12', cv_pnl(n, True))] + issues(f, 1, f'Q{n}'))   # v3.23
f = 'v22_all4_pnl'
case('Q-all4-none-late', 'All 4 paid 25 Jun 2026, none lodged, at 1 Sep 2027: all "due date passed", 4 issues',
     '2027-09-01', [(f, B, f'{q}19', PASSED) for q in 'BCDE'] + [(f, B, 'B22', 0), (f, CV, 'F12', cv_pnl(1, True))]
     + issues(f, 4, 'Q1, Q2, Q3, Q4'))   # v3.23
case('Q-all4-none-dec', 'Same at 2 Dec 2026: only Q1 is past due (1 issue); Q2-Q4 "Paid, not lodged"', D2,
     [(f, B, 'B19', PASSED)] + [(f, B, f'{q}19', PNL) for q in 'CDE'] + [(f, B, 'B22', 0), (f, CV, 'F12', cv_pnl(1, True))]
     + issues(f, 1, 'Q1'))   # v3.23
case('Q-all4-none-oct', 'Same at 20 Oct 2026: Q1 "due soon", 0 issues', '2026-10-20',
     [(f, B, 'B19', SOON)] + [(f, B, f'{q}19', PNL) for q in 'CDE'] + issues(f, 0))

# ---- D: formulas against v3.21
wb = openpyxl.load_workbook(TRK)
cached = openpyxl.load_workbook(TRK, data_only=True)
bs, cv, sh, rs = wb[B], wb[CV], wb['Start Here'], wb['Rules & Sources']
prev = openpyxl.load_workbook(PREV_FILE)
def formulas(w):
    return {(ws.title, c.coordinate): c.value for ws in w for row in ws.iter_rows() for c in row
            if isinstance(c.value, str) and c.value.startswith('=')}
fa, fb = formulas(prev), formulas(wb)
changed = sorted(k for k in set(fa) | set(fb) if fa.get(k) != fb.get(k))
flag('D1', f'Formulas ({len(fb)}): only BAS Summary B19:E19, B29 and Cover F12 differ from v3.21',
     changed in (sorted([(B, 'B19'), (B, 'C19'), (B, 'D19'), (B, 'E19'), (B, 'B29'), (CV, 'F12')]),
                 sorted([(B, 'B19'), (B, 'C19'), (B, 'D19'), (B, 'E19'), (B, 'B29'), (B, 'C33'), (CV, 'F12')])), changed)  # v3.23: + C33
P = 'AND(ISNUMBER({q}18),{q}18>=DATE(2020,1,1))'
L = 'AND(ISNUMBER({q}17),{q}17>=FY_START)'
ok = True
for q in 'BCDE':
    old = f'IF({P.format(q=q)},"Paid",'
    new = (f'IF({P.format(q=q)},IF({L.format(q=q)},"Paid",IF(TODAY()>{q}7,"{PASSED}",IF({q}7-TODAY()<=21,"{SOON}",'
           f'"{PNL}"))),')
    ok &= fa[(B, f'{q}19')].count(old) == 1 and fb.get((B, f'{q}19')) == fa[(B, f'{q}19')].replace(old, new)
flag('D2', 'Each B19:E19 = v3.21 with only the "Paid" branch split by Lodged on and the due date', ok, fb.get((B, 'B19'), '')[:200])
ANCHOR = '+SUMPRODUCT(--ISNUMBER($B$18:$E$18))-COUNTIF($B$18:$E$18,">="&DATE(2020,1,1))'
TERM = ''.join(f'+IFERROR(--AND(GST_REG<>"No",{P.format(q=q)},ISBLANK({q}17),OR({q}8<>0,{q}12<>0),TODAY()>{q}7),0)'
               for q in 'BCDE')
TERM_323 = ''.join(   # v3.23: Paid on blank OR real (was: real only); one rule for paid and unpaid quarters
    f'+IFERROR(--AND(GST_REG<>"No",ISBLANK({q}17),OR(ISBLANK({q}18),{P.format(q=q)}),OR({q}8<>0,{q}12<>0),TODAY()>{q}7),0)'
    for q in 'BCDE')
flag('D3', 'Checks B29 = v3.21 plus one IFERROR(--AND(...)) term per quarter: registered, paid, Lodged on blank, '
     'entries, past the due date', fb.get((B, 'B29')) in (fa[(B, 'B29')].replace(ANCHOR, ANCHOR + T) for T in (TERM, TERM_323)),  # v3.23
     fb.get((B, 'B29'), '')[-400:])
f12 = fa[(CV, 'F12')]
for n, q in enumerate('BCDE', 1):
    S = f"'BAS Summary'!{q}"
    f12 = f12.replace(f'"Q{n} BAS · "&TEXT(', f'"Q{n} BAS"&IF(AND(ISNUMBER({S}18),{S}18>=DATE(2020,1,1))," paid, not lodged","")&" · "&TEXT(')
flag('D4', 'Cover F12 = v3.21 with " paid, not lodged" added to each quarter\'s not-lodged text when Paid on is a real '
     'date (8 places); length within Excel\'s 8,192-character limit',
     fb.get((CV, 'F12')) == f12 and fb[(CV, 'F12')].count('" paid, not lodged"') == 8 and len(fb[(CV, 'F12')]) < 8192,
     len(fb.get((CV, 'F12'), '')))
def cf(w):
    return {r.formula[0]: r.dxf for c in w[B].conditional_formatting if str(c.sqref) == 'B19:E19' for r in c.rules}
rules = cf(wb)
def look(x): return (x.fill.fgColor.rgb if x.fill else None, x.font.color.rgb if x.font and x.font.color else None)
flag('D5', 'B19:E19 colours: "Paid, not lodged: due date passed" as "Due date passed"; "Paid, not lodged" and '
     '"...: due soon" as "Due soon"; v3.21 rules kept',
     set(rules) == {'"Due date passed"', '"Due soon"', '"Paid"', f'"{PASSED}"', f'"{SOON}"', f'"{PNL}"'}
     and look(rules[f'"{PASSED}"']) == look(rules['"Due date passed"'])
     and look(rules[f'"{SOON}"']) == look(rules['"Due soon"']) == look(rules[f'"{PNL}"'])
     and {k: look(x) for k, x in cf(prev).items()} == {k: look(rules[k]) for k in cf(prev)},
     {k: look(x) for k, x in rules.items()})

# ---- R/V: version 3.22 and wording
VER = r'3\.(?:2[2-9])'   # v3.23: 3.22 or later
FOOT = 'Version 3.22 · Rules checked 1–7 Dec 2026 · Self-use tool, general information only · Not a registered tax or BAS agent'
TABS = ('Start Here', 'Settings', 'Income', 'Expenses', 'BAS Summary', 'Example', 'Rules & Sources')
flag('R1', 'Print footer "Version 3.22 · Rules checked 1–7 Dec 2026 · ..." on all 7 printed tabs; Cover has none',
     all(re.fullmatch(re.escape(FOOT).replace('3\\.22', VER).replace('1–7', '1–1?7'), wb[t].oddFooter.center.text or '') for t in TABS)  # v3.23
     and cv.oddFooter.center.text is None,
     [wb[t].oddFooter.center.text for t in TABS][:2])
def texts(ws):
    return {c.coordinate: c.value for row in ws.iter_rows() for c in row if isinstance(c.value, str)}
stale = [(s_, c) for s_ in wb.sheetnames for c, t in texts(wb[s_]).items()
         if re.search(r'Version 3\.21\b|· v3\.21\b', t) and not (s_ == 'Rules & Sources' and wb[s_][c].row >= 31)]
flag('V-1', 'Version 3.22 on the Cover, Start Here B3 and last line, Rules & Sources edition and test-log header; no '
     '3.21 left on show',
     re.fullmatch(f'FY2026-27 · 1 Jul 2026 to 30 Jun 2027 · v{VER}', cv['B7'].value) and re.match(f'Version {VER}  ·', sh['B3'].value)  # v3.23
     and re.fullmatch(f'FY2026-27 · Version {VER} · Rules checked 1–1?7 December 2026', sh[f'B{sh.max_row}'].value)  # v3.23; v3.24: 1–17
     and re.match(f'Edition: Version {VER}, rules checked 1–1?7 December 2026\\.', rs['A25'].value)  # v3.23; v3.24: 1–17
     and any(re.fullmatch(f'v{VER} test log: hand-worked result \\(all PASS, recalculated \\d+ Dec 2026\\)', rs[f'B{r}'].value or '') for r in range(50, 70))  # v3.23; v3.24: any day
     and not stale, stale)
log = [str(rs[f'A{r}'].value) for r in range(50, rs.max_row + 1)]
flag('V-2', 'History: 3.22 (13 December 2026) above 3.21; V22 row before "Random"',
     any(rs[f'A{r}'].value == '3.22' and rs[f'F{r}'].value == '13 December 2026' and rs[f'A{r + 1}'].value == '3.21'
         and 'Paid, not lodged' in rs[f'B{r}'].value for r in range(31, 40))   # v3.23: a newer row may sit above
     and any(x.startswith('V22 ') for x in log) and rs[f'A{rs.max_row}'].value == 'Random', rs['B31'].value)  # v3.23: V23 may follow
flag('V-3', 'A29 says a quarter with entries and no Lodged on date after its due date is counted (v3.22: a paid one; '
     'v3.23: paid or not); G19 explains "Paid, not lodged"; row 29 tall enough (136)',
     ('paid but has no Lodged on date after its due date' in bs['A29'].value
      or 'has no Lodged on date after its due date, paid or not' in bs['A29'].value)   # v3.23
     and bs.row_dimensions[29].height == 136
     and 'Paid, not lodged = a Paid on date but no Lodged on date' in bs['G19'].value, bs['A29'].value[-200:])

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
flag('K1', f'Every formula ({total}) cached; fullCalcOnLoad on; creator Fair Go Admin Co.; cached Cover = blank-file text',
     total > 5000 and missing == 0 and wb.calculation.fullCalcOnLoad and wb.properties.creator == 'Fair Go Admin Co.'
     and cached[CV]['F12'].value == 'No entries yet – add your first sale or purchase to start'
     and cached[B]['B33'].value == 0, (total, missing, cached[CV]['F12'].value))
ERR = ('#REF!', '#VALUE!', '#NAME?', '#DIV/0!', '#N/A', '#NUM!', '#NULL!', 'Err:')
def errs(w): return [(ws.title, c, t) for ws in w for c, t in texts(ws).items() if t.startswith(ERR)]
files = [(d, f) for d in DATES for f in sorted(os.listdir(f'{RUN}calc_{d}')) if f.startswith('v22_')] \
    if all(os.path.isdir(f'{RUN}calc_{d}') for d in DATES) else []
e22 = [(d, f, x) for d, f in files for x in errs(openpyxl.load_workbook(f'{RUN}calc_{d}/{f}', data_only=True))]
flag('C-1', f'Control: {len(files)} recalculated v22 files (19 files x 6 dates = 114), no error values in any, nor in the tracker',
     len(files) == 114 and not e22 and not errs(cached), (len(files), e22[:5]))
print('RESULT', sum(ok for _, ok in res), '/', len(res))
