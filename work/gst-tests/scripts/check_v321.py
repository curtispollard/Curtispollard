# Checks v3.21 (Athena re-QA of v3.20, Fix 95/100, 11 Dec 2026: F3 and observation 1) on the recalculated files
# (today = 2 Dec 2026). Every expected value here is hand-worked, not read back from the sheet.
#   F   F3: Q1 sale $1,100 Taxable on 3 Aug 2026 (G1 1,100, 1A 100.00, net GST 100.00), lodged 20 Oct 2026, paid
#       early on 30 Jun or 25 Jun 2026: B19 "Paid", B22 0, B29 0, B33 0, "All clear", Cover moves on to "Q2 BAS ·
#       Mon 1 Mar 2027" (v3.20: "Lodged, not paid", 100, 1 issue). Paid early but not lodged: "Paid", 0 issues, Cover
#       Q1 overdue (lodging is still owed).
#   L   Lodged on keeps the FY floor: 30 Jun 2026 (also 23:59) = not lodged, "Due date passed", keep aside 100, 1
#       issue, Cover Q1 overdue. Both 30 Jun 2026: Paid on counts, Lodged on does not: "Paid", 0, 1 issue, overdue.
#   B   Bounds, one input at a time: Lodged on 1 Jul 2026 counts; Paid on 31 Dec 2019 (and 23:59) flagged, 1 Jan
#       2020 counts; 31 Dec 2036 (the validation ceiling) counts in both rows; 1 Jan 2037 and 15 Jan 2029 still count
#       in the formulas (no formula ceiling). TRUE, FALSE, 0, 5 and text in Paid on: 1 issue, not paid.
#   S   Each Paid on cell: 25 Jun 2026 = that quarter "Paid", 0 issues; 31 Dec 2019 = 1 issue, not paid.
#   A   All four quarters owe GST (100/200/300/400), lodged on time: paid early on 25 Jun 2026 -> all "Paid", keep
#       aside 0, 0 issues, "All FY2026-27 BAS lodged"; paid 31 Dec 2019 -> keep aside 1,000, 4 issues.
#   D   Validation: one rule per row, Stop alert, Lodged on 1 Jul 2026 - 31 Dec 2036, Paid on 1 Jan 2020 - 31 Dec 2036,
#       each bound tested with real dates at and beyond it; the formula floors equal the validation floors; only
#       B19:E19, B22, B29 and Cover F12 formulas differ from v3.20; Lodged on keeps FY_START everywhere.
#   R/V Version 3.21 on every printed tab and edition line; history row; V20 log row corrected; V21 row; A29 and G18.
#   K/C Every formula cached; no error values in the tracker or any v21 file.
# v3.22 (Athena re-QA of v3.21, obs 1): a real Paid on date with Lodged on blank (or not a valid date) reads "Paid, not
# lodged" (": due date passed" once due; then 1 issue if Lodged on is blank, Cover "Q1 BAS paid, not lodged"). Changed
# expectations, each marked 'v3.22' beside it: F3-only, L3, S-early-*18; D5 strips the v3.22 change first; R1/V-1/V-2/V-3
# accept version 3.21 or later. Every bound, F3 (lodged and paid early), A1/A2 and validation case is unchanged.
# v3.23 (Athena final QA of v3.22, obs 1 and 2): past its due date, a quarter with entries and no Lodged on date counts
# 1 issue paid or not (Paid on blank or a real date). At 2 Dec 2026 Q1 is such a quarter in S-early-C/D/E18 and
# S-pre2020-C/D/E18 (+1 issue, 'late' below); in F3-only and S-early-B18 the count is unchanged (1). C33 names the
# cause: 'BAS past due, not lodged: Q1 (see row 19)', or the rows message + '. Also BAS past due, not lodged: Q1'.
# D4 accepts C33; D5 strips the v3.23 change too. Changed expectations are marked 'v3.23'.
import openpyxl, os, re, zipfile, datetime as dt
import xml.etree.ElementTree as ET
RUN = os.environ['GST_RUN'] + '/ath/'
TRK = os.environ['GST_TRACKER']
HERE = os.path.dirname(os.path.abspath(__file__))
PREV_FILE = os.path.normpath(os.path.join(HERE, '..', '..', 'store-assets', 'for-curtis',
                                          'Sole-Trader GST & BAS Tracker FY2026-27 v3.20.xlsx'))
C = {}
def v(f, s, c):
    p = RUN + 'calc/' + f + '.xlsx'
    if f not in C: C[f] = openpyxl.load_workbook(p, data_only=True) if os.path.exists(p) else None
    return C[f][s][c].value if C[f] is not None else '<no file>'
res = []
def case(tag, desc, checks):
    bad = []
    for f, s, c, exp in checks:
        got = v(f, s, c)
        if isinstance(exp, (int, float)) and not isinstance(exp, bool):
            ok = isinstance(got, (int, float)) and not isinstance(got, bool) and abs(got - exp) < 0.005
        else:
            ok = got == exp
        if not ok: bad.append(f'{f}!{s}!{c} got {got!r} exp {exp!r}')
    res.append((tag, not bad)); print('PASS' if not bad else 'FAIL', tag, desc, bad)
def flag(tag, desc, ok, got=''):
    res.append((tag, bool(ok))); print('PASS' if ok else 'FAIL', tag, desc, '' if ok else got)
B, CV = 'BAS Summary', 'Cover'
Q1, Q2 = 'Wed 28 Oct 2026', 'Tue 2 Mar 2027'  # v3.24: Q2 due Tue 2 Mar 2027 (Sun 28 Feb, then Mon 1 Mar WA Labour Day; Tax & Compliance check 17 Dec 2026)
OVERDUE = f'Q1 BAS · {Q1} · due date passed – lodge when ready'
PNL_OVERDUE = f'Q1 BAS paid, not lodged · {Q1} · due date passed – lodge when ready'   # v3.22
PNL_PASSED = 'Paid, not lodged: due date passed'   # v3.22
LODGED_UNPAID = f'Q1 BAS lodged – payment due {Q1} · due date passed – pay when ready'
NEXT_Q2 = f'Q2 BAS · {Q2}'
CLEAR, ATTN = 'All clear', 'Rows need attention: see the tabs'
UP = 'Upcoming'
LATE_ONLY, LATE_ALSO = 'BAS past due, not lodged: Q1 (see row 19)', ATTN + '. Also BAS past due, not lodged: Q1'
def issues(f, n, late=0):   # v3.23: late = 1 when Q1 is past due with entries and no Lodged on date
    c33 = CLEAR if n + late == 0 else LATE_ONLY if n == 0 else LATE_ALSO if late else ATTN
    return [(f, B, 'B29', n + late), (f, B, 'B33', n + late), (f, B, 'C33', c33)]
def q1(f, status, keep, n, cover, sale=True, late=0):   # v3.23: late, see issues()
    out = [(f, B, 'B19', status), (f, B, 'C19', UP), (f, B, 'D19', UP), (f, B, 'E19', UP), (f, B, 'B22', keep),
           (f, CV, 'F12', cover)] + issues(f, n, late)
    if sale: out += [(f, B, 'B8', 1100), (f, B, 'B11', 100), (f, B, 'B13', 100)]
    return out

# ---- F: Athena F3 (FY9, FY10) and paid early without a Lodged on date
for f, d in (('v21_paid_0630', '30 Jun 2026'), ('v21_paid_0625', '25 Jun 2026')):
    case(f'F3-{d[:2]}', f'Athena F3: Q1 lodged 20 Oct 2026, paid early on {d}: "Paid", keep aside 0, 0 issues, All clear, '
         'Cover on to Q2 (v3.20: "Lodged, not paid", 100, 1 issue)', q1(f, 'Paid', 0, 0, NEXT_Q2))
case('F3-only', 'Paid early on 30 Jun 2026, Lodged on blank: v3.22 "Paid, not lodged: due date passed", keep aside 0, '
     '1 issue; Cover "Q1 BAS paid, not lodged" overdue',
     q1('v21_paid_0630_only', PNL_PASSED, 0, 0, PNL_OVERDUE, late=1))   # v3.22: was "Paid", 0 issues, Cover Q1 overdue; v3.23: C33 names Q1

# ---- L: Lodged on keeps the FY2026-27 floor (Athena FY1, FY2, FY12)
case('L1', 'Lodged on 30 Jun 2026: still flagged, not lodged, "Due date passed", keep aside 100, 1 issue, Cover overdue',
     q1('v21_lodged_0630', 'Due date passed', 100, 1, OVERDUE))
case('L2', 'Lodged on 30 Jun 2026 23:59: still flagged (1 issue), not lodged',
     q1('v21_lodged_0630_2359', 'Due date passed', 100, 1, OVERDUE))
case('L3', 'Both 30 Jun 2026: Paid on counts ("Paid", keep aside 0), Lodged on does not (1 issue, Cover Q1 overdue)',
     q1('v21_both_0630', PNL_PASSED, 0, 1, PNL_OVERDUE))   # v3.22: was "Paid" and "Q1 BAS · ..."; still 1 issue

# ---- B: bounds, one input at a time
case('B-l-floor', 'Lodged on 1 Jul 2026 (first valid day): "Lodged, not paid", keep aside 100, 0 issues',
     q1('v21_l_0701', 'Lodged, not paid', 100, 0, LODGED_UNPAID))
for k, d in (('l_2029', '15 Jan 2029 (Athena FY8)'), ('l_2036', '31 Dec 2036 (validation ceiling)'),
             ('l_2037', '1 Jan 2037 (past the validation ceiling; formulas have none)')):
    case(f'B-{k}', f'Lodged on {d}: counts as lodged, 0 issues', q1(f'v21_{k}', 'Lodged, not paid', 100, 0, LODGED_UNPAID))
for k, d in (('p_2019', '31 Dec 2019 (floor - 1 day)'), ('p_2019_2359', '31 Dec 2019 23:59'), ('p_true', 'TRUE'),
             ('p_false', 'FALSE'), ('p_zero', '0'), ('p_small', '5 (a stray number)'), ('p_text', 'text "not yet" (F2)')):
    case(f'B-{k}', f'Paid on {d}, lodged 20 Oct: not paid, keep aside 100, 1 issue',
         q1(f'v21_{k}', 'Lodged, not paid', 100, 1, LODGED_UNPAID))
for k, d in (('p_2020', '1 Jan 2020 (floor)'), ('p_2036', '31 Dec 2036 (validation ceiling)'),
             ('p_2037', '1 Jan 2037 (past the validation ceiling; formulas have none)')):
    case(f'B-{k}', f'Paid on {d}, lodged 20 Oct: "Paid", keep aside 0, 0 issues', q1(f'v21_{k}', 'Paid', 0, 0, NEXT_Q2))

# ---- S: each Paid on cell
for q in 'BCDE':
    f = f'v21_early_{q}18'
    st = {'B19': 'Due date passed', 'C19': UP, 'D19': UP, 'E19': UP}
    st[f'{q}19'] = PNL_PASSED if q == 'B' else 'Paid, not lodged'   # v3.22: was "Paid" (Lodged on is blank)
    case(f'S-early-{q}18', f'25 Jun 2026 in {q}18, Lodged on blank: v3.22 {q}19 "Paid, not lodged", '
         f'1 issue (Q1 past due, not lodged), keep aside {0 if q == "B" else 100}',
         [(f, B, k, x) for k, x in st.items()] + issues(f, 0, 1)   # v3.22: Q1 is past due -> 1 issue; v3.23: also when Q2-Q4 is the paid one
         + [(f, B, 'B22', 0 if q == 'B' else 100), (f, CV, 'F12', PNL_OVERDUE if q == 'B' else OVERDUE)])
    f = f'v21_pre2020_{q}18'
    late = 0 if q == 'B' else 1   # v3.23: a bad Q1 Paid on is counted once; a bad Q2-Q4 Paid on leaves Q1 late too
    case(f'S-pre2020-{q}18', f'31 Dec 2019 in {q}18: {1 + late} issue(s), no quarter paid, keep aside 100, Cover Q1 overdue',
         [(f, B, 'B19', 'Due date passed'), (f, B, 'C19', UP), (f, B, 'D19', UP), (f, B, 'E19', UP), (f, B, 'B22', 100),
          (f, CV, 'F12', OVERDUE)] + issues(f, 1, late))
fmt = {(k, q): openpyxl.load_workbook(f'{RUN}in/v21_{k}_{q}18.xlsx')[B][f'{q}18'].number_format
       for k in ('early', 'pre2020') for q in 'BCDE'}
flag('S-fmt', 'Each date sits in the shipped dd/mm/yyyy cell', set(fmt.values()) == {'dd/mm/yyyy'}, fmt)

# ---- A: all four quarters owe GST
f = 'v21_all4_early'
case('A1', 'All 4 quarters owe 100/200/300/400, lodged on time, paid early 25 Jun 2026: all "Paid", keep aside 0, '
     '0 issues, "All FY2026-27 BAS lodged"',
     [(f, B, f'{q}13', n) for q, n in zip('BCDE', (100, 200, 300, 400))] + [(f, B, f'{q}19', 'Paid') for q in 'BCDE']
     + [(f, B, 'B22', 0), (f, CV, 'F12', 'All FY2026-27 BAS lodged')] + issues(f, 0))
f = 'v21_all4_pre2020'
case('A2', 'Same, paid 31 Dec 2019 in all 4: all "Lodged, not paid", keep aside 1,000, 4 issues, Q1 payment past due',
     [(f, B, f'{q}19', 'Lodged, not paid') for q in 'BCDE'] + [(f, B, 'B22', 1000), (f, CV, 'F12', LODGED_UNPAID)]
     + issues(f, 4))

# ---- D: validation (every bound against real dates), formula diff, floors
wb = openpyxl.load_workbook(TRK)
cached = openpyxl.load_workbook(TRK, data_only=True)
bs, cv, sh, rs = wb[B], wb[CV], wb['Start Here'], wb['Rules & Sources']
dvs = {str(d.sqref): d for d in bs.data_validations.dataValidation if str(d.sqref) in ('B17:E17', 'B18:E18', 'B17:E18')}
def dateof(s):
    m = re.fullmatch(r'DATE\((\d{4}),(\d{1,2}),(\d{1,2})\)', s or '')
    return dt.date(*map(int, m.groups())) if m else None
flag('D1', 'Two date rules (B17:E17 and B18:E18), none on B17:E18; each "between", Stop alert, message within 255 '
     'characters naming its range',
     set(dvs) == {'B17:E17', 'B18:E18'}
     and all(d.type == 'date' and (d.operator in (None, 'between')) and d.showErrorMessage and d.errorStyle == 'stop'
             and len(d.error or '') <= 255 and '31 Dec 2036' in d.error for d in dvs.values())
     and '1 Jul 2026' in dvs['B17:E17'].error and '1 Jan 2020' in dvs['B18:E18'].error
     and 'early payment' in dvs['B18:E18'].error,
     {k: (d.formula1, d.formula2, d.errorStyle, len(d.error or '')) for k, d in dvs.items()})
def allowed(rng, day):
    d = dvs.get(rng)
    lo, hi = dateof(d.formula1), dateof(d.formula2)
    return lo is not None and hi is not None and lo <= day <= hi
REAL = {  # real date -> (allowed in Lodged on, allowed in Paid on)
    dt.date(2019, 12, 31): (False, False), dt.date(2020, 1, 1): (False, True), dt.date(2026, 6, 25): (False, True),
    dt.date(2026, 6, 30): (False, True), dt.date(2026, 7, 1): (True, True), dt.date(2026, 10, 20): (True, True),
    dt.date(2028, 12, 31): (True, True), dt.date(2029, 1, 15): (True, True), dt.date(2036, 12, 31): (True, True),
    dt.date(2037, 1, 1): (False, False)}
got = {str(day): (allowed('B17:E17', day), allowed('B18:E18', day)) for day in REAL} if set(dvs) >= {'B17:E17', 'B18:E18'} else {}
flag('D2', 'Validation against real dates at and beyond each bound: Paid on accepts 25 and 30 Jun 2026 and 1 Jan 2020, '
     'blocks 31 Dec 2019; Lodged on blocks 30 Jun 2026, accepts 1 Jul 2026; both accept 15 Jan 2029 and 31 Dec 2036 '
     'and block 1 Jan 2037', got == {str(k): x for k, x in REAL.items()}, got)
flag('D3', 'Formula floors equal the validation floors: Lodged on FY_START = Settings C9 = 1 Jul 2026 = B17:E17 '
     'formula1; Paid on DATE(2020,1,1) = B18:E18 formula1',
     cached['Settings']['C9'].value == dt.datetime(2026, 7, 1) and set(dvs) >= {'B17:E17', 'B18:E18'}
     and dateof(dvs['B17:E17'].formula1) == dt.date(2026, 7, 1) and dvs['B18:E18'].formula1 == 'DATE(2020,1,1)'
     and all(f'{q}18>=DATE(2020,1,1)' in bs[f'{q}19'].value and f'{q}17>=FY_START' in bs[f'{q}19'].value for q in 'BCDE'),
     [bs['B19'].value[:160]])
prev = openpyxl.load_workbook(PREV_FILE)
def formulas(w):
    return {(ws.title, c.coordinate): c.value for ws in w for row in ws.iter_rows() for c in row
            if isinstance(c.value, str) and c.value.startswith('=')}
fa, fb = formulas(prev), formulas(wb)
changed = sorted(k for k in set(fa) | set(fb) if fa.get(k) != fb.get(k))
flag('D4', f'Formulas ({len(fb)}): only BAS Summary B19:E19, B22, B29 and Cover F12 differ from v3.20',
     changed in (sorted([(B, 'B19'), (B, 'C19'), (B, 'D19'), (B, 'E19'), (B, 'B22'), (B, 'B29'), (CV, 'F12')]),
                 sorted([(B, 'B19'), (B, 'C19'), (B, 'D19'), (B, 'E19'), (B, 'B22'), (B, 'B29'), (B, 'C33'), (CV, 'F12')])), changed)  # v3.23: + C33
OLD_NUM = 'SUMPRODUCT(--ISNUMBER($B$17:$E$18))-COUNTIF($B$17:$E$18,">="&FY_START)'
NEW_NUM = ('SUMPRODUCT(--ISNUMBER($B$17:$E$17))-COUNTIF($B$17:$E$17,">="&FY_START)'
           '+SUMPRODUCT(--ISNUMBER($B$18:$E$18))-COUNTIF($B$18:$E$18,">="&DATE(2020,1,1))')
def undo322(k, x):   # v3.22: remove the paid-not-lodged change so D5 still checks the v3.21 change alone
    P = 'AND(ISNUMBER({q}18),{q}18>=DATE(2020,1,1))'
    for q in 'BCDE':
        Pq = P.format(q=q)
        x = x.replace(f'IF({Pq},IF(AND(ISNUMBER({q}17),{q}17>=FY_START),"Paid",IF(TODAY()>{q}7,"Paid, not lodged: due date '
                      f'passed",IF({q}7-TODAY()<=21,"Paid, not lodged: due soon","Paid, not lodged"))),', f'IF({Pq},"Paid",')
        x = x.replace(f'+IFERROR(--AND(GST_REG<>"No",{Pq},ISBLANK({q}17),OR({q}8<>0,{q}12<>0),TODAY()>{q}7),0)', '')
        x = x.replace(f'+IFERROR(--AND(GST_REG<>"No",ISBLANK({q}17),OR(ISBLANK({q}18),{Pq}),OR({q}8<>0,{q}12<>0),'   # v3.23
                      f'TODAY()>{q}7),0)', '')
    for n, q in enumerate('BCDE', 1):
        S = f"'BAS Summary'!{q}"
        x = x.replace(f'"Q{n} BAS"&IF(AND(ISNUMBER({S}18),{S}18>=DATE(2020,1,1))," paid, not lodged","")&" · "&TEXT(',
                      f'"Q{n} BAS · "&TEXT(')
    return x
fb = {k: undo322(k, x) for k, x in fb.items()}   # v3.22
same = lambda k, a, b: fb[k] == fa[k].replace(a, b)
flag('D5', 'Each changed formula = v3.20 with only the Paid on floor swapped (Lodged on keeps FY_START)',
     same((B, 'B29'), OLD_NUM, NEW_NUM)
     and same((B, 'B22'), '(B18:E18>=FY_START)', '(B18:E18>=DATE(2020,1,1))')
     and all(same((B, f'{q}19'), f'{q}18>=FY_START', f'{q}18>=DATE(2020,1,1)') for q in 'BCDE')
     and fb[(CV, 'F12')] == re.sub(r"('BAS Summary'![B-E]18)>=FY_START", r'\1>=DATE(2020,1,1)', fa[(CV, 'F12')])
     and not re.search(r"[B-E]18>=FY_START", fb[(CV, 'F12')]) and fb[(CV, 'F12')].count('17>=FY_START') == 8,
     [k for k in changed])

# ---- R/V: version 3.21 and wording
VER = r'3\.(?:2[1-9])'   # v3.22: 3.21 or later
FOOT = 'Version 3.21 · Rules checked 1–7 Dec 2026 · Self-use tool, general information only · Not a registered tax or BAS agent'
TABS = ('Start Here', 'Settings', 'Income', 'Expenses', 'BAS Summary', 'Example', 'Rules & Sources')
flag('R1', 'Print footer "Version 3.21 · Rules checked 1–7 Dec 2026 · ..." on all 7 printed tabs; Cover has none',
     all(re.fullmatch(re.escape(FOOT).replace('3\\.21', VER).replace('1–7', '1–1?7'), wb[t].oddFooter.center.text or '') for t in TABS)  # v3.22
     and cv.oddFooter.center.text is None,
     [wb[t].oddFooter.center.text for t in TABS][:2])
def texts(ws):
    return {c.coordinate: c.value for row in ws.iter_rows() for c in row if isinstance(c.value, str)}
stale = [(s_, c) for s_ in wb.sheetnames for c, t in texts(wb[s_]).items()
         if re.search(r'Version 3\.20\b|· v3\.20\b|2028', t) and not (s_ == 'Rules & Sources' and wb[s_][c].row >= 31)]
flag('V-1', 'Version 3.21 on the Cover, Start Here B3 and last line, Rules & Sources edition and test-log header; no '
     '3.20 or 2028 left on show',
     re.fullmatch(f'FY2026-27 · 1 Jul 2026 to 30 Jun 2027 · v{VER}', cv['B7'].value) and re.match(f'Version {VER}  ·', sh['B3'].value)  # v3.22
     and re.fullmatch(f'FY2026-27 · Version {VER} · Rules checked 1–1?7 December 2026', sh[f'B{sh.max_row}'].value)  # v3.22; v3.24: 1–17
     and re.match(f'Edition: Version {VER}, rules checked 1–1?7 December 2026\\.', rs['A25'].value)  # v3.22; v3.24: 1–17
     and any(re.fullmatch(f'v{VER} test log: hand-worked result \\(all PASS, recalculated \\d+ Dec 2026\\)', rs[f'B{r}'].value or '') for r in range(50, 70))  # v3.22
     and not stale, stale)
log = {rs[f'A{r}'].value: rs[f'B{r}'].value for r in range(50, rs.max_row + 1)}
flag('V-2', 'History: 3.21 (12 December 2026) above 3.20; V21 row before "Random"; V20 row no longer says a pre-July '
     'date flags in Paid on',
     any(rs[f'A{r}'].value == '3.21' and rs[f'F{r}'].value == '12 December 2026' and rs[f'A{r + 1}'].value == '3.20'
         and 'early payment' in rs[f'B{r}'].value for r in range(31, 40))   # v3.22: a newer row may sit above (v3.24: row 34)
     and any(str(k).startswith('V21 ') for k in log) and rs[f'A{rs.max_row}'].value == 'Random'   # v3.22
     and 'a date before 1 Jul 2026 in each Lodged on cell' in log.get('V20 1–36', '')
     and 'a date before 1 Jul 2026 in each of B17:E18' not in log.get('V20 1–36', ''), rs['B31'].value)
flag('V-3', 'A29 names a Lodged on date before 1 Jul 2026 and a Paid on date before 1 Jan 2020, and says an early '
     'payment counts; G18 note says an early payment counts',
     'a Lodged on date before 1 Jul 2026' in bs['A29'].value and 'a Paid on date before 1 Jan 2020' in bs['A29'].value
     and 'an early payment counts as paid' in bs['A29'].value and bs.row_dimensions[29].height >= 108   # v3.22: taller (136) for the added sentence
     and 'date before 1 Jul 2026 in Lodged on / Paid on' not in bs['A29'].value
     and 'An early payment made before the quarter counts too' in bs['G18'].value, bs['A29'].value)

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
files = sorted(f for f in os.listdir(RUN + 'calc') if f.startswith('v21_'))
e21 = [(f, x) for f in files for x in errs(openpyxl.load_workbook(RUN + 'calc/' + f, data_only=True))]
flag('C-1', f'Control: {len(files)} recalculated v21 files (expected 30), no error values in any, nor in the tracker',
     len(files) == 30 and not e21 and not errs(cached), (len(files), e21[:5]))
print('RESULT', sum(ok for _, ok in res), '/', len(res))
