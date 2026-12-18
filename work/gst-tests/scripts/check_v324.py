# Checks v3.24 (Tax & Compliance, Fair Go BAS due-date check, 17 Dec 2026: 8 tracker fixes) on the files built by
# build_v324.py, each recalculated at six fixed "today" dates. Every expected value is hand-worked, not read back from
# the sheet. Q2 2026-27 standard date Sun 28 Feb 2027 -> Mon 1 Mar 2027 (weekend) -> Tue 2 Mar 2027 (Mon 1 Mar is WA
# Labour Day, a whole-state public holiday; ATO weekends/public holidays page, 2027 table). Q1 Wed 28 Oct 2026, Q3 Wed
# 28 Apr 2027, Q4 Wed 28 Jul 2027 unchanged.
#   Q   Q2 sale $2,200 (G1 2,200, 1A 200), Q1 lodged and paid. Status by date (21-day "due soon" window, due date itself
#       not passed): 2 Dec 2026 and 8 Feb 2027 (22 days) "Upcoming"; 9 Feb (21 days), 1 Mar and 2 Mar "Due soon";
#       3 Mar "Due date passed" and 1 issue. Paid-not-lodged, lodged-not-paid and both-done follow the same date.
#       Cover "Next due" names Tue 2 Mar 2027; on 2 Mar no "due date passed"; on 3 Mar it says so.
#       On v3.23 (1 Mar) these bite: 8 Feb reads "Due soon", 2 Mar reads "Due date passed" with 1 issue.
#   X   The 8 fixes as text in the shipped file (exact strings from the Tax & Compliance page).
#   D   Formulas: none differs from v3.23 (the fix is one date cell and wording).
#   R/V Rules range "1–17 Dec" = real min–max of the As-at dates (F16/F17 now 17 Dec) everywhere it is stated;
#       Version 3.24 on every printed tab and edition line; history row; V24 row; E13 and V19 test-log rows.
#   K/C Every formula cached, cached C7 = 2 Mar 2027; no error values in the tracker or in any v24 file at any date.
import openpyxl, os, re, zipfile, datetime as dt
import xml.etree.ElementTree as ET
RUN = os.environ['GST_RUN'] + '/v24/'
TRK = os.environ['GST_TRACKER']
HERE = os.path.dirname(os.path.abspath(__file__))
PREV_FILE = os.path.normpath(os.path.join(HERE, '..', '..', 'store-assets', 'for-curtis',
                                          'Sole-Trader GST & BAS Tracker FY2026-27 v3.23.xlsx'))
DATES = ('2026-12-02', '2027-02-08', '2027-02-09', '2027-03-01', '2027-03-02', '2027-03-03')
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
B, CV, ST = 'BAS Summary', 'Cover', 'Settings'
Q2 = 'Tue 2 Mar 2027'
CLEAR = 'All clear'
LATE = 'BAS past due, not lodged: Q2 (see row 19)'
PL, PP = ' · due date passed – lodge when ready', ' · due date passed – pay when ready'
DUE = [dt.datetime(2026, 10, 28), dt.datetime(2027, 3, 2), dt.datetime(2027, 4, 28), dt.datetime(2027, 7, 28)]
def dates(f): return [(f, B, f'{q}7', x) for q, x in zip('BCDE', DUE)]

# ---- Q: Q2 status, Checks and Cover by date (hand-worked)
UP, SOON, PASSED = 'Upcoming', 'Due soon', 'Due date passed'
#            2 Dec 2026       8 Feb 2027      9 Feb 2027      1 Mar 2027      2 Mar 2027      3 Mar 2027
PLAN = {
    'v24_q2_none': (
        [UP, UP, SOON, SOON, SOON, PASSED], 200,
        ['Q2 BAS · ' + Q2] * 5 + ['Q2 BAS · ' + Q2 + PL], True),
    'v24_q2_pnl': (
        ['Paid, not lodged'] * 2 + ['Paid, not lodged: due soon'] * 3 + ['Paid, not lodged: due date passed'], 0,
        ['Q2 BAS paid, not lodged · ' + Q2] * 5 + ['Q2 BAS paid, not lodged · ' + Q2 + PL], True),
    'v24_q2_lnp': (
        ['Lodged, not paid'] * 6, 200,
        ['Q2 BAS lodged – payment due ' + Q2] * 5 + ['Q2 BAS lodged – payment due ' + Q2 + PP], False),
    'v24_q2_both': (['Paid'] * 6, 0, ['Q3 BAS · Wed 28 Apr 2027'] * 6, False),
}
for f, (status, keep, cover, counts) in PLAN.items():
    for k, d in enumerate(DATES):
        n = 1 if counts and d == '2027-03-03' else 0
        case(f'Q-{f[7:]}-{d}', f'{f} at {d}: C19 "{status[k]}", {n} issue(s), keep aside {keep}, Cover "{cover[k]}"', d,
             [(f, B, 'C19', status[k]), (f, B, 'B33', n), (f, B, 'B29', n), (f, B, 'C33', LATE if n else CLEAR),
              (f, B, 'B22', keep), (f, CV, 'F12', cover[k]), (f, B, 'B19', 'Paid'),
              (f, B, 'C8', 2200), (f, B, 'C11', 200)] + dates(f))
case('Q-blank', 'Blank file at 2 Mar 2027: due dates shown (C7 2 Mar 2027), Cover "No entries yet", 0 issues', '2027-03-02',
     dates('v24_blank') + [('v24_blank', CV, 'F12', 'No entries yet – add your first sale or purchase to start'),
                           ('v24_blank', B, 'B33', 0)])

# ---- X: the 8 fixes in the shipped file
wb = openpyxl.load_workbook(TRK)
cached = openpyxl.load_workbook(TRK, data_only=True)
st, bs, ex, rs, cv, sh = wb[ST], wb[B], wb['Example'], wb['Rules & Sources'], wb[CV], wb['Start Here']
flag('X1', 'Settings E17 = Tue 2 Mar 2027, dd/mm/yyyy; E16, E18, E19 unchanged (28 Oct 2026, 28 Apr 2027, 28 Jul 2027)',
     st['E17'].value == DUE[1] and st['E17'].value.strftime('%a') == 'Tue' and st['E17'].number_format == 'dd/mm/yyyy'
     and [st[f'E{r}'].value for r in (16, 18, 19)] == [DUE[0], DUE[2], DUE[3]] and st['F17'].value == 'No extra time (already extended)',
     (st['E17'].value, st['E17'].number_format))
flag('X2', 'Settings B20: "Q2 gets no extra time: it already has a one-month extension. Its date is Tue 2 Mar 2027 (28 Feb is '
     'a Sunday and Mon 1 Mar is WA Labour Day)."',
     st['B20'].value.endswith('Q2 gets no extra time: it already has a one-month extension. Its date is Tue 2 Mar 2027 '
                              '(28 Feb is a Sunday and Mon 1 Mar is WA Labour Day).'), st['B20'].value)
flag('X3', 'BAS Summary G7 ends "(Q2: no extra time; due Tue 2 Mar 2027)"',
     bs['G7'].value.endswith('(Q2: no extra time; due Tue 2 Mar 2027)'), bs['G7'].value)
flag('X4', 'Example C33 "Lodge by Tue 2 Mar 2027 (no online extension for Q2). ..."',
     ex['C33'].value.startswith('Lodge by Tue 2 Mar 2027 (no online extension for Q2).'), ex['C33'].value)
S3 = ('https://www.ato.gov.au/tax-and-super-professionals/for-tax-professionals/prepare-and-lodge/registered-agent-lodgment-'
      'program/lodgment-and-payment-dates-on-weekends-or-public-holidays')
flag('X5', 'Rules & Sources B16 Tue 2 Mar 2027 with the WA Labour Day reason; S3 in D16 and E16; F16 17 December 2026',
     rs['B16'].value == 'Wed 28 Oct 2026 · Tue 2 Mar 2027 (28 Feb is a Sunday; Mon 1 Mar is WA Labour Day, a whole-state '
     'holiday, so the next business day applies Australia-wide) · Wed 28 Apr 2027 · Wed 28 Jul 2027'
     and rs['D16'].value.endswith('; ATO: Lodgment and payment dates on weekends or public holidays')
     and rs['E16'].value.split(' ; ')[-1] == S3 and rs['F16'].value == '17 December 2026', (rs['B16'].value, rs['D16'].value))
log = {rs[f'A{r}'].value: rs[f'B{r}'].value for r in range(31, rs.max_row + 1)}
flag('X6', 'Test log E13: Cover "Next due" retested at 2 Dec 2026, 2 Mar 2027 and 3 Mar 2027; Q2 overdue on 3 Mar',
     log.get('E13 1–8', '').startswith('Cover "Next due" at 2 Dec 2026, 2 Mar 2027 and 3 Mar 2027: Q1 overdue; Q2 due Tue 2 '
                                       'Mar 2027 shown on the day; Q2 overdue on 3 Mar;'), log.get('E13 1–8'))
flag('X7', 'Test log V19: "Q2 BAS · Tue 2 Mar 2027"', 'Q2 BAS · Tue 2 Mar 2027' in log.get('V19 1–6', '')
     and 'Mon 1 Mar' not in log.get('V19 1–6', ''), log.get('V19 1–6'))
flag('X8', 'Settings B21 "A due date on a weekend, or on a public holiday for a whole state or territory anywhere in '
     'Australia, moves to the next business day"; Rules & Sources row 17 cites the two-week concession terms page (S2)',
     'A due date on a weekend, or on a public holiday for a whole state or territory anywhere in Australia, moves to the '
     'next business day.' in st['B21'].value
     and rs['D17'].value == 'ATO: Two week lodgment concession: terms and conditions'
     and rs['E17'].value.endswith('/two-week-lodgment-concession-terms-and-conditions') and rs['F17'].value == '17 December 2026',
     (st['B21'].value, rs['D17'].value))
def texts(ws):
    return {c.coordinate: c.value for row in ws.iter_rows() for c in row if isinstance(c.value, str)}
old = [(s_, c) for s_ in wb.sheetnames for c, t in texts(wb[s_]).items()
       if re.search(r'Mon 1 Mar 2027|1 Mar already|1 March 2027', t) and not (s_ == 'Rules & Sources' and wb[s_][c].row >= 31
                                                                             and wb[s_][f'A{wb[s_][c].row}'].value not in ('E13 1–8', 'V19 1–6', 'V24 1–42'))]
flag('X-sweep', 'No "Mon 1 Mar 2027" left on show (version-history rows of earlier versions excepted)', not old, old)

# ---- D: formulas against v3.23
prev = openpyxl.load_workbook(PREV_FILE)
def formulas(w):
    return {(ws.title, c.coordinate): c.value for ws in w for row in ws.iter_rows() for c in row
            if isinstance(c.value, str) and c.value.startswith('=')}
fa, fb = formulas(prev), formulas(wb)
changed = sorted(k for k in set(fa) | set(fb) if fa.get(k) != fb.get(k))
flag('D1', f'Formulas ({len(fb)}): none differs from v3.23', not changed and len(fb) == len(fa), changed[:5])
flag('D2', 'BAS Summary C7 still reads Settings E17 (INDEX(Settings!$E$16:$E$19,2))',
     bs['C7'].value == '=INDEX(Settings!$E$16:$E$19,2)', bs['C7'].value)

# ---- R/V: version 3.24
FOOT = 'Version 3.24 · Rules checked 1–17 Dec 2026 · Self-use tool, general information only · Not a registered tax or BAS agent'
TABS = ('Start Here', 'Settings', 'Income', 'Expenses', 'BAS Summary', 'Example', 'Rules & Sources')
flag('R1', 'Print footer "Version 3.24 · ..." on all 7 printed tabs; Cover has none',
     all(wb[t].oddFooter.center.text == FOOT for t in TABS) and cv.oddFooter.center.text is None,
     [wb[t].oddFooter.center.text for t in TABS][:2])
asat = [int(rs[f'F{r}'].value.split()[0]) for r in range(5, 25)]
rng = [(s_, c) for s_ in wb.sheetnames for c, t in texts(wb[s_]).items()
       if re.search(r'1–\d+ Dec', t) and not (s_ == 'Rules & Sources' and wb[s_][c].row >= 31)]
flag('R2', 'As-at dates on Rules & Sources rows 5-24 run 1 to 17 December 2026, and every stated range (8 cells: Start Here '
     'B3, B43, B60, last line; BAS Summary A47; Rules & Sources A2, A25, A26) says "1–17 Dec"',
     (min(asat), max(asat)) == (1, 17) and len(rng) == 8
     and all('1–17 Dec' in texts(wb[s_])[c] and '1–7 Dec' not in texts(wb[s_])[c] for s_, c in rng), (asat, rng))
stale = [(s_, c) for s_ in wb.sheetnames for c, t in texts(wb[s_]).items()
         if re.search(r'Version 3\.23\b|· v3\.23\b', t) and not (s_ == 'Rules & Sources' and wb[s_][c].row >= 31)]
flag('V-1', 'Version 3.24 on the Cover, Start Here B3 and last line, Rules & Sources edition and test-log header; no 3.23 '
     'left on show',
     cv['B7'].value == 'FY2026-27 · 1 Jul 2026 to 30 Jun 2027 · v3.24' and sh['B3'].value.startswith('Version 3.24  ·')
     and sh[f'B{sh.max_row}'].value == 'FY2026-27 · Version 3.24 · Rules checked 1–17 December 2026'
     and rs['A25'].value.startswith('Edition: Version 3.24, rules checked 1–17 December 2026.')
     and any(rs[f'B{r}'].value == 'v3.24 test log: hand-worked result (all PASS, recalculated 18 Dec 2026)' for r in range(50, 70))
     and not stale, stale)
flag('V-2', 'History: 3.24 (18 December 2026) above 3.23 and names Tue 2 Mar 2027 and WA Labour Day; V24 row before "Random"',
     rs['A31'].value == '3.24' and rs['F31'].value == '18 December 2026' and rs['A32'].value == '3.23'
     and 'Tue 2 Mar 2027' in rs['B31'].value and 'WA Labour Day' in rs['B31'].value
     and rs[f'A{rs.max_row - 1}'].value == 'V24 1–42' and rs[f'A{rs.max_row}'].value == 'Random', rs['B31'].value)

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
flag('K1', f'Every formula ({total}) cached; cached BAS Summary C7 = 2 Mar 2027; fullCalcOnLoad on; creator Fair Go Admin Co.',
     total > 5000 and missing == 0 and cached[B]['C7'].value == DUE[1] and wb.calculation.fullCalcOnLoad
     and wb.properties.creator == 'Fair Go Admin Co.', (total, missing, cached[B]['C7'].value))
ERR = ('#REF!', '#VALUE!', '#NAME?', '#DIV/0!', '#N/A', '#NUM!', '#NULL!', 'Err:')
def errs(w): return [(ws.title, c, t) for ws in w for c, t in texts(ws).items() if t.startswith(ERR)]
files = [(d, f) for d in DATES for f in sorted(os.listdir(f'{RUN}calc_{d}')) if f.startswith('v24_')] \
    if all(os.path.isdir(f'{RUN}calc_{d}') for d in DATES) else []
e24 = [(d, f, x) for d, f in files for x in errs(openpyxl.load_workbook(f'{RUN}calc_{d}/{f}', data_only=True))]
flag('C-1', f'Control: {len(files)} recalculated v24 files (5 files x 6 dates = 30), no error values in any, nor in the tracker',
     len(files) == 30 and not e24 and not errs(cached), (len(files), e24[:5]))
print('RESULT', sum(ok for _, ok in res), '/', len(res))
