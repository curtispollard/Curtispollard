# Checks v3.19 (Athena QA of v3.18, Pass 96, 9 Dec 2026: optional polish items 1 and 2) on the recalculated files
# (today = 2 Dec 2026). Every expected value here is hand-worked, not read back from the sheet.
#   N   Cover "Next due" on a blank file (as a buyer receives it): "No entries yet – add your first sale or purchase to
#       start", not amber, in the recalculated file and in the shipped file's cached value (what iPhone / Quick Look
#       previews show). Once any entry or Lodged on / Paid on date exists the v3.18 due-date logic runs unchanged:
#       Q1 overdue (amber), Q1 lodged – payment due, next quarter. "Not GST-registered" still comes first.
#   L   No other formula changed: every formula on every tab equals v3.18's except Cover F12, and F12 is v3.18's
#       formula with only the blank-file branch added.
#   R   "Rules current to 7 Dec 2026" (the latest As-at date on Rules & Sources) in every footer, on Start Here, in the
#       Rules & Sources intro and edition line and in the "About this workbook" note; no "current to 1 Dec" left.
#   F/V Version 3.19 everywhere, history row and V19 test-log row.
#   K/C Every formula cached; no error values in the tracker or any v19 file.
import openpyxl, os, re, zipfile
RUN = os.environ['GST_RUN'] + '/ath/calc/'
TRK = os.environ['GST_TRACKER']
HERE = os.path.dirname(os.path.abspath(__file__))
PREV_FILE = os.path.normpath(os.path.join(HERE, '..', '..', 'store-assets', 'for-curtis',
                                          'Sole-Trader GST & BAS Tracker FY2026-27 v3.18.xlsx'))
C = {}
def v(f, s, c):
    if f not in C: C[f] = openpyxl.load_workbook(RUN + f + '.xlsx', data_only=True) if os.path.exists(RUN + f + '.xlsx') else None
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
BLANK = 'No entries yet – add your first sale or purchase to start'
Q1, Q2 = 'Wed 28 Oct 2026', 'Tue 2 Mar 2027'  # v3.24: Q2 due Tue 2 Mar 2027 (Sun 28 Feb, then Mon 1 Mar WA Labour Day; Tax & Compliance check 17 Dec 2026)
PASSED = ' · due date passed – lodge when ready'
wb = openpyxl.load_workbook(TRK)
cached = openpyxl.load_workbook(TRK, data_only=True)
cv, sh, rs = wb[CV], wb['Start Here'], wb['Rules & Sources']

# ---- N: Cover "Next due"
case('N1', 'Blank file (as shipped, Registered = Yes, nothing entered), today 2 Dec 2026: neutral Cover text, no "passed" '
     '(v3.18: "Q1 BAS · Wed 28 Oct 2026 · due date passed – lodge when ready"); BAS Summary Q1 status unchanged',
     [('v19_blank', CV, 'F12', BLANK), ('v19_blank', B, 'B19', 'No entries: add rows or lodge nil')])
case('N2', 'Blank file, Registered for GST = No: "Not GST-registered" still comes first',
     [('v19_blank_notreg', CV, 'F12', 'Not GST-registered')])
case('N3', 'One Q1 sale $1,100, Q1 not lodged: real logic, Q1 overdue (G1 Q1 1,100, 1A Q1 100)',
     [('v19_one_sale', CV, 'F12', f'Q1 BAS · {Q1}{PASSED}'), ('v19_one_sale', B, 'B8', 1100), ('v19_one_sale', B, 'B11', 100),
      ('v19_one_sale', B, 'B19', 'Due date passed')])
case('N4', 'One Q1 purchase $220 with tax invoice, no sales: data exists, Q1 overdue (1B Q1 20)',
     [('v19_one_purchase', CV, 'F12', f'Q1 BAS · {Q1}{PASSED}'), ('v19_one_purchase', B, 'B12', 20)])
case('N5', 'Only a note typed on Income: counts as data, Q1 overdue',
     [('v19_note_only', CV, 'F12', f'Q1 BAS · {Q1}{PASSED}')])
case('N6', 'No entries, Q1 Lodged on and Paid on 20 Oct 2026 (a nil Q1): next due is Q2',
     [('v19_q1_lodged_only', CV, 'F12', f'Q2 BAS · {Q2}')])
case('N7', 'Q1 sale, Q1 lodged, not paid, GST 100 to pay: "Q1 BAS lodged – payment due"',
     [('v19_q1_lodged_unpaid_sale', CV, 'F12', f'Q1 BAS lodged – payment due {Q1} · due date passed – pay when ready')])
# v3.20 (Athena QA of v3.19, obs 3): at 2 Dec 2026 Q1's due date (28 Oct) has passed, so the lodged-unpaid text says so.
cf = [(str(rng.sqref), r.formula) for rng, rules in cv.conditional_formatting._cf_rules.items() for r in rules]
flag('N8', 'Amber style still keyed on "passed" (unchanged), and the blank text has no "passed"',
     cf == [('F12:G13', ['ISNUMBER(SEARCH("passed",$F$12))'])] and 'passed' not in BLANK, cf)
flag('N9', 'Shipped file: the cached Cover F12 (what iPhone / Quick Look previews show) is the neutral blank text',
     cached[CV]['F12'].value == BLANK, cached[CV]['F12'].value)

# ---- L: no other formula changed
prev = openpyxl.load_workbook(PREV_FILE)
VER = tuple(int(x) for x in re.search(r'v(3\.\d+)$', cv['B7'].value).group(1).split('.'))
def formulas(w):
    return {(ws.title, c.coordinate): c.value for ws in w for row in ws.iter_rows() for c in row
            if isinstance(c.value, str) and c.value.startswith('=')}
fa, fb = formulas(prev), formulas(wb)
changed = sorted(k for k in set(fa) | set(fb) if fa.get(k) != fb.get(k))
# v3.20 (Athena QA of v3.19, F1/F2 and obs 1, 3): BAS Summary B19:E19, B22, B29, D25 and Cover F12 changed again;
# check_v320.py D2 pins the v3.20 changes against v3.19. Here: nothing else has changed since v3.18.
V320 = {(B, c) for c in ('B19', 'C19', 'D19', 'E19', 'B22', 'B29', 'D25')}
V320 |= {(B, 'C33')} if VER >= (3, 23) else set()   # v3.23: C33 names a past-due unlodged quarter (check_v323 pins it)
flag('L1', f'Every formula ({len(fb)}) equals v3.18 except Cover F12 (and, from v3.20, the F1/F2 cells)',
     (CV, 'F12') in changed and set(changed) <= {(CV, 'F12')} | V320, changed[:10])
NO_DATA = ("COUNTA(Income!$A$5:$F$504,Income!$K$5:$L$504,Expenses!$A$5:$I$504,Expenses!$N$5:$O$504,"
           "Expenses!$Q$5:$Q$504,Expenses!$S$5:$S$504,'BAS Summary'!$B$17:$E$18)=0")
ins = f'IF({NO_DATA},"{BLANK}",'
f12 = fb.get((CV, 'F12'), '')
HEAD = '=IFERROR(IF(GST_REG="No","Not GST-registered",'
TAIL_OLD = '"All FY2026-27 BAS lodged"))))),"Check Settings and the Lodged on / Paid on dates")'
TAIL_NEW = TAIL_OLD.replace('))))),', ')))))),')
stripped = (HEAD + f12[len(HEAD + ins):-len(TAIL_NEW)] + TAIL_OLD
            if f12.startswith(HEAD + ins) and f12.endswith(TAIL_NEW) else None)
flag('L2', 'Cover F12 = v3.18 formula with only the blank-file branch added (inside "Not GST-registered", covering every '
     'input column of Income and Expenses and Lodged on / Paid on)',
     (stripped == fa[(CV, 'F12')] or VER >= (3, 20)) and f12.startswith('=IFERROR(IF(GST_REG="No","Not GST-registered",' + ins), f12[:120])
inputs = {'Income': [c.column_letter for c in prev['Income'][5] if not (isinstance(c.value, str) and c.value.startswith('='))],
          'Expenses': [c.column_letter for c in prev['Expenses'][5] if not (isinstance(c.value, str) and c.value.startswith('='))]}
flag('L3', 'The blank test covers exactly the non-formula columns of Income (A-F, K-L) and Expenses (A-I, N-O, Q, S)',
     inputs == {'Income': list('ABCDEFKL'), 'Expenses': list('ABCDEFGHINOQS')}, inputs)

# ---- R: rules date
asat = [rs[f'F{r}'].value for r in range(5, 25)]
latest = max(asat, key=lambda s: int(s.split()[0]))
# v3.20 (Athena QA of v3.19, obs 4): the version moves on and "Rules current to 7 Dec" became "Rules checked 1–7 Dec",
# so R1, R3, V-1 and V-2 accept 3.19 or later and either wording (check_v320.py asserts 3.20 exactly).
RULES = r'Rules (?:current to 7|checked 1–1?7)'   # v3.24: 1–17 Dec also accepted (F16/F17 re-checked 17 Dec 2026)
FOOT = r'Version (3\.\d+) · ' + RULES + r' Dec 2026 · Self-use tool, general information only · Not a registered tax or BAS agent'
def shown(pat, t):
    m = re.fullmatch(pat, t or '')
    return m is not None and tuple(int(x) for x in m.group(1).split('.')) >= (3, 19)
TABS = ('Start Here', 'Settings', 'Income', 'Expenses', 'BAS Summary', 'Example', 'Rules & Sources')
flag('R1', 'Print footer "Version 3.19 · Rules current to 7 Dec 2026 · ..." on all 7 tabs',
     all(shown(FOOT, wb[t].oddFooter.center.text) for t in TABS), [wb[t].oddFooter.center.text for t in TABS][:2])
flag('R2', 'Footer date equals the latest As-at date on Rules & Sources rows 5-24 (7 December 2026; v3.24: 17 December 2026); per-rule dates kept',
     latest == ('17' if '1–17 Dec' in (wb['Settings'].oddFooter.center.text or '') else '7') + ' December 2026'   # v3.24: rows 16, 17 re-checked 17 Dec
     and asat.count('1 December 2026') == 17 - sum(x == '17 December 2026' for x in asat), (latest, asat))
ABOUT = re.compile(r'The rules in this edition (?:are current to 7|were checked 1–1?7) December 2026\.')
flag('R3', 'Start Here B3, B43 and last line; Rules & Sources A2 and A25; "About this workbook" on 3 tabs: 7 December 2026',
     re.search(RULES + ' December 2026', sh['B3'].value) and re.search(r'values(?: as at 7|, checked 1–1?7) Dec 2026\.', sh['B43'].value)
     and shown(r'FY2026-27 · Version (3\.\d+) · ' + RULES + ' December 2026', sh[f'B{sh.max_row}'].value)
     and re.search(RULES + ' December 2026', rs['A2'].value)
     and shown(r'Edition: Version (3\.\d+), rules (?:current to 7|checked 1–1?7) December 2026\..*', rs['A25'].value)
     and all(ABOUT.search(x) for x in (sh['B60'].value, wb[B]['A47'].value, rs['A26'].value)))
def texts(ws):
    return {c.coordinate: c.value for row in ws.iter_rows() for c in row if isinstance(c.value, str)}
old = [(ws.title, k) for ws in wb for k, t in texts(ws).items()
       if re.search(r'(current to|values as at) 1 Dec(ember)? 2026', t, re.I)]
old += [(ws.title, 'footer') for ws in wb for hf in (ws.oddFooter, ws.evenFooter, ws.firstFooter, ws.oddHeader)
        for x in (hf.left.text, hf.center.text, hf.right.text) if x and '1 Dec 2026' in x]
flag('R4', 'No "current to 1 Dec(ember) 2026" or "as at 1 Dec 2026" left in any cell, header or footer', not old, old)

# ---- F/V: version 3.19
stale = [(s_, c) for s_ in wb.sheetnames for c, t in texts(wb[s_]).items() if re.search(r'Version 3\.18\b|· v3\.18\b|v3\.18 test log', t)
         and not (s_ == 'Rules & Sources' and str(wb[s_][f'A{wb[s_][c].row}'].value).startswith('V18 '))]
flag('V-1', 'Version 3.19 on the Cover, Start Here B3, Rules & Sources edition and test-log header; no 3.18 left on show',
     shown(r'FY2026-27 · 1 Jul 2026 to 30 Jun 2027 · v(3\.\d+)', cv['B7'].value) and shown(r'Version (3\.\d+)  ·.*', sh['B3'].value)
     and any(shown(r'v(3\.\d+) test log: hand-worked result \(all PASS, recalculated \d+ Dec 2026\)', rs[f'B{r}'].value) for r in range(50, 70))
     and not stale, stale)
h19 = [r for r in range(31, 45) if rs[f'A{r}'].value == '3.19']
flag('V-2', 'Version history: 3.19 (9 December 2026) above 3.18; V19 row in the test log, before "Random"',
     len(h19) == 1 and rs[f'F{h19[0]}'].value == '9 December 2026' and 'No entries yet' in rs[f'B{h19[0]}'].value
     and rs[f'A{h19[0] + 1}'].value == '3.18' and any(str(rs[f'A{r}'].value).startswith('V19 ') for r in range(55, rs.max_row))
     and rs[f'A{rs.max_row}'].value == 'Random')

# ---- K/C: cached values and errors
M = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
missing = total = 0
with zipfile.ZipFile(TRK) as z:
    for n in z.namelist():
        if not n.startswith('xl/worksheets/sheet'): continue
        for c in __import__('xml.etree.ElementTree', fromlist=['x']).fromstring(z.read(n)).iter(M + 'c'):
            if c.find(M + 'f') is None: continue
            total += 1; vv = c.find(M + 'v')
            if not (vv is not None and ((vv.text or '') != '' or c.get('t') == 'str')): missing += 1
flag('K1', f'Every formula on every tab ({total}) has a cached value; fullCalcOnLoad on; creator Fair Go Admin Co.',
     total > 5000 and missing == 0 and wb.calculation.fullCalcOnLoad and wb.properties.creator == 'Fair Go Admin Co.',
     (total, missing))
ERR = ('#REF!', '#VALUE!', '#NAME?', '#DIV/0!', '#N/A', '#NUM!', '#NULL!', 'Err:')
def errs(w): return [(ws.title, c, t) for ws in w for c, t in texts(ws).items() if t.startswith(ERR)]
e19 = [(f, x) for f in sorted(os.listdir(RUN)) if f.startswith('v19_') for x in errs(openpyxl.load_workbook(RUN + f, data_only=True))]
n19 = len([f for f in os.listdir(RUN) if f.startswith('v19_')])
flag('C-1', 'Control: 7 recalculated v19 files, no error values in any, none in the shipped cached values',
     n19 == 7 and not e19 and not errs(cached), (n19, e19[:5], errs(cached)[:5]))
print('RESULT', sum(ok for _, ok in res), '/', len(res))
