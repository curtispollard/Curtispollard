# Checks v3.20 (Athena QA of v3.19, Fix 88/100, 10 Dec 2026: F1, F2; observations 1, 3 and 4) on the recalculated
# files (today = 2 Dec 2026). Every expected value here is hand-worked, not read back from the sheet.
#   F   Athena's repros. Q1 sale $1,100 Taxable on 3 Aug 2026: G1 1,100, 1A 1,100/11 = 100.00, net GST 100.00.
#       F1 "yesterday" in Lodged on: not lodged -> Q1 status "Due date passed" (28 Oct 2026 < 2 Dec 2026), Cover
#       "Q1 BAS · Wed 28 Oct 2026 · due date passed – lodge when ready", keep aside 100.00, Checks 1 issue.
#       F2 Lodged on 20 Oct 2026, "not yet" in Paid on: "Lodged, not paid", keep aside 100.00, Checks 1 issue.
#   S   Sweep: text, TRUE and a date before 1 Jul 2026 in EACH of B17:E18, typed into the shipped dd/mm/yyyy cell.
#       Each = exactly 1 issue, Q1 still "Due date passed", keep aside 100.00, Q2-Q4 "Upcoming" (no data, due
#       1 Mar / 28 Apr / 28 Jul 2027 > 21 days away). Must-pass control: a real date (20 Oct 2026) in each cell
#       = 0 issues, "All clear", and that quarter lodged or paid.
#   E   An error value in Paid on keeps its v3.9 path (1 issue, retype messages), counted once, not twice.
#   O   Obs 1: 60,000 GST-free sale in Nov 2026 = 80% of 75,000 exactly: "At or over 80% of $75,000"; 59,999: under.
#       Obs 3: lodged, unpaid, past the due date: "... payment due Wed 28 Oct 2026 · due date passed – pay when ready".
#   D   Stop alert on the B17:E18 date validation; only the intended formulas changed vs v3.19; formulas use only
#       ISNUMBER / ISBLANK / ISERROR / SUMPRODUCT / -- / COUNTIF for the new test.
#   R/V Obs 4: "Rules checked 1–7 Dec 2026" (min and max As-at date) in every footer and edition line; Version 3.20.
#   K/C Every formula cached; no error values in the tracker or any v20 file (other than the typed #N/A).
# v3.21 (Athena re-QA of v3.20, F3): a real Paid on date before 1 Jul 2026 is an early payment and now counts as
# paid (Paid on floor 1 Jan 2020; Lodged on keeps 1 Jul 2026). Changed expectations, each marked 'v3.21' beside it:
# S-early-*18 now expects the real-date control result; D1/D3 accept the per-row rules; R1/R3/V-1/V-2/V-3 accept
# version 3.20 or later. Everything else, incl. every F1/F2 text and TRUE case, is unchanged.
# v3.22 (Athena re-QA of v3.21, obs 1): a real Paid on date with Lodged on blank reads "Paid, not lodged" (": due date
# passed" once due; then 1 issue, Cover "Q1 BAS paid, not lodged"). Changed expectations, each marked 'v3.22' beside it:
# S-early-*18 and S-date-*18 (a Paid on date alone, Lodged on blank); D3 accepts the v3.22 B29 term. Every text, TRUE
# and Lodged on case is unchanged.
# v3.23 (Athena final QA of v3.22, obs 1 and 2): past its due date, a quarter with entries and no Lodged on date counts
# 1 issue whether or not it is paid (Paid on blank or a real date; a bad Paid on cell is already counted once). At
# 2 Dec 2026 Q1 (sale $1,100, due 28 Oct 2026) is such a quarter unless B17 or B18 holds the value under test, so
# every case with B17 and B18 both blank or B18 a real date gets +1 ('late' below), and C33 names the cause:
# 'BAS past due, not lodged: Q1 (see row 19)' when that is the only issue, or 'Rows need attention: see the tabs.
# Also BAS past due, not lodged: Q1' beside a bad cell. Changed expectations are marked 'v3.23'. F1, F2, E1, S-all
# and every bad value in B17 or B18 are unchanged.
import openpyxl, os, re, zipfile
RUN = os.environ['GST_RUN'] + '/ath/'
TRK = os.environ['GST_TRACKER']
HERE = os.path.dirname(os.path.abspath(__file__))
PREV_FILE = os.path.normpath(os.path.join(HERE, '..', '..', 'store-assets', 'for-curtis',
                                          'Sole-Trader GST & BAS Tracker FY2026-27 v3.19.xlsx'))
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
Q1 = 'Wed 28 Oct 2026'
OVERDUE = f'Q1 BAS · {Q1} · due date passed – lodge when ready'
LODGED_UNPAID = f'Q1 BAS lodged – payment due {Q1} · due date passed – pay when ready'
CLEAR, ATTN = 'All clear', 'Rows need attention: see the tabs'
LATE_ONLY, LATE_ALSO = 'BAS past due, not lodged: Q1 (see row 19)', ATTN + '. Also BAS past due, not lodged: Q1'
def issues(f, n, late=0):   # v3.23: late = 1 when Q1 is past due with entries and no Lodged on date
    c33 = CLEAR if n + late == 0 else LATE_ONLY if n == 0 else LATE_ALSO if late else ATTN
    return [(f, B, 'B33', n + late), (f, B, 'C33', c33)]

# ---- F: Athena's two repros, hand-worked
case('F1', 'Athena F1: "yesterday" in Q1 Lodged on, Q1 sale $1,100: not lodged, Q1 overdue on the Cover, keep aside '
     '100.00, 1 issue (v3.19: "Lodged, not paid", "Q1 BAS lodged – payment due", 0 issues, All clear)',
     [('v20_f1', B, 'B8', 1100), ('v20_f1', B, 'B11', 100), ('v20_f1', B, 'B13', 100),
      ('v20_f1', B, 'B19', 'Due date passed'), ('v20_f1', CV, 'F12', OVERDUE), ('v20_f1', B, 'B22', 100),
      ('v20_f1', B, 'B29', 1)] + issues('v20_f1', 1))
case('F2', 'Athena F2: Q1 lodged 20 Oct 2026, "not yet" in Paid on: "Lodged, not paid", keep aside 100.00, 1 issue '
     '(v3.19: "Paid", keep aside 0, Cover moved on to Q2, All clear)',
     [('v20_f2', B, 'B19', 'Lodged, not paid'), ('v20_f2', B, 'B22', 100), ('v20_f2', CV, 'F12', LODGED_UNPAID),
      ('v20_f2', B, 'B29', 1)] + issues('v20_f2', 1))

# ---- S: every cell of B17:E18, text / TRUE / pre-FY date (must block) and a real date (must pass)
UP = 'Upcoming'
def statuses(f, override=None):
    s = {'B19': 'Due date passed', 'C19': UP, 'D19': UP, 'E19': UP}
    s.update(override or {})
    return [(f, B, k, x) for k, x in s.items()]
def pnl_expect(f, q):   # v3.22: Q1 sale, a real Paid on date in {q}18 only, at 2 Dec 2026
    if q == 'B':   # Q1 is past its 28 Oct due date and has entries: 1 issue, Cover names it
        return issues(f, 0, late=1) + statuses(f, {'B19': 'Paid, not lodged: due date passed'}) + [   # v3.23: C33 names Q1
            (f, B, 'B22', 0), (f, CV, 'F12', 'Q1 BAS paid, not lodged · Wed 28 Oct 2026 · due date passed – lodge when ready')]
    return issues(f, 0, late=1) + statuses(f, {f'{q}19': 'Paid, not lodged'}) + [(f, B, 'B22', 100), (f, CV, 'F12', OVERDUE)]   # v3.23: Q1 late, was 0
for cell in ('B17', 'C17', 'D17', 'E17', 'B18', 'C18', 'D18', 'E18'):
    for kind, what in (('txt', 'text "yesterday"'), ('true', 'TRUE'), ('early', 'date 30 Jun 2026 (before FY2026-27)')):
        f = f'v20_{kind}_{cell}'
        if kind == 'early' and cell[1:] == '18':   # v3.21 (F3): an early real payment counts as paid, as the control
            q = cell[0]
            case(f'S-{kind}-{cell}', f'{what} in {cell}: v3.22 early payment counts, Lodged on blank: {q}19 "Paid, not lodged"',
                 pnl_expect(f, q))   # v3.22: was "Paid", 0 issues, Cover Q1 overdue
            continue
        late = 0 if cell in ('B17', 'B18') else 1   # v3.23: the bad cell is not in Q1, so Q1 is also past due, not lodged
        case(f'S-{kind}-{cell}', f'{what} in {cell}: {1 + late} issue(s), no quarter lodged or paid, keep aside 100.00, Cover Q1 overdue',
             issues(f, 1, late) + statuses(f) + [(f, B, 'B22', 100), (f, CV, 'F12', OVERDUE)])
    f, q = f'v20_date_{cell}', cell[0]
    if cell[1:] == '18':   # v3.22: a Paid on date alone (Lodged on blank) reads "Paid, not lodged", counted once past due
        case(f'S-date-{cell}', f'Control: 20 Oct 2026 in {cell}, Lodged on blank: v3.22 {q}19 "Paid, not lodged"', pnl_expect(f, q))
        continue
    st = 'Lodged, not paid' if cell[1:] == '17' else 'Paid'
    keep = 0 if cell == 'B18' else 100
    cover = LODGED_UNPAID if cell == 'B17' else OVERDUE
    late = 0 if cell == 'B17' else 1   # v3.23: Q1 is past due, not lodged, unless B17 (Q1 Lodged on) holds the date
    case(f'S-date-{cell}', f'Control: 20 Oct 2026 in {cell}: {late} issue(s) (Q1 past due, not lodged), {q}19 "{st}", keep aside {keep:.2f}',
         issues(f, 0, late) + statuses(f, {f'{q}19': st}) + [(f, B, 'B22', keep), (f, CV, 'F12', cover)])
case('S-all', 'Control: a real date in all 8 cells: every quarter "Paid", keep aside 0, 0 issues, Cover all lodged',
     issues('v20_all_dates', 0) + [('v20_all_dates', B, f'{q}19', 'Paid') for q in 'BCDE']
     + [('v20_all_dates', B, 'B22', 0), ('v20_all_dates', CV, 'F12', 'All FY2026-27 BAS lodged')])
fmt = {}
for cell in ('B17', 'C17', 'D17', 'E17', 'B18', 'C18', 'D18', 'E18'):
    for kind in ('txt', 'true', 'early', 'date'):
        wbi = openpyxl.load_workbook(f'{RUN}in/v20_{kind}_{cell}.xlsx')
        fmt[(kind, cell)] = (wbi[B][cell].number_format, type(wbi[B][cell].value).__name__)
flag('S-fmt', 'Each bad value sits in the shipped cell format (dd/mm/yyyy): text as str, TRUE as bool, dates as datetime',
     all(nf == 'dd/mm/yyyy' for nf, _ in fmt.values())
     and all(t == {'txt': 'str', 'true': 'bool', 'early': 'datetime', 'date': 'datetime'}[k] for (k, _), (_, t) in fmt.items()),
     fmt)

# ---- E: error value path unchanged and counted once
case('E1', '#N/A in Paid on (Q1 lodged): status and keep aside ask to retype, counted once (1 issue), Cover message',
     [('v20_err_B18', B, 'B19', 'Retype the Lodged on / Paid on date'), ('v20_err_B18', B, 'B22', 'Retype the Paid on dates'),
      ('v20_err_B18', B, 'B29', 1), ('v20_err_B18', CV, 'F12', 'Check Settings and the Lodged on / Paid on dates')]
     + issues('v20_err_B18', 1))

# ---- O: observations 1 and 3
case('O1', 'Obs 1: GST-free sale 60,000 (exactly 0.8 x 75,000) in Nov 2026: "At or over 80%"; 59,999: under',
     [('v20_80pc', B, 'B25', 60000), ('v20_80pc', B, 'D25', 'At or over 80% of $75,000'),
      ('v20_80pc_under', B, 'B25', 59999), ('v20_80pc_under', B, 'D25', 'Under $75,000 on the figures entered')])
case('O3', 'Obs 3: Q1 lodged 20 Oct, unpaid, at 2 Dec 2026 (past 28 Oct): "due date passed – pay when ready"',
     [('v20_date_B17', CV, 'F12', LODGED_UNPAID)])

# ---- D: validation, formula diff, portable functions
wb = openpyxl.load_workbook(TRK)
cached = openpyxl.load_workbook(TRK, data_only=True)
bs, cv, sh, rs = wb[B], wb[CV], wb['Start Here'], wb['Rules & Sources']
dv = [d for d in bs.data_validations.dataValidation if str(d.sqref) in ('B17:E18', 'B17:E17')]  # v3.21: Lodged on has its own rule
flag('D1', 'B17:E18 date validation (1 Jul 2026 – 31 Dec 2028) now shows a Stop alert with a message',
     len(dv) == 1 and dv[0].type == 'date' and dv[0].showErrorMessage and dv[0].errorStyle == 'stop'
     and dv[0].formula1 == 'DATE(2026,7,1)' and 'not a date' in (dv[0].error or ''), dv)  # v3.21: ceiling may rise
prev = openpyxl.load_workbook(PREV_FILE)
def formulas(w):
    return {(ws.title, c.coordinate): c.value for ws in w for row in ws.iter_rows() for c in row
            if isinstance(c.value, str) and c.value.startswith('=')}
fa, fb = formulas(prev), formulas(wb)
changed = sorted(k for k in set(fa) | set(fb) if fa.get(k) != fb.get(k))
flag('D2', f'Formulas ({len(fb)}): only BAS Summary B19:E19, B22, B29, D25 and Cover F12 differ from v3.19',
     changed in (sorted([(B, 'B19'), (B, 'C19'), (B, 'D19'), (B, 'E19'), (B, 'B22'), (B, 'B29'), (B, 'D25'), (CV, 'F12')]),
                 sorted([(B, 'B19'), (B, 'C19'), (B, 'D19'), (B, 'E19'), (B, 'B22'), (B, 'B29'), (B, 'C33'), (B, 'D25'), (CV, 'F12')])),  # v3.23: + C33
     changed)
R = '$B$17:$E$18'
TERM = (f'SUMPRODUCT(--ISERROR({R}))+SUMPRODUCT(--NOT(ISBLANK({R})),--NOT(ISNUMBER({R})),--NOT(ISERROR({R})))'
        f'+SUMPRODUCT(--ISNUMBER({R}))-COUNTIF({R},">="&FY_START)')
TERM_321 = TERM.replace('SUMPRODUCT(--ISNUMBER($B$17:$E$18))-COUNTIF($B$17:$E$18,">="&FY_START)',   # v3.21: per-row floor
                        'SUMPRODUCT(--ISNUMBER($B$17:$E$17))-COUNTIF($B$17:$E$17,">="&FY_START)'
                        '+SUMPRODUCT(--ISNUMBER($B$18:$E$18))-COUNTIF($B$18:$E$18,">="&DATE(2020,1,1))')
TERM_322 = TERM_321 + ''.join(   # v3.22: + paid, Lodged on blank, entries, past due (one per quarter)
    f'+IFERROR(--AND(GST_REG<>"No",AND(ISNUMBER({q}18),{q}18>=DATE(2020,1,1)),ISBLANK({q}17),OR({q}8<>0,{q}12<>0),TODAY()>{q}7),0)'
    for q in 'BCDE')
TERM_323 = TERM_321 + ''.join(   # v3.23: + no Lodged on, Paid on blank or real, entries, past due (one per quarter)
    f'+IFERROR(--AND(GST_REG<>"No",ISBLANK({q}17),OR(ISBLANK({q}18),AND(ISNUMBER({q}18),{q}18>=DATE(2020,1,1))),OR({q}8<>0,{q}12<>0),TODAY()>{q}7),0)'
    for q in 'BCDE')
flag('D3', 'Checks B29 = v3.19 plus the non-date count (ISNUMBER, ISBLANK, ISERROR, SUMPRODUCT, --, COUNTIF only)',
     fb[(B, 'B29')] in (fa[(B, 'B29')].replace(f'SUMPRODUCT(--ISERROR({R}))', T) for T in (TERM, TERM_321, TERM_322, TERM_323)), fb[(B, 'B29')][:200])
flag('D4', 'No "B17=\\"\\"" / "<>\\"\\"" blank tests left on Lodged on / Paid on in row 19, B22 or Cover F12',
     not any(re.search(r'[B-E]1[78](=""|<>"")', fb[k]) for k in changed), [k for k in changed if re.search(r'[B-E]1[78](=""|<>"")', fb[k])])

# ---- R/V: obs 4 and version 3.20
asat = [int(rs[f'F{r}'].value.split()[0]) for r in range(5, 25)]
VER = r'3\.(?:2\d)'   # v3.21: 3.20 or later
FOOT = 'Version 3.20 · Rules checked 1–7 Dec 2026 · Self-use tool, general information only · Not a registered tax or BAS agent'
TABS = ('Start Here', 'Settings', 'Income', 'Expenses', 'BAS Summary', 'Example', 'Rules & Sources')
flag('R1', 'Print footer "Version 3.20 · Rules checked 1–7 Dec 2026 · ..." on all 7 printed tabs; Cover has none',
     all(re.fullmatch(re.escape(FOOT).replace('3\\.20', VER).replace('1–7', '1–1?7'), wb[t].oddFooter.center.text or '') for t in TABS) and cv.oddFooter.center.text is None,  # v3.21: 3.20 or later
     [wb[t].oddFooter.center.text for t in TABS][:2])
flag('R2', '"1–7 Dec" is the real range of the As-at dates on Rules & Sources rows 5-24 (min 1, max 7 December)',
     (min(asat), max(asat)) == (1, 17 if '1–17 Dec' in (wb['Settings'].oddFooter.center.text or '') else 7), asat)   # v3.24: 1–17 Dec once rows 16, 17 were re-checked 17 Dec
ABOUT = re.compile(r'The rules in this edition were checked 1–1?7 December 2026\.')   # v3.24: 1–17 also accepted
flag('R3', 'Start Here B3, B43, last line; Rules & Sources A2, A25; "About this workbook" on 3 tabs: checked 1–7 Dec',
     re.search('Rules checked 1–1?7 December 2026', sh['B3'].value) and re.search(r'checked 1–1?7 Dec 2026\.', sh['B43'].value)   # v3.24
     and re.fullmatch(f'FY2026-27 · Version {VER} · Rules checked 1–1?7 December 2026', sh[f'B{sh.max_row}'].value)  # v3.21; v3.24: 1–17
     and re.search('Rules checked 1–1?7 December 2026', rs['A2'].value)   # v3.24
     and re.match(f'Edition: Version {VER}, rules checked 1–1?7 December 2026\\.', rs['A25'].value)  # v3.21; v3.24: 1–17
     and all(ABOUT.search(x) for x in (sh['B60'].value, bs['A47'].value, rs['A26'].value)))   # v3.24
def texts(ws):
    return {c.coordinate: c.value for row in ws.iter_rows() for c in row if isinstance(c.value, str)}
old = [(ws.title, k) for ws in wb for k, t in texts(ws).items()
       if re.search(r'current to \d|values as at \d', t, re.I) and not (ws.title == 'Rules & Sources' and ws[k].row >= 31)]
flag('R4', 'No "current to <date>" or "values as at <date>" left on show (history rows excepted)', not old, old)
stale = [(s_, c) for s_ in wb.sheetnames for c, t in texts(wb[s_]).items()
         if re.search(r'Version 3\.19\b|· v3\.19\b', t) and not (s_ == 'Rules & Sources' and wb[s_][c].row >= 31)]
flag('V-1', 'Version 3.20 on the Cover, Start Here B3, Rules & Sources edition and test-log header; no 3.19 left on show',
     re.fullmatch(f'FY2026-27 · 1 Jul 2026 to 30 Jun 2027 · v{VER}', cv['B7'].value) and re.match(f'Version {VER}  ·', sh['B3'].value)  # v3.21
     and any(re.fullmatch(f'v{VER} test log: hand-worked result \\(all PASS, recalculated \\d+ Dec 2026\\)', rs[f'B{r}'].value or '') for r in range(50, 70))  # v3.21
     and not stale, stale)
flag('V-2', 'Version history: 3.20 (11 December 2026) above 3.19; V20 row in the test log, before "Random"',
     any(rs[f'A{r}'].value == '3.20' and rs[f'F{r}'].value == '11 December 2026' and rs[f'A{r + 1}'].value == '3.19'
         for r in range(31, 40))  # v3.21: a newer row may sit above 3.20 (v3.23: range widened)
     and any(str(rs[f'A{r}'].value).startswith('V20 ') for r in range(rs.max_row - 8, rs.max_row))  # v3.21: V21 may follow (v3.23: range widened, V21-V23 follow)
     and rs[f'A{rs.max_row}'].value == 'Random')
flag('V-3', 'A29 (Checks label) names text, TRUE/FALSE or a pre-FY date in Lodged on / Paid on',
     'text, TRUE/FALSE or a date before 1 Jul 2026 in Lodged on / Paid on' in bs['A29'].value
     or ('text or TRUE/FALSE in Lodged on / Paid on, a Lodged on date before 1 Jul 2026' in bs['A29'].value),  # v3.21: pre-FY date names Lodged on only
     bs['A29'].value)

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
flag('K1', f'Every formula ({total}) cached; fullCalcOnLoad on; creator Fair Go Admin Co.; cached Cover = blank-file text',
     total > 5000 and missing == 0 and wb.calculation.fullCalcOnLoad and wb.properties.creator == 'Fair Go Admin Co.'
     and cached[CV]['F12'].value == 'No entries yet – add your first sale or purchase to start'
     and cached[B]['B33'].value == 0, (total, missing, cached[CV]['F12'].value))
ERR = ('#REF!', '#VALUE!', '#NAME?', '#DIV/0!', '#N/A', '#NUM!', '#NULL!', 'Err:')
def errs(w, skip=()):
    return [(ws.title, c, t) for ws in w for c, t in texts(ws).items() if t.startswith(ERR) and (ws.title, c) not in skip]
files = sorted(f for f in os.listdir(RUN + 'calc') if f.startswith('v20_'))
e20 = [(f, x) for f in files
       for x in errs(openpyxl.load_workbook(RUN + 'calc/' + f, data_only=True), {(B, 'B18')} if 'err_B18' in f else ())]
flag('C-1', f'Control: {len(files)} recalculated v20 files (expected 38), no error values except the typed #N/A',
     len(files) == 38 and not e20 and not errs(cached), (len(files), e20[:5]))
print('RESULT', sum(ok for _, ok in res), '/', len(res))
