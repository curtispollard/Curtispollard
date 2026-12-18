# v3.24 from v3.23 (Tax & Compliance, Fair Go BAS due-date check, 17 Dec 2026: the 8 tracker fixes, all applied).
#  The Q2 2026-27 BAS due date is Tue 2 Mar 2027, not Mon 1 Mar: the standard date Sun 28 Feb 2027 moves to the next
#  business day, and Mon 1 Mar 2027 is Labour Day in WA, a public holiday for a whole state. ATO practice (weekends or
#  public holidays page, PS LA 2011/15): a holiday for the whole of any state or territory lets taxpayers in every state
#  lodge and pay on the next business day. Its 2027 table: 1 March (Mon) Labour Day (WA), first business day 2 March (Tue).
#   Fix 1  Settings!E17 1 Mar 2027 -> 2 Mar 2027 (BAS Summary C7, the Cover "Next due", status and Checks read it).
#   Fix 2  Settings!B20 Q2 sentence reworded.            Fix 3  BAS Summary!G7 Q2 bracket reworded.
#   Fix 4  Example!C33 "Lodge by Tue 2 Mar 2027".
#   Fix 5  Rules & Sources!B16 reworded; ATO weekends/public holidays page (S3) added to D16 and E16; F16 17 Dec 2026.
#   Fix 6  Test log E13 row: Cover "Next due" retested at 2 Dec 2026, 2 Mar 2027 and 3 Mar 2027.
#   Fix 7  Test log V19 row: "Q2 BAS · Tue 2 Mar 2027".
#   Fix 8  Settings!B21 "on a weekend, or on a public holiday for a whole state or territory anywhere in Australia";
#          and its optional part: Rules & Sources row 17 (online extension) cites the two-week lodgment concession terms
#          page (S2) instead of the BAS due-dates page, as at 17 Dec 2026.
#  Rules range: F16/F17 are now 17 Dec 2026, so "rules checked 1–7 Dec" becomes "1–17 Dec" wherever it is stated (the
#  footers, Start Here B3, B43, B60 and last line, BAS Summary A47, Rules & Sources A2, A25, A26). The suite has required
#  this range to equal the real min–max of the As-at dates since v3.20 (check_v319/v320 R2).
#  Nothing else changes: no formula differs from v3.23. Version 3.24 on footers, Cover, Start Here, edition; history
#  row 3.24; V24 test-log row.
#   python3 work/gst-v34/scripts/make_v324.py
import copy, os, re, shutil, sys, tempfile, zipfile, openpyxl
from openpyxl.cell.rich_text import CellRichText
sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from cache_values import inject

VERSION, PREV = '3.24', '3.23'
DATE = '18 December 2026'
PREV_RULES, RULES = 'Rules checked 1–7 Dec 2026', 'Rules checked 1–17 Dec 2026'
FOOTER = f'Version {VERSION} · {RULES} · Self-use tool, general information only · Not a registered tax or BAS agent'
PREV_FOOTER = f'Version {PREV} · {PREV_RULES} · Self-use tool, general information only · Not a registered tax or BAS agent'
OWNER = 'Fair Go Admin Co.'
PAID = 'AND(ISNUMBER({q}18),{q}18>=DATE(2020,1,1))'
LODGED = 'AND(ISNUMBER({q}17),{q}17>=FY_START)'

HERE = os.path.dirname(os.path.abspath(__file__))
WORK = os.path.normpath(os.path.join(HERE, '..', '..'))
DIR = os.path.join(WORK, 'store-assets', 'for-curtis') + os.sep
SRC = DIR + f'Sole-Trader GST & BAS Tracker FY2026-27 v{PREV}.xlsx'
DST = os.environ.get('GST_V324_OUT') or DIR + f'Sole-Trader GST & BAS Tracker FY2026-27 v{VERSION}.xlsx'

wb = openpyxl.load_workbook(SRC, rich_text=True)      # keep the licence's bold runs
cv, ss, sr, bs = (wb[n] for n in ('Cover', 'Start Here', 'Rules & Sources', 'BAS Summary'))
def rep(s, old, new, n, ctx):
    assert s.count(old) == n, (ctx, old, s.count(old))
    return s.replace(old, new)
rich_cells = [c.coordinate for row in ss.iter_rows() for c in row if isinstance(c.value, CellRichText)]
assert rich_cells == ['B5'] + [f'B{r}' for r in range(51, 59)], rich_cells

# ---- Fix 1: Settings!E17 (keep the cell's dd/mm/yyyy style)
import datetime as _dt
st, ex = wb['Settings'], wb['Example']
assert st['B17'].value == 'Q2' and st['E17'].value == _dt.datetime(2027, 3, 1) and st['E17'].number_format == 'dd/mm/yyyy'
st['E17'].value = _dt.datetime(2027, 3, 2)
assert st['E17'].value.weekday() == 1   # Tuesday
# ---- Fix 2: Settings!B20
st['B20'] = rep(st['B20'].value, 'Q2 gets no extra time: its Mon 1 Mar 2027 date (28 Feb is a Sunday) already includes an extension.',
                'Q2 gets no extra time: it already has a one-month extension. Its date is Tue 2 Mar 2027 (28 Feb is a Sunday '
                'and Mon 1 Mar is WA Labour Day).', 1, 'Settings B20')
# ---- Fix 8: Settings!B21
st['B21'] = rep(st['B21'].value, 'A due date on a weekend or public holiday moves',
                'A due date on a weekend, or on a public holiday for a whole state or territory anywhere in Australia, moves',
                1, 'Settings B21')
# ---- Fix 3: BAS Summary!G7
bs['G7'] = rep(bs['G7'].value, '(Q2: no extra time, 1 Mar already includes one)', '(Q2: no extra time; due Tue 2 Mar 2027)', 1, 'G7')
# ---- Fix 4: Example!C33
ex['C33'] = rep(ex['C33'].value, 'Lodge by Mon 1 Mar 2027', 'Lodge by Tue 2 Mar 2027', 1, 'Example C33')
# ---- Fix 5: Rules & Sources row 16
S3_T = 'ATO: Lodgment and payment dates on weekends or public holidays'
S3_U = ('https://www.ato.gov.au/tax-and-super-professionals/for-tax-professionals/prepare-and-lodge/registered-agent-lodgment-'
        'program/lodgment-and-payment-dates-on-weekends-or-public-holidays')
assert sr['A16'].value == 'Quarterly due dates FY2026-27' and sr['F16'].value == '1 December 2026'
sr['B16'] = rep(sr['B16'].value, 'Mon 1 Mar 2027 (28 Feb is a Sunday)',
                'Tue 2 Mar 2027 (28 Feb is a Sunday; Mon 1 Mar is WA Labour Day, a whole-state holiday, so the next business '
                'day applies Australia-wide)', 1, 'R&S B16')
assert sr['D16'].value == 'ATO: Due dates for lodging and paying your BAS'
sr['D16'] = sr['D16'].value + '; ' + S3_T                    # same separators as the other multi-source rows (7, 13, 14)
sr['E16'] = sr['E16'].value + ' ; ' + S3_U
sr['F16'] = '17 December 2026'
sr.row_dimensions[16].height = 64                           # B16 now 4 lines, E16 two addresses (row 13 is 52 for 3)
# ---- Fix 8 (optional part): Rules & Sources row 17 cites the two-week concession terms page (S2)
assert sr['A17'].value == 'Online lodgment extension' and sr['D17'].value == 'ATO: Due dates for lodging and paying your BAS'
sr['D17'] = 'ATO: Two week lodgment concession: terms and conditions'
sr['E17'] = ('https://www.ato.gov.au/online-services/businesses-and-organisations-online-services/lodgments-in-online-'
             'services-for-business/two-week-lodgment-concession-terms-and-conditions')
sr['F17'] = '17 December 2026'

# ---- rules range "1–7 Dec" -> "1–17 Dec" (the As-at dates on Rules & Sources rows 5-24 now run 1 to 17 December 2026)
asat = [int(sr[f'F{r}'].value.split()[0]) for r in range(5, 25)]
assert (min(asat), max(asat)) == (1, 17), asat
RANGE_CELLS = {('Start Here', 'B3'), ('Start Here', 'B43'), ('Start Here', 'B60'), ('Start Here', f'B{ss.max_row}'),
               ('BAS Summary', 'A47'), ('Rules & Sources', 'A2'), ('Rules & Sources', 'A25'), ('Rules & Sources', 'A26')}
hit = set()
for ws in wb:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and '1–7 Dec' in c.value and not (ws.title == 'Rules & Sources' and c.row >= 31):
                assert not isinstance(c.value, CellRichText), (ws.title, c.coordinate)
                c.value = rep(c.value, '1–7 Dec', '1–17 Dec', 1, (ws.title, c.coordinate)); hit.add((ws.title, c.coordinate))
assert hit == RANGE_CELLS, sorted(hit ^ RANGE_CELLS)

# ---- footer on all 7 printed tabs
footed = []
for ws in wb:
    t = ws.oddFooter.center.text
    if t is None: continue
    assert t == PREV_FOOTER, (ws.title, t)
    ws.oddFooter.center.text = FOOTER; footed.append(ws.title)
assert footed == ['Start Here', 'Settings', 'Income', 'Expenses', 'BAS Summary', 'Example', 'Rules & Sources'], footed

# ---- Rules & Sources: version history row 3.22 and test log (rows from 31 rewritten, as in make_v321)
assert sr['A30'].value == 'Version' and sr['A31'].value == PREV
old_rows = {rr: (sr[f'A{rr}'].value, sr[f'B{rr}'].value, sr[f'F{rr}'].value) for rr in range(31, sr.max_row + 1)}
hist_old, tests_old, mode, test_hdr = [], [], 'hist', None
for rr in range(31, sr.max_row + 1):
    a, b, fd = old_rows[rr]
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
hist = [(VERSION, 'Q2 due date is Tue 2 Mar 2027, not Mon 1 Mar: 28 Feb is a Sunday and Mon 1 Mar is WA Labour Day, a '
         'whole-state public holiday, so the next business day applies Australia-wide. Notes, Example and sources updated; '
         'rules checked 1–17 December 2026.',
         DATE)] + hist_old
assert test_hdr == ('Test case', f'v{PREV} test log: hand-worked result (all PASS, recalculated 13 Dec 2026)', 'Result')
E13_OLD = ('Cover "Next due" at 2 Dec 2026, 1 Mar 2027 and 2 Mar 2027: Q1 overdue; Q2 due Mon 1 Mar 2027 shown on the day; '
           'Q2 overdue on 2 Mar; quarters lodged early skipped; not registered; all lodged.')
E13_NEW = ('Cover "Next due" at 2 Dec 2026, 2 Mar 2027 and 3 Mar 2027: Q1 overdue; Q2 due Tue 2 Mar 2027 shown on the day; '
           'Q2 overdue on 3 Mar; quarters lodged early skipped; not registered; all lodged.')     # Fix 6
fixed = []
for k, (a, b, fd) in enumerate(tests_old):
    if a == 'E13 1–8':
        assert b == E13_OLD, b; tests_old[k] = (a, E13_NEW, fd); fixed.append(a)
    elif a == 'V19 1–6':
        tests_old[k] = (a, rep(b, 'Q2 BAS · Mon 1 Mar 2027', 'Q2 BAS · Tue 2 Mar 2027', 1, 'V19'), fd); fixed.append(a)   # Fix 7
assert fixed == ['E13 1–8', 'V19 1–6'], fixed
tests = tests_old[:-1] + [
    ('V24 1–42', 'Q2 due Tue 2 Mar 2027 (Settings E17, BAS Summary C7): on 1 and 2 Mar 2027 Q2 is "Due soon", the Cover '
     'shows "Q2 BAS · Tue 2 Mar 2027" and Checks 0; on 3 Mar "Due date passed" and 1 issue. Q1, Q3, Q4 dates unchanged.', 'PASS'),
    tests_old[-1],
]
r = 31
for v, t, fd in hist: body(r, v, t, fd); r += 1
r += 1
header(r, 'Test case', f'v{VERSION} test log: hand-worked result (all PASS, recalculated 18 Dec 2026)', 'Result'); r += 1
for c, t, fd in tests: body(r, c, t, fd); r += 1

# ---- versions
sr['A25'] = rep(sr['A25'].value, f'Version {PREV}', f'Version {VERSION}', 1, 'edition')
cv['B7'] = rep(cv['B7'].value, f'v{PREV}', f'v{VERSION}', 1, 'Cover B7')
for c in ('B3', f'B{ss.max_row}'):
    ss[c] = rep(ss[c].value, f'Version {PREV}', f'Version {VERSION}', 1, c)

# ---- sweep: no old version left on show (history and test-log rows from 31 excepted)
for ws in wb:
    for row in ws.iter_rows():
        for c in row:
            t = c.value
            if not isinstance(t, str) or (ws.title == 'Rules & Sources' and (c.row >= 31 or c.column == 6)): continue
            assert not re.search(rf'Version {re.escape(PREV)}\b|· v{re.escape(PREV)}\b', t), (ws.title, c.coordinate, t)
            assert '2028' not in t, (ws.title, c.coordinate)
            assert not re.search(r'Mon 1 Mar 2027|\\b1 Mar already', t) or (ws.title == 'Rules & Sources' and c.row < 31 and 'Labour Day' in t), (ws.title, c.coordinate, t)

# ---- save, then post-process the package (as make_v320: Excel's shared-string rich text, app.xml company)
wb.properties.creator = OWNER
wb.properties.lastModifiedBy = OWNER
wb.calculation.fullCalcOnLoad = True
tmp = tempfile.mkdtemp()
wb.save(f'{tmp}/out.xlsx')
APP = ('<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">'
       f'<Application>Microsoft Excel Compatible / Openpyxl {openpyxl.__version__}</Application>'
       f'<AppVersion>3.1</AppVersion><Company>{OWNER}</Company></Properties>')
SST_CT = ('<Override PartName="/xl/sharedStrings.xml" '
          'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>')
SST_REL = ('<Relationship Id="rIdSst1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" '
           'Target="sharedStrings.xml"/>')
RICH = re.compile(r'<c r="([A-Z]+[0-9]+)"([^>]*?) t="inlineStr"><is>(<r>.*?)</is></c>', re.S)
RPR_ORDER = ['b', 'i', 'strike', 'condense', 'extend', 'outline', 'shadow', 'u', 'vertAlign', 'sz', 'color', 'rFont',
             'family', 'charset', 'scheme']
def excel_rpr(m):   # Excel's own run-property order (b first ... rFont last); <b/> as Excel writes it
    kids = re.findall(r'<(\w+)\b[^>]*/>', m.group(1))
    els = {k: e for k, e in zip(kids, re.findall(r'<\w+\b[^>]*/>', m.group(1)))}
    els = {k: ('<b/>' if k == 'b' else e) for k, e in els.items()}
    assert set(els) <= set(RPR_ORDER), els
    return '<rPr>' + ''.join(els[k] for k in RPR_ORDER if k in els) + '</rPr>'
sst = []
with zipfile.ZipFile(f'{tmp}/out.xlsx') as zin, zipfile.ZipFile(f'{tmp}/pp.xlsx', 'w', zipfile.ZIP_DEFLATED) as zout:
    assert 'xl/sharedStrings.xml' not in zin.namelist()
    for item in zin.infolist():
        data = zin.read(item.filename)
        if item.filename == 'docProps/app.xml':
            assert b'<Company>' not in data; data = APP.encode()
        elif item.filename.startswith('xl/worksheets/sheet'):
            def to_shared(m):
                sst.append(re.sub(r'<rPr>(.*?)</rPr>', excel_rpr, m.group(3)))
                return f'<c r="{m.group(1)}"{m.group(2)} t="s"><v>{len(sst) - 1}</v></c>'
            data = RICH.sub(to_shared, data.decode('utf-8')).encode('utf-8')
        elif item.filename == '[Content_Types].xml':
            data = data.replace(b'</Types>', SST_CT.encode() + b'</Types>')
        elif item.filename == 'xl/_rels/workbook.xml.rels':
            data = data.replace(b'</Relationships>', SST_REL.encode() + b'</Relationships>')
        assert b'Aussie Admin' not in data, item.filename
        zout.writestr(item, data)
    zout.writestr('xl/sharedStrings.xml',
                  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                  f'<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="{len(sst)}" '
                  f'uniqueCount="{len(sst)}">' + ''.join(f'<si>{s}</si>' for s in sst) + '</sst>')
assert len(sst) == len(rich_cells), (len(sst), rich_cells)
stats = inject(f'{tmp}/pp.xlsx', DST, '2026-12-18')   # cached results as at the build date
shutil.rmtree(tmp)
assert not stats['missing'], stats['missing'][:5]
print('saved', DST, f"rich cells as shared strings {len(sst)}; formulas {stats['formulas']}, cached {stats['cached']}")
