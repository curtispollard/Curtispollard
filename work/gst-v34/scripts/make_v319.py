# v3.19 from v3.18 (Athena QA of v3.18, Pass 96, 9 Dec 2026, optional polish items 1 and 2). No tax logic changes:
#  1  "Rules current to" date: the print footer on all 7 tabs, Start Here (B3, B43 and the last line) and Rules & Sources
#     (A2 intro, A25 edition line) said 1 Dec 2026, while Rules & Sources row 24 ($1,000 tax invoice) is as at
#     7 December 2026 and the tax-agent review pack says "rules current to 7 December 2026". All now say 7 Dec 2026, the
#     latest As-at date on Rules & Sources (rows 5-24). The per-rule As-at dates are not touched: each is the date that
#     row was last verified.
#  2  Blank-file Cover status: a blank tracker (as a buyer receives it) showed "Q1 BAS · Wed 28 Oct 2026 · due date
#     passed – lodge when ready" in amber, because TODAY() (Dec 2026) is past the Q1 date and no Lodged on date is
#     filled. Q1 FY2026-27 really was due 28 Oct 2026 for a quarterly self-lodger (11 Nov 2026 if lodged online), so the
#     wording is right for a registered user who has not lodged; but a blank template cannot know that, and many buyers
#     lodged Q1 elsewhere or start the tracker mid-year. Decision: while the file holds no data at all (no input on
#     Income or Expenses and no Lodged on / Paid on date on BAS Summary), Cover "Next due" reads
#     "No entries yet – add your first sale or purchase to start" (no date: a past Q1 date shown without "passed" would
#     wrongly suggest it is still ahead). The text has no "passed", so the amber style stays off. As soon as any entry or
#     Lodged on / Paid on date exists, the v3.18 logic runs unchanged (due date passed, lodged – payment due, next
#     quarter, all lodged). "Not GST-registered" still comes first. BAS Summary row 19 Status is unchanged.
# Version history row 3.19 and a V19 test-log row (Rules & Sources rows from 31 rewritten, as in make_v318).
#   python3 work/gst-v34/scripts/make_v319.py
import copy, os, re, shutil, sys, tempfile, zipfile, openpyxl
from openpyxl.cell.rich_text import CellRichText
sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from cache_values import inject

VERSION, PREV = '3.19', '3.18'
DATE = '9 December 2026'
RULES_OLD_S, RULES_NEW_S = '1 Dec 2026', '7 Dec 2026'
RULES_OLD_L, RULES_NEW_L = '1 December 2026', '7 December 2026'
FOOTER = (f'Version {VERSION} · Rules current to {RULES_NEW_S} · Self-use tool, general information only · '
          'Not a registered tax or BAS agent')
PREV_FOOTER = (f'Version {PREV} · Rules current to {RULES_OLD_S} · Self-use tool, general information only · '
               'Not a registered tax or BAS agent')
OWNER = 'Fair Go Admin Co.'
BLANK_MSG = 'No entries yet – add your first sale or purchase to start'

HERE = os.path.dirname(os.path.abspath(__file__))
WORK = os.path.normpath(os.path.join(HERE, '..', '..'))
DIR = os.path.join(WORK, 'store-assets', 'for-curtis') + os.sep
SRC = DIR + f'Sole-Trader GST & BAS Tracker FY2026-27 v{PREV}.xlsx'
DST = os.environ.get('GST_V319_OUT') or DIR + f'Sole-Trader GST & BAS Tracker FY2026-27 v{VERSION}.xlsx'

wb = openpyxl.load_workbook(SRC, rich_text=True)      # keep the licence's bold runs
cv, ss, sr = (wb[n] for n in ('Cover', 'Start Here', 'Rules & Sources'))
def rep(s, old, new, n, ctx):
    assert s.count(old) == n, (ctx, old, s.count(old))
    return s.replace(old, new)
rich_cells = [c.coordinate for row in ss.iter_rows() for c in row if isinstance(c.value, CellRichText)]
assert rich_cells == ['B5'] + [f'B{r}' for r in range(51, 59)], rich_cells

# ---- 1: "Rules current to" = the latest As-at date on Rules & Sources
asat = [sr[f'F{r}'].value for r in range(5, 25)]
assert sr['A5'].value == 'GST rate' and sr['A24'].value.startswith('Tax invoice of $1,000'), 'Rules & Sources layout'
assert max(asat, key=lambda s: int(s.split()[0])) == RULES_NEW_L and all(s.endswith(' December 2026') for s in asat), asat
ss['B3'] = rep(ss['B3'].value, f'Rules current to {RULES_OLD_L}', f'Rules current to {RULES_NEW_L}', 1, 'B3')
ss['B43'] = rep(ss['B43'].value, f'values as at {RULES_OLD_S}.', f'values as at {RULES_NEW_S}.', 1, 'B43')
last = f'B{ss.max_row}'
ss[last] = rep(ss[last].value, f'Rules current to {RULES_OLD_L}', f'Rules current to {RULES_NEW_L}', 1, last)
sr['A2'] = rep(sr['A2'].value, f'Rules current to {RULES_OLD_L}.', f'Rules current to {RULES_NEW_L}.', 1, 'A2')
sr['A25'] = rep(sr['A25'].value, f'rules current to {RULES_OLD_L}.', f'rules current to {RULES_NEW_L}.', 1, 'A25')
ABOUT = f'The rules in this edition are current to {RULES_OLD_L}.'      # the "About this workbook" note, on 3 tabs
about = [(ws, c) for ws in wb for row in ws.iter_rows() for c in row if isinstance(c.value, str) and ABOUT in c.value]
assert [(ws.title, c.coordinate) for ws, c in about] == [('Start Here', 'B60'), ('BAS Summary', 'A47'),
                                                         ('Rules & Sources', 'A26')], about
for ws, c in about: c.value = rep(c.value, ABOUT, ABOUT.replace(RULES_OLD_L, RULES_NEW_L), 1, c.coordinate)

# ---- 2: Cover "Next due" on a blank file
OLD_HEAD = '=IFERROR(IF(GST_REG="No","Not GST-registered",'
OLD_TAIL = '"All FY2026-27 BAS lodged"))))),"Check Settings and the Lodged on / Paid on dates")'
f12 = cv['F12'].value
assert f12.startswith(OLD_HEAD) and f12.endswith(OLD_TAIL) and f12.count(OLD_HEAD) == 1, f12[:80]
NO_DATA = ("COUNTA(Income!$A$5:$F$504,Income!$K$5:$L$504,Expenses!$A$5:$I$504,Expenses!$N$5:$O$504,"
           "Expenses!$Q$5:$Q$504,Expenses!$S$5:$S$504,'BAS Summary'!$B$17:$E$18)=0")
cv['F12'] = (OLD_HEAD + f'IF({NO_DATA},"{BLANK_MSG}",' + f12[len(OLD_HEAD):-len(OLD_TAIL)]
             + OLD_TAIL.replace('))))),', ')))))),'))
assert cv['F12'].value.count('(') == cv['F12'].value.count(')')
assert 'passed' not in BLANK_MSG     # the amber rule is ISNUMBER(SEARCH("passed",$F$12))

# ---- footer on all 7 tabs from VERSION
footed = []
for ws in wb:
    t = ws.oddFooter.center.text
    if t is None: continue
    assert t == PREV_FOOTER, (ws.title, t)
    ws.oddFooter.center.text = FOOTER; footed.append(ws.title)
assert footed == ['Start Here', 'Settings', 'Income', 'Expenses', 'BAS Summary', 'Example', 'Rules & Sources'], footed

# ---- Rules & Sources: version history row 3.19 and test log (rows from 31 rewritten, as in make_v318)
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
hist = [(VERSION, 'Rules current to 7 December 2026 (the latest As-at date above) in every footer and edition line. '
         'On a blank file the Cover "Next due" reads "No entries yet – add your first sale or purchase to start" until '
         'the first entry or Lodged on date. No BAS figure changes.', DATE)] + hist_old
assert test_hdr == ('Test case', f'v{PREV} test log: hand-worked result (all PASS, recalculated 9 Dec 2026)', 'Result')
tests = tests_old[:-1] + [
    ('V19 1–6', 'Blank file at 2 Dec 2026: Cover "No entries yet – add your first sale or purchase to start", not amber. '
     'One Q1 sale, or one Q1 purchase, not lodged: "Q1 BAS · Wed 28 Oct 2026 · due date passed – lodge when ready" '
     '(amber). Only Q1 Lodged on and Paid on filled: Q2 BAS · Mon 1 Mar 2027. Not registered: "Not GST-registered". '
     'G1, 1A, 1B, G10 and G11 unchanged on every earlier case.', 'PASS'),
    tests_old[-1],
]
r = 31
for v, t, fd in hist: body(r, v, t, fd); r += 1
r += 1
header(r, 'Test case', f'v{VERSION} test log: hand-worked result (all PASS, recalculated 9 Dec 2026)', 'Result'); r += 1
for c, t, fd in tests: body(r, c, t, fd); r += 1

# ---- versions (all from VERSION / PREV)
sr['A25'] = rep(sr['A25'].value, f'Version {PREV}', f'Version {VERSION}', 1, 'edition')
cv['B7'] = rep(cv['B7'].value, f'v{PREV}', f'v{VERSION}', 1, 'Cover B7')
for c in ('B3', f'B{ss.max_row}'):
    ss[c] = rep(ss[c].value, f'Version {PREV}', f'Version {VERSION}', 1, c)

# ---- sweep: no old version or old rules date left on show (history and test-log rows from 31, As-at column F excepted)
for ws in wb:
    for row in ws.iter_rows():
        for c in row:
            t = c.value
            if not isinstance(t, str) or (ws.title == 'Rules & Sources' and (c.row >= 31 or c.column == 6)): continue
            assert not re.search(rf'Version {re.escape(PREV)}\b|· v{re.escape(PREV)}\b', t), (ws.title, c.coordinate, t)
            assert not re.search(r'(current to|values as at) 1 Dec(ember)? 2026', t, re.I), (ws.title, c.coordinate, t)

# ---- save, then post-process the package (as make_v318: Excel's shared-string rich text, app.xml company)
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
stats = inject(f'{tmp}/pp.xlsx', DST, '2026-12-09')   # cached results as at the build date (Athena QA v3.18 item 2)
shutil.rmtree(tmp)
assert not stats['missing'], stats['missing'][:5]
print('saved', DST, f"rich cells as shared strings {len(sst)}; formulas {stats['formulas']}, cached {stats['cached']}")
