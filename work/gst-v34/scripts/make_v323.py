# v3.23 from v3.22 (Athena final QA of v3.22, Fix 97/100, 13 Dec 2026: observations 1 and 2, both low).
#  Obs 1  Checks ranked the milder state above the worse one: past its due date, a quarter with entries that was paid but
#         not lodged counted 1 issue, while one neither lodged nor paid counted 0. Decision: one rule for both states.
#           Checks B29: the v3.22 per-quarter term (registered, PAID, Lodged on blank, entries, past due) becomes
#             registered, Lodged on BLANK, Paid on BLANK OR a real date, entries (G1 or 1B not 0), past the due date.
#             So an overdue quarter with entries and no Lodged on date counts 1 issue whether or not it is paid.
#             Why count rather than count neither: an unlodged BAS after its due date is the one thing the ATO charges a
#             failure-to-lodge penalty for, paid or not, so a check that says "All clear" then is wrong. Paying is
#             a separate obligation already shown in GST to keep aside. One bad cell = one issue is kept: a Lodged on
#             cell holding text, TRUE or a pre-July date is not blank and a Paid on cell holding text, TRUE or a pre-2020
#             date is neither blank nor real, so both are counted once by the existing bad-date terms and not again
#             here (F1, F2, SW, BADPAID unchanged). Not counted before the due date (unchanged) and not for a quarter
#             with no entries (its status already says "No entries: add rows or lodge nil", unchanged).
#  Obs 2  C33 said "Rows need attention: see the tabs" when the only issue was an unlodged quarter. Now, when every issue
#         is a past-due unlodged quarter: "BAS past due, not lodged: Q1 (see row 19)" (quarters listed, e.g. "Q1, Q2");
#         when there are row issues too: "Rows need attention: see the tabs. Also BAS past due, not lodged: Q1".
#         The Settings messages and the rows-only message are unchanged. C33 wraps; row 33 is 2 lines tall.
#  A29 and G19 notes reworded. Version history row 3.23 and a V23 test-log row.
#   python3 work/gst-v34/scripts/make_v323.py
import copy, os, re, shutil, sys, tempfile, zipfile, openpyxl
from openpyxl.cell.rich_text import CellRichText
from openpyxl.worksheet.datavalidation import DataValidation
sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from cache_values import inject

VERSION, PREV = '3.23', '3.22'
DATE = '13 December 2026'
RULES = 'Rules checked 1–7 Dec 2026'
FOOTER = f'Version {VERSION} · {RULES} · Self-use tool, general information only · Not a registered tax or BAS agent'
PREV_FOOTER = f'Version {PREV} · {RULES} · Self-use tool, general information only · Not a registered tax or BAS agent'
OWNER = 'Fair Go Admin Co.'
PAID = 'AND(ISNUMBER({q}18),{q}18>=DATE(2020,1,1))'
LODGED = 'AND(ISNUMBER({q}17),{q}17>=FY_START)'

HERE = os.path.dirname(os.path.abspath(__file__))
WORK = os.path.normpath(os.path.join(HERE, '..', '..'))
DIR = os.path.join(WORK, 'store-assets', 'for-curtis') + os.sep
SRC = DIR + f'Sole-Trader GST & BAS Tracker FY2026-27 v{PREV}.xlsx'
DST = os.environ.get('GST_V323_OUT') or DIR + f'Sole-Trader GST & BAS Tracker FY2026-27 v{VERSION}.xlsx'

wb = openpyxl.load_workbook(SRC, rich_text=True)      # keep the licence's bold runs
cv, ss, sr, bs = (wb[n] for n in ('Cover', 'Start Here', 'Rules & Sources', 'BAS Summary'))
def rep(s, old, new, n, ctx):
    assert s.count(old) == n, (ctx, old, s.count(old))
    return s.replace(old, new)
rich_cells = [c.coordinate for row in ss.iter_rows() for c in row if isinstance(c.value, CellRichText)]
assert rich_cells == ['B5'] + [f'B{r}' for r in range(51, 59)], rich_cells

# ---- Checks B29: one issue per quarter past its due date with entries and no Lodged on date, paid or not
def term(q):
    return (f'IFERROR(--AND(GST_REG<>"No",ISBLANK({q}17),OR(ISBLANK({q}18),{PAID.format(q=q)}),OR({q}8<>0,{q}12<>0),'
            f'TODAY()>{q}7),0)')
OLD = ''.join(f'+IFERROR(--AND(GST_REG<>"No",{PAID.format(q=q)},ISBLANK({q}17),OR({q}8<>0,{q}12<>0),TODAY()>{q}7),0)'
              for q in 'BCDE')
NEW = ''.join('+' + term(q) for q in 'BCDE')
bs['B29'] = rep(bs['B29'].value, OLD, NEW, 1, 'B29')
bs['A29'] = rep(bs['A29'].value, 'Also counted: a quarter with entries that is paid but has no Lodged on date after its due date',
                'Also counted: a quarter with entries that has no Lodged on date after its due date, paid or not', 1, 'A29')
bs['G19'] = rep(bs['G19'].value, '(counted in Checks once the due date has passed).',
                '(after its due date, any quarter with entries and no Lodged on date counts 1 issue in Checks, paid or not).',
                1, 'G19')

# ---- C33: name the unlodged quarters when they are the cause
ATTN = '"Rows need attention: see the tabs"'
N = '(' + '+'.join(term(q) for q in 'BCDE') + ')'
LIST = 'SUBSTITUTE(TRIM(' + '&'.join(f'IF({term(q)}=1,"Q{n} ","")' for n, q in enumerate('BCDE', 1)) + ')," ",", ")'
NEWC = (f'IF(B33={N},"BAS past due, not lodged: "&{LIST}&" (see row 19)",'
        f'IF({N}>0,"Rows need attention: see the tabs. Also BAS past due, not lodged: "&{LIST},{ATTN}))')
bs['C33'] = rep(bs['C33'].value, ATTN, NEWC, 1, 'C33')
assert bs['C33'].value.count('(') == bs['C33'].value.count(')') and len(bs['C33'].value) < 8000, len(bs['C33'].value)
from openpyxl.styles import Alignment
al = bs['C33'].alignment
bs['C33'].alignment = Alignment(horizontal=al.horizontal, vertical=al.vertical, wrap_text=True, indent=al.indent)
assert bs.row_dimensions[33].height is None
bs.row_dimensions[33].height = 28   # two lines at Calibri 10 across C33:E33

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
hist = [(VERSION, 'Past its due date, a quarter with entries and no Lodged on date now counts 1 issue in Checks whether '
         'or not it is paid (before, only a paid one did). The Checks total names the quarter: "BAS past due, not lodged: '
         'Q1 (see row 19)".', DATE)] + hist_old
assert test_hdr == ('Test case', f'v{PREV} test log: hand-worked result (all PASS, recalculated 13 Dec 2026)', 'Result')
tests = tests_old[:-1] + [
    ('V23 1–30', 'Q1 sale $1,100, no Lodged on date: after 28 Oct 2026, paid or not, 1 issue and Checks "BAS past due, not '
     'lodged: Q1 (see row 19)"; before it 0 issues. Bad Lodged on / Paid on cell still 1 issue, not 2.', 'PASS'),
    tests_old[-1],
]
r = 31
for v, t, fd in hist: body(r, v, t, fd); r += 1
r += 1
header(r, 'Test case', f'v{VERSION} test log: hand-worked result (all PASS, recalculated 13 Dec 2026)', 'Result'); r += 1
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
stats = inject(f'{tmp}/pp.xlsx', DST, '2026-12-13')   # cached results as at the build date
shutil.rmtree(tmp)
assert not stats['missing'], stats['missing'][:5]
print('saved', DST, f"rich cells as shared strings {len(sst)}; formulas {stats['formulas']}, cached {stats['cached']}")
