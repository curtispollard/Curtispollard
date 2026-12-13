# v3.22 from v3.21 (Athena re-QA of v3.21, Fix 97/100, 12 Dec 2026: observation 1, paid but not lodged).
#  Obs 1  B19:E19 checked Paid on before Lodged on, so a quarter with a Paid on date and no Lodged on date read "Paid",
#         Checks counted 0 and only the Cover said lodging was overdue. Now:
#           Status B19:E19: Paid on and Lodged on both real -> "Paid" (unchanged). Paid on real, Lodged on not ->
#             "Paid, not lodged: due date passed" after the due date, "Paid, not lodged: due soon" within 21 days,
#             otherwise "Paid, not lodged". Lodged, not paid and the no-date states are unchanged.
#           Checks B29: +1 per quarter that is paid, has a blank Lodged on, has entries (G1 or 1B not 0, the same
#             test as the "No entries" status) and is past its due date, while registered. Lodged on must be BLANK:
#             text, TRUE or a pre-July date in Lodged on is already counted once by the bad-date term, so one bad cell
#             stays one issue.
#           Not counted before the due date (decision): nothing is late until the due date. Paying first is a normal,
#             ATO-accepted order (a voluntary payment sits as a credit until the BAS posts) and a quarter cannot be
#             lodged before it ends, so a user doing the right thing would see an issue and learn to ignore Checks.
#             Before the due date the status still names it ("Paid, not lodged", amber "due soon" in the last 21 days)
#             and the Cover says "paid, not lodged". This matches the no-date quarter, which is also not counted before
#             it is due. A paid quarter with no entries is not counted either (same rule as the "No entries" status;
#             its status still reads "Paid, not lodged").
#           Cover F12: the not-lodged branch now reads "Q1 BAS paid, not lodged · <due> · due date passed – lodge when
#             ready" (or "Q1 BAS paid, not lodged · <due>" before the due date), matching B19.
#           B19:E19 conditional formats: the new labels take the "Due date passed" / "Due soon" colours.
#  A29 and G19 notes explain the new status and the count. Version history row 3.22 and a V22 test-log row.
#   python3 work/gst-v34/scripts/make_v322.py
import copy, os, re, shutil, sys, tempfile, zipfile, openpyxl
from openpyxl.cell.rich_text import CellRichText
from openpyxl.worksheet.datavalidation import DataValidation
sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from cache_values import inject

VERSION, PREV = '3.22', '3.21'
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
DST = os.environ.get('GST_V322_OUT') or DIR + f'Sole-Trader GST & BAS Tracker FY2026-27 v{VERSION}.xlsx'

wb = openpyxl.load_workbook(SRC, rich_text=True)      # keep the licence's bold runs
cv, ss, sr, bs = (wb[n] for n in ('Cover', 'Start Here', 'Rules & Sources', 'BAS Summary'))
def rep(s, old, new, n, ctx):
    assert s.count(old) == n, (ctx, old, s.count(old))
    return s.replace(old, new)
rich_cells = [c.coordinate for row in ss.iter_rows() for c in row if isinstance(c.value, CellRichText)]
assert rich_cells == ['B5'] + [f'B{r}' for r in range(51, 59)], rich_cells

PNL = 'Paid, not lodged'
# ---- Status B19:E19: paid but not lodged names the lodgement still owed
for q in 'BCDE':
    P, L = PAID.format(q=q), LODGED.format(q=q)
    new = (f'IF({P},IF({L},"Paid",IF(TODAY()>{q}7,"{PNL}: due date passed",'
           f'IF({q}7-TODAY()<=21,"{PNL}: due soon","{PNL}"))),')
    bs[f'{q}19'] = rep(bs[f'{q}19'].value, f'IF({P},"Paid",', new, 1, f'{q}19')

# ---- Checks B29: one issue per quarter paid, Lodged on blank, with entries, past its due date (registered only)
TERM = ''.join(f'+IFERROR(--AND(GST_REG<>"No",{PAID.format(q=q)},ISBLANK({q}17),OR({q}8<>0,{q}12<>0),TODAY()>{q}7),0)'
               for q in 'BCDE')
ANCHOR = '+SUMPRODUCT(--ISNUMBER($B$18:$E$18))-COUNTIF($B$18:$E$18,">="&DATE(2020,1,1))'
bs['B29'] = rep(bs['B29'].value, ANCHOR, ANCHOR + TERM, 1, 'B29')
bs['A29'] = rep(bs['A29'].value, 'or a projected turnover below zero: retype them',
                'or a projected turnover below zero: retype them. Also counted: a quarter with entries that is paid but has '
                'no Lodged on date after its due date (lodge the BAS, then type the date in Lodged on)', 1, 'A29')
assert bs.row_dimensions[29].height == 108
bs.row_dimensions[29].height = 136   # two more lines at Calibri 10 in column A (46 wide)
bs['G19'] = rep(bs['G19'].value, 'Due soon = within 21 days.',
                'Due soon = within 21 days. Paid, not lodged = a Paid on date but no Lodged on date: the BAS still has to '
                'be lodged (counted in Checks once the due date has passed).', 1, 'G19')

# ---- Cover F12: the not-lodged branch says "paid, not lodged" when Paid on is a real date
f12 = cv['F12'].value
for n, q in enumerate('BCDE', 1):
    S = f"'BAS Summary'!{q}"
    P = f"AND(ISNUMBER({S}18),{S}18>=DATE(2020,1,1))"
    f12 = rep(f12, f'"Q{n} BAS · "&TEXT(', f'"Q{n} BAS"&IF({P}," paid, not lodged","")&" · "&TEXT(', 2, f'F12 Q{n}')
assert f12.count('(') == f12.count(')') and len(f12) < 8000, len(f12)
cv['F12'] = f12

# ---- B19:E19 conditional formats for the new labels (same colours as Due date passed / Due soon)
from openpyxl.formatting.rule import Rule
rules = {r.formula[0]: r for cf in bs.conditional_formatting if str(cf.sqref) == 'B19:E19' for r in cf.rules}
assert set(rules) == {'"Due date passed"', '"Due soon"', '"Paid"'}, set(rules)
for label, like in ((f'{PNL}: due date passed', '"Due date passed"'), (f'{PNL}: due soon', '"Due soon"'), (PNL, '"Due soon"')):
    bs.conditional_formatting.add('B19:E19', Rule(type='cellIs', operator='equal', formula=[f'"{label}"'],
                                                  dxf=copy.copy(rules[like].dxf)))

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
hist = [(VERSION, 'A quarter with a Paid on date but no Lodged on date now reads "Paid, not lodged" (with "due soon" or '
         '"due date passed"), not "Paid", and the Cover says the same. Once its due date has passed it counts as 1 issue '
         'in Checks if the quarter has entries.', DATE)] + hist_old
assert test_hdr == ('Test case', f'v{PREV} test log: hand-worked result (all PASS, recalculated 12 Dec 2026)', 'Result')
tests = tests_old[:-1] + [
    ('V22 1–36', 'Q1 sale $1,100 paid 30 Jun 2026, Lodged on blank: before the due date "Paid, not lodged" (0 issues; '
     '"due soon" in the last 21 days); after it "Paid, not lodged: due date passed", 1 issue, Cover "Q1 BAS paid, not '
     'lodged". Lodged, not paid, both dates and neither date unchanged.', 'PASS'),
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
