# v3.21 from v3.20 (Athena re-QA of v3.20, Fix 95/100, 11 Dec 2026: failure F3 and observation 1).
#  F3     v3.20 put the "date in FY2026-27 or later" floor (>= FY_START, 1 Jul 2026) on Paid on as well as Lodged on.
#         A real voluntary payment made before the quarter (e.g. 30 Jun or 25 Jun 2026; the ATO accepts voluntary
#         payments at any time and holds them as a credit until the BAS posts) was read as not paid: Q1 "Lodged, not
#         paid", GST to keep aside $100, 1 issue, and the Stop alert blocked the real date in Excel and Google Sheets.
#         Now:
#           Lodged on (B17:E17): floor unchanged, >= FY_START (1 Jul 2026). No FY2026-27 BAS can be lodged before
#             its period starts, so an earlier date is always a typo (wrong year).
#           Paid on (B18:E18): any real date on or after PAID_FROM = DATE(2020,1,1). Why 1 Jan 2020: it is years
#             before any plausible early payment towards an FY2026-27 BAS (a credit can sit on the ATO account for a
#             long time, so the floor is kept generous), yet it still catches the non-dates that reach a date cell as
#             numbers: 0, FALSE, TRUE (LibreOffice reads TRUE as 1 = 31 Dec 1899), a small number typed by mistake,
#             and a wrong-century or wrong-decade year such as 2002 or 2012. A literal DATE() is used, not a
#             defined name, so Google Sheets (no named constants) reads it the same way.
#         Status row 19, GST to keep aside B22, Checks B29 and the Cover "Next due" F12 all use the per-row floor.
#  Obs 1  The date validation ceiling of 31 Dec 2028 would Stop a real very late lodgement or payment (e.g. a Q1 BAS
#         lodged in 2029; the formulas already accept it). The validation is split per row and both rows now run to
#         31 Dec 2036: ten years after the year ends, past the ATO's usual 4-year GST credit and refund time limits
#         and the 5-year record-keeping period, so no real late date is blocked, while a mistyped decade (2062 for
#         2026) still is. The formulas keep no ceiling (a pasted later date still counts as lodged or paid).
#  A29 and the BAS Summary G18 note say an early payment counts. Version history row 3.21, V20 log row corrected
#  (a pre-July date now flags in Lodged on only) and a V21 row. Version 3.21 on every printed tab.
#   python3 work/gst-v34/scripts/make_v321.py
import copy, os, re, shutil, sys, tempfile, zipfile, openpyxl
from openpyxl.cell.rich_text import CellRichText
from openpyxl.worksheet.datavalidation import DataValidation
sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from cache_values import inject

VERSION, PREV = '3.21', '3.20'
DATE = '12 December 2026'
RULES = 'Rules checked 1–7 Dec 2026'
FOOTER = f'Version {VERSION} · {RULES} · Self-use tool, general information only · Not a registered tax or BAS agent'
PREV_FOOTER = f'Version {PREV} · {RULES} · Self-use tool, general information only · Not a registered tax or BAS agent'
OWNER = 'Fair Go Admin Co.'
PAID_FROM = 'DATE(2020,1,1)'          # Paid on floor (see the header)
CEILING = 'DATE(2036,12,31)'          # validation ceiling for both rows (obs 1)

HERE = os.path.dirname(os.path.abspath(__file__))
WORK = os.path.normpath(os.path.join(HERE, '..', '..'))
DIR = os.path.join(WORK, 'store-assets', 'for-curtis') + os.sep
SRC = DIR + f'Sole-Trader GST & BAS Tracker FY2026-27 v{PREV}.xlsx'
DST = os.environ.get('GST_V321_OUT') or DIR + f'Sole-Trader GST & BAS Tracker FY2026-27 v{VERSION}.xlsx'

wb = openpyxl.load_workbook(SRC, rich_text=True)      # keep the licence's bold runs
cv, ss, sr, bs = (wb[n] for n in ('Cover', 'Start Here', 'Rules & Sources', 'BAS Summary'))
def rep(s, old, new, n, ctx):
    assert s.count(old) == n, (ctx, old, s.count(old))
    return s.replace(old, new)
rich_cells = [c.coordinate for row in ss.iter_rows() for c in row if isinstance(c.value, CellRichText)]
assert rich_cells == ['B5'] + [f'B{r}' for r in range(51, 59)], rich_cells

# ---- F3: Paid on uses its own floor; Lodged on keeps FY_START
for q in 'BCDE':
    bs[f'{q}19'] = rep(bs[f'{q}19'].value, f'AND(ISNUMBER({q}18),{q}18>=FY_START)',
                       f'AND(ISNUMBER({q}18),{q}18>={PAID_FROM})', 1, f'{q}19')
bs['B22'] = rep(bs['B22'].value, '(B18:E18>=FY_START)', f'(B18:E18>={PAID_FROM})', 1, 'B22')
OLD_NUM = 'SUMPRODUCT(--ISNUMBER($B$17:$E$18))-COUNTIF($B$17:$E$18,">="&FY_START)'
NEW_NUM = ('SUMPRODUCT(--ISNUMBER($B$17:$E$17))-COUNTIF($B$17:$E$17,">="&FY_START)'
           f'+SUMPRODUCT(--ISNUMBER($B$18:$E$18))-COUNTIF($B$18:$E$18,">="&{PAID_FROM})')
bs['B29'] = rep(bs['B29'].value, OLD_NUM, NEW_NUM, 1, 'B29')
bs['A29'] = rep(bs['A29'].value,
                'text, TRUE/FALSE or a date before 1 Jul 2026 in Lodged on / Paid on (read as not lodged / not paid '
                'until retyped)',
                'text or TRUE/FALSE in Lodged on / Paid on, a Lodged on date before 1 Jul 2026 or a Paid on date '
                'before 1 Jan 2020 (read as not lodged / not paid until retyped; an early payment counts as paid)',
                1, 'A29')
assert bs.row_dimensions[29].height == 66
bs.row_dimensions[29].height = 108   # the longer label (Calibri 10, column A 46 wide) needs about 8 lines
bs['G18'] = rep(bs['G18'].value, 'Type the date you paid (or got the refund)',
                'Type the date you paid (or got the refund). An early payment made before the quarter counts too',
                1, 'G18')
f12 = cv['F12'].value
for q in 'BCDE':
    S = f"'BAS Summary'!{q}18"
    f12 = rep(f12, f'AND(ISNUMBER({S}),{S}>=FY_START)', f'AND(ISNUMBER({S}),{S}>={PAID_FROM})', 1, f'F12 {q}')
assert f12.count('(') == f12.count(')') and not re.search(r"'BAS Summary'![B-E]18>=FY_START", f12)
cv['F12'] = f12
for q in 'BCDE':   # Lodged on keeps the FY floor everywhere
    assert f'AND(ISNUMBER({q}17),{q}17>=FY_START)' in bs[f'{q}19'].value
    assert cv['F12'].value.count(f"AND(ISNUMBER('BAS Summary'!{q}17),'BAS Summary'!{q}17>=FY_START)") == 2

# ---- validation: one rule per row (obs 1 ceiling), Stop alert, each message within Excel's 255-character limit
old = [d for d in bs.data_validations.dataValidation if str(d.sqref) == 'B17:E18']
assert len(old) == 1 and old[0].formula1 == 'DATE(2026,7,1)' and old[0].formula2 == 'DATE(2028,12,31)', old
bs.data_validations.dataValidation.remove(old[0])
MSG = {
    'B17:E17': ('Lodged on: date only', 'DATE(2026,7,1)',
                'Type the date you lodged, for example 20/10/2026, from 1 Jul 2026 (no FY2026-27 BAS can be lodged '
                'earlier) to 31 Dec 2036. Text such as "yesterday", or TRUE/FALSE, is not a date: the quarter stays '
                'not lodged and it is counted in the Checks.'),
    'B18:E18': ('Paid on: date only', PAID_FROM,
                'Type the date you paid, for example 28/10/2026. Any date from 1 Jan 2020 to 31 Dec 2036, so an early '
                'payment such as 25/06/2026 counts. Text such as "not yet", or TRUE/FALSE, is not a date: the quarter '
                'stays not paid and it is counted in the Checks.')}
for rng, (title, lo, msg) in MSG.items():
    assert len(msg) <= 255 and len(title) <= 32, (rng, len(msg))
    dv = DataValidation(type='date', operator='between', formula1=lo, formula2=CEILING, allow_blank=old[0].allow_blank,
                        showErrorMessage=True, errorStyle='stop', errorTitle=title, error=msg)
    dv.add(rng); bs.add_data_validation(dv)

# ---- footer on all 7 printed tabs
footed = []
for ws in wb:
    t = ws.oddFooter.center.text
    if t is None: continue
    assert t == PREV_FOOTER, (ws.title, t)
    ws.oddFooter.center.text = FOOTER; footed.append(ws.title)
assert footed == ['Start Here', 'Settings', 'Income', 'Expenses', 'BAS Summary', 'Example', 'Rules & Sources'], footed

# ---- Rules & Sources: version history row 3.21 and test log (rows from 31 rewritten, as in make_v320)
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
hist = [(VERSION, 'Paid on accepts any real date from 1 Jan 2020, so an early payment made before the quarter counts as '
         'paid; Lodged on still needs a date from 1 Jul 2026. The date check on both rows now runs to 31 Dec 2036, so a '
         'very late real lodgement or payment is not blocked.', DATE)] + hist_old
assert test_hdr == ('Test case', f'v{PREV} test log: hand-worked result (all PASS, recalculated 11 Dec 2026)', 'Result')
V20_OLD = 'Text, TRUE and a date before 1 Jul 2026 in each of B17:E18: 1 issue each, never lodged or paid; a real date in each: 0.'
V20_NEW = ('Text or TRUE in each of B17:E18, or a date before 1 Jul 2026 in each Lodged on cell: 1 issue each, never '
           'lodged or paid; a real date in each: 0.')
v20 = [i for i, t in enumerate(tests_old) if t[0] == 'V20 1–36']
assert len(v20) == 1
a, b, fd = tests_old[v20[0]]; tests_old[v20[0]] = (a, rep(b, V20_OLD, V20_NEW, 1, 'V20 row'), fd)
tests = tests_old[:-1] + [
    ('V21 1–40', 'Q1 sale $1,100 lodged 20 Oct 2026 and paid early on 30 Jun or 25 Jun 2026: "Paid", keep aside 0.00, 0 '
     'issues, All clear. Lodged on 30 Jun 2026: still 1 issue, not lodged. Bounds: Lodged on 30 Jun 2026 flagged, 1 Jul '
     '2026 counts; Paid on 31 Dec 2019 flagged, 1 Jan 2020 counts; 31 Dec 2036 counts in both rows.', 'PASS'),
    tests_old[-1],
]
r = 31
for v, t, fd in hist: body(r, v, t, fd); r += 1
r += 1
header(r, 'Test case', f'v{VERSION} test log: hand-worked result (all PASS, recalculated 12 Dec 2026)', 'Result'); r += 1
for c, t, fd in tests: body(r, c, t, fd); r += 1

# ---- versions
sr['A25'] = rep(sr['A25'].value, f'Version {PREV}', f'Version {VERSION}', 1, 'edition')
cv['B7'] = rep(cv['B7'].value, f'v{PREV}', f'v{VERSION}', 1, 'Cover B7')
for c in ('B3', f'B{ss.max_row}'):
    ss[c] = rep(ss[c].value, f'Version {PREV}', f'Version {VERSION}', 1, c)

# ---- sweep: no old version left on show (history and test-log rows from 31 excepted); no 2028 ceiling left
for ws in wb:
    for row in ws.iter_rows():
        for c in row:
            t = c.value
            if not isinstance(t, str) or (ws.title == 'Rules & Sources' and (c.row >= 31 or c.column == 6)): continue
            assert not re.search(rf'Version {re.escape(PREV)}\b|· v{re.escape(PREV)}\b', t), (ws.title, c.coordinate, t)
            assert '2028' not in t, (ws.title, c.coordinate)
            assert not re.search(r'[B-E]18>=FY_START|\$B\$17:\$E\$18,">="', t), (ws.title, c.coordinate)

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
stats = inject(f'{tmp}/pp.xlsx', DST, '2026-12-12')   # cached results as at the build date
shutil.rmtree(tmp)
assert not stats['missing'], stats['missing'][:5]
print('saved', DST, f"rich cells as shared strings {len(sst)}; formulas {stats['formulas']}, cached {stats['cached']}")
