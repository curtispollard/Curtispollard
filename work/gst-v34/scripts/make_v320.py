# v3.20 from v3.19 (Athena QA of v3.19, Fix 88/100, 10 Dec 2026: failures F1 and F2, observations 1, 3 and 4).
#  F1/F2  Text or TRUE typed in BAS Summary Lodged on / Paid on (B17:E18) was read as lodged or paid: "yesterday" in
#         Lodged on gave "Lodged, not paid" and "Q1 BAS lodged – payment due"; "not yet" in Paid on gave "Paid",
#         GST to keep aside $0 and "All clear". Now a Lodged on / Paid on cell counts as filled only when it holds a
#         date in FY2026-27 or later (ISNUMBER and >= FY_START; a TRUE reads as 1 under LibreOffice, so the floor
#         catches it there, and ISNUMBER catches it in Excel and Google Sheets). Anything else is treated as blank by
#         Status (row 19), GST to keep aside (B22) and the Cover "Next due" (F12), and is counted in Checks (B29):
#           SUMPRODUCT(--NOT(ISBLANK(r)),--NOT(ISNUMBER(r)),--NOT(ISERROR(r)))   text / TRUE (Excel, Sheets)
#           + SUMPRODUCT(--ISNUMBER(r)) - COUNTIF(r,">="&FY_START)               a number before 1 Jul 2026 (TRUE in LO)
#         Error values keep their v3.9 path (counted once by ISERROR; status "Retype the Lodged on / Paid on date").
#         The date validation on B17:E18 now has a Stop alert. Only ISNUMBER, ISBLANK, ISERROR, SUMPRODUCT, -- and
#         COUNTIF, which behave the same in Excel, Google Sheets and LibreOffice.
#  Obs 1  The $75,000 watch said "Over 80% of $75,000" for >= 80%: now "At or over 80% of $75,000" (D25, 2 places).
#  Obs 3  Lodged but unpaid after the due date: Cover reads "Q1 BAS lodged – payment due Wed 28 Oct 2026 · due date
#         passed – pay when ready" (amber, as the amber rule keys on "passed"). Before the due date: unchanged.
#  Obs 4  "Rules current to 7 Dec 2026" overstated: 17 rows were last checked on 1 Dec, 2 on 2 Dec and 1 on 7 Dec. Now
#         "Rules checked 1–7 Dec 2026" (the actual range of the As-at dates) in every footer and edition line.
# Version history row 3.20 and a V20 test-log row.
#   python3 work/gst-v34/scripts/make_v320.py
import copy, os, re, shutil, sys, tempfile, zipfile, openpyxl
from openpyxl.cell.rich_text import CellRichText
sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from cache_values import inject

VERSION, PREV = '3.20', '3.19'
DATE = '11 December 2026'
OLD_S, NEW_S = 'Rules current to 7 Dec 2026', 'Rules checked 1–7 Dec 2026'
OLD_L, NEW_L = 'Rules current to 7 December 2026', 'Rules checked 1–7 December 2026'
FOOTER = (f'Version {VERSION} · {NEW_S} · Self-use tool, general information only · Not a registered tax or BAS agent')
PREV_FOOTER = (f'Version {PREV} · {OLD_S} · Self-use tool, general information only · Not a registered tax or BAS agent')
OWNER = 'Fair Go Admin Co.'

HERE = os.path.dirname(os.path.abspath(__file__))
WORK = os.path.normpath(os.path.join(HERE, '..', '..'))
DIR = os.path.join(WORK, 'store-assets', 'for-curtis') + os.sep
SRC = DIR + f'Sole-Trader GST & BAS Tracker FY2026-27 v{PREV}.xlsx'
DST = os.environ.get('GST_V320_OUT') or DIR + f'Sole-Trader GST & BAS Tracker FY2026-27 v{VERSION}.xlsx'

wb = openpyxl.load_workbook(SRC, rich_text=True)      # keep the licence's bold runs
cv, ss, sr, bs = (wb[n] for n in ('Cover', 'Start Here', 'Rules & Sources', 'BAS Summary'))
def rep(s, old, new, n, ctx):
    assert s.count(old) == n, (ctx, old, s.count(old))
    return s.replace(old, new)
rich_cells = [c.coordinate for row in ss.iter_rows() for c in row if isinstance(c.value, CellRichText)]
assert rich_cells == ['B5'] + [f'B{r}' for r in range(51, 59)], rich_cells

# ---- F1/F2: a Lodged on / Paid on cell is "filled" only when it holds a date in FY2026-27 or later
def ok(ref): return f'AND(ISNUMBER({ref}),{ref}>=FY_START)'
for q in 'BCDE':
    f = bs[f'{q}19'].value
    f = rep(f, f'IF({q}18<>"","Paid"', f'IF({ok(f"{q}18")},"Paid"', 1, f'{q}19')
    f = rep(f, f'IF({q}17<>"","Lodged, not paid"', f'IF({ok(f"{q}17")},"Lodged, not paid"', 1, f'{q}19')
    bs[f'{q}19'] = f
bs['B22'] = rep(bs['B22'].value, 'SUMPRODUCT((B18:E18="")*(B13:E13>0)*B13:E13)',
                'SUMPRODUCT((1-ISNUMBER(B18:E18)*(B18:E18>=FY_START))*(B13:E13>0)*B13:E13)', 1, 'B22')
R = '$B$17:$E$18'
BAD_DATES = (f'SUMPRODUCT(--NOT(ISBLANK({R})),--NOT(ISNUMBER({R})),--NOT(ISERROR({R})))'
             f'+SUMPRODUCT(--ISNUMBER({R}))-COUNTIF({R},">="&FY_START)')
bs['B29'] = rep(bs['B29'].value, f'SUMPRODUCT(--ISERROR({R}))', f'SUMPRODUCT(--ISERROR({R}))+{BAD_DATES}', 1, 'B29')
bs['A29'] = rep(bs['A29'].value, 'or Settings, or text or TRUE/FALSE instead of a number in Settings rows 46–57',
                'or Settings; text, TRUE/FALSE or a date before 1 Jul 2026 in Lodged on / Paid on (read as not '
                'lodged / not paid until retyped); or text or TRUE/FALSE instead of a number in Settings rows 46–57',
                1, 'A29')
dv = [d for d in bs.data_validations.dataValidation if str(d.sqref) == 'B17:E18']
assert len(dv) == 1 and dv[0].type == 'date' and not dv[0].showErrorMessage, dv
dv[0].showErrorMessage = True; dv[0].errorStyle = 'stop'; dv[0].errorTitle = 'Date only'
dv[0].error = ('Type the date you lodged or paid, for example 20/10/2026 (1 Jul 2026 to 31 Dec 2028). Text such as '
               '"yesterday" or "not yet", or TRUE/FALSE, is not a date: the quarter stays not lodged / not paid and '
               'it is counted in the Checks.')

# Cover F12: the same test for each quarter, plus obs 3 (lodged, unpaid, past the due date)
f12 = cv['F12'].value
for q, n in zip('BCDE', '1234'):
    S = f"'BAS Summary'!{q}"
    f12 = rep(f12, f'IF(OR({S}17="",AND({S}18="",N({S}13)>0)),IF({S}17="",',
              f'IF(OR(NOT({ok(S + "17")}),AND(NOT({ok(S + "18")}),N({S}13)>0)),IF(NOT({ok(S + "17")}),', 1, f'F12 Q{n}')
    old = f'"Q{n} BAS lodged – payment due "&TEXT({S}7,"ddd d mmm yyyy")'
    f12 = rep(f12, old, f'IF(TODAY()>{S}7,{old}&" · due date passed – pay when ready",{old})', 1, f'F12 Q{n} paid')
assert f12.count('(') == f12.count(')') and '17=""' not in f12 and '18=""' not in f12
cv['F12'] = f12

# ---- obs 1: >= 80% reads "At or over 80%"
bs['D25'] = rep(bs['D25'].value, '"Over 80% of $75,000', '"At or over 80% of $75,000', 2, 'D25')

# ---- obs 4: "Rules checked 1–7 Dec 2026" = the actual range of the As-at dates on Rules & Sources rows 5-24
asat = [int(sr[f'F{r}'].value.split()[0]) for r in range(5, 25)]
assert all(sr[f'F{r}'].value.endswith(' December 2026') for r in range(5, 25)) and (min(asat), max(asat)) == (1, 7), asat
ss['B3'] = rep(ss['B3'].value, OLD_L, NEW_L, 1, 'B3')
ss['B43'] = rep(ss['B43'].value, 'FY2026-27 values as at 7 Dec 2026.', 'FY2026-27 values, checked 1–7 Dec 2026.', 1, 'B43')
last = f'B{ss.max_row}'
ss[last] = rep(ss[last].value, OLD_L, NEW_L, 1, last)
sr['A2'] = rep(sr['A2'].value, f'{OLD_L}.', f'{NEW_L} (each row\'s As at date is when it was last checked).', 1, 'A2')
sr['A25'] = rep(sr['A25'].value, 'rules current to 7 December 2026.', 'rules checked 1–7 December 2026.', 1, 'A25')
ABOUT, ABOUT_NEW = 'The rules in this edition are current to 7 December 2026.', 'The rules in this edition were checked 1–7 December 2026.'
about = [(ws, c) for ws in wb for row in ws.iter_rows() for c in row if isinstance(c.value, str) and ABOUT in c.value]
assert [(ws.title, c.coordinate) for ws, c in about] == [('Start Here', 'B60'), ('BAS Summary', 'A47'),
                                                         ('Rules & Sources', 'A26')], about
for ws, c in about: c.value = rep(c.value, ABOUT, ABOUT_NEW, 1, c.coordinate)

# ---- footer on all 7 printed tabs
footed = []
for ws in wb:
    t = ws.oddFooter.center.text
    if t is None: continue
    assert t == PREV_FOOTER, (ws.title, t)
    ws.oddFooter.center.text = FOOTER; footed.append(ws.title)
assert footed == ['Start Here', 'Settings', 'Income', 'Expenses', 'BAS Summary', 'Example', 'Rules & Sources'], footed

# ---- Rules & Sources: version history row 3.20 and test log (rows from 31 rewritten, as in make_v319)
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
hist = [(VERSION, 'Lodged on / Paid on count only a real date: text or TRUE there is no longer read as lodged or paid, '
         'is counted in Checks and gets a Stop alert. Lodged but unpaid past the due date says "due date passed". '
         '"At or over 80%". Footers say "Rules checked 1–7 Dec 2026".', DATE)] + hist_old
assert test_hdr == ('Test case', f'v{PREV} test log: hand-worked result (all PASS, recalculated 9 Dec 2026)', 'Result')
tests = tests_old[:-1] + [
    ('V20 1–36', 'Q1 sale $1,100 (net GST 100): "yesterday" in Lodged on: Q1 "Due date passed", 1 issue, keep aside '
     '100.00; "not yet" in Paid on with a Lodged on date: "Lodged, not paid", keep aside 100.00, 1 issue. Text, TRUE '
     'and a date before 1 Jul 2026 in each of B17:E18: 1 issue each, never lodged or paid; a real date in each: 0.',
     'PASS'),
    tests_old[-1],
]
r = 31
for v, t, fd in hist: body(r, v, t, fd); r += 1
r += 1
header(r, 'Test case', f'v{VERSION} test log: hand-worked result (all PASS, recalculated 11 Dec 2026)', 'Result'); r += 1
for c, t, fd in tests: body(r, c, t, fd); r += 1

# ---- versions
sr['A25'] = rep(sr['A25'].value, f'Version {PREV}', f'Version {VERSION}', 1, 'edition')
cv['B7'] = rep(cv['B7'].value, f'v{PREV}', f'v{VERSION}', 1, 'Cover B7')
for c in ('B3', f'B{ss.max_row}'):
    ss[c] = rep(ss[c].value, f'Version {PREV}', f'Version {VERSION}', 1, c)

# ---- sweep: no old version or "current to" left on show (history and test-log rows from 31 excepted)
for ws in wb:
    for row in ws.iter_rows():
        for c in row:
            t = c.value
            if not isinstance(t, str) or (ws.title == 'Rules & Sources' and (c.row >= 31 or c.column == 6)): continue
            assert not re.search(rf'Version {re.escape(PREV)}\b|· v{re.escape(PREV)}\b', t), (ws.title, c.coordinate, t)
            assert not re.search(r'current to \d|values as at \d', t, re.I), (ws.title, c.coordinate, t)
            assert '"Over 80%' not in t, (ws.title, c.coordinate)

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
stats = inject(f'{tmp}/pp.xlsx', DST, '2026-12-11')   # cached results as at the build date (Athena QA v3.18 item 2)
shutil.rmtree(tmp)
assert not stats['missing'], stats['missing'][:5]
print('saved', DST, f"rich cells as shared strings {len(sst)}; formulas {stats['formulas']}, cached {stats['cached']}")
