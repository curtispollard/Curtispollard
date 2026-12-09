# v3.18 from v3.17 (Athena QA of v3.17, Pass 95, 9 Dec 2026, polish Q1-Q3; Curtis's "all zeros" question, 9 Dec 2026):
#  1  Q2 (important): Checks row 37 counted a negative G10 or G11, which a Simpler BAS user (most buyers) does not
#     report and cannot clear (a valid earlier-quarter supplier credit note in a quarter with few purchases).
#     New Settings choice "BAS reporting method" (C23, defined name BAS_METHOD; dropdown Simpler BAS / Full
#     reporting; default Simpler BAS). Row 37 counts a negative G10/G11 only when it is not "Simpler BAS" (a blank
#     or error counts, to be safe). Negative G1, 1A and 1B are counted on both methods. Label and note say so; the
#     Start Here Step 1 line names the new choice. No BAS figure (G1, G2, G3, 1A, 1B, G10, G11) changes.
#  2  Q1: BAS Summary A4 treats a "Licensed to" (Start Here C4) holding only tabs, non-breaking spaces, other
#     control characters or spaces as blank: TRIM(CLEAN(SUBSTITUTE(SUBSTITUTE(C4,UNICHAR(160)," "),CHAR(9)," "))),
#     so the counsel's fallback line shows; a real name is cleaned the same way.
#  3  Q3: the licence lead-ins on Start Here ("Single-user licence.", "One business per purchase.", "What's fine." ...)
#     are bold runs. v3.17 already had them as bold runs, but in openpyxl's inline-string form (<is><r>), which plain
#     readers report as unformatted text. v3.18 stores every rich-text cell in Excel's own form: a shared string
#     (xl/sharedStrings.xml) with a bold first run, which Excel, Google Sheets, LibreOffice and Quick Look all read.
#  4  Cached results (Curtis: "Why in the example on the sheet does it show all zeros?"): every formula carries its
#     computed value (cache_values.py: LibreOffice recalculates a copy; only the values are injected), so phone and
#     Mac Quick Look previews show the figures. fullCalcOnLoad stays on, so Excel and Sheets still recalculate.
# Version history row 3.18 and a V18 test-log row (Rules & Sources rows from 31 rewritten, as in make_v317).
#   python3 work/gst-v34/scripts/make_v318.py
import copy, os, re, shutil, sys, tempfile, zipfile, openpyxl
from openpyxl.styles import Alignment
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.cell.rich_text import CellRichText
sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from cache_values import inject

VERSION, PREV = '3.18', '3.17'
DATE = '9 December 2026'
FOOTER = (f'Version {VERSION} · Rules current to 1 Dec 2026 · Self-use tool, general information only · '
          'Not a registered tax or BAS agent')
OWNER = 'Fair Go Admin Co.'
SIMPLER, FULL = 'Simpler BAS', 'Full reporting'

HERE = os.path.dirname(os.path.abspath(__file__))
WORK = os.path.normpath(os.path.join(HERE, '..', '..'))
DIR = os.path.join(WORK, 'store-assets', 'for-curtis') + os.sep
SRC = DIR + f'Sole-Trader GST & BAS Tracker FY2026-27 v{PREV}.xlsx'
DST = os.environ.get('GST_V318_OUT') or DIR + f'Sole-Trader GST & BAS Tracker FY2026-27 v{VERSION}.xlsx'

wb = openpyxl.load_workbook(SRC, rich_text=True)      # keep the licence's bold runs
sb, cv, ss, sr, st = (wb[n] for n in ('BAS Summary', 'Cover', 'Start Here', 'Rules & Sources', 'Settings'))
def rep(s, old, new, n, ctx):
    assert s.count(old) == n, (ctx, old, s.count(old))
    return s.replace(old, new)
rich_cells = [c.coordinate for row in ss.iter_rows() for c in row if isinstance(c.value, CellRichText)]
assert rich_cells == ['B5'] + [f'B{r}' for r in range(51, 59)], rich_cells

# ---- 1: Settings "BAS reporting method" (rows 22-23 free; no formula refers to Settings rows 22-24)
assert all(st[f'{c}{r}'].value is None for r in (22, 23) for c in 'ABCDEFG')
assert not any(re.search(r"Settings!\$?[A-Z]+\$?2[23]\b", c.value) for w in wb for row in w.iter_rows() for c in row
               if isinstance(c.value, str) and c.value.startswith('='))
assert 'BAS_METHOD' not in wb.defined_names
HEAD_R, R = 22, 23
st[f'B{HEAD_R}'] = 'Your BAS'
st[f'B{HEAD_R}']._style = copy.copy(st['B3']._style)
st.row_dimensions[HEAD_R].height = 24
st[f'B{R}'] = 'BAS reporting method'
st[f'C{R}'] = SIMPLER
st[f'D{R}'] = ('Simpler BAS (most small businesses, GST turnover under $10m): you report G1, 1A and 1B only. '
               'Full reporting: you also report G2, G3, G10 and G11, and Checks also flags a negative G10 or G11.')
for c in 'BCD': st[f'{c}{R}']._style = copy.copy(st[f'{c}7']._style)    # label / cream unlocked input / grey note
assert st[f'C{R}'].protection.locked is False and st[f'C{R}'].fill.fgColor.rgb == '00FFF8E1'
st[f'D{R}'].alignment = Alignment(wrap_text=True, vertical='top')
st.merge_cells(f'D{R}:G{R}')
st.row_dimensions[R].height = 26
dv = DataValidation(type='list', formula1=f'"{SIMPLER},{FULL}"', allow_blank=False, showErrorMessage=True,
                    errorStyle='stop', errorTitle='Pick from the list',
                    error=f'Choose {SIMPLER} or {FULL} from the dropdown list.')
dv.add(f'C{R}'); st.add_data_validation(dv)
wb.defined_names['BAS_METHOD'] = DefinedName('BAS_METHOD', attr_text=f'Settings!$C${R}')
ss['C14'] = rep(ss['C14'].value, 'say whether you are registered for GST, and pick cash or accrual.',
                'say whether you are registered for GST, pick cash or accrual, and pick Simpler BAS or full reporting.', 1, 'C14')

# Checks row 37: negative G10/G11 only on full reporting
OLD37 = '=COUNTIF(B8:E8,"<0")+COUNTIF(B11:E11,"<0")+COUNTIF(B12:E12,"<0")+COUNTIF(B15:E15,"<0")+COUNTIF(B16:E16,"<0")'
assert sb['B37'].value == OLD37 and '+B37+' in sb['B33'].value
sb['B37'] = ('=COUNTIF(B8:E8,"<0")+COUNTIF(B11:E11,"<0")+COUNTIF(B12:E12,"<0")'
             f'+IF(IFERROR(BAS_METHOD="{SIMPLER}",FALSE),0,COUNTIF(B15:E15,"<0")+COUNTIF(B16:E16,"<0"))')
sb['A37'] = rep(sb['A37'].value, 'Quarters with a negative G1, 1A, 1B, G10 or G11 (',
                'Quarters with a negative G1, 1A or 1B, or (full reporting only) G10 or G11 (', 1, 'A37')
sb['C37'] = rep(sb['C37'].value, 'A negative G10 or G11 (full reporting only) usually comes from an earlier-quarter supplier '
                'credit note in a quarter with few purchases.',
                'A negative G10 or G11 usually comes from an earlier-quarter supplier credit note in a quarter with few '
                f'purchases. It is counted only when Settings → BAS reporting method is {FULL}: Simpler BAS does not '
                'report G10 or G11.', 1, 'C37')
sb.row_dimensions[37].height = 58

# ---- 2: "Licensed to" whitespace (tab, non-breaking space, other control characters) = blank
f4 = sb['A4'].value
assert f4.count("TRIM('Start Here'!$C$4&\"\")") == 2, f4
CLEANED = "TRIM(CLEAN(SUBSTITUTE(SUBSTITUTE('Start Here'!$C$4&\"\",_xlfn.UNICHAR(160),\" \"),CHAR(9),\" \")))"
sb['A4'] = f4.replace("TRIM('Start Here'!$C$4&\"\")", CLEANED)

# ---- footer on all 7 tabs from VERSION
footed = []
for ws in wb:
    t = ws.oddFooter.center.text
    if t is None: continue
    assert t == FOOTER.replace(VERSION, PREV), (ws.title, t)
    ws.oddFooter.center.text = FOOTER; footed.append(ws.title)
assert footed == ['Start Here', 'Settings', 'Income', 'Expenses', 'BAS Summary', 'Example', 'Rules & Sources'], footed

# ---- Rules & Sources: version history row 3.18 and test log (rows from 31 rewritten, as in make_v317)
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
hist = [(VERSION, 'New Settings choice "BAS reporting method" (Simpler BAS or Full reporting): Checks count a negative '
         'G10 or G11 only on full reporting. A "Licensed to" holding only tabs or non-breaking spaces counts as blank. '
         'Licence lead-ins bold in every app; every formula saved with its result. No BAS figure changes.', DATE)] + hist_old
assert test_hdr == ('Test case', f'v{PREV} test log: hand-worked result (all PASS, recalculated 9 Dec 2026)', 'Result')
tests = tests_old[:-1] + [
    ('V18 1–5', 'Earlier-quarter supplier credit note -$440 alone in Q2 (G11 Q2 -440): Simpler BAS, Checks row 37 = 0 and '
     '"All clear"; Full reporting, row 37 = 1. Negative 1A still counted on Simpler BAS. "Licensed to" holding only a tab '
     'or a non-breaking space: the fallback line. G1, 1A, 1B, G10 and G11 unchanged on every earlier case; no error values.',
     'PASS'),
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

# ---- save, then post-process the package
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
def excel_rpr(m):   # Excel's own run-property order (b first ... rFont last); <b val="1"/> as Excel writes it, <b/>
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
if os.environ.get('GST_V318_PRE'): shutil.copy(f'{tmp}/pp.xlsx', os.environ['GST_V318_PRE'])   # for the cache check
stats = inject(f'{tmp}/pp.xlsx', DST, '2026-12-09')
shutil.rmtree(tmp)
print('saved', DST, f"rich cells as shared strings {len(sst)}; formulas {stats['formulas']}, cached {stats['cached']}")
