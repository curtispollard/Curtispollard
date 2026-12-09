# v3.17 from v3.16 (Curtis approved the single-user licence and "Licensed to" field, 9 Dec 2026; Australian Counsel's
# wording in work/gst-tests/LICENCE_v317.md; polish items P1-P4 from the v3.16 sign-off, 9 Dec 2026):
#  1  Licence. Start Here rows 4-5 (old rows 4-45 move down 3): LICENSED_TO_PROMPT label in B4, an unlocked cream input
#     cell C4:E4 with the Data Validation help text (input message), and LICENCE_SHORT in B5:H5. LICENCE_FULL as a
#     headed "Licence" section near the bottom of Start Here (after "What this doesn't cover", with a page break
#     before it), above "About this workbook" (the tools-not-advice disclaimer it points to, "on this tab") and the
#     version line. Every licence string is read from LICENCE_v317.md, so the wording is verbatim.
#     BAS Summary A4: a small grey line inside the print area (a page footer cannot read a cell without macros):
#     "Licensed to <name> · Single-user licence · © 2026 Curtis Pollard", or "Single-user licence · © 2026 Curtis
#     Pollard" when the field is blank (counsel: no "Licensed to", no error, no nagging text). It reads only the
#     Start Here cell and never feeds a figure or a check. "© 2026 Curtis Pollard" form (business name not registered).
#     The help text's example name "Sam Lee Landscaping" is replaced by the Example tab's fictional landscaper,
#     "Saltbush Garden Care", as counsel's note asks when the two clash.
#  2  P4 metadata: docProps core creator and lastModifiedBy, and docProps app Company, are "Fair Go Admin Co." (the old
#     "Aussie Admin Sheets" creator is gone from every part of the file).
#  3  P1: the G15/G16 note names the Checks flags that G10/G11 leave out, and the two that stay in.
#  4  P2: Checks row 37 also counts quarters with a negative G10 or G11 (so they add to Total issues); label and note
#     say so. No BAS figure (G1, G2, G3, 1A, 1B, G10, G11) changes.
#  5  P3: BAS Summary row 29 (first Checks label) tall enough for its 5 lines, so it is not clipped in print or previews.
# Version history row 3.17 and a V17 test-log row (Rules & Sources rows from 31 rewritten, as in make_v316).
#   python3 work/gst-v34/scripts/make_v317.py
import copy, os, re, shutil, tempfile, zipfile, openpyxl
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.pagebreak import Break

VERSION, PREV = '3.17', '3.16'
DATE = '9 December 2026'
FOOTER = (f'Version {VERSION} · Rules current to 1 Dec 2026 · Self-use tool, general information only · '
          'Not a registered tax or BAS agent')
OWNER = 'Fair Go Admin Co.'
COPY = '© 2026 Curtis Pollard'

HERE = os.path.dirname(os.path.abspath(__file__))
WORK = os.path.normpath(os.path.join(HERE, '..', '..'))
DIR = os.path.join(WORK, 'store-assets', 'for-curtis') + os.sep
SRC = DIR + f'Sole-Trader GST & BAS Tracker FY2026-27 v{PREV}.xlsx'
DST = os.environ.get('GST_V317_OUT') or DIR + f'Sole-Trader GST & BAS Tracker FY2026-27 v{VERSION}.xlsx'
LIC = open(os.path.join(WORK, 'gst-tests', 'LICENCE_v317.md'), encoding='utf-8').read()

# ---- licence wording, verbatim from LICENCE_v317.md
def section(n):
    m = re.search(rf'^## {n}\. .*?$(.*?)(?=^## |\Z)', LIC, re.S | re.M)
    assert m, n
    return m.group(1)
def runs(md):  # '**Bold.** rest' -> [(text, bold), ...]
    out = [(t, i % 2 == 1) for i, t in enumerate(md.split('**')) if t]
    assert md.count('**') % 2 == 0, md
    return out
SHORT_MD = re.search(r'^> (.+)$', section(1), re.M).group(1)
s2 = section(2)
full_body = s2.split('\n---\n')[1].strip()          # between the two rules
FULL_MD = [p.strip() for p in full_body.split('\n\n') if p.strip()]
assert FULL_MD[0] == '**Licence**' and FULL_MD[1] == f'{COPY}. All rights reserved.' and len(FULL_MD) == 9, FULL_MD[:2]
s4 = section(4)
LABEL = re.search(r'\*\*Cell label \(Start Here\):\*\*\s*> (.+)', s4).group(1).strip()
HELP_TITLE = re.search(r'- Title: `([^`]+)`', s4).group(1)
HELP_MSG = re.search(r'- Message:\s*> (.+)', s4).group(1).strip()
assert LABEL == 'Licensed to (your business name)' and HELP_TITLE == 'Licensed to (optional)', (LABEL, HELP_TITLE)
EX_OLD, EX_NEW = 'Sam Lee Landscaping', 'Saltbush Garden Care'   # counsel: use the Example tab's landscaper if they clash
assert HELP_MSG.count(EX_OLD) == 1
HELP_MSG = HELP_MSG.replace(EX_OLD, EX_NEW)
assert len(HELP_TITLE) <= 32 and len(HELP_MSG) <= 255, (len(HELP_TITLE), len(HELP_MSG))
FOOT_FILLED = re.search(r'When the cell is filled: `([^`]+)`', s4).group(1)
FOOT_BLANK = re.search(r'When it is blank: `([^`]+)`', s4).group(1)
assert FOOT_FILLED == f'Licensed to [name] · Single-user licence · {COPY}' and FOOT_BLANK == f'Single-user licence · {COPY}'

wb = openpyxl.load_workbook(SRC)
sb, cv, ss, sr, ex = (wb[n] for n in ('BAS Summary', 'Cover', 'Start Here', 'Rules & Sources', 'Example'))
assert ex['A1'].value == f'Worked example · {EX_NEW} (fictional)', ex['A1'].value
def rep(s, old, new, n, ctx):
    assert s.count(old) == n, (ctx, old, s.count(old))
    return s.replace(old, new)

# ---- 1a: Start Here, move rows to make room (no formula anywhere refers to Start Here; no CF, DV or breaks on it)
assert not ss.conditional_formatting and not ss.data_validations.dataValidation and not ss.row_breaks.brk
assert not any(isinstance(c.value, str) and "'Start Here'!" in c.value for w in wb for row in w.iter_rows() for c in row)
assert ss['B4'].value == 'What this does' and ss['B42'].value == "What this doesn't cover"
assert ss['B47'].value.startswith('About this workbook.') and ss['B50'].value.startswith('FY2026-27 · Version')
assert all(ss[f'{c}{r}'].value is None for r in (46, 49) for c in 'ABCDEFGH')
TOP, LIC_ROWS = 3, len(FULL_MD)                # 3 new rows at the top; 9 licence rows (heading, ©, 7 paragraphs)
LIC_START = 45 + TOP + 2                       # old 45 -> 48 (end of "doesn't cover"), 49 blank, licence from 50
TAIL = LIC_START + LIC_ROWS + 1 - 47           # old 47-50 (About, blank, version) start after one blank row
heights = {r: ss.row_dimensions[r].height for r in range(1, 51)}
merged = [r for r in ss.merged_cells.ranges if r.min_row >= 4]
for r in merged: ss.unmerge_cells(str(r))
ss.move_range('A47:H50', rows=TAIL)
ss.move_range('A4:H45', rows=TOP)
def shift(r): return r + (TOP if r <= 45 else TAIL if r >= 47 else 0)
for r in merged: ss.merge_cells(start_row=shift(r.min_row), start_column=r.min_col, end_row=shift(r.max_row), end_column=r.max_col)
for r in range(4, 80): ss.row_dimensions[r].height = None
for r in range(4, 51):
    if r != 46 and heights[r]: ss.row_dimensions[shift(r)].height = heights[r]

INK, GREEN_, GREY = '002B2B2B', '00183A2F', '006B6B6B'
thin = Side(style='thin', color='00D9D4C7')
# row 4: label + unlocked input; row 5: LICENCE_SHORT; row 6 blank
ss['B4'] = LABEL
ss['B4'].font = Font(name='Calibri', sz=10, b=True, color=GREEN_)
ss['B4'].alignment = Alignment(vertical='center')
ss.merge_cells('C4:E4')
for c in 'CDE':
    cell = ss[f'{c}4']
    cell.fill = PatternFill('solid', fgColor='00FFF8E1')                      # cream = you type here (colour key)
    cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
    cell.protection = Protection(locked=False)
    cell.font = Font(name='Calibri', sz=10, color=INK)
    cell.alignment = Alignment(horizontal='left', vertical='center')
ss.row_dimensions[4].height = 22
dv = DataValidation(allow_blank=True, showInputMessage=True, promptTitle=HELP_TITLE, prompt=HELP_MSG)
dv.add('C4:E4'); ss.add_data_validation(dv)
def rich(md, sz=10, color=INK):
    return CellRichText([TextBlock(InlineFont(rFont='Calibri', sz=sz, b=b or None, color=color), t) for t, b in runs(md)])
ss['B5'] = rich(SHORT_MD, 9.5, GREY)
ss['B5'].alignment = Alignment(wrap_text=True, vertical='top')
ss.merge_cells('B5:H5'); ss.row_dimensions[5].height = 28

# ---- 1b: LICENCE_FULL section
ss.row_breaks.append(Break(id=LIC_START - 1))   # the licence starts a new printed page
r = LIC_START
ss[f'B{r}'] = 'Licence'
ss[f'B{r}'].font = Font(name='Calibri', sz=13, b=True, color=GREEN_)
ss[f'B{r}'].alignment = Alignment(vertical='top')
ss.row_dimensions[r].height = 22
for md in FULL_MD[1:]:
    r += 1
    ss[f'B{r}'] = rich(md)
    ss[f'B{r}'].alignment = Alignment(wrap_text=True, vertical='top')
    ss.merge_cells(f'B{r}:H{r}')
    plain = md.replace('**', '')
    ss.row_dimensions[r].height = 15 * -(-len(plain) // 135) + 5
assert r == LIC_START + LIC_ROWS - 1 and ss[f'B{r + 2}'].value.startswith('About this workbook.')

# ---- 1c: BAS Summary A4, "Licensed to" line (Start Here C4)
assert all(sb[f'{c}4'].value is None for c in 'ABCDEFG')
sb['A4'] = (f'=IFERROR(IF(TRIM(\'Start Here\'!$C$4&"")="","{FOOT_BLANK}",'
            f'"{FOOT_FILLED.split("[name]")[0]}"&TRIM(\'Start Here\'!$C$4&"")&"{FOOT_FILLED.split("[name]")[1]}"),'
            f'"{FOOT_BLANK}")')
sb['A4'].font = Font(name='Calibri', sz=8, color=GREY)
sb['A4'].alignment = Alignment(horizontal='left', vertical='center', wrap_text=False)

# ---- 3: G15/G16 note (P1): name the flags, and the two that stay in
OLD_NOTE = (' Held-back purchases (no tax invoice, or a row flagged in Checks) are left out until the credit can be '
            'claimed, as in 1B, so they are counted once.')
NOTE = (" Left out until the credit can be claimed, as in 1B, so each is counted once: rows flagged 'Need tax invoice', "
        "'Invoice GST is more than 1/11', a car or earlier-quarter credit note to fix, or 'Pick…'. Rows flagged 'Business "
        "use' or 'Invoice GST is not a number' stay in until fixed (see Checks).")
for rr in (15, 16):
    sb[f'G{rr}'] = rep(sb[f'G{rr}'].value, OLD_NOTE, NOTE, 1, f'G{rr}')
# make sure the note names exactly the M conditions in the G10/G11 formulas
f15 = sb['B15'].value
assert all(k in f15 for k in ('"<>Need tax invoice (over $82.50)"', '"<>Invoice GST is more than 1/11 of the amount"',
                              '"<>Car credit note*"', '"<>Earlier-quarter*"', '"<>Pick*"')) and f15.count('$M$5:$M$504') == 5

# ---- 4: Checks row 37 counts negative G10/G11 too (P2)
assert sb['B37'].value == '=COUNTIF(B8:E8,"<0")+COUNTIF(B11:E11,"<0")+COUNTIF(B12:E12,"<0")', sb['B37'].value
assert '+B37+' in sb['B33'].value
sb['B37'] = sb['B37'].value + '+COUNTIF(B15:E15,"<0")+COUNTIF(B16:E16,"<0")'
sb['A37'] = rep(sb['A37'].value, 'Quarters with a negative G1, 1A or 1B (', 'Quarters with a negative G1, 1A, 1B, G10 or G11 (', 1, 'A37')
sb['C37'] = rep(sb['C37'].value, 'how to report this quarter.', 'how to report this quarter. A negative G10 or G11 (full '
                'reporting only) usually comes from an earlier-quarter supplier credit note in a quarter with few purchases.', 1, 'C37')
sb.row_dimensions[37].height = 44
# P3: the first Checks label (A29, 5 wrapped lines in column A) was clipped top and bottom at 44 pt in every render
assert sb.row_dimensions[29].height == 44 and sb['A29'].alignment.wrap_text
sb.row_dimensions[29].height = 66

# ---- footer on all 7 tabs from VERSION
footed = []
for ws in wb:
    t = ws.oddFooter.center.text
    if t is None: continue
    assert t == FOOTER.replace(VERSION, PREV), (ws.title, t)
    ws.oddFooter.center.text = FOOTER; footed.append(ws.title)
assert footed == ['Start Here', 'Settings', 'Income', 'Expenses', 'BAS Summary', 'Example', 'Rules & Sources'], footed

# ---- Rules & Sources: version history row 3.17 and test log (rows from 31 rewritten, as in make_v316)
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
hist = [(VERSION, f'Single-user licence: a "Licensed to" field and the licence summary at the top of Start Here, the full '
         f'licence near the bottom, and a small "Licensed to" line on the BAS Summary ({COPY}). Checks also count a '
         'quarter with a negative G10 or G11; the G10/G11 note names the rows it leaves out. No BAS figure changes.', DATE)] + hist_old
assert test_hdr == ('Test case', f'v{PREV} test log: hand-worked result (all PASS, recalculated 8 Dec 2026)', 'Result')
tests = tests_old[:-1] + [
    ('V17 1–6', '"Licensed to" blank: BAS Summary A4 reads "Single-user licence · © 2026 Curtis Pollard"; filled with a '
     'name: "Licensed to <name> · Single-user licence · © 2026 Curtis Pollard"; all BAS figures identical either way. '
     'Earlier-quarter supplier credit note of -$440 alone in Q2: G11 Q2 -440, 1A Q2 40, Checks row 37 counts 1 (was 0); '
     'capital credit note alone in Q3: G10 negative, counted. G1, 1A, 1B, G10 and G11 unchanged on every earlier case; '
     f'print footer "Version {VERSION}" on all 7 tabs; no error values.', 'PASS'),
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
ver_row = shift(50)
for c in ('B3', f'B{ver_row}'):
    ss[c] = rep(ss[c].value, f'Version {PREV}', f'Version {VERSION}', 1, c)

# ---- 2: metadata (core here; app.xml Company after saving, as openpyxl writes its own app.xml)
wb.properties.creator = OWNER
wb.properties.lastModifiedBy = OWNER
wb.calculation.fullCalcOnLoad = True
tmp = tempfile.mkdtemp()
wb.save(f'{tmp}/out.xlsx')
APP = ('<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">'
       f'<Application>Microsoft Excel Compatible / Openpyxl {openpyxl.__version__}</Application>'
       f'<AppVersion>3.1</AppVersion><Company>{OWNER}</Company></Properties>')
with zipfile.ZipFile(f'{tmp}/out.xlsx') as zin, zipfile.ZipFile(DST, 'w', zipfile.ZIP_DEFLATED) as zout:
    for item in zin.infolist():
        data = zin.read(item.filename)
        if item.filename == 'docProps/app.xml':
            assert b'<Company>' not in data; data = APP.encode()
        assert b'Aussie Admin' not in data, item.filename
        zout.writestr(item, data)
shutil.rmtree(tmp)
print('saved', DST)
