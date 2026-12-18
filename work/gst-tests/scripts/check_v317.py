# Checks v3.17 (single-user licence and "Licensed to" field, Curtis approved 9 Dec 2026, wording in
# work/gst-tests/LICENCE_v317.md; v3.16 sign-off polish P1-P4) on the recalculated files (today = 2 Dec 2026).
# Expected text is read from LICENCE_v317.md itself (nothing is read back from the sheet as an expectation).
#   L   Licence: LICENSED_TO_PROMPT label + unlocked input cell + help text on Start Here, LICENCE_SHORT beside it,
#       LICENCE_FULL verbatim as a headed section on Start Here, "© 2026 Curtis Pollard" form; BAS Summary echoes the
#       field ("Licensed to <name> · Single-user licence · © 2026 Curtis Pollard"), with counsel's blank fallback
#       ("Single-user licence · © 2026 Curtis Pollard"), and never changes a figure.
#   M   Metadata: creator, last modified by and company "Fair Go Admin Co."; no "Aussie Admin" in any part (P4).
#   N   A negative G10 or G11 is counted in Checks row 37 and Total issues (P2).
#   P   G15/G16 note names the flags left out and the two that stay in (P1); first Checks row not clipped (P3).
#   F/V Footer "Version 3.17" on all 7 tabs; version 3.17 everywhere, history row and V17 test-log row.
#   C   Control: no #REF!, #VALUE!, #NAME? (or other error value) in the recalculated tracker or any v17 file.
import openpyxl, os, re, zipfile
RUN = os.environ['GST_RUN'] + '/ath/calc/'
TRK = os.environ['GST_TRACKER']
HERE = os.path.dirname(os.path.abspath(__file__))
MD = open(os.path.join(HERE, '..', 'LICENCE_v317.md'), encoding='utf-8').read()
C = {}
def v(f, s, c):
    if f not in C: C[f] = openpyxl.load_workbook(RUN + f + '.xlsx', data_only=True)
    return C[f][s][c].value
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
B, E = 'BAS Summary', 'Expenses'

# ---- expected wording, from LICENCE_v317.md
def sec(title):
    i = MD.index(f'## {title}'); j = MD.find('\n## ', i + 1)
    return MD[i:j if j > 0 else None]
plain = lambda t: t.replace('**', '').strip()
SHORT = plain(re.search(r'^> (.*)$', sec('1. LICENCE_SHORT'), re.M).group(1))
parts = [p for p in re.split(r'^---$', sec('2. LICENCE_FULL'), flags=re.M)]
FULL = [plain(p) for p in parts[1].strip().split('\n\n')]     # first block between the two rules
s4 = sec('4. LICENSED_TO_PROMPT')
LABEL = re.search(r'Cell label \(Start Here\):\*\*\s+> (.*)', s4).group(1).strip()
TITLE = re.search(r'Title: `(.*?)`', s4).group(1)
MSG = re.search(r'Message:\s+> (.*)', s4).group(1).strip().replace('Sam Lee Landscaping', 'Saltbush Garden Care')
FILLED = re.search(r'When the cell is filled: `(.*?)`', s4).group(1)
BLANK = re.search(r'When it is blank: `(.*?)`', s4).group(1)
assert FULL[0] == 'Licence' and len(FULL) == 9 and FULL[1].startswith('© 2026 Curtis Pollard.'), FULL[:2]
assert BLANK == 'Single-user licence · © 2026 Curtis Pollard' and FILLED.startswith('Licensed to [name] · ')
named = lambda n: FILLED.replace('[name]', n)

wb = openpyxl.load_workbook(TRK)
sh, rs, bs, cv = wb['Start Here'], wb['Rules & Sources'], wb['BAS Summary'], wb['Cover']
def texts(ws):
    return {c.coordinate: c.value for row in ws.iter_rows() for c in row if isinstance(c.value, str)}
sht = texts(sh)

# ---- L1: label + unlocked input + help text, near the top of Start Here
lab = [k for k, t in sht.items() if t == LABEL]
inp = None
if len(lab) == 1:
    lc = sh[lab[0]]
    inp = sh.cell(lc.row, lc.column + 1)
flag('L1-1', f'Start Here: label "{LABEL}" once, in the top 6 rows', len(lab) == 1 and sh[lab[0]].row <= 6, lab)
flag('L1-2', 'Start Here: the cell right of the label is an unlocked, empty, cream input cell',
     inp is not None and inp.protection.locked is False and inp.value is None and inp.fill.fgColor.rgb == '00FFF8E1',
     inp and (inp.coordinate, inp.protection.locked, inp.value, inp.fill.fgColor.rgb))
dvs = [d for d in sh.data_validations.dataValidation if inp is not None and inp.coordinate in d.sqref]
flag('L1-3', f'Input cell help text: title "{TITLE}" and counsel\'s message (Example tab landscaper as the example name)',
     len(dvs) == 1 and dvs[0].showInputMessage and dvs[0].promptTitle == TITLE and dvs[0].prompt == MSG
     and len(MSG) <= 255 and len(TITLE) <= 32, [(d.promptTitle, d.prompt) for d in dvs])
# ---- L2: LICENCE_SHORT verbatim, beside or below the label
short = [k for k, t in sht.items() if t == SHORT]
flag('L2', 'LICENCE_SHORT verbatim on Start Here, beside or just below the "Licensed to" label',
     len(short) == 1 and lab and 0 <= sh[short[0]].row - sh[lab[0]].row <= 2, short)
# ---- L3: LICENCE_FULL verbatim, headed, rows in order, on Start Here (where the disclaimer is: "on this tab")
head = [k for k, t in sht.items() if t == 'Licence']
ok3, got3 = False, head
if len(head) == 1:
    hc = sh[head[0]]
    got3 = [sh.cell(hc.row + i, hc.column).value for i in range(len(FULL))]
    ok3 = got3 == FULL and hc.font.b and hc.font.sz >= 12
flag('L3-1', f'LICENCE_FULL verbatim on Start Here: bold "Licence" heading, then its {len(FULL) - 1} paragraphs in order', ok3, got3)
about = [sh[k].row for k, t in sht.items() if t.startswith('About this workbook.')]
dont = [sh[k].row for k, t in sht.items() if t == "What this doesn't cover"]
flag('L3-2', 'Licence section sits below "What this doesn\'t cover" and above the "About this workbook" disclaimer (same tab)',
     head and about and dont and dont[0] < sh[head[0]].row < about[0] and 'See the disclaimer on this tab.' in FULL[6])
everything = [t for ws in wb for t in texts(ws).values()]
flag('L4', 'Copyright form "© 2026 Curtis Pollard" (not "trading as": business name not registered yet)',
     any('© 2026 Curtis Pollard. All rights reserved.' == t for t in everything)
     and not any('trading as' in t for t in everything))
# ---- L5-L8: the BAS Summary line
f4 = bs['A4'].value
flag('L5', 'BAS Summary A4 (inside the print area, near the top) reads the Start Here input cell, small and grey',
     isinstance(f4, str) and inp is not None and f"'Start Here'!${inp.column_letter}${inp.row}" in f4
     and bs['A4'].font.sz <= 9 and not bs.print_area, f4)
rt =openpyxl.load_workbook(os.environ['GST_RUN'] + '/rt/out/tracker.xlsx', data_only=True)
flag('L6-1', f'Shipped tracker, field blank: BAS Summary A4 = "{BLANK}"', rt[B]['A4'].value == BLANK, rt[B]['A4'].value)
case('L6-2', 'Field blank with entries: fallback text', [('v17_lic_blank', B, 'A4', BLANK)])
case('L6-3', 'Field only spaces: fallback text', [('v17_lic_spaces', B, 'A4', BLANK)])
case('L7-1', 'Field "Sam Lee Landscaping": "Licensed to Sam Lee Landscaping · Single-user licence · © 2026 Curtis Pollard"',
     [('v17_lic_named', B, 'A4', named('Sam Lee Landscaping'))])
case('L7-2', 'Field with spaces round the name: trimmed', [('v17_lic_padded', B, 'A4', named('Saltbush Garden Care'))])
grid = lambda f: [[v(f, B, f'{c}{r}') for c in 'BCDEF'] for r in range(6, 46)] + [[v(f, 'Cover', 'B13')]]
same = grid('v17_lic_blank') == grid('v17_lic_named') == grid('v17_lic_padded') == grid('v17_lic_spaces')
flag('L8', 'The field changes no figure: BAS Summary B6:F45 and the Cover identical whether it is blank, filled or spaces',
     same and v('v17_lic_named', B, 'B16') == 396 and v('v17_lic_named', B, 'D15') == 2200)
# ---- M: metadata
with zipfile.ZipFile(TRK) as z:
    core, app = z.read('docProps/core.xml').decode(), z.read('docProps/app.xml').decode()
    old = [n for n in z.namelist() if b'Aussie Admin' in z.read(n)]
flag('M1', 'docProps/core.xml: creator and last modified by are "Fair Go Admin Co."',
     '<dc:creator>Fair Go Admin Co.</dc:creator>' in re.sub(r' xmlns:\w+="[^"]*"', '', core)
     and wb.properties.creator == 'Fair Go Admin Co.' and wb.properties.lastModifiedBy == 'Fair Go Admin Co.', core)
flag('M2', 'docProps/app.xml: Company is "Fair Go Admin Co."', '<Company>Fair Go Admin Co.</Company>' in app, app)
flag('M3', 'No part of the file mentions "Aussie Admin"', not old, old)
# ---- N: negative G10/G11 in Checks (P2)
f = 'v17_neg_g11'
case('N1', 'Earlier-quarter supplier credit note -$440 alone in Q2: G11 2,200/-440, 1B Q1 200, 1A Q2 40; Checks row 37 = 1, Total issues 1 (v3.16: 0)',
     [(f, B, 'B16', 2200), (f, B, 'C16', -440), (f, B, 'B12', 200), (f, B, 'C11', 40), (f, B, 'C12', 0),
      (f, B, 'B37', 1), (f, B, 'B33', 2), (f, E, 'M6', 'OK')])   # v3.23: +1, Q1 has entries and no Lodged on date and 2 Dec 2026 is past its due date (Athena final QA v3.22 obs 1)
f = 'v17_neg_g10'
case('N2', 'Capital credit note -$1,100 alone in Q3: G10 3,300/-1,100, 1B Q2 300, 1A Q3 100; Checks row 37 = 1, Total issues 1 (v3.16: 0)',
     [(f, B, 'C15', 3300), (f, B, 'D15', -1100), (f, B, 'C12', 300), (f, B, 'D11', 100),
      (f, B, 'B37', 1), (f, B, 'B33', 1)])
case('N3', 'Control: no negative label, row 37 = 0', [('v17_lic_blank', B, 'B37', 0)])
# v3.18 (v3.17 QA Q2): G10/G11 count only on full reporting (Settings BAS_METHOD); check_v318.py asserts that wording.
flag('N4', 'Row 37 label and formula cover G10 and G11',
     (bs['A37'].value.startswith('Quarters with a negative G1, 1A, 1B, G10 or G11 (')
      and bs['B37'].value == '=COUNTIF(B8:E8,"<0")+COUNTIF(B11:E11,"<0")+COUNTIF(B12:E12,"<0")+COUNTIF(B15:E15,"<0")+COUNTIF(B16:E16,"<0")'
      and 'A negative G10 or G11 (full reporting only)' in bs['C37'].value)
     or (bs['A37'].value.startswith('Quarters with a negative G1, 1A or 1B, or (full reporting only) G10 or G11 (')
         and bs['B37'].value == '=COUNTIF(B8:E8,"<0")+COUNTIF(B11:E11,"<0")+COUNTIF(B12:E12,"<0")'
                                '+IF(IFERROR(BAS_METHOD="Simpler BAS",FALSE),0,COUNTIF(B15:E15,"<0")+COUNTIF(B16:E16,"<0"))'
         and 'A negative G10 or G11 usually comes from' in bs['C37'].value), bs['A37'].value)
# ---- P: polish
NOTE = (" Left out until the credit can be claimed, as in 1B, so each is counted once: rows flagged 'Need tax invoice', "
        "'Invoice GST is more than 1/11', a car or earlier-quarter credit note to fix, or 'Pick…'. Rows flagged 'Business "
        "use' or 'Invoice GST is not a number' stay in until fixed (see Checks).")
flag('P1', 'G15/G16 note names the flags left out of G10/G11 and the two that stay in (no "a row flagged in Checks")',
     all(bs[f'G{r}'].value.endswith(NOTE) and 'a row flagged in Checks' not in bs[f'G{r}'].value for r in (15, 16)))
flag('P3', 'BAS Summary row 29 (first Checks label, 5 wrapped lines) is at least 60 pt tall, so it is not clipped',
     (bs.row_dimensions[29].height or 0) >= 60, bs.row_dimensions[29].height)
# ---- F: footer
# v3.18: the shown version moves on, so F, V-1, V-2 and V-3 accept 3.17 or later in the same places and formats
# (check_v318.py asserts 3.18 exactly), and V-3 finds the 3.17 history row and V17 test-log row wherever they now sit.
# v3.20 (Athena QA of v3.19, obs 4): "Rules current to 7 Dec 2026" overstated the check dates, so the line now reads
# "Rules checked 1–7 Dec(ember) 2026"; these patterns accept either wording, and the test-log header date may move on.
def shown(pat, t):
    m = re.fullmatch(pat, t or '')
    return m is not None and tuple(int(x) for x in m.group(1).split('.')) >= (3, 17)
# v3.19 (Athena QA of v3.18, polish 1): "Rules current to" moved from 1 to 7 Dec 2026 (latest As-at date), so the
# date in these patterns accepts 1 or 7 December; nothing else in the expectation changed.
# v3.24: rules checked 1–17 Dec (F16/F17 re-checked 17 Dec 2026) also accepted
FOOT = (r'Version (3\.\d+) · Rules (?:current to [17]|checked 1–1?7) Dec 2026 · Self-use tool, general information only · '
        r'Not a registered tax or BAS agent')
for t in ('Start Here', 'Settings', 'Income', 'Expenses', 'BAS Summary', 'Example', 'Rules & Sources'):
    flag(f'F-{t}', f'{t}: print footer reads "Version 3.17 (or later) · ..."', shown(FOOT, wb[t].oddFooter.center.text), wb[t].oddFooter.center.text)
others = [(ws.title, x) for ws in wb for hf in (ws.oddFooter, ws.evenFooter, ws.firstFooter, ws.oddHeader)
          for x in (hf.left.text, hf.center.text, hf.right.text) if x and re.search(r'Version 3\.(?:\d|1[0-6])\b', x)]
flag('F-ALL', 'No header or footer on any tab shows a version before 3.17', not others, others)
# ---- V: version 3.17
ver = [k for k, t in sht.items() if shown(r'FY2026-27 · Version (3\.\d+) · Rules (?:current to [17]|checked 1–1?7) December 2026', t)]
flag('V-1', 'Version 3.17 or later on the Cover (B7), Start Here (B3 and the last line), Rules & Sources edition (A25) and test-log header',
     shown(r'FY2026-27 · 1 Jul 2026 to 30 Jun 2027 · v(3\.\d+)', cv['B7'].value) and shown(r'Version (3\.\d+)  ·.*', sh['B3'].value)
     and len(ver) == 1 and sh[ver[0]].row == sh.max_row and shown(r'Edition: Version (3\.\d+), .*', str(rs['A25'].value))
     and any(shown(r'v(3\.\d+) test log: hand-worked result \(all PASS, recalculated \d+ Dec 2026\)', rs[f'B{r}'].value) for r in range(50, 66)))
stale = [(s, c) for s in wb.sheetnames for c, t in texts(wb[s]).items() if re.search(r'Version 3\.16\b|· v3\.16\b|v3\.16 test log', t)
         and not (s == 'Rules & Sources' and str(wb[s][f'A{wb[s][c].row}'].value).startswith('V16 '))]  # V16 log row is history
flag('V-2', 'No "Version 3.16" / "v3.16" left on show anywhere (the V16 test-log row is history)', not stale, stale)
h17 = [r for r in range(31, 45) if rs[f'A{r}'].value == '3.17']
flag('V-3', 'Version history: 3.17 (9 December 2026) directly above 3.16; V17 row in the test log, before "Random"',
     rs['A30'].value == 'Version' and len(h17) == 1 and rs[f'F{h17[0]}'].value == '9 December 2026'
     and 'licence' in rs[f'B{h17[0]}'].value and f'B{h17[0]}:E{h17[0]}' in {str(r) for r in rs.merged_cells.ranges}
     and rs[f'A{h17[0] + 1}'].value == '3.16'
     and any(str(rs[f'A{r}'].value).startswith('V17 ') for r in range(55, rs.max_row)) and rs[f'A{rs.max_row}'].value == 'Random')
# ---- C: control
ERR = ('#REF!', '#VALUE!', '#NAME?', '#DIV/0!', '#N/A', '#NUM!', '#NULL!', 'Err:')
def errs(w): return [(ws.title, c, t) for ws in w for c, t in texts(ws).items() if t.startswith(ERR)]
flag('C-1', 'Control: the recalculated tracker has no #REF!, #VALUE!, #NAME? or other error values', not errs(rt), errs(rt)[:10])
e17 = [(f, x) for f in sorted(os.listdir(RUN)) if f.startswith('v17_') for x in errs(openpyxl.load_workbook(RUN + f, data_only=True))]
flag('C-2', 'Control: no error values in any recalculated v17 test file', not e17, e17[:10])
print('RESULT', sum(ok for _, ok in res), '/', len(res))
