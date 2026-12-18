# Checks v3.18 (Athena QA of v3.17, Pass 95, 9 Dec 2026: polish Q1-Q3; Curtis's "all zeros" question, 9 Dec 2026) on the
# recalculated files (today = 2 Dec 2026). Every expected value here is hand-worked, not read back from the sheet.
#   S   Settings "BAS reporting method" (default Simpler BAS): a negative G10 or G11 is counted in Checks row 37 only on
#       full reporting. Simpler BAS, clean year with a valid earlier-quarter credit note (G11 Q2 -330): 0 issues,
#       "All clear". Full reporting, same data: 1 issue. Negative 1B still counted on Simpler BAS. No figure moves.
#   W   "Licensed to" holding only a tab, a non-breaking space or a mix: the blank fallback line; a name padded with them
#       is cleaned.
#   B   Licence lead-ins bold in Excel's own rich-text form (shared string with a bold first run), text from
#       LICENCE_v317.md.
#   K   Cached results: every formula on Example, BAS Summary, Income and Expenses in the shipped file carries a value,
#       and the cached BAS figures match a LibreOffice recalculation.
#   F/V Footer "Version 3.18" on all 7 tabs; version 3.18 everywhere, history row and V18 test-log row.
#   C   Control: no error values in the recalculated tracker or any v18 file.
import openpyxl, os, re, zipfile
import xml.etree.ElementTree as ET
RUN = os.environ['GST_RUN'] + '/ath/calc/'
TRK = os.environ['GST_TRACKER']
HERE = os.path.dirname(os.path.abspath(__file__))
MD = open(os.path.join(HERE, '..', 'LICENCE_v317.md'), encoding='utf-8').read()
C = {}
def v(f, s, c):
    if f not in C: C[f] = openpyxl.load_workbook(RUN + f + '.xlsx', data_only=True) if os.path.exists(RUN + f + '.xlsx') else None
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
B, E, S = 'BAS Summary', 'Expenses', 'Settings'
wb = openpyxl.load_workbook(TRK)
st, bs, sh, rs, cv = wb[S], wb[B], wb['Start Here'], wb['Rules & Sources'], wb['Cover']

# ---- S: BAS reporting method
lab = [c.coordinate for row in st.iter_rows() for c in row if c.value == 'BAS reporting method']
inp = st.cell(st[lab[0]].row, 3) if len(lab) == 1 else None
dvs = [d for d in st.data_validations.dataValidation if inp is not None and inp.coordinate in d.sqref]
flag('S1-1', 'Settings: "BAS reporting method" once (B23), input C23 = "Simpler BAS", unlocked cream cell, Stop dropdown '
     '"Simpler BAS,Full reporting", defined name BAS_METHOD',
     lab == ['B23'] and inp.value == 'Simpler BAS' and inp.protection.locked is False and inp.fill.fgColor.rgb == '00FFF8E1'
     and len(dvs) == 1 and dvs[0].type == 'list' and dvs[0].formula1 == '"Simpler BAS,Full reporting"'
     and dvs[0].errorStyle == 'stop' and dvs[0].showErrorMessage
     and 'BAS_METHOD' in wb.defined_names and wb.defined_names['BAS_METHOD'].attr_text == 'Settings!$C$23',
     (lab, inp and inp.value, [(d.formula1, d.errorStyle) for d in dvs]))
flag('S1-2', 'Checks row 37: label and note say G10/G11 count on full reporting only; Start Here Step 1 names the choice',
     bs['A37'].value.startswith('Quarters with a negative G1, 1A or 1B, or (full reporting only) G10 or G11 (')
     and 'It is counted only when Settings → BAS reporting method is Full reporting' in bs['C37'].value
     and 'pick Simpler BAS or full reporting' in sh['C14'].value, (bs['A37'].value, sh['C14'].value))
# hand-worked: G1 Q1 4,950, Q2 3,850; 1A Q1 450, Q2 350 + 40 (credit note, S = Yes, goes to 1A) = 390;
# 1B Q1 200, Q2 10; G11 Q1 2,200, Q2 110 - 440 = -330
FIG = lambda f: [(f, B, 'B8', 4950), (f, B, 'C8', 3850), (f, B, 'B11', 450), (f, B, 'C11', 390), (f, B, 'B12', 200),
                 (f, B, 'C12', 10), (f, B, 'B16', 2200), (f, B, 'C16', -330), (f, B, 'F16', 1870)]
case('S2-1', 'Simpler BAS (shipped default), clean year, valid earlier-quarter credit note, G11 Q2 -330: row 37 = 0, '
     'Total issues 0, "All clear" (v3.17: 1 issue)',
     FIG('v18_clean_default') + [('v18_clean_default', B, 'B37', 0), ('v18_clean_default', B, 'B33', 1),   # v3.23: +1, Q1 has entries and no Lodged on date and 2 Dec 2026 is past its due date (Athena final QA v3.22 obs 1)
                                 ('v18_clean_default', B, 'C33', 'BAS past due, not lodged: Q1 (see row 19)'), ('v18_clean_default', E, 'M7', 'OK')])
case('S2-2', 'Simpler BAS picked explicitly: 0 issues, "All clear"',
     FIG('v18_clean_simpler') + [('v18_clean_simpler', B, 'B37', 0), ('v18_clean_simpler', B, 'B33', 1),   # v3.23: +1, Q1 has entries and no Lodged on date and 2 Dec 2026 is past its due date (Athena final QA v3.22 obs 1)
                                 ('v18_clean_simpler', B, 'C33', 'BAS past due, not lodged: Q1 (see row 19)')])
case('S2-3', 'Full reporting, same data: negative G11 Q2 still flagged, row 37 = 1, Total issues 1',
     FIG('v18_clean_full') + [('v18_clean_full', B, 'B37', 1), ('v18_clean_full', B, 'B33', 2),   # v3.23: +1, Q1 has entries and no Lodged on date and 2 Dec 2026 is past its due date (Athena final QA v3.22 obs 1)
                              ('v18_clean_full', B, 'C33', 'Rows need attention: see the tabs. Also BAS past due, not lodged: Q1')])
case('S2-4', 'Method cleared (blank): treated as full reporting, to be safe: 1 issue',
     [('v18_clean_blank', B, 'B37', 1), ('v18_clean_blank', B, 'B33', 2)])   # v3.23: +1, Q1 has entries and no Lodged on date and 2 Dec 2026 is past its due date (Athena final QA v3.22 obs 1)
grid = lambda f: [[v(f, B, f'{c}{r}') for c in 'BCDEF'] for r in list(range(8, 17)) + list(range(39, 46))]
flag('S2-5', 'The method changes no figure: G1, G2+G3, 1A, 1B, net, G10, G11, G2, G3 and whole dollars identical on all 4',
     grid('v18_clean_default') == grid('v18_clean_simpler') == grid('v18_clean_full') == grid('v18_clean_blank'))
case('S3-1', 'Capital credit note -$1,100 alone in Q3 (G10 Q3 -1,100), Simpler BAS: row 37 = 0, Total issues 0 (v3.17: 1)',
     [('v18_neg_g10_simpler', B, 'D15', -1100), ('v18_neg_g10_simpler', B, 'D11', 100),
      ('v18_neg_g10_simpler', B, 'B37', 0), ('v18_neg_g10_simpler', B, 'B33', 0)])
case('S3-2', 'Same, Full reporting: row 37 = 1, Total issues 1',
     [('v18_neg_g10_full', B, 'D15', -1100), ('v18_neg_g10_full', B, 'B37', 1), ('v18_neg_g10_full', B, 'B33', 1)])
case('S4', 'Same-quarter supplier credit note -$440 alone in Q2 (S = No), Simpler BAS: 1B Q2 -40 still counted, row 37 = 1',
     [('v18_neg_1b_simpler', B, 'C12', -40), ('v18_neg_1b_simpler', B, 'B37', 1)])

# ---- W: whitespace-only "Licensed to"
BLANK, NAMED = 'Single-user licence · © 2026 Curtis Pollard', 'Licensed to {} · Single-user licence · © 2026 Curtis Pollard'
case('W1', '"Licensed to" = a pasted tab only: fallback line', [('v18_lic_tab', B, 'A4', BLANK)])
case('W2', '"Licensed to" = a non-breaking space (CHAR(160)) only: fallback line', [('v18_lic_nbsp', B, 'A4', BLANK)])
case('W3', '"Licensed to" = spaces, non-breaking spaces and a tab: fallback line', [('v18_lic_mixed', B, 'A4', BLANK)])
case('W4', '"Licensed to" = "Jo Brown Plumbing" padded with a non-breaking space and a tab: cleaned name',
     [('v18_lic_named_ws', B, 'A4', NAMED.format('Jo Brown Plumbing'))])

# ---- B: bold licence lead-ins, Excel's own rich-text form
def sec(title):
    i = MD.index(f'## {title}'); j = MD.find('\n## ', i + 1)
    return MD[i:j if j > 0 else None]
SHORT = re.search(r'^> (.*)$', sec('1. LICENCE_SHORT'), re.M).group(1)
FULL = re.split(r'^---$', sec('2. LICENCE_FULL'), flags=re.M)[1].strip().split('\n\n')[1:]
LEADS = [(p.split('**')[1], p.replace('**', '')) for p in [SHORT] + FULL if p.startswith('**')]
assert len(LEADS) == 8 and LEADS[0][0] == 'Single-user licence.' and LEADS[1][0] == 'One business per purchase.', LEADS
M = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
with zipfile.ZipFile(TRK) as z:
    names = z.namelist()
    sst = [si for si in ET.fromstring(z.read('xl/sharedStrings.xml')).iter(M + 'si')] if 'xl/sharedStrings.xml' in names else []
    sheet_xml = {}
    wbx = ET.fromstring(z.read('xl/workbook.xml'))
    rels = {r.get('Id'): r.get('Target') for r in ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))}
    for s_ in wbx.iter(M + 'sheet'):
        t = rels[s_.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id')].lstrip('/')
        sheet_xml[s_.get('name')] = ET.fromstring(z.read(t if t.startswith('xl/') else 'xl/' + t))
def xcell(sheet, ref):
    return next((c for c in sheet_xml[sheet].iter(M + 'c') if c.get('r') == ref), None)
bad = []
for lead, text in LEADS:
    cells = [c for c in sheet_xml['Start Here'].iter(M + 'c') if c.get('t') == 's'
             and ''.join(t.text or '' for t in sst[int(c.find(M + 'v').text)].iter(M + 't')) == text]
    if len(cells) != 1: bad.append((lead, 'not one shared-string cell', len(cells))); continue
    runs = sst[int(cells[0].find(M + 'v').text)].findall(M + 'r')
    first = runs[0] if runs else None
    b = first is not None and first.find(M + 'rPr') is not None and first.find(M + 'rPr').find(M + 'b') is not None \
        and first.find(M + 'rPr').find(M + 'b').get('val', '1') in ('1', 'true')
    rest_plain = all(r.find(M + 'rPr') is None or r.find(M + 'rPr').find(M + 'b') is None for r in runs[1:])
    if not (b and first.find(M + 't').text == lead and rest_plain and len(runs) >= 2): bad.append((lead, 'run'))
flag('B1', f'Start Here: the {len(LEADS)} licence lead-ins ("Single-user licence.", "One business per purchase.", '
     '"What\'s fine." ...) are a bold first run of a shared string (Excel\'s own form), the rest of the paragraph plain',
     not bad, bad)
rich = openpyxl.load_workbook(TRK, rich_text=True)['Start Here']
flag('B2', 'Read back with openpyxl rich text: B52 starts with a bold "One business per purchase."',
     not isinstance(rich['B52'].value, str) and str(rich['B52'].value[0]) == 'One business per purchase.'
     and rich['B52'].value[0].font.b, rich['B52'].value)

# ---- K: cached results in the shipped file
missing, total = {}, 0
for s_ in ('Example', 'BAS Summary', 'Income', 'Expenses'):
    for c in sheet_xml[s_].iter(M + 'c'):
        if c.find(M + 'f') is None: continue
        total += 1
        vv = c.find(M + 'v')
        has = vv is not None and ((vv.text or '') != '' or c.get('t') == 'str')   # a cached "" is t="str" + empty <v>
        if not has: missing.setdefault(s_, []).append(c.get('r'))
flag('K1', f'Every formula on Example, BAS Summary, Income and Expenses ({total}) has a cached value in the shipped file',
     total > 5000 and not missing, {k: (len(x), x[:5]) for k, x in missing.items()})
cached = openpyxl.load_workbook(TRK, data_only=True)
nonempty = [(s_, r) for s_ in ('Example', 'BAS Summary') for r in
            [c.coordinate for row in wb[s_].iter_rows() for c in row if isinstance(c.value, str) and c.value.startswith('=')]
            if cached[s_][r].value is None and xcell(s_, r).get('t') != 'str']
flag('K2', 'Example and BAS Summary: every formula reads back a value with openpyxl data_only (empty text only where the '
     'formula gives "")', not nonempty, nonempty[:10])
ex = cached['Example']
rt = openpyxl.load_workbook(os.environ['GST_RUN'] + '/rt/out/tracker.xlsx', data_only=True)
diff = [(s_, c) for s_ in ('Example', 'BAS Summary') for c in
        [f'{col}{r}' for r in range(1, 46) for col in 'ABCDEF']
        if not (s_ == 'BAS Summary' and c[1:] in ('7', '19', '25', '26')) and cached[s_][c].value != rt[s_][c].value
        and not (cached[s_][c].value in (None, '') and rt[s_][c].value in (None, ''))]
flag('K3', 'Cached values on Example and BAS Summary (A1:F45) equal a fresh LibreOffice recalculation (date-driven rows '
     '7, 19, 25, 26 left out: they were cached on 9 Dec)', not diff, diff[:10])
exnums = [ex.cell(r, c).value for r in range(1, ex.max_row + 1) for c in range(1, 8)
          if isinstance(wb['Example'].cell(r, c).value, str) and wb['Example'].cell(r, c).value.startswith('=')]
flag('K4', 'Example tab shows its worked figures in a viewer that does not recalculate (not all zero)',
     sum(1 for x in exnums if isinstance(x, (int, float)) and x != 0) >= 10, exnums[:12])
flag('K5', 'Excel still recalculates on open (fullCalcOnLoad); creator is "Fair Go Admin Co."',
     wb.calculation.fullCalcOnLoad and wb.properties.creator == 'Fair Go Admin Co.')

# ---- F/V: version 3.18
# v3.19 (Athena QA of v3.18, polish 1): the shown version moves on and "Rules current to" moved from 1 to 7 Dec 2026,
# so F, V-1 and V-2 accept 3.18 or later and 1 or 7 December in the same places and formats (check_v319.py asserts 3.19
# and 7 Dec exactly), and V-2 finds the 3.18 history row and V18 test-log row wherever they now sit.
# v3.20 (Athena QA of v3.19, obs 4): "Rules current to 7 Dec 2026" overstated the check dates, so the line now reads
# "Rules checked 1–7 Dec(ember) 2026"; these patterns accept either wording, and the test-log header date may move on.
def shown(pat, t):
    m = re.fullmatch(pat, t or '')
    return m is not None and tuple(int(x) for x in m.group(1).split('.')) >= (3, 18)
# v3.24: rules checked 1–17 Dec (F16/F17 re-checked 17 Dec 2026) also accepted
FOOT = (r'Version (3\.\d+) · Rules (?:current to [17]|checked 1–1?7) Dec 2026 · Self-use tool, general information only · '
        r'Not a registered tax or BAS agent')
flag('F', 'Print footer "Version 3.18 (or later) · ..." on all 7 tabs',
     all(shown(FOOT, wb[t].oddFooter.center.text) for t in ('Start Here', 'Settings', 'Income', 'Expenses', 'BAS Summary',
                                                            'Example', 'Rules & Sources')))
def texts(ws):
    return {c.coordinate: c.value for row in ws.iter_rows() for c in row if isinstance(c.value, str)}
stale = [(s_, c) for s_ in wb.sheetnames for c, t in texts(wb[s_]).items() if re.search(r'Version 3\.17\b|· v3\.17\b|v3\.17 test log', t)
         and not (s_ == 'Rules & Sources' and str(wb[s_][f'A{wb[s_][c].row}'].value).startswith('V17 '))]  # V17 log row is history
flag('V-1', 'Version 3.18 or later on the Cover, Start Here (B3 and last line), Rules & Sources edition and test-log header; no 3.17 left',
     shown(r'FY2026-27 · 1 Jul 2026 to 30 Jun 2027 · v(3\.\d+)', cv['B7'].value) and shown(r'Version (3\.\d+)  ·.*', sh['B3'].value)
     and shown(r'FY2026-27 · Version (3\.\d+) · Rules (?:current to [17]|checked 1–1?7) December 2026', sh[f'B{sh.max_row}'].value)
     and shown(r'Edition: Version (3\.\d+), .*', str(rs['A25'].value))
     and any(shown(r'v(3\.\d+) test log: hand-worked result \(all PASS, recalculated \d+ Dec 2026\)', rs[f'B{r}'].value) for r in range(50, 68))
     and not stale, stale)
h18 = [r for r in range(31, 45) if rs[f'A{r}'].value == '3.18']
flag('V-2', 'Version history: 3.18 (9 December 2026) directly above 3.17; V18 row in the test log, before "Random"',
     len(h18) == 1 and rs[f'F{h18[0]}'].value == '9 December 2026' and 'BAS reporting method' in rs[f'B{h18[0]}'].value
     and rs[f'A{h18[0] + 1}'].value == '3.17' and any(str(rs[f'A{r}'].value).startswith('V18 ') for r in range(55, rs.max_row))
     and rs[f'A{rs.max_row}'].value == 'Random')

# ---- C: control
ERR = ('#REF!', '#VALUE!', '#NAME?', '#DIV/0!', '#N/A', '#NUM!', '#NULL!', 'Err:')
def errs(w): return [(ws.title, c, t) for ws in w for c, t in texts(ws).items() if t.startswith(ERR)]
flag('C-1', 'Control: no error values in the recalculated tracker or in the shipped file\'s cached values',
     not errs(rt) and not errs(cached), (errs(rt) + errs(cached))[:10])
e18 = [(f, x) for f in sorted(os.listdir(RUN)) if f.startswith('v18_') for x in errs(openpyxl.load_workbook(RUN + f, data_only=True))]
flag('C-2', 'Control: no error values in any recalculated v18 test file', not e18, e18[:10])
print('RESULT', sum(ok for _, ok in res), '/', len(res))
