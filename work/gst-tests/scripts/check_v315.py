# Checks the v3.15 fixes for the Tax & Compliance review of v3.14 (Fix (notes only), 94/100, 7 Dec 2026). Notes and
# citation only, no formula changes, so no scenarios: the text is read from the tracker itself, the case 28 wording
# from check.py, and the error scan from the tracker as recalculated by run_all.sh (rt/out, today = 2 Dec 2026).
# Expected text is the review's wording, typed here; nothing is read back from the sheet as an expectation.
#   C1  Rules & Sources row 24: law GST Act s29-70(1)(c), source the GST Act, legislation.gov.au URL; no GSTR 2013/1.
#   C2  BAS Summary G44 (G2 note) and C3 G45 (G3 note): the review's text, verbatim.
#   C4  Income "Export (GST-free)" help: the Income tab has no data-validation input message, so the text is in the
#       tab's help line A2 (the nearest help cell).
#   C5  check.py case 28 description says 2,965.36 (script text; does not depend on the tracker).
#   C6  Version 3.15 shown everywhere, with a 3.15 version-history row and test-log header.
#   C7  Control: no #REF!, #VALUE!, #NAME? (or other error value) anywhere in the recalculated tracker.
import openpyxl, os, re
wb = openpyxl.load_workbook(os.environ['GST_TRACKER'])
sh, rs, bs, cv, inc = (wb[n] for n in ('Start Here', 'Rules & Sources', 'BAS Summary', 'Cover', 'Income'))
res = []
def flag(tag, desc, ok, got=''):
    res.append((tag, ok)); print('PASS' if ok else 'FAIL', tag, desc, '' if ok else got)
def every_text(w):
    for ws in w:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str): yield ws.title, c.coordinate, c.value
# ---- C1: citation
ROW24 = ('Tax invoice of $1,000 or more',
         "A tax invoice with a total price of $1,000 or more (incl. GST) must also show the buyer's identity or ABN",
         'GST Act s29-70(1)(c)', 'A New Tax System (Goods and Services Tax) Act 1999',
         'https://www.legislation.gov.au/C2004A00446/latest/text', '7 December 2026')
got = tuple(rs[f'{c}24'].value for c in 'ABCDEF')
flag('C1-1', 'Rules & Sources row 24: C24 GST Act s29-70(1)(c), D24 the GST Act, E24 legislation.gov.au, As at 7 December 2026 kept',
     got == ROW24 and all(list(rs[f'{c}24']._style) == list(rs[f'{c}23']._style) for c in 'ABCDEF'), got)
hits = [(s, c) for s, c, t in every_text(wb) if 'GSTR 2013/1' in t or '2013/1' in t]
flag('C1-2', 'GSTR 2013/1 is cited nowhere in the workbook', not hits, hits)
# ---- C2, C3: G2 / G3 notes
G44 = ('Sales marked "Export (GST-free)": goods you export, at their free-on-board (FOB) value. If you charge the '
       'customer for overseas freight or insurance, enter that part as a separate "GST-free" line so it goes to G3. '
       'Exported services go to G3 too.')
G45 = ('Sales marked "GST-free", including exported services (s38-190) and overseas freight or insurance on exports. '
       'G2 + G3 = row 9')
flag('C2', 'BAS Summary G44 (G2 note): the review text verbatim, next to the G2 row',
     bs['G44'].value == G44 and bs['A44'].value.startswith('G2 '), bs['G44'].value)
flag('C3', 'BAS Summary G45 (G3 note): the review text verbatim, next to the G3 row',
     bs['G45'].value == G45 and bs['A45'].value.startswith('G3 '), bs['G45'].value)
# ---- C4: Income help for "Export (GST-free)"
HELP = 'Exported goods only (FOB value). Exported services: pick "GST-free".'
prompts = [dv.prompt for dv in inc.data_validations.dataValidation if dv.prompt]
f_dv = [dv for dv in inc.data_validations.dataValidation if 'F5' in str(dv.sqref)]
a2 = inc['A2'].value or ''
flag('C4', 'Income help line A2 tells the user: "Export (GST-free)": exported goods only (FOB value), exported services pick "GST-free"; column F list unchanged',
     a2.startswith('One row per sale. Amounts INCLUDE GST.') and a2.endswith('"Export (GST-free)": ' + HELP)
     and (HELP in a2 or any(HELP in p for p in prompts)) and len(f_dv) == 1
     and f_dv[0].formula1 == '=Settings!$G$5:$G$9' and wb['Settings']['G7'].value == 'Export (GST-free)', a2)
# ---- C5: check.py case 28 description
src = open(os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '..', 'gst-v34', 'scripts', 'check.py')).read()
c28 = [l for l in src.splitlines() if l.startswith('case(28,')]
# v3.16 (Athena QA of v3.15, Fix 92): G10/G11 leave out held-back purchases, so case 28 is now 2,877.36 (the $110
# fuel row at 80% with no tax invoice leaves Q1 G11); description and expected value must still agree.
flag('C5', 'check.py case 28 description and expected value agree: 2,877.36 since v3.16 (not 3,405.36 or 2,965.36)',
     len(c28) == 1 and 'tracker test log: 2,877.36)' in c28[0] and '3,405.36' not in c28[0]
     and "(A,B,'B16',2877.36)" in c28[0], c28)
# ---- C6: version 3.15
# v3.16 (Athena QA of v3.15, Fix 92): the shown version moves on, so C6-1 accepts 3.15 or later in the same places
# and formats (check_v316.py asserts 3.16 exactly), and C6-3 finds the 3.15 history row wherever it now sits.
# v3.17 (licence): the Start Here version line is the sheet's last row (B50 to v3.16, B63 from v3.17), and the test-log
# header date may move on (recalculated 9 Dec 2026 in v3.17).
# v3.19 (Athena QA of v3.18, polish 1): "Rules current to" moved from 1 to 7 Dec 2026 (latest As-at date), so the
# date in these patterns accepts 1 or 7 December; nothing else in the expectation changed.
# v3.20 (Athena QA of v3.19, obs 4): "Rules current to 7 Dec 2026" overstated the check dates, so the line now reads
# "Rules checked 1–7 Dec(ember) 2026"; these patterns accept either wording, and the test-log header date may move on.
def shown(pat, t):
    m = re.fullmatch(pat, t or '')
    return m is not None and tuple(int(x) for x in m.group(1).split('.')) >= (3, 15)
flag('C6-1', 'Version 3.15 or later on the Cover (B7), Start Here (B3, B50), Rules & Sources edition line (A25) and test-log header',
     shown(r'FY2026-27 · 1 Jul 2026 to 30 Jun 2027 · v(3\.\d+)', cv['B7'].value)
     and shown(r'Version (3\.\d+)  ·.*', sh['B3'].value) and shown(r'FY2026-27 · Version (3\.\d+) · Rules (?:current to [17]|checked 1–1?7) December 2026', sh[f'B{sh.max_row}'].value)  # v3.24: rules checked 1–17 Dec (Rules & Sources F16/F17 re-checked 17 Dec 2026); test-log header row 64 (one more history row)
     and shown(r'Edition: Version (3\.\d+), .*', str(rs['A25'].value))
     and any(shown(r'v(3\.\d+) test log: hand-worked result \(all PASS, recalculated \d+ Dec 2026\)', rs[f'B{r}'].value) for r in range(50, 70)))  # v3.24: header moved to row 64
stale = [(s, c) for s, c, t in every_text(wb) if re.search(r'Version 3\.14\b|· v3\.14\b|v3\.14 test log', t)]
flag('C6-2', 'No "Version 3.14" / "v3.14" left on show anywhere', not stale, stale)
h15 = [r for r in range(31, 45) if rs[f'A{r}'].value == '3.15']
flag('C6-3', 'Version history: 3.15 (8 December 2026) directly above 3.14 (7 December 2026); V15 row in the test log',
     rs['A30'].value == 'Version' and len(h15) == 1 and rs[f'F{h15[0]}'].value == '8 December 2026'
     and 's29-70(1)(c)' in rs[f'B{h15[0]}'].value and f'B{h15[0]}:E{h15[0]}' in {str(r) for r in rs.merged_cells.ranges}
     and rs[f'A{h15[0] + 1}'].value == '3.14' and rs[f'F{h15[0] + 1}'].value == '7 December 2026'
     and any(str(rs[f'A{r}'].value).startswith('V15 ') for r in range(55, rs.max_row + 1))
     and rs[f'A{rs.max_row}'].value == 'Random')
# ---- C7: control, recalculated tracker
rt = openpyxl.load_workbook(os.environ['GST_RUN'] + '/rt/out/tracker.xlsx', data_only=True)
ERR = ('#REF!', '#VALUE!', '#NAME?', '#DIV/0!', '#N/A', '#NUM!', '#NULL!', 'Err:')
errs = [(s, c, t) for s, c, t in every_text(rt) if t.startswith(ERR)]
flag('C7', 'Control: the recalculated tracker has no #REF!, #VALUE!, #NAME? or other error values', not errs, errs[:10])
print('RESULT', sum(ok for _, ok in res), '/', len(res))
