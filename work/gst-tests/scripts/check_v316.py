# Checks the v3.16 fixes for Athena's QA of v3.15 (Fix 92, 8 Dec 2026) on the recalculated files (today = 2 Dec
# 2026). Expected values are hand-worked here; nothing is read back from the sheet as an expectation.
#   G   G10/G11 (BAS Summary rows 15-16) leave out a purchase whose GST credit is held back, exactly as 1B does
#       (same claim quarter, Expenses P; same Expenses M conditions). A held-back purchase is counted once, in the
#       quarter its credit is claimed. "_lodge" files are the file as it stood when that quarter was lodged (tax
#       invoice not yet held); "_inv" files are the same purchase after its invoice arrived. G10/G11 amount = the
#       GST-inclusive price (100% business use); credit = price / 11. No income, so 1A = 0 throughout.
#   F   Print footer: "Version 3.16 · ..." on all 7 tabs that print with a footer (every tab but the Cover).
#   V   Version 3.16 shown everywhere, version-history row and test-log row.
#   C   Control: no #REF!, #VALUE!, #NAME? (or other error value) anywhere in the recalculated tracker.
import openpyxl, os, re
RUN = os.environ['GST_RUN'] + '/ath/calc/'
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
    res.append((tag, ok)); print('PASS' if ok else 'FAIL', tag, desc, '' if ok else got)
B, E = 'BAS Summary', 'Expenses'
def row(f, r, q1, q2, q3, q4):
    return [(f, B, f'{c}{r}', x) for c, x in zip('BCDEF', (q1, q2, q3, q4, q1 + q2 + q3 + q4))]

# ---- G1: held back when Q1 is lodged, invoice arrives in Q2
f = 'v16_late_lodge'
case('G1-1', 'Late invoice, at Q1 lodging: $1,100 bought 20 Aug 2026, no tax invoice: held back, so G11 0 and 1B 0 in every quarter (v3.15: G11 Q1 1,100)',
     [(f, E, 'M5', 'Need tax invoice (over $82.50)'), (f, E, 'P5', 'Q1'), (f, B, 'B34', 100)]
     + row(f, 16, 0, 0, 0, 0) + row(f, 15, 0, 0, 0, 0) + row(f, 12, 0, 0, 0, 0) + row(f, 11, 0, 0, 0, 0))
f = 'v16_late_inv'
case('G1-2', 'Late invoice, after it arrived 15 Oct 2026: G11 1,100 and credit 100 both in Q2, none in Q1; 1A 0',
     [(f, E, 'M5', 'OK'), (f, E, 'P5', 'Q2')] + row(f, 16, 0, 1100, 0, 0) + row(f, 12, 0, 100, 0, 0)
     + row(f, 15, 0, 0, 0, 0) + row(f, 11, 0, 0, 0, 0) + [(f, B, 'B34', 0)])
got = (v('v16_late_lodge', B, 'B16') or 0) + (v('v16_late_inv', B, 'C16') or 0)
flag('G1-3', 'Late invoice, as lodged: Q1 BAS G11 (at Q1 lodging) + Q2 BAS G11 (after the invoice) = 1,100, the price counted once (v3.15: 2,200)',
     isinstance(got, (int, float)) and abs(got - 1100) < 0.005, got)
# ---- G2: held back all year
f = 'v16_held_all_year'
case('G2', 'Held back all year: $550 bought 10 Feb 2027, tax invoice "No": in no quarter\'s G10, G11 or 1B; 1 issue, credit 50 held back (v3.15: G11 Q3 550)',
     [(f, E, 'M5', 'Need tax invoice (over $82.50)'), (f, B, 'B32', 1), (f, B, 'B34', 50)]
     + row(f, 16, 0, 0, 0, 0) + row(f, 15, 0, 0, 0, 0) + row(f, 12, 0, 0, 0, 0) + row(f, 11, 0, 0, 0, 0))
# ---- G3: normal purchases
f = 'v16_normal'
case('G3', 'Normal: $330 on 5 Sep 2026 with its tax invoice + $66 on 6 Sep 2026 (under $82.50, no invoice needed): G11 Q1 396, 1B Q1 30 + 6 = 36, G10 0',
     [(f, E, 'M5', 'OK'), (f, E, 'M6', 'OK'), (f, B, 'B34', 0)]
     + row(f, 16, 396, 0, 0, 0) + row(f, 12, 36, 0, 0, 0) + row(f, 15, 0, 0, 0, 0) + row(f, 11, 0, 0, 0, 0))
# ---- G4: capital, held back then invoiced
f = 'v16_cap_lodge'
case('G4-1', 'Capital, at Q2 lodging: $2,200 tool bought 3 Nov 2026, no tax invoice: G10 0 and 1B 0 in every quarter (v3.15: G10 Q2 2,200)',
     row(f, 15, 0, 0, 0, 0) + row(f, 16, 0, 0, 0, 0) + row(f, 12, 0, 0, 0, 0) + [(f, B, 'B34', 200)])
f = 'v16_cap_inv'
case('G4-2', 'Capital, invoice received 10 Jan 2027: G10 2,200 and credit 200 both in Q3 only',
     row(f, 15, 0, 0, 2200, 0) + row(f, 16, 0, 0, 0, 0) + row(f, 12, 0, 0, 200, 0))
got = (v('v16_cap_lodge', B, 'C15') or 0) + (v('v16_cap_inv', B, 'D15') or 0)
flag('G4-3', 'Capital, as lodged: Q2 BAS G10 (at Q2 lodging) + Q3 BAS G10 (after the invoice) = 2,200, counted once (v3.15: 4,400)',
     isinstance(got, (int, float)) and abs(got - 2200) < 0.005, got)
# ---- G5: everything in one file, end of year
f = 'v16_mixed'
case('G5', 'All in one file at year end: G10 0/0/2,200/0; G11 396/1,100/0/0 (the $550 still held back is left out); 1B 36/100/200/0; 1A 0; net GST -36/-100/-200/0',
     row(f, 15, 0, 0, 2200, 0) + row(f, 16, 396, 1100, 0, 0) + row(f, 12, 36, 100, 200, 0)
     + row(f, 11, 0, 0, 0, 0) + row(f, 13, -36, -100, -200, 0) + [(f, B, 'B34', 50), (f, B, 'B32', 1)])

# ---- Formula and text, read from the tracker itself
wb = openpyxl.load_workbook(os.environ['GST_TRACKER'])
sh, rs, bs, cv = wb['Start Here'], wb['Rules & Sources'], wb['BAS Summary'], wb['Cover']
M = ('Expenses!$M$5:$M$504,"<>Need tax invoice (over $82.50)",Expenses!$M$5:$M$504,"<>Invoice GST is more than 1/11 of '
     'the amount",Expenses!$M$5:$M$504,"<>Car credit note*",Expenses!$M$5:$M$504,"<>Earlier-quarter*",'
     'Expenses!$M$5:$M$504,"<>Pick*"')
want = {f'{c}{r}': f'=SUMIFS(Expenses!$R$5:$R$504,Expenses!$P$5:$P$504,{c}$5,Expenses!$H$5:$H$504,{h},{M})'
        for c in 'BCDE' for r, h in ((15, '"Yes"'), (16, '"<>Yes"'))}
bad = {k: bs[k].value for k, w in want.items() if bs[k].value != w}
same_1b = all(M in bs[f'{c}12'].value and f'Expenses!$P$5:$P$504,{c}$5' in bs[f'{c}12'].value for c in 'BCDE')
flag('G-F', 'B15:E16 use the claim quarter (Expenses P) and exactly the 5 column M conditions of 1B (row 12)',
     not bad and same_1b, bad)
# v3.17 (v3.16 sign-off P1): the note was reworded to name the Checks flags (check_v317.py P1 asserts the exact text);
# here: both notes still say held-back purchases are left out until the credit can be claimed, as in 1B.
flag('G-N', 'G15 and G16: one-line note that held-back purchases are left out until the credit can be claimed, as in 1B',
     all(str(bs[f'G{r}'].value).endswith('Held-back purchases (no tax invoice, or a row flagged in Checks) are left out '
                                          'until the credit can be claimed, as in 1B, so they are counted once.')
         or "Left out until the credit can be claimed, as in 1B, so each is counted once: rows flagged 'Need tax invoice'"
         in str(bs[f'G{r}'].value) for r in (15, 16)))
# ---- F: print footer
# v3.17: the shown version moves on, so F, V-1 and V-3 accept 3.16 or later in the same places and formats
# (check_v317.py asserts 3.17 exactly), and V-3 finds the 3.16 history row and V16 test-log row wherever they now sit.
# v3.20 (Athena QA of v3.19, obs 4): "Rules current to 7 Dec 2026" overstated the check dates, so the line now reads
# "Rules checked 1–7 Dec(ember) 2026"; these patterns accept either wording, and the test-log header date may move on.
def shown(pat, t):
    m = re.fullmatch(pat, t or '')
    return m is not None and tuple(int(x) for x in m.group(1).split('.')) >= (3, 16)
# v3.19 (Athena QA of v3.18, polish 1): "Rules current to" moved from 1 to 7 Dec 2026 (latest As-at date), so the
# date in these patterns accepts 1 or 7 December; nothing else in the expectation changed.
# v3.24: rules checked 1–17 Dec (F16/F17 re-checked 17 Dec 2026) also accepted
FOOT = (r'Version (3\.\d+) · Rules (?:current to [17]|checked 1–1?7) Dec 2026 · Self-use tool, general information only · '
        r'Not a registered tax or BAS agent')
TABS = ('Start Here', 'Settings', 'Income', 'Expenses', 'BAS Summary', 'Example', 'Rules & Sources')
for t in TABS:
    ws = wb[t]
    flag(f'F-{t}', f'{t}: print footer reads "Version 3.16 (or later) · ..."', shown(FOOT, ws.oddFooter.center.text),
         ws.oddFooter.center.text)
others = [(ws.title, x) for ws in wb for hf in (ws.oddFooter, ws.evenFooter, ws.firstFooter, ws.oddHeader)
          for x in (hf.left.text, hf.center.text, hf.right.text) if x and re.search(r'Version 3\.(?:\d|1[0-5])\b', x)]
flag('F-ALL', 'No header or footer on any tab shows a version before 3.16', not others, others)
# ---- V: version 3.16
flag('V-1', 'Version 3.16 or later on the Cover (B7), Start Here (B3, last line), Rules & Sources edition line (A25) and test-log header',
     shown(r'FY2026-27 · 1 Jul 2026 to 30 Jun 2027 · v(3\.\d+)', cv['B7'].value)
     and shown(r'Version (3\.\d+)  ·.*', sh['B3'].value)
     and shown(r'FY2026-27 · Version (3\.\d+) · Rules (?:current to [17]|checked 1–1?7) December 2026', sh[f'B{sh.max_row}'].value)  # v3.24
     and shown(r'Edition: Version (3\.\d+), .*', str(rs['A25'].value))
     and any(shown(r'v(3\.\d+) test log: hand-worked result \(all PASS, recalculated \d+ Dec 2026\)', rs[f'B{r}'].value) for r in range(50, 70)))  # v3.24: header moved to row 64
def every_text(w):
    for ws in w:
        for rr in ws.iter_rows():
            for c in rr:
                if isinstance(c.value, str): yield ws.title, c.coordinate, c.value
stale = [(s, c) for s, c, t in every_text(wb) if re.search(r'Version 3\.15\b|· v3\.15\b|v3\.15 test log', t)]
flag('V-2', 'No "Version 3.15" / "v3.15" left on show anywhere', not stale, stale)
h16 = [r for r in range(31, 45) if rs[f'A{r}'].value == '3.16']
flag('V-3', 'Version history: 3.16 (8 December 2026) directly above 3.15; V16 row in the test log, before "Random"',
     rs['A30'].value == 'Version' and len(h16) == 1 and rs[f'F{h16[0]}'].value == '8 December 2026'
     and 'G10 and G11' in rs[f'B{h16[0]}'].value and f'B{h16[0]}:E{h16[0]}' in {str(r) for r in rs.merged_cells.ranges}
     and rs[f'A{h16[0] + 1}'].value == '3.15' and rs[f'F{h16[0] + 1}'].value == '8 December 2026'
     and any(str(rs[f'A{r}'].value).startswith('V16 ') for r in range(55, rs.max_row)) and rs[f'A{rs.max_row}'].value == 'Random')
# ---- C: control, recalculated tracker
rt = openpyxl.load_workbook(os.environ['GST_RUN'] + '/rt/out/tracker.xlsx', data_only=True)
ERR = ('#REF!', '#VALUE!', '#NAME?', '#DIV/0!', '#N/A', '#NUM!', '#NULL!', 'Err:')
errs = [(s, c, t) for s, c, t in every_text(rt) if t.startswith(ERR)]
flag('C', 'Control: the recalculated tracker has no #REF!, #VALUE!, #NAME? or other error values', not errs, errs[:10])
print('RESULT', sum(ok for _, ok in res), '/', len(res))
