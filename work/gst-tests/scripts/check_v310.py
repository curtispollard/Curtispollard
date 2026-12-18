# Checks Athena's hand-worked S1 baseline (QA v3.9, section 1) and the D1 fix on the recalculated files.
# Expected values are Athena's hand-worked figures, copied from her QA page; nothing is derived from the sheet.
import openpyxl, os, datetime as dt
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
        if isinstance(exp, dt.date):
            ok = isinstance(got, dt.datetime) and got.date() == exp
        elif isinstance(exp, (int, float)) and not isinstance(exp, bool):
            ok = isinstance(got, (int, float)) and abs(got - exp) < 0.005
        else:
            ok = got == exp
        if not ok: bad.append(f'{f}!{s}!{c} got {got!r} exp {exp!r}')
    res.append((tag, not bad)); print('PASS' if not bad else 'FAIL', tag, desc, bad)
B = 'BAS Summary'
# ---- S1 (registered, cash basis), recalculated with today = 2 Dec 2026
lab = {'G1': (8, 3080, 6050, 1100), '1A': (11, 200, 560, 100), '1B': (12, 105, 6379, 0),
       'G10': (15, 0, 69883, 0), 'G11': (16, 1155, -44, 30)}
# v3.16 (Athena QA of v3.15, Fix 92): G10/G11 leave out held-back purchases as 1B does. S1's $880 tools of 20 Sep
# 2026 has no tax invoice (held back, the 1 issue below), so Q1 G11 = 1,100 + 55 = 1,155 (was 2,035 = 1,100 + 55 + 880).
for name, (row, q1, q2, q3) in lab.items():
    case(f'S1-{name}', f'{name} Q1-Q3 hand-worked', [('s1', B, f'B{row}', q1), ('s1', B, f'C{row}', q2), ('s1', B, f'D{row}', q3)])
case('S1-net', 'Net and result Q1/Q2', [('s1', B, 'B13', 95), ('s1', B, 'B14', 'Pay ATO'), ('s1', B, 'C13', -5819), ('s1', B, 'C14', 'Refund due')])
case('S1-keep', 'Keep aside 95 + 100', [('s1', B, 'B22', 195)])
case('S1-turnover', 'Turnover at 2 Dec 2026 = 7,850 (Jan 2027 sale left out)', [('s1', B, 'B25', 7850)])
# v3.17 (v3.16 sign-off P2): Checks row 37 also counts a negative G10/G11. S1's Q2 G11 is -44 (phone 66 less the -110
# earlier-quarter credit note), so Total issues = 1 ($880 no invoice) + 1 (negative G11) = 2; B32 and B34 unchanged.
# v3.18 (v3.17 QA Q2): a negative G10/G11 counts only on full reporting (Settings C23, default Simpler BAS), so on the
# shipped default S1 is back to 1 issue; on a tracker without the setting (C23 empty: v3.17) it is 2.
G11_NEG = 0 if v('s1', 'Settings', 'C23') == 'Simpler BAS' else 1
# v3.23 (Athena final QA v3.22 obs 1): S1 has Q1 entries and no Lodged on date, and 2 Dec 2026 is past the Q1 due date
# (28 Oct 2026), so B29 counts 1 more (Q1 BAS past due, not lodged): B29 0 -> 1, B33 +1. Q2-Q4 are not yet due.
case('S1-checks', f'{2 + G11_NEG} issue(s) ($880 no invoice; Q1 not lodged past due; Q2 G11 -44 negative counted only on full reporting), $80 held back', [('s1', B, 'B33', 2 + G11_NEG), ('s1', B, 'B37', G11_NEG), ('s1', B, 'B32', 1), ('s1', B, 'B34', 80), ('s1', B, 'B29', 1)])
case('S1-whole', 'Whole dollars Q1', [('s1', B, 'B39', 3080), ('s1', B, 'B40', 200), ('s1', B, 'B41', 105)])
case('S1-due', 'Due dates (Q2 Sunday, then WA Labour Day: Tue 2 Mar 2027)', [('s1', B, 'B7', dt.date(2026, 10, 28)), ('s1', B, 'C7', dt.date(2027, 3, 2)),  # v3.24: Q2 due Tue 2 Mar 2027 (Sun 28 Feb, then Mon 1 Mar WA Labour Day; Tax & Compliance check 17 Dec 2026)
     ('s1', B, 'D7', dt.date(2027, 4, 28)), ('s1', B, 'E7', dt.date(2027, 7, 28))])
# ---- D1 (Athena QA v3.9 defect 1)
MSG = 'Retype the sales figures: an error value is in Settings rows 46–57 or the projected turnover'
case('D1-1', 'Settings C57 = #N/A: counted, retype message', [('d1_c57', B, 'B29', 1), ('d1_c57', B, 'D25', MSG), ('d1_c57', B, 'B33', 1)])
case('D1-2', 'Projected turnover B26 = #VALUE!: counted, retype message', [('d1_b26', B, 'B29', 1), ('d1_b26', B, 'D25', MSG), ('d1_b26', B, 'B33', 1)])
case('D1-3', 'Settings C4 = #N/A: counted', [('d1_c4', B, 'B29', 1), ('d1_c4', B, 'B33', 1)])
case('D1-4', 'Clean file: 0 and All clear', [('d1_clean', B, 'B29', 0), ('d1_clean', B, 'B33', 0), ('d1_clean', B, 'C33', 'All clear'),
     ('d1_clean', B, 'D25', 'Under $75,000 on the figures entered')])
case('D1-5', 'S1 + C57 error: every BAS label equals S1', [('d1_s1_c57', B, f'{c}{r}', v('s1', B, f'{c}{r}')) for r in (8, 11, 12, 15, 16) for c in 'BCDE']
     + [('d1_s1_c57', B, 'B29', 2), ('d1_s1_c57', B, 'D25', MSG)])   # v3.23: C57 error 1 + S1's Q1 not lodged past due 1
case('D1-6', 'Three turnover errors counted as 3', [('d1_multi', B, 'B29', 3), ('d1_multi', B, 'D25', MSG)])
print('RESULT', sum(ok for _, ok in res), '/', len(res))
