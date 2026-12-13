# Checks the v3.11 fixes for Athena QA v3.10 (5 Dec 2026) on the recalculated files (today = 2 Dec 2026).
# Expected values are hand-worked below; nothing is read back from the sheet except the S1 baseline for
# the "labels unchanged" comparison (S1 itself is checked against Athena's hand figures in check_v310.py).
#   Turnover window at 2 Dec 2026: months after EOMONTH(TODAY(),-12) = 30 Nov 2025, so Settings rows
#   C51:C57 (Dec 2025 to Jun 2026) count and C46:C50 (Jul to Nov 2025) do not (GST Act s188-15: current
#   month plus the previous 11). The $75,000 threshold (s23-5); the watch says "Over 80%" at 60,000 or more.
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
        if isinstance(exp, (int, float)) and not isinstance(exp, bool):
            ok = isinstance(got, (int, float)) and abs(got - exp) < 0.005
        else:
            ok = got == exp
        if not ok: bad.append(f'{f}!{s}!{c} got {got!r} exp {exp!r}')
    res.append((tag, not bad)); print('PASS' if not bad else 'FAIL', tag, desc, bad)
B, S = 'BAS Summary', 'Settings'
# Wording changed in v3.13 (Athena QA v3.12 N17: the message also covers a pasted TRUE/FALSE, so "text" alone was wrong).
TXT = 'Retype the sales figures: text or TRUE/FALSE, not a number, is in Settings rows 46–57'
ERR = 'Retype the sales figures: an error value is in Settings rows 46–57 or the projected turnover'
ROWS = 'Rows need attention: see the tabs'
# ---- R3: text in Settings C46:C57 is flagged, never silently ignored
case('R3-1', 'Athena repro: C50 = "12,000" (text) flags 1 issue, not All clear; turnover 0 (Nov 2025 is outside the window)',
     [('v11_c50_text', B, 'B29', 1), ('v11_c50_text', B, 'B33', 1), ('v11_c50_text', B, 'C33', ROWS),
      ('v11_c50_text', B, 'D25', TXT), ('v11_c50_text', B, 'B25', 0)])
# v3.16 (Athena QA of v3.15, Fix 92): G10/G11 leave out held-back purchases as 1B does, so S1's $880 purchase with no
# tax invoice leaves Q1 G11: 1,155 (was 2,035). Same change as S1-G11 in check_v310.py.
S1HAND = {'B8': 3080, 'C8': 6050, 'B11': 200, 'C11': 560, 'B12': 105, 'C12': 6379, 'C15': 69883, 'B16': 1155, 'C16': -44}
# v3.17 (v3.16 sign-off P2): S1's negative Q2 G11 (-44) is now counted in Checks row 37, so issues = 2 + 1 = 3.
# v3.18: S1's negative Q2 G11 counts only on full reporting (Settings C23; default Simpler BAS): issues 1 + 1 = 2 there.
G11_NEG = 0 if v('v11_s1_c50_text', 'Settings', 'C23') == 'Simpler BAS' else 1
case('R3-2', f'S1 + C50 text: S1 hand labels unchanged, every BAS label equals S1, issues {2 + G11_NEG} (S1) + 1, turnover 7,850',
     [('v11_s1_c50_text', B, c, x) for c, x in S1HAND.items()]
     + [('v11_s1_c50_text', B, f'{c}{r}', v('s1', B, f'{c}{r}')) for r in (8, 11, 12, 15, 16) for c in 'BCDE']
     + [('v11_s1_c50_text', B, 'B29', 2), ('v11_s1_c50_text', B, 'B33', 3 + G11_NEG), ('v11_s1_c50_text', B, 'B25', 7850),   # v3.23: +1, Q1 has entries and no Lodged on date and 2 Dec 2026 is past its due date (Athena final QA v3.22 obs 1)
        ('v11_s1_c50_text', B, 'D25', TXT)])
case('R3-3', 'Text in C46 and C57: one issue per cell = 2', [('v11_two_text', B, 'B29', 2), ('v11_two_text', B, 'B33', 2),
     ('v11_two_text', B, 'D25', TXT)])
case('R3-4', 'Control: number 12,000 in C52 (Jan 2026): counted in turnover, 0 issues, All clear; 12,000/75,000 = 16%',
     [('v11_c52_num', B, 'B25', 12000), ('v11_c52_num', B, 'C25', 0.16), ('v11_c52_num', B, 'B29', 0), ('v11_c52_num', B, 'B33', 0),
      ('v11_c52_num', B, 'C33', 'All clear'), ('v11_c52_num', B, 'D25', 'Under $75,000 on the figures entered')])
case('R3-5', 'Control: 61,000 in C52 is at least 80% of 75,000 (60,000): "Over 80%"; 61,000/75,000 = 0.81333',
     [('v11_c52_61k', B, 'B25', 61000), ('v11_c52_61k', B, 'C25', 61000 / 75000), ('v11_c52_61k', B, 'D25', 'At or over 80% of $75,000'),  # v3.20 (Athena QA of v3.19, obs 1): the test is >=, so the text now reads "At or over 80%"
      ('v11_c52_61k', B, 'B33', 0)])
case('R3-6', 'Error in C57 plus text in C50: 2 issues; the error message keeps priority',
     [('v11_err_and_text', B, 'B29', 2), ('v11_err_and_text', B, 'B33', 2), ('v11_err_and_text', B, 'D25', ERR)])
# ---- N12: each Settings C4:C7 cell alone = 1 issue (C4 alone is D1-3 in check_v310.py)
case('N12-1', 'C5 (ABN) = #REF!: 1 issue', [('v11_c5_err', B, 'B29', 1), ('v11_c5_err', B, 'B33', 1), ('v11_c5_err', B, 'C33', ROWS)])
case('N12-2', 'C6 (Registered for GST?) = #N/A: 1 issue, not 2 (B29 skips C6, B33 counts it once via GST_REG)',
     [('v11_c6_err', B, 'B29', 0), ('v11_c6_err', B, 'B33', 1),
      ('v11_c6_err', B, 'C33', 'Settings: Registered for GST? must be Yes or No')])
case('N12-3', 'C7 (Accounting basis) = #N/A: 1 issue', [('v11_c7_err', B, 'B29', 1), ('v11_c7_err', B, 'B33', 1)])
# ---- N9: cover message when Settings holds the error
case('N9-1', 'C6 = #N/A: cover reads "Check Settings and the Lodged on / Paid on dates"',
     [('v11_c6_err', 'Cover', 'F12', 'Check Settings and the Lodged on / Paid on dates')])
# ---- R3 structure: the Stop alert exists on the tracker itself
wb = openpyxl.load_workbook(os.environ['GST_TRACKER'])
dvs = [d for d in wb[S].data_validations.dataValidation if str(d.sqref) == 'C46:C57']
ok = (len(dvs) == 1 and dvs[0].type == 'decimal' and dvs[0].errorStyle in (None, 'stop') and dvs[0].showErrorMessage
      and wb[S].protection.sheet and not wb[S]['C46'].protection.locked)
res.append(('R3-DV', ok)); print('PASS' if ok else 'FAIL', 'R3-DV', 'Settings C46:C57: decimal validation, Stop alert, cells unlocked on the protected sheet')
print('RESULT', sum(ok for _, ok in res), '/', len(res))
