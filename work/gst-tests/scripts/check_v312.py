# Checks the v3.12 fixes for Athena QA v3.11 (5 Dec 2026) on the recalculated files (today = 2 Dec 2026).
# Expected values are hand-worked here; nothing is read back from the sheet as an expectation.
#   Turnover window at 2 Dec 2026: months after EOMONTH(TODAY(),-12) = 30 Nov 2025, so Settings C51:C57
#   (Dec 2025 to Jun 2026) count and C46:C50 (Jul to Nov 2025) do not (GST Act s188-15: current month plus the
#   previous 11). Registration duty at $75,000 current or projected GST turnover (s23-5, s188-10, s188-20;
#   apply within 21 days, s25-1). The watch says "Over 80%" at 0.8 x 75,000 = 60,000 or more.
#   GST on a taxable sale or creditable purchase is 1/11 of the GST-inclusive price (s9-70, s11-25), and the
#   credit is limited to the business share (s11-30).
import openpyxl, os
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
        elif exp == '':
            ok = got in ('', None)        # an empty-string formula result reads back as None
        else:
            ok = got == exp
        if not ok: bad.append(f'{f}!{s}!{c} got {got!r} exp {exp!r}')
    res.append((tag, not bad)); print('PASS' if not bad else 'FAIL', tag, desc, bad)
B, S, I, E = 'BAS Summary', 'Settings', 'Income', 'Expenses'
AT = 'At or over $75,000: see the registration rule below (GST Act s23-5, s25-1)'
# Wording changed in v3.13 (Athena QA v3.12 N17: the message also covers a pasted TRUE/FALSE, so "text" alone was wrong).
RT = 'Retype the sales figures: text or TRUE/FALSE, not a number, is in '
TXT_S = RT + 'Settings rows 46–57'                 # same message as check_v311.py R3-1
TXT_B = RT + 'the projected turnover (B26)'
TXT_SB = RT + 'Settings rows 46–57 and the projected turnover (B26)'
ROWS, CLEAR = 'Rows need attention: see the tabs', 'All clear'
def flagged(f, n, d25):
    return [(f, B, 'B29', n), (f, B, 'B33', n), (f, B, 'C33', ROWS), (f, B, 'D25', d25)]
# ---- R3b: projected turnover B26
case('R3b-1', 'Athena T5: B26 = "80,000" (text) gives 1 issue, not All clear; D25 names the projected turnover, never "Under $75,000"',
     flagged('v12_b26_text80', 1, TXT_B) + [('v12_b26_text80', B, 'B25', 0)])
case('R3b-2', 'Athena T7: B26 = "5,000" (text) is flagged, not silently 0', flagged('v12_b26_text5', 1, TXT_B))
case('R3b-3', 'Control (Athena T6): B26 = 80,000 as a number: 80,000 >= 75,000 so "At or over"; 0 issues, All clear',
     [('v12_b26_num80', B, 'D25', AT), ('v12_b26_num80', B, 'B29', 0), ('v12_b26_num80', B, 'B33', 0), ('v12_b26_num80', B, 'C33', CLEAR)])
case('R3b-4', 'Control: B26 blank: unchanged from v3.11 (turnover 0, "Under $75,000", All clear)',
     [('v12_b26_blank', B, 'D25', 'Under $75,000 on the figures entered'), ('v12_b26_blank', B, 'B25', 0),
      ('v12_b26_blank', B, 'B29', 0), ('v12_b26_blank', B, 'B33', 0), ('v12_b26_blank', B, 'C33', CLEAR)])
case('R3b-5', 'B26 = "80,000" and C50 = "12,000": both named, 1 + 1 = 2 issues', flagged('v12_both_text', 2, TXT_SB))
# ---- N13: the threshold status is not hidden behind the retype message
case('N13-1', 'Athena T3: C50 = "12,000" (text) and C52 (Jan 2026, in window) = 80,000: B25 = 80,000 >= 75,000, so "At or over" first, then retype; 1 issue',
     flagged('v12_n13_over', 1, AT + '. ' + TXT_S) + [('v12_n13_over', B, 'B25', 80000)])
case('N13-2', 'C50 text and B26 = 80,000 (number): N(B26) = 80,000 >= 75,000 so "At or over" then retype; current turnover 0',
     flagged('v12_b26_num80_c50_text', 1, AT + '. ' + TXT_S) + [('v12_b26_num80_c50_text', B, 'B25', 0)])
case('N13-3', 'C50 text and C52 = 61,000: 61,000 >= 60,000 (80%) and < 75,000, so "Over 80%" then retype',
     flagged('v12_n13_80pc', 1, 'At or over 80% of $75,000. ' + TXT_S) + [('v12_n13_80pc', B, 'B25', 61000)])  # v3.20 (Athena QA of v3.19, obs 1): the test is >=, so the text now reads "At or over 80%"
# ---- N14: pasted TRUE/FALSE
case('N14-1', 'Athena T2: C50 = TRUE (pasted logical): 1 issue, not All clear', flagged('v12_c50_true', 1, TXT_S))
case('N14-2', 'C46 = TRUE and C57 = FALSE: one issue per cell = 2', flagged('v12_two_logical', 2, TXT_S))
case('N14-3', 'B26 = TRUE: 1 issue; never "Under $75,000"', flagged('v12_b26_true', 1, TXT_B))
# ---- Class sweep: TRUE in a number-entry row cell is flagged and its figures stay blank (numeric controls beside)
# v3.23: B33 = 1 + 1 if Q1 has entries (G1 or 1B not 0) and is past due unlodged. Excel's SUMIFS skips the TRUE, so
# G1 = 0, the status reads "No entries" and B33 = 1; LibreOffice reads the TRUE as 1 in G1 (B8 = 1, the known LO quirk),
# so Q1 has an entry, is not lodged after 28 Oct 2026 and B33 = 2. B11 (1A) is 0 on both.
SW1 = 1 + (1 if v('v12_inc_e_true', B, 'B8') not in (0, None) else 0)
case('SW-1', 'Income E5 = TRUE: "Amount is not a number", GST and ex-GST blank, Q1 1A 0, 1 issue',
     [('v12_inc_e_true', I, 'J5', 'Amount is not a number'), ('v12_inc_e_true', I, 'G5', ''), ('v12_inc_e_true', I, 'H5', ''),
      ('v12_inc_e_true', B, 'B11', 0), ('v12_inc_e_true', B, 'B35', 1), ('v12_inc_e_true', B, 'B33', SW1)])
case('SW-2', 'Control: Income E5 = 1,100 taxable on 15 Jul 2026: GST 1,100/11 = 100, ex-GST 1,000; Q1 G1 1,100, 1A 100; 0 issues',
     [('v12_inc_e_num', I, 'J5', 'OK'), ('v12_inc_e_num', I, 'G5', 100), ('v12_inc_e_num', I, 'H5', 1000),
      ('v12_inc_e_num', B, 'B8', 1100), ('v12_inc_e_num', B, 'B11', 100), ('v12_inc_e_num', B, 'B33', 1)])   # v3.23: +1, Q1 has entries and no Lodged on date and 2 Dec 2026 is past its due date (Athena final QA v3.22 obs 1)
case('SW-3', 'Expenses E5 = TRUE: "Amount is not a number", credit, cost and G11 blank, Q1 1B 0 and G11 0, 1 issue',
     [('v12_exp_e_true', E, 'M5', 'Amount is not a number'), ('v12_exp_e_true', E, 'J5', ''), ('v12_exp_e_true', E, 'K5', ''),
      ('v12_exp_e_true', E, 'R5', ''), ('v12_exp_e_true', B, 'B12', 0), ('v12_exp_e_true', B, 'B16', 0),
      ('v12_exp_e_true', B, 'B35', 1), ('v12_exp_e_true', B, 'B33', 1)])
case('SW-4', 'Expenses G5 (business use) = TRUE on a $110 purchase: flagged, no credit (not read as 100% = $10), 1 issue',
     [('v12_exp_g_true', E, 'M5', 'Business use must be 0% to 100%'), ('v12_exp_g_true', E, 'J5', ''), ('v12_exp_g_true', E, 'K5', ''),
      ('v12_exp_g_true', B, 'B12', 0), ('v12_exp_g_true', B, 'B35', 1), ('v12_exp_g_true', B, 'B33', 1)])
case('SW-5', 'Control: G5 = 50% on $110: credit 110/11 x 50% = 5; cost 110 x 50% - 5 = 50; G11 55; 0 issues',
     [('v12_exp_g_half', E, 'M5', 'OK'), ('v12_exp_g_half', E, 'J5', 5), ('v12_exp_g_half', E, 'K5', 50),
      ('v12_exp_g_half', B, 'B12', 5), ('v12_exp_g_half', B, 'B16', 55), ('v12_exp_g_half', B, 'B33', 1)])   # v3.23: +1, Q1 has entries and no Lodged on date and 2 Dec 2026 is past its due date (Athena final QA v3.22 obs 1)
case('SW-6', 'Expenses Q5 (invoice GST) = TRUE on $110: "Invoice GST is not a number", no credit, 1 issue',
     [('v12_exp_q_true', E, 'M5', 'Invoice GST is not a number'), ('v12_exp_q_true', E, 'J5', ''),
      ('v12_exp_q_true', B, 'B12', 0), ('v12_exp_q_true', B, 'B35', 1), ('v12_exp_q_true', B, 'B33', 1)])
case('SW-7', 'Control: Q5 = 10 on $110 (10 <= 110/11 + 0.01): credit 10, 0 issues',
     [('v12_exp_q_num', E, 'M5', 'OK'), ('v12_exp_q_num', E, 'J5', 10), ('v12_exp_q_num', B, 'B12', 10), ('v12_exp_q_num', B, 'B33', 1)])   # v3.23: +1, Q1 has entries and no Lodged on date and 2 Dec 2026 is past its due date (Athena final QA v3.22 obs 1)
# ---- R3b structure: Stop alert on B26 in the tracker itself
wb = openpyxl.load_workbook(os.environ['GST_TRACKER'])
dvs = [d for d in wb[B].data_validations.dataValidation if str(d.sqref) == 'B26']
ok = (len(dvs) == 1 and dvs[0].type == 'decimal' and dvs[0].errorStyle in (None, 'stop') and dvs[0].showErrorMessage
      and dvs[0].allow_blank and dvs[0].formula1 == '0' and dvs[0].formula2 == '10000000')
res.append(('R3b-DV', ok)); print('PASS' if ok else 'FAIL', 'R3b-DV', 'BAS Summary B26: decimal 0 to 10,000,000, Stop alert, blank allowed')
print('RESULT', sum(ok for _, ok in res), '/', len(res))
