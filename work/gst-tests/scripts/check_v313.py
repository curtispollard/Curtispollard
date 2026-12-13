# Checks the v3.13 fixes for Athena QA v3.12 (6 Dec 2026) on the recalculated files (today = 2 Dec 2026).
# Expected values are hand-worked here; nothing is read back from the sheet as an expectation.
#   Turnover window at 2 Dec 2026: Settings C51:C57 (Dec 2025 to Jun 2026) count, C46:C50 do not (s188-15).
#   Registration duty at $75,000 current or projected GST turnover (s23-5, s188-10, s188-20; s25-1).
#   Projected turnover is an estimate of the value of supplies: it cannot be below zero, so a negative B26 is an
#   input error (N15); 0 is a valid estimate. GST in a GST-inclusive price is 1/11 (s9-70, s11-25); the credit is
#   limited to the business share (s11-30); refunds and supplier credit notes are negative adjustments
#   (Div 19), so negative amounts in Income E, Expenses E and a minus invoice GST in Expenses Q stay valid.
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
            ok = got in ('', None)
        else:
            ok = got == exp
        if not ok: bad.append(f'{f}!{s}!{c} got {got!r} exp {exp!r}')
    res.append((tag, not bad)); print('PASS' if not bad else 'FAIL', tag, desc, bad)
B, S, I, E = 'BAS Summary', 'Settings', 'Income', 'Expenses'
AT = 'At or over $75,000: see the registration rule below (GST Act s23-5, s25-1)'
RT = 'Retype the sales figures: '
TL = 'text or TRUE/FALSE, not a number, is in '
NEG = 'the projected turnover (B26) is negative; enter 0 or more'
ROWS, CLEAR = 'Rows need attention: see the tabs', 'All clear'
BASIS = 'Settings: Accounting basis must be Cash or Accrual'
GSTMSG = 'Settings: Registered for GST? must be Yes or No'
def flagged(f, n, d25):
    return [(f, B, 'B29', n), (f, B, 'B33', n), (f, B, 'C33', ROWS), (f, B, 'D25', d25)]
def clear(f):
    return [(f, B, 'B29', 0), (f, B, 'B33', 0), (f, B, 'C33', CLEAR)]
def q1_late(f):   # v3.23: +1, Q1 has entries and no Lodged on date and 2 Dec 2026 is past its due date (Athena final QA v3.22 obs 1)
    return [(f, B, 'B29', 1), (f, B, 'B33', 1), (f, B, 'C33', 'BAS past due, not lodged: Q1 (see row 19)')]
# ---- N15: negative projected turnover
case('N15-1', 'Athena A01: B26 = -80,000 (pasted number): 1 issue, not All clear; D25 names the negative, never "Under $75,000"',
     flagged('v13_b26_neg80', 1, RT + NEG) + [('v13_b26_neg80', B, 'B25', 0)])
case('N15-2', 'Boundary: B26 = -0.01 < 0: 1 issue', flagged('v13_b26_neg_cent', 1, RT + NEG))
case('N15-3', 'Control: B26 = 0 is a valid estimate: 0 < 60,000 so "Under $75,000", All clear',
     clear('v13_b26_zero') + [('v13_b26_zero', B, 'D25', 'Under $75,000 on the figures entered')])
case('N15-4', 'B26 = -80,000 and C52 (Jan 2026, in window) = 80,000: B25 80,000 >= 75,000 so "At or over" first, then the negative; 1 issue',
     flagged('v13_b26_neg_over', 1, AT + '. ' + RT + NEG) + [('v13_b26_neg_over', B, 'B25', 80000)])
case('N15-5', 'B26 = -5,000 and C50 = "12,000" (text): two bad cells, 1 + 1 = 2 issues, both named',
     flagged('v13_b26_neg_c50_text', 2, RT + TL + 'Settings rows 46–57, and ' + NEG))
case('N15-6', 'B26 = "-80,000" as text: counted once (text), not twice (text and negative)',
     flagged('v13_b26_text_neg', 1, RT + TL + 'the projected turnover (B26)'))
# ---- Sign sweep: valid negatives stay valid (controls)
case('SG-1', 'Income: 1,100 taxable 15 Jul + refund -220 taxable 15 Aug (same quarter, L blank): GST 100 and -220/11 = -20; Q1 G1 880, 1A 80; 0 issues',
     [('v13_inc_refund', I, 'J6', 'OK'), ('v13_inc_refund', I, 'G6', -20), ('v13_inc_refund', I, 'H6', -200),
      ('v13_inc_refund', B, 'B8', 880), ('v13_inc_refund', B, 'B11', 80)] + q1_late('v13_inc_refund'))
case('SG-2', 'Expenses: 1,100 + supplier credit note -110 (same quarter, S blank): credits 100 and -10; Q1 1B 90, G11 990; 0 issues',
     [('v13_exp_credit', E, 'M6', 'OK'), ('v13_exp_credit', E, 'J6', -10), ('v13_exp_credit', B, 'B12', 90),
      ('v13_exp_credit', B, 'B16', 990)] + q1_late('v13_exp_credit'))
case('SG-3', 'Expenses Q5 = -10 on $110 (minus sign optional): credit SIGN(110) x 10 = 10; 0 issues',
     [('v13_exp_q_minus', E, 'M5', 'OK'), ('v13_exp_q_minus', E, 'J5', 10), ('v13_exp_q_minus', B, 'B12', 10)] + q1_late('v13_exp_q_minus'))
case('SG-4', 'Expenses G5 = -50% on $110: "Business use must be 0% to 100%", no credit, 1 issue',
     [('v13_exp_g_neg', E, 'M5', 'Business use must be 0% to 100%'), ('v13_exp_g_neg', E, 'J5', ''),
      ('v13_exp_g_neg', B, 'B12', 0), ('v13_exp_g_neg', B, 'B33', 1)])
# ---- N16: Settings C7
case('N16-1', 'Athena A15: C7 = "Maybe": 1 issue, C33 names the accounting basis; no row issue in B29',
     [('v13_c7_maybe', B, 'B29', 0), ('v13_c7_maybe', B, 'B33', 1), ('v13_c7_maybe', B, 'C33', BASIS)])
case('N16-2', 'Control: C7 = "Accrual": All clear', clear('v13_c7_accrual'))
case('N16-3', 'Athena A15: C7 = TRUE (pasted): 1 issue', [('v13_c7_true', B, 'B33', 1), ('v13_c7_true', B, 'C33', BASIS)])
case('N16-4', 'C7 blank: not Cash or Accrual, 1 issue', [('v13_c7_blank', B, 'B33', 1), ('v13_c7_blank', B, 'C33', BASIS)])
case('N16-5', 'C6 and C7 both "Maybe": 1 + 1 = 2 issues; C33 shows the GST registration message first',
     [('v13_c6_c7_bad', B, 'B33', 2), ('v13_c6_c7_bad', B, 'C33', GSTMSG)])
# ---- N17: wording for a pasted TRUE/FALSE
case('N17-1', 'B26 = TRUE: "text or TRUE/FALSE, not a number"; 1 issue', flagged('v13_b26_true', 1, RT + TL + 'the projected turnover (B26)'))
case('N17-2', 'C50 = FALSE: "text or TRUE/FALSE, not a number"; 1 issue', flagged('v13_c50_false', 1, RT + TL + 'Settings rows 46–57'))
# ---- Documented LibreOffice-only expectation (Athena A25, A26). LibreOffice has no logical type: a TRUE pasted
# into a currency or percent cell is the number 1 there, shown as $1.00 or 100%. Excel and Google Sheets flag it
# (SW-1, SW-4 in check_v312). This suite runs in LibreOffice, so the LibreOffice result is what is asserted; if a
# future LibreOffice flags it, this case fails and the expectation should be updated with that reason.
case('LO-1', 'LibreOffice only: Income E5 TRUE in the shipped currency format reads as $1: GST round(1/11) = 0.09, ex-GST 0.91, row OK',
     [('v13_lo_inc_e_true_cur', I, 'J5', 'OK'), ('v13_lo_inc_e_true_cur', I, 'G5', 0.09), ('v13_lo_inc_e_true_cur', I, 'H5', 0.91),
      ('v13_lo_inc_e_true_cur', B, 'B8', 1), ('v13_lo_inc_e_true_cur', B, 'B11', 0.09)])
case('LO-2', 'LibreOffice only: Expenses G5 TRUE in the shipped percent format reads as 100% on $110: credit 10, row OK',
     [('v13_lo_exp_g_true_pct', E, 'M5', 'OK'), ('v13_lo_exp_g_true_pct', E, 'J5', 10), ('v13_lo_exp_g_true_pct', B, 'B12', 10)])
# ---- Supported apps line, read from the tracker itself
APPS = 'Made for Microsoft Excel and Google Sheets. LibreOffice and Apple Numbers are not supported.'
wb = openpyxl.load_workbook(os.environ['GST_TRACKER'])
# v3.17 (licence): Start Here rows 4-45 moved down 3 for the "Licensed to" field; the apps line is found by its bullet.
apps = [c.value for c in wb['Start Here']['B'] if str(c.value).startswith('•  Made for')]
ok = apps == ['•  ' + APPS] and str(wb['Cover']['B17'].value).endswith(' ' + APPS)
res.append(('APPS', ok)); print('PASS' if ok else 'FAIL', 'APPS', 'Start Here apps line (B9, B12 from v3.17) and Cover B17 name Excel and Google Sheets as supported, LibreOffice and Numbers not')
print('RESULT', sum(ok for _, ok in res), '/', len(res))
