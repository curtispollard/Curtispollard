# Builds the v3.13 scenarios (Athena QA v3.12: N15 negative projected turnover and the amount sign sweep, N16
# Settings C7 off the list, N17 retype wording, and the documented LibreOffice-only edge). Inputs only; expected
# values live in check_v313.py. No error values are pasted (C7 #N/A is covered by check_v311 N12-3), so the e39
# formula-error scan needs no whitelist. Run via work/gst-tests/run_all.sh.
import openpyxl, os, sys, datetime as dt
sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
OUT = os.environ['GST_RUN'] + '/ath/in/'
from build_v310 import load
os.makedirs(OUT, exist_ok=True)
D = dt.datetime
SH = {'S': 'Settings', 'B': 'BAS Summary', 'I': 'Income', 'E': 'Expenses'}
def save(name, keep_format=False, **cells):
    wb = load()
    for ref, val in cells.items():
        sh, c = ref.split('__'); cell = wb[SH[sh]][c]; cell.value = val
        # As in build_v312: General format models an Excel/Sheets paste of a logical. keep_format=True keeps the
        # shipped currency/percent format, the LibreOffice-only path Athena measured (A25, A26).
        if isinstance(val, bool) and not keep_format: cell.number_format = 'General'
    wb.save(OUT + name + '.xlsx')
# N15: negative projected turnover (written directly = a paste the Stop alert never sees)
save('v13_b26_neg80', B__B26=-80000)                                  # Athena A01
save('v13_b26_neg_cent', B__B26=-0.01)                                # boundary just below 0
save('v13_b26_zero', B__B26=0)                                        # control: 0 is valid
save('v13_b26_neg_over', B__B26=-80000, S__C52=80000)                 # status still shown first
save('v13_b26_neg_c50_text', B__B26=-5000, S__C50='12,000')           # two different problems, 2 issues
save('v13_b26_text_neg', B__B26='-80,000')                            # text minus: counted once, as text
# Sign sweep controls: negatives that are valid stay valid
ROW_I = dict(I__F5='Taxable (GST)', I__F6='Taxable (GST)')
save('v13_inc_refund', I__A5=D(2026, 7, 15), I__E5=1100, I__A6=D(2026, 8, 15), I__E6=-220, **ROW_I)
ROW_E = dict(E__A5=D(2026, 7, 10), E__D5='Materials & stock', E__F5='GST included', E__I5='Yes',
             E__A6=D(2026, 8, 10), E__D6='Materials & stock', E__F6='GST included', E__I6='Yes')
save('v13_exp_credit', E__E5=1100, E__E6=-110, **ROW_E)
save('v13_exp_q_minus', E__A5=D(2026, 7, 10), E__D5='Materials & stock', E__F5='GST included', E__I5='Yes',
     E__E5=110, E__Q5=-10)
save('v13_exp_g_neg', E__A5=D(2026, 7, 10), E__D5='Materials & stock', E__F5='GST included', E__I5='Yes',
     E__E5=110, E__G5=-0.5)
# N16: Settings C7
save('v13_c7_maybe', S__C7='Maybe')                                   # Athena A15
save('v13_c7_accrual', S__C7='Accrual')                               # control
save('v13_c7_true', S__C7=True)                                       # Athena A15 (TRUE)
save('v13_c7_blank', S__C7=None)
save('v13_c6_c7_bad', S__C6='Maybe', S__C7='Maybe')                   # both Settings choices off the list
# N17: wording for a pasted TRUE/FALSE
save('v13_b26_true', B__B26=True)
save('v13_c50_false', S__C50=False)
# Documented LibreOffice-only edge (Athena A25, A26): logical pasted into a currency / percent cell
save('v13_lo_inc_e_true_cur', keep_format=True, I__A5=D(2026, 7, 15), I__F5='Taxable (GST)', I__E5=True)
save('v13_lo_exp_g_true_pct', keep_format=True, E__A5=D(2026, 7, 10), E__D5='Materials & stock',
     E__F5='GST included', E__I5='Yes', E__E5=110, E__G5=True)
print('built', sorted(f for f in os.listdir(OUT) if f.startswith('v13_')))
