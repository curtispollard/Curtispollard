# Builds the v3.12 scenarios (Athena QA v3.11: R3b text in projected turnover B26, N13 status beside the retype
# message, N14 pasted TRUE/FALSE, and the class sweep over every number-entry input cell). Inputs only; expected
# values live in check_v312.py. No error values are pasted, so the e39 formula-error scan needs no whitelist.
# Run via work/gst-tests/run_all.sh.
import openpyxl, os, sys, datetime as dt
sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
OUT = os.environ['GST_RUN'] + '/ath/in/'
from build_v310 import load
os.makedirs(OUT, exist_ok=True)
D = dt.datetime
SH = {'S': 'Settings', 'B': 'BAS Summary', 'I': 'Income', 'E': 'Expenses'}
def save(name, **cells):
    wb = load()
    for ref, val in cells.items():
        sh, c = ref.split('__'); cell = wb[SH[sh]][c]; cell.value = val
        # A pasted TRUE/FALSE is a logical in Excel and Google Sheets whatever the cell's format. LibreOffice has
        # no logical type: it treats a logical as the number 1 or 0 and recognises it only by a Boolean/General
        # format, so on a currency-formatted cell it would read as $1.00. General format here models the Excel
        # paste, so the ISLOGICAL checks are exercised in the LibreOffice run.
        if isinstance(val, bool): cell.number_format = 'General'
    wb.save(OUT + name + '.xlsx')
# R3b: projected turnover B26
save('v12_b26_text80', B__B26='80,000')                                # Athena T5
save('v12_b26_text5', B__B26='5,000')                                  # Athena T7
save('v12_b26_num80', B__B26=80000)                                    # control (Athena T6)
save('v12_b26_blank')                                                  # control: blank
save('v12_b26_num80_c50_text', B__B26=80000, S__C50='12,000')          # N13 via projected turnover
save('v12_both_text', B__B26='80,000', S__C50='12,000')                # both texts named, 2 issues
# N13: Settings text beside numeric figures at or over / near the threshold
save('v12_n13_over', S__C50='12,000', S__C52=80000)                    # Athena T3
save('v12_n13_80pc', S__C50='12,000', S__C52=61000)
# N14: pasted logicals
save('v12_c50_true', S__C50=True)                                      # Athena T2
save('v12_two_logical', S__C46=True, S__C57=False)
save('v12_b26_true', B__B26=True)
# Class sweep: a TRUE in each number-entry row column (Income E; Expenses E, G, Q), with numeric controls
ROW_I = dict(I__A5=D(2026, 7, 15), I__F5='Taxable (GST)')
ROW_E = dict(E__A5=D(2026, 7, 10), E__D5='Materials & stock', E__F5='GST included', E__I5='Yes')
save('v12_inc_e_true', I__E5=True, **ROW_I)
save('v12_inc_e_num', I__E5=1100, **ROW_I)
save('v12_exp_e_true', E__E5=True, **ROW_E)
save('v12_exp_g_true', E__E5=110, E__G5=True, **ROW_E)
save('v12_exp_g_half', E__E5=110, E__G5=0.5, **ROW_E)
save('v12_exp_q_true', E__E5=110, E__Q5=True, **ROW_E)
save('v12_exp_q_num', E__E5=110, E__Q5=10, **ROW_E)
print('built', sorted(f for f in os.listdir(OUT) if f.startswith('v12_')))
