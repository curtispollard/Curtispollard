# Builds the v3.11 scenarios (Athena QA v3.10: R3 text in Settings C46:C57, N12 one bad Settings cell = one
# issue, N9 cover message). Inputs only; expected values live in check_v311.py. Run via work/gst-tests/run_all.sh.
import openpyxl, os, sys
sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
OUT = os.environ['GST_RUN'] + '/ath/in/'
SRC = os.environ['GST_TRACKER']
from build_v310 import s1, load   # Athena's S1 inputs (build_v310.py only builds when run directly)
os.makedirs(OUT, exist_ok=True)
def save(name, **cells):
    wb = load()
    if cells.pop('_s1', False): s1(wb)
    for ref, val in cells.items():
        sh, c = ref.split('__'); wb[{'S': 'Settings', 'B': 'BAS Summary'}[sh]][c] = val
    wb.save(OUT + name + '.xlsx')
save('v11_c50_text', S__C50='12,000')                                  # R3 Athena repro
save('v11_s1_c50_text', _s1=True, S__C50='12,000')                     # labels must equal S1
save('v11_two_text', S__C46='5000', S__C57='abc')                      # two text cells
save('v11_c52_num', S__C52=12000)                                      # control: a number is counted, no issue
save('v11_c52_61k', S__C52=61000)                                      # control: 80% watch still works
save('v11_err_and_text', S__C57='#N/A', S__C50='12,000')               # error message keeps priority
save('v11_c5_err', S__C5='#REF!')
save('v11_c6_err', S__C6='#N/A')                                       # N12 + N9
save('v11_c7_err', S__C7='#N/A')
print('built', sorted(f for f in os.listdir(OUT) if f.startswith('v11_')))
