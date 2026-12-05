# Builds Athena's hand-worked v3.9 baseline S1 (QA page 2 Dec 2026, section 1) and the D1 scenarios.
# Inputs only; expected values live in check_v310.py. Run via work/gst-tests/run_all.sh.
import openpyxl, datetime as dt, os
D = dt.datetime
OUT = os.environ['GST_RUN'] + '/ath/in/'
SRC = os.environ['GST_TRACKER']
T, GF, IT, NR = 'Taxable (GST)', 'GST-free', 'Input-taxed', 'Not reportable'
GI, ITE = 'GST included', 'Input-taxed (e.g. account fees, interest)'

def s1(wb):
    i, e = wb['Income'], wb['Expenses']
    inc = [(D(2026, 7, 15), 2200, T, None), (D(2026, 8, 20), 550, GF, None), (D(2026, 9, 3), 330, IT, None),
           (D(2026, 8, 5), 500, NR, None), (D(2026, 10, 10), 4400, T, None), (D(2026, 12, 31, 23, 30), 1650, T, None),
           (D(2026, 11, 15), -220, T, 'Yes'), (D(2027, 1, 1), 1100, T, None)]
    for k, (d, a, t, L) in enumerate(inc):
        r = 5 + k; i[f'A{r}'] = d; i[f'E{r}'] = a; i[f'F{r}'] = t
        if L: i[f'L{r}'] = L
    # (date, category, amount, status, business use, capital, invoice, credit note S)
    exp = [(D(2026, 7, 10), 'Materials & stock', 1100, GI, None, None, 'Yes', None),
           (D(2026, 8, 12), 'Software & subscriptions', 55, GI, None, None, 'No', None),
           (D(2026, 9, 20), 'Tools & equipment', 880, GI, None, None, 'No', None),
           (D(2026, 11, 5), 'Phone & internet', 132, GI, 0.5, None, 'Yes', None),
           (D(2026, 12, 1), 'Vehicle: car purchase', 88000, GI, None, 'Yes', 'Yes', None),
           (D(2027, 1, 15), 'Bank & merchant fees', 30, ITE, None, None, None, None),
           (D(2026, 11, 20), 'Materials & stock', -110, GI, None, None, 'Yes', 'Yes')]
    for k, (d, cat, a, st, bu, cap, inv, S) in enumerate(exp):
        r = 5 + k; e[f'A{r}'] = d; e[f'D{r}'] = cat; e[f'E{r}'] = a; e[f'F{r}'] = st
        if bu is not None: e[f'G{r}'] = bu
        if cap: e[f'H{r}'] = cap
        if inv: e[f'I{r}'] = inv
        if S: e[f'S{r}'] = S
    return wb

def load(): return openpyxl.load_workbook(SRC)
if __name__ == '__main__':
    os.makedirs(OUT, exist_ok=True)
    s1(load()).save(OUT + 's1.xlsx')                                   # Athena S1 baseline
    wb = load(); wb.save(OUT + 'd1_clean.xlsx')                          # clean file
    wb = load(); wb['Settings']['C57'] = '#N/A'; wb.save(OUT + 'd1_c57.xlsx')
    wb = load(); wb['BAS Summary']['B26'] = '#VALUE!'; wb.save(OUT + 'd1_b26.xlsx')
    wb = load(); wb['Settings']['C4'] = '#N/A'; wb.save(OUT + 'd1_c4.xlsx')
    wb = s1(load()); wb['Settings']['C57'] = '#N/A'; wb.save(OUT + 'd1_s1_c57.xlsx')   # labels must equal S1
    wb = load(); wb['Settings']['C50'] = '#DIV/0!'; wb['Settings']['C51'] = '#REF!'; wb['BAS Summary']['B26'] = '#NUM!'; wb.save(OUT + 'd1_multi.xlsx')
    print('built', sorted(os.listdir(OUT)))
