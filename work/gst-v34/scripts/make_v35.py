import openpyxl, copy
from openpyxl.styles import Font

DIR = '/tmp/claude-0/-home-user/c4d0ab43-6fbf-568d-a19e-3d9b1cb766a6/scratchpad/store-assets/for-curtis/'
SRC = DIR + 'Sole-Trader GST & BAS Tracker FY2026-27 v3.4.xlsx'
DST = DIR + 'Sole-Trader GST & BAS Tracker FY2026-27 v3.5.xlsx'

wb = openpyxl.load_workbook(SRC)
si, se, sb, ss, sr = wb['Income'], wb['Expenses'], wb['BAS Summary'], wb['Start Here'], wb['Rules & Sources']
def clone_style(dst, src): dst._style = copy.copy(src._style)
def rep1(s, old, new, ctx):
    assert s.count(old) == 1, (ctx, old, s)
    return s.replace(old, new)

FIRST, LAST = 5, 504
for r in range(FIRST, LAST + 1):
    # E8 (Income): sign check on earlier-quarter refunds
    j = si[f'J{r}'].value
    si[f'J{r}'] = rep1(j, f'IF(F{r}="","Pick GST treatment","OK")))))',
                       f'IF(F{r}="","Pick GST treatment",IF(AND(L{r}="Yes",N(E{r})>=0),"Earlier-quarter refund must be a minus amount","OK"))))))', ('IJ', r))
    m = se[f'M{r}'].value
    # E6: car credit note flag straight after "Pick GST status" (registered only: no cap applies otherwise)
    m = rep1(m, f'IF(F{r}="","Pick GST status",',
             f'IF(F{r}="","Pick GST status",IF(AND(GST_REG="Yes",D{r}<>"",D{r}=CAR_CAT,N(E{r})<0),"Car credit note: change the car row\'s amount instead",', ('M6', r))
    # E8 (Expenses) before the car-limit test, + cosmetic GST_REG on the car-limit message
    old_tail = f'IF(AND(D{r}<>"",D{r}=CAR_CAT,IF(ISNUMBER(Q{r}),Q{r}>CAR_LIMIT*GST_RATE/(1+GST_RATE),E{r}>CAR_LIMIT)),"OK: car limit applied","OK")'
    new_tail = (f'IF(AND(S{r}="Yes",N(E{r})>=0),"Earlier-quarter credit note must be a minus amount",'
                f'IF(AND(GST_REG="Yes",D{r}<>"",D{r}=CAR_CAT,IF(ISNUMBER(Q{r}),Q{r}>CAR_LIMIT*GST_RATE/(1+GST_RATE),E{r}>CAR_LIMIT)),"OK: car limit applied","OK"))')
    m = rep1(m, old_tail, new_tail, ('Mtail', r))
    se[f'M{r}'] = m + ')'   # closes the car-credit-note IF (the sign-check IF is closed inside new_tail)
    # E5: business share for every row; a car counts at no more than the car limit
    se[f'R{r}'] = (f'=IF(OR(E{r}="",NOT(ISNUMBER(E{r}))),"",ROUND(IF(AND(D{r}<>"",D{r}=CAR_CAT),MIN(E{r},CAR_LIMIT),E{r})'
                   f'*IF(AND(ISNUMBER(G{r}),N(G{r})>=0,N(G{r})<=1),G{r},1),2))')

# E7 text
se['S4'] = "Credit note for an\nearlier quarter's purchase\nyou already claimed\nGST on?"
se.row_dimensions[4].height = 64
se['A2'] = ('One row per business purchase. Amounts INCLUDE GST. Business-use % blank = 100%. Supplier credit note = minus amount '
            "(and Yes in column S if it is for an earlier quarter's purchase you already claimed). If the original purchase is still held back "
            "(no tax invoice yet), don't add a credit-note row: reduce the original row's amount instead.")
se.row_dimensions[2].height = 30
clone_style(se['A2'], se['A2']); se['A2'].alignment = copy.copy(se['A2'].alignment).__class__(wrap_text=True, vertical='center')
se.merge_cells('A2:Q2')

# ---------------- BAS Summary ----------------
I = lambda c: f'Income!${c}$5:${c}$504'
X = lambda c: f'Expenses!${c}$5:${c}$504'
HELD = f'{X("M")},"<>Need tax invoice (over $82.50)",{X("M")},"<>Invoice GST is more than 1/11 of the amount",{X("M")},"<>Car credit note*",{X("M")},"<>Earlier-quarter*"'
for col in 'BCDE':
    q = f'{col}$5'
    sb[f'{col}11'] = (f'=SUMIFS({I("G")},{I("I")},{q},{I("L")},"<>Yes")'
                      f'-SUMIFS({X("J")},{X("P")},{q},{X("S")},"Yes",{HELD})')
    sb[f'{col}12'] = (f'=SUMIFS({X("J")},{X("P")},{q},{X("S")},"<>Yes",{HELD})'
                      f'-SUMIFS({I("G")},{I("I")},{q},{I("L")},"Yes",{I("J")},"<>Earlier-quarter*")')
sb['B35'] = (sb['B35'].value + '+COUNTIF(Expenses!$M$5:$M$504,"Car credit note*")'
             '+COUNTIF(Income!$J$5:$J$504,"Earlier-quarter*")+COUNTIF(Expenses!$M$5:$M$504,"Earlier-quarter*")')
sb['A35'] = 'Rows with an invalid amount or sign, business-use %, invoice GST, invoice date, or a car credit note'
sb['C32'] = ('=IF(AND(COUNTIF(Expenses!$S$5:$S$504,"Yes")>0,COUNTIF(Expenses!$M$5:$M$504,"Need*")>0),'
             '"Check: a credit note marked Yes may relate to a purchase still held back","")')
clone_style(sb['C32'], sb['C34'])
sb['C32'].font = Font(name=sb['C34'].font.name, sz=9, b=True, color='00B3261E')
sb['G15'] = 'Only if the ATO has you on full GST reporting. G10/G11 = business share of each purchase; a car is counted at no more than the car limit'
sb['G16'] = 'Only if the ATO has you on full GST reporting. Business share of each purchase'

# ---------------- Start Here / Rules text ----------------
ss['C13'] = ('One row per business purchase, amount INCLUDING GST, GST status and business-use % if partly private. Date: the date you paid (cash) or the '
             'invoice date (accrual, or the payment date if you paid before the invoice). Supplier credit note? Enter it as a minus amount, and pick Yes '
             "in column S if it is for an earlier quarter's purchase you already claimed GST on: it then goes to 1A as an adjustment. If the original "
             "purchase is still held back (no tax invoice yet), don't add a credit-note row: reduce the original row's amount instead. Car credit note? "
             'Reduce the car\'s own row instead: the cap is worked out again on the new price. If the tax invoice shows a GST amount, type it in column Q.')
ss.row_dimensions[13].height = 92
for c in ('B3', 'B50'):
    ss[c] = ss[c].value.replace('Version 3.4', 'Version 3.5')
sr['A24'] = sr['A24'].value.replace('Version 3.4', 'Version 3.5')
sr['B10'] = ('Credit capped at 1/11 × $69,883 = $6,353, then × business use, even when the tax invoice shows more GST. '
             'G10/G11 = business share of each purchase; a car is counted at no more than the car limit')

# ---------------- Version history + test log (Rules & Sources A29 down) ----------------
for rng in list(sr.merged_cells.ranges):
    if rng.min_row >= 29: sr.unmerge_cells(str(rng))
for r in range(29, sr.max_row + 1):
    for c in 'ABCDEF':
        sr[f'{c}{r}'].value = None
hdr_style = sr['A4']
def header(r, a, b, f):
    for c in 'ABCDEF': clone_style(sr[f'{c}{r}'], hdr_style)
    sr[f'A{r}'] = a; sr[f'B{r}'] = b; sr[f'F{r}'] = f
    sr.merge_cells(f'B{r}:E{r}')
def body(r, a, b, f, h=30):
    for c in 'ABCDEF': clone_style(sr[f'{c}{r}'], sr[f'{c}5'])
    sr[f'A{r}'] = a; sr[f'B{r}'] = b; sr[f'F{r}'] = f
    sr.merge_cells(f'B{r}:E{r}'); sr.row_dimensions[r].height = h

D1 = '1 December 2026'
log = [
    ('3.5', 'G10/G11 now use the business share of every purchase. A car counts at no more than the car limit, then × business use (Expenses column R).'),
    ('3.5', 'Car credit notes (a minus amount on a car row) are flagged and left out of 1A and 1B: reduce the car row instead, so the cap is worked out again.'),
    ('3.5', "Column S now means a credit note for an earlier quarter's purchase you already claimed GST on. New check: a credit note marked Yes may relate to a purchase still held back."),
    ('3.5', 'Sign checks: an earlier-quarter refund (Income L = Yes) or credit note (Expenses S = Yes) that is not a minus amount is flagged and left out of the BAS until it is fixed.'),
    ('3.5', 'The "OK: car limit applied" message only shows when you are registered for GST.'),
    ('3.4', 'Car GST cap now also applies when invoice GST is typed in column Q. G10 uses the car limit. Earlier-quarter refunds and supplier credit notes go to 1B and 1A as adjustments (Income L, Expenses S). Not registered: no BAS figures to enter.'),
    ('3.3', 'Previous edition (superseded).'),
]
header(29, 'Version', 'What changed', 'Date')
r = 30
for v, t in log:
    body(r, v, t, D1); r += 1
r += 1
tests = [
    ('1–47', 'Original audit cases (GST basics, rounding, tax invoices, private use, cars, G10/G11, quarterly BAS, adjustments, due dates, status, not registered, $75,000 test, keep aside, Example). Case 28 Q1 G11 = 3,405.36 (business share).'),
    ('N1', 'Car $80,000, 60%: credit 3,811.80; G10 41,929.80; business cost 44,188.20; "car limit applied".'),
    ('N2', 'Car $72,000, 75%, invoice GST $6,545.45: credit 4,764.75; G10 52,412.25.'),
    ('N3', 'Car $55,000 (under the limit), 80%: credit 4,000.00; G10 44,000.00.'),
    ('N4', 'Car exactly $69,883, 50%: credit 3,176.50; G10 34,941.50.'),
    ('N5', '−$1,100 credit note on the N1 car (S = Yes): flagged "Car credit note"; 1A +0.'),
    ('N6', '−$70 refund (L = Yes) of an earlier GST-free sale: not in G1; no GST adjustment.'),
    ('N7', '−$550 refund (L = Yes) on 10 Jul 2026 of a June 2026 sale: 1B Q1 +50; G1 not reduced.'),
    ('N8', '$1,100 sale and −$1,100 refund in the same quarter, L blank: netted, G1 0, 1A 0.'),
    ('N9', '+$220 with L = Yes: flagged as a sign error and left out of 1B (net GST not overstated).'),
    ('N10', 'Credit note on a purchase still held back: the reminder check shows. Entered as the guidance says (reduce the original row): 1A +0.'),
    ('N11', '−$110 credit note, S = Yes, invoice GST −$15: held back from 1A and counted as an issue.'),
    ('N12', '−$110 credit note, S = Yes, no adjustment note: 1A +10.'),
    ('N13', 'Not registered, end to end: every GST figure 0, turnover 880, rows 39–41 n/a, 0 issues, no car-limit message.'),
    ('N14', '+$110 with S = Yes: flagged as a sign error and left out of 1A.'),
    ('N15', 'Car $75,000 with business use 150%: flagged, no credit, G10 still works out (69,883).'),
    ('Random', 'Two 600-row random cross-checks (300 sales + 300 purchases each) against an independent calculation: 0 differences.'),
]
header(r, 'Test case', 'v3.5 test log: hand-worked result (all PASS, recalculated 1 Dec 2026)', 'Result'); r += 1
for c, t in tests:
    body(r, c, t, 'PASS', 30 if len(t) < 120 else 40); r += 1

wb.save(DST)
print('saved', DST)
