import openpyxl, copy, sys
from openpyxl.worksheet.datavalidation import DataValidation

DIR = '/tmp/claude-0/-home-user/c4d0ab43-6fbf-568d-a19e-3d9b1cb766a6/scratchpad/store-assets/for-curtis/'
SRC = DIR + 'Sole-Trader GST & BAS Tracker FY2026-27 v3.3.xlsx'
DST = DIR + 'Sole-Trader GST & BAS Tracker FY2026-27 v3.4.xlsx'

wb = openpyxl.load_workbook(SRC)
si, se, sb, ss, sr = wb['Income'], wb['Expenses'], wb['BAS Summary'], wb['Start Here'], wb['Rules & Sources']

def clone_style(dst, src):
    dst._style = copy.copy(src._style)

FIRST, LAST = 5, 504
HELD1 = '"<>Need tax invoice (over $82.50)"'
HELD2 = '"<>Invoice GST is more than 1/11 of the amount"'

# ---------------- Income: new column L (earlier-quarter refund flag) ----------------
si['L4'] = "Refund of an earlier\nquarter's sale?"
clone_style(si['L4'], si['K4'])
for r in range(FIRST, LAST + 1):
    clone_style(si[f'L{r}'], se['I5'])          # cream input, centred
for r in range(1, 4):
    clone_style(si[f'L{r}'], si[f'K{r}'])
si.column_dimensions['L'].width = 18
si['A2'] = si['A2'].value + " Refund of a sale from an earlier quarter: minus amount and Yes in column L."
dv = DataValidation(type='list', formula1='=Settings!$I$5:$I$6', allow_blank=True)
dv.add(f'L{FIRST}:L{LAST}')
si.add_data_validation(dv)
si.auto_filter.ref = f'A4:L{LAST}'

# ---------------- Expenses: E1 fix (J, M), E2 helper R, E3 flag S ----------------
se['R4'] = 'G10/G11 amount\n(auto)'
clone_style(se['R4'], se['P4'])
se['S4'] = "Credit note for an\nearlier quarter's\npurchase?"
clone_style(se['S4'], se['Q4'])
for r in range(1, 4):
    clone_style(se[f'R{r}'], se[f'Q{r}'])
    clone_style(se[f'S{r}'], se[f'Q{r}'])
se.column_dimensions['R'].width = 15
se.column_dimensions['S'].width = 18
old_m_tail = 'IF(AND(D{r}<>"",D{r}=CAR_CAT,E{r}>CAR_LIMIT,NOT(ISNUMBER(Q{r}))),"OK: car limit applied","OK")'
new_m_tail = 'IF(AND(D{r}<>"",D{r}=CAR_CAT,IF(ISNUMBER(Q{r}),Q{r}>CAR_LIMIT*GST_RATE/(1+GST_RATE),E{r}>CAR_LIMIT)),"OK: car limit applied","OK")'
for r in range(FIRST, LAST + 1):
    se[f'J{r}'] = (f'=IF(OR(E{r}="",F{r}="",NOT(ISNUMBER(E{r}))),"",IF(OR(AND(G{r}<>"",OR(NOT(ISNUMBER(G{r})),N(G{r})<0,N(G{r})>1)),AND(Q{r}<>"",NOT(ISNUMBER(Q{r})))),"",'
                   f'IF(AND(GST_REG="Yes",F{r}="GST included"),ROUND(IF(AND(D{r}<>"",D{r}=CAR_CAT),MIN(IF(ISNUMBER(Q{r}),Q{r},E{r}*GST_RATE/(1+GST_RATE)),CAR_LIMIT*GST_RATE/(1+GST_RATE)),'
                   f'IF(ISNUMBER(Q{r}),Q{r},E{r}*GST_RATE/(1+GST_RATE)))*IF(G{r}="",1,G{r}),2),0)))')
    m = se[f'M{r}'].value
    ot = old_m_tail.format(r=r)
    assert m.count(ot) == 1, (r, m)
    se[f'M{r}'] = m.replace(ot, new_m_tail.format(r=r))
    se[f'R{r}'] = (f'=IF(OR(E{r}="",NOT(ISNUMBER(E{r}))),"",IF(AND(D{r}<>"",D{r}=CAR_CAT,E{r}>CAR_LIMIT),'
                   f'ROUND(CAR_LIMIT*IF(AND(ISNUMBER(G{r}),N(G{r})>=0,N(G{r})<=1),G{r},1),2),E{r}))')
    clone_style(se[f'R{r}'], se['K5'])          # green-grey auto, currency
    clone_style(se[f'S{r}'], se['I5'])          # cream input, centred
se['A2'] = se['A2'].value.replace('Supplier credit note = minus amount.',
                                  "Supplier credit note = minus amount (and Yes in column S if the purchase was in an earlier quarter).")
dv = DataValidation(type='list', formula1='=Settings!$I$5:$I$6', allow_blank=True)
dv.add(f'S{FIRST}:S{LAST}')
se.add_data_validation(dv)
se.auto_filter.ref = f'A4:S{LAST}'

# ---------------- BAS Summary ----------------
INC = lambda c: f'Income!${c}$5:${c}$504'
EXP = lambda c: f'Expenses!${c}$5:${c}$504'
for col in 'BCDE':
    q = f'{col}$5'
    notL = f'{INC("L")},"<>Yes"'
    sb[f'{col}8'] = f'=SUMIFS({INC("E")},{INC("I")},{q},{INC("F")},"<>Not reportable",{notL})'
    sb[f'{col}9'] = (f'=SUMIFS({INC("E")},{INC("I")},{q},{INC("F")},"GST-free",{notL})'
                     f'+SUMIFS({INC("E")},{INC("I")},{q},{INC("F")},"Export (GST-free)",{notL})')
    sb[f'{col}10'] = f'=SUMIFS({INC("E")},{INC("I")},{q},{INC("F")},"Input-taxed",{notL})'
    sb[f'{col}11'] = (f'=SUMIFS({INC("G")},{INC("I")},{q},{notL})'
                      f'-SUMIFS({EXP("J")},{EXP("P")},{q},{EXP("S")},"Yes",{EXP("M")},{HELD1},{EXP("M")},{HELD2})')
    sb[f'{col}12'] = (f'=SUMIFS({EXP("J")},{EXP("P")},{q},{EXP("S")},"<>Yes",{EXP("M")},{HELD1},{EXP("M")},{HELD2})'
                      f'-SUMIFS({INC("G")},{INC("I")},{q},{INC("L")},"Yes")')
    sb[f'{col}15'] = f'=SUMIFS({EXP("R")},{EXP("L")},{q},{EXP("H")},"Yes")'
    sb[f'{col}16'] = f'=SUMIFS({EXP("R")},{EXP("L")},{q},{EXP("H")},"<>Yes")'
    sb[f'{col}39'] = f'=IF(GST_REG="No","n/a",ROUNDDOWN({col}8,0))'
    sb[f'{col}40'] = f'=IF(GST_REG="No","n/a",ROUNDDOWN({col}11,0))'
    sb[f'{col}41'] = f'=IF(GST_REG="No","n/a",ROUNDDOWN({col}12,0))'
sb['A38'] = '=IF(GST_REG="No","Not registered: no BAS GST labels to report. Watch the $75,000 test above","Enter on BAS (whole dollars, cents left out)")'
sb['G39'] = '=IF(GST_REG="No","You are not registered for GST, so there are no GST labels to enter on a BAS.","Report whole dollars on the BAS. G1 includes GST: tick Yes on the form.")'
sb['G8'] = ('=IF(GST_REG="No","Not GST-registered: a sales total for your own records, not a BAS figure.",'
            '"All sales incl. GST-free and input-taxed. On the BAS, answer Yes to \'Does the amount shown at G1 include GST?\'")')
sb['G11'] = 'GST you collected and owe the ATO. Includes supplier credit notes for earlier-quarter purchases (increasing adjustments, Expenses column S)'
sb['G12'] = (sb['G12'].value + ". Includes refunds of earlier-quarter sales (decreasing adjustments, Income column L)")
sb['G15'] = 'Only if the ATO has you on full GST reporting. A car over the car limit counts at the car limit × business use'
sb['A37'] = 'Quarters with negative G1 or 1A (refunds of earlier-quarter sales need Yes in Income column L)'

# ---------------- Start Here ----------------
ss['B3'] = ss['B3'].value.replace('Version 3.3', 'Version 3.4')
ss['B50'] = ss['B50'].value.replace('Version 3.3', 'Version 3.4')
ss['C12'] = ('One row per sale, amount INCLUDING GST, with a GST treatment. Date: cash = the date money is received (part-payments as separate rows); '
             'accrual = the invoice date, or the payment date if any payment came first. Refund or credit note to a customer: enter a minus amount on the '
             'refund date, same GST treatment as the sale, and keep the adjustment note. If the sale was in an earlier quarter, pick Yes in column L: '
             'it then goes to 1B as an adjustment.')
ss['C13'] = ('One row per business purchase, amount INCLUDING GST, GST status and business-use % if partly private. Date: the date you paid (cash) or the '
             'invoice date (accrual, or the payment date if you paid before the invoice). Supplier credit note? Enter it as a minus amount, and pick Yes '
             'in column S if the purchase was in an earlier quarter: it then goes to 1A as an adjustment. If the tax invoice shows a GST amount, type it in column Q.')
ss.row_dimensions[12].height = 60
ss.row_dimensions[13].height = 60
ss['B35'] = 'Cars: the GST credit on a car is capped at 1/11 of the car limit ($69,883 in 2026-27, so $6,353), then × business use, even if the invoice shows more GST.'

# ---------------- Rules & Sources ----------------
sr['B10'] = 'Credit capped at 1/11 × $69,883 = $6,353, then × business use, even when the tax invoice shows more GST. G10 = car limit × business use'
sr['B13'] = ('Refund or credit note in the same quarter as the sale or purchase: netted (minus amount). For an earlier quarter it is an adjustment: '
             'customer refund = decreasing adjustment at 1B; supplier credit note = increasing adjustment at 1A. Adjustment note if over $75')
sr['C13'] = 'GST Act Div 19 (incl. s19-55), s29-20, s29-75; GST Reg 29-80.02'
sr['D13'] = 'GST Act 1999; GST Regulations 2019; ATO: How to make adjustments'
sr['E13'] = (sr['E13'].value + ' ; https://www.ato.gov.au/businesses-and-organisations/gst-excise-and-indirect-taxes/gst/completing-your-bas-for-gst/'
             'making-adjustments-on-your-activity-statements/how-to-make-adjustments')
sr.row_dimensions[13].height = 52
sr['A24'] = sr['A24'].value.replace('Version 3.3', 'Version 3.4')

# Version history (change log)
hdr = {'A': 'Version', 'B': 'What changed', 'F': 'Date'}
sr['A29'] = 'Version history'
clone_style(sr['A29'], sr['A4']); sr['A29'].font = copy.copy(sr['A4'].font)
for c in 'BCDEF':
    clone_style(sr[f'{c}29'], sr['A4'])
sr['A29'] = 'Version'; sr['B29'] = 'What changed'; sr['F29'] = 'Date'
sr.merge_cells('B29:E29')
log = [
    ('3.4', 'Car GST credit cap ($6,353, then × business use) now also applies when the invoice GST is typed in Expenses column Q. The car check now says "OK: car limit applied" in that case too.'),
    ('3.4', 'G10 and G11 now count a car above the car limit at the car limit × business use (new Expenses column R, "G10/G11 amount").'),
    ('3.4', 'Refunds of sales from an earlier quarter (new Income column L) now go to 1B, and supplier credit notes for earlier-quarter purchases (new Expenses column S) go to 1A, as adjustments. G1, 1A and 1B no longer net them. Net GST is unchanged.'),
    ('3.4', 'Not registered for GST: BAS Summary now shows "n/a" and a not-registered message instead of G1, 1A and 1B figures to enter on a BAS.'),
    ('3.3', 'Previous edition (superseded by 3.4).'),
]
for i, (v, txt) in enumerate(log):
    r = 30 + i
    sr[f'A{r}'] = v; sr[f'B{r}'] = txt; sr[f'F{r}'] = '1 December 2026'
    for c in 'ABCDEF':
        clone_style(sr[f'{c}{r}'], sr[f'{c}5'])
    sr.merge_cells(f'B{r}:E{r}')
    sr.row_dimensions[r].height = 30

wb.save(DST)
print('saved', DST)
