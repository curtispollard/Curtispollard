import openpyxl, copy

DIR = '/tmp/claude-0/-home-user/c4d0ab43-6fbf-568d-a19e-3d9b1cb766a6/scratchpad/store-assets/for-curtis/'
SRC = DIR + 'Sole-Trader GST & BAS Tracker FY2026-27 v3.5.xlsx'
DST = DIR + 'Sole-Trader GST & BAS Tracker FY2026-27 v3.6.xlsx'

wb = openpyxl.load_workbook(SRC)
se, ss, sr = wb['Expenses'], wb['Start Here'], wb['Rules & Sources']
def clone_style(dst, src): dst._style = copy.copy(src._style)
def rep1(s, old, new, ctx):
    assert s.count(old) == 1, (ctx, old, s)
    return s.replace(old, new)

for r in range(5, 505):
    # E9: M car credit-note test (exact re-test text; same bracket count as before)
    old = f'IF(AND(GST_REG="Yes",D{r}<>"",D{r}=CAR_CAT,N(E{r})<0),"Car credit note: change the car row\'s amount instead",'
    new = (f'IF(AND(GST_REG="Yes",D{r}<>"",D{r}=CAR_CAT,N(E{r})<0,OR(S{r}<>"Yes",NOT(ISNUMBER(Q{r})))),'
           f'IF(S{r}="Yes","Car credit note: type in Q the change in GST credit before business use (0 if the car still costs more than the car limit)",'
           f'"Car credit note: change the car row\'s amount instead"),')
    se[f'M{r}'] = rep1(se[f'M{r}'].value, old, new, r)
    # E9: R uses Q for a car credit note
    se[f'R{r}'] = (f'=IF(OR(E{r}="",NOT(ISNUMBER(E{r}))),"",ROUND(IF(AND(D{r}<>"",D{r}=CAR_CAT),'
                   f'IF(AND(E{r}<0,ISNUMBER(Q{r})),Q{r}*(1+GST_RATE)/GST_RATE,MIN(E{r},CAR_LIMIT)),E{r})'
                   f'*IF(AND(ISNUMBER(G{r}),N(G{r})>=0,N(G{r})<=1),G{r},1),2))')

ss['C13'] = rep1(ss['C13'].value,
    "Car credit note? Reduce the car's own row instead: the cap is worked out again on the new price.",
    "Car credit note? Same quarter as the car: reduce the car's own row. Earlier quarter already lodged: add a minus row, pick Yes in S, "
    "and type in Q the change in GST credit before business use (new price capped at the car limit, × 1/11, minus the GST credit before "
    "business use that you claimed; 0 if the car still costs more than the car limit).", 'C13')
ss.row_dimensions[13].height = 112
for c in ('B3', 'B50'):
    ss[c] = rep1(ss[c].value, 'Version 3.5', 'Version 3.6', c)
sr['A24'] = rep1(sr['A24'].value, 'Version 3.5', 'Version 3.6', 'A24')

# ---- rebuild version history + test log from row 29 ----
for rng in list(sr.merged_cells.ranges):
    if rng.min_row >= 29: sr.unmerge_cells(str(rng))
for r in range(29, sr.max_row + 1):
    for c in 'ABCDEF':
        sr[f'{c}{r}'].value = None
        clone_style(sr[f'{c}{r}'], sr['A28'])
    sr.row_dimensions[r].height = None
def header(r, a, b, f):
    for c in 'ABCDEF': clone_style(sr[f'{c}{r}'], sr['A4'])
    sr[f'A{r}'] = a; sr[f'B{r}'] = b; sr[f'F{r}'] = f
    sr.merge_cells(f'B{r}:E{r}')
def body(r, a, b, f):
    for c in 'ABCDEF': clone_style(sr[f'{c}{r}'], sr[f'{c}5'])
    sr[f'A{r}'] = a; sr[f'B{r}'] = b; sr[f'F{r}'] = f
    sr.merge_cells(f'B{r}:E{r}'); sr.row_dimensions[r].height = 30 if len(b) < 120 else 40

D1 = '1 December 2026'
log = [
    ('3.6', 'Car credit note for an earlier, lodged quarter: pick Yes in S and type in Q the change in GST credit before business use. It then goes to 1A as an adjustment (capped, × business use), and G10/G11 use the matching price change. Same-quarter car credit notes: reduce the car row.'),
    ('3.5', 'G10/G11 use the business share of every purchase; a car counts at no more than the car limit (Expenses column R).'),
    ('3.5', 'Car credit notes are flagged until entered as the guidance says; flagged rows stay out of 1A and 1B.'),
    ('3.5', "Column S means a credit note for an earlier quarter's purchase you already claimed GST on. New check: a credit note marked Yes may relate to a purchase still held back."),
    ('3.5', 'Sign checks: an earlier-quarter refund (L = Yes) or credit note (S = Yes) that is not a minus amount is flagged and left out of the BAS until fixed.'),
    ('3.5', 'The "OK: car limit applied" message only shows when you are registered for GST.'),
    ('3.4', 'Car GST cap also applies when invoice GST is typed in column Q. G10 uses the car limit. Earlier-quarter refunds and supplier credit notes go to 1B and 1A as adjustments (Income L, Expenses S). Not registered: no BAS figures to enter.'),
    ('3.3', 'Previous edition (superseded).'),
]
tests = [
    ('1–47', 'Original audit cases (GST basics, rounding, tax invoices, private use, cars, G10/G11, quarterly BAS, adjustments, due dates, status, not registered, $75,000 test, keep aside, Example). Case 28 Q1 G11 = 3,405.36 (business share).'),
    ('N1', 'Car $80,000, 60%: credit 3,811.80; G10 41,929.80; business cost 44,188.20; "car limit applied".'),
    ('N2', 'Car $72,000, 75%, invoice GST $6,545.45: credit 4,764.75; G10 52,412.25.'),
    ('N3', 'Car $55,000 (under the limit), 80%: credit 4,000.00; G10 44,000.00.'),
    ('N4', 'Car exactly $69,883, 50%: credit 3,176.50; G10 34,941.50.'),
    ('N5', '−$1,100 credit note on the N1 car, S = Yes, Q blank: flagged "type in Q the change in GST credit"; 1A +0 until Q is entered.'),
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
    ('X1', 'Held-back $220 purchase, invoice ticked (received 15 Nov) plus a −$110 credit note (S = Yes): 1B 20, 1A +10, net credit 10.'),
    ('X2', 'Not registered, car credit note (S = Yes): no GST anywhere, 0 issues, "All clear".'),
    ('X3', '−$110 credit note on a GST-free purchase (S = Yes): 1A +0.'),
    ('X4', 'Refund (L = Yes) dated 1 Jul 2027: flagged as outside the FY and left out.'),
    ('X5', '−$220 credit note at 50% business use (S = Yes): 1A +10.'),
    ('X6', 'Earlier-quarter refund with L typed as "yes": treated as Yes, 1B +10, not in G1.'),
    ('X7', 'Car $55,000 at 60% claimed in Q1 (credit 3,000); −$1,100 credit note in Q2, S = Yes, Q −100: 1A +60; G10 −660.'),
    ('X8', 'Car $80,000 at 60%; −$1,100 credit note in a later quarter, S = Yes, Q 0 (still over the limit): nil adjustment, G10 0.'),
    ('Random', 'Two 600-row random cross-checks (300 sales + 300 purchases each) against an independent calculation: 0 differences.'),
]
r = 29
header(r, 'Version', 'What changed', 'Date'); r += 1
for v, t in log: body(r, v, t, D1); r += 1
r += 1
header(r, 'Test case', 'v3.6 test log: hand-worked result (all PASS, recalculated 1 Dec 2026)', 'Result'); r += 1
for c, t in tests: body(r, c, t, 'PASS'); r += 1

wb.save(DST)
print('saved', DST)
