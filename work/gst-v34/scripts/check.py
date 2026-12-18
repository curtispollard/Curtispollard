import openpyxl, json, datetime as dt, sys, os
from decimal import Decimal as Dm, ROUND_HALF_UP, ROUND_DOWN
BASE = os.environ['GST_RUN'] + '/gst-v34'   # set by work/gst-tests/run_all.sh
C = {}
def wb(n):
    if n not in C: C[n] = openpyxl.load_workbook(f'{BASE}/calc/{n}.xlsx', data_only=True)
    return C[n]
def v(n, sh, cell): return wb(n)[sh][cell].value
D = dt.datetime

results = []
def case(no, area, desc, checks):
    """checks: list of (scenario, sheet, cell, expected)"""
    ok = True; act = []
    for scen, sh, cell, exp in checks:
        a = v(scen, sh, cell)
        if isinstance(exp, (int, float)) and not isinstance(exp, bool):
            good = isinstance(a, (int, float)) and abs(a - exp) < 0.005
        elif isinstance(exp, dt.date):
            good = isinstance(a, dt.datetime) and a.date() == (exp.date() if isinstance(exp, dt.datetime) else exp)
        elif isinstance(exp, tuple) and exp[0] == 'startswith':
            good = isinstance(a, str) and a.startswith(exp[1])
        elif isinstance(exp, tuple) and exp[0] == 'contains':
            good = isinstance(a, str) and exp[1] in a
        else:
            good = (a == exp) or (exp == '' and a is None)
        ok &= good
        act.append(f'{scen}!{sh}!{cell}={a!r}' + ('' if good else f' (exp {exp!r})'))
    results.append((no, area, desc, ok, act))

A, I, E, B = 'A_registered_cash', 'Income', 'Expenses', 'BAS Summary'
case(1, 'GST basics', 'Taxable sale $1,100', [(A,I,'G5',100),(A,I,'H5',1000),(A,I,'I5','Q1')])
case(2, 'GST-free', 'GST-free sale $550', [(A,I,'G6',0),(A,I,'I6','Q1'),(A,B,'B9',2750)])
case(3, 'GST-free', 'Export $2,200', [(A,I,'G7',0),(A,I,'I7','Q1')])
case(4, 'Input-taxed', 'Residential rent $1,500', [(A,I,'G8',0),(A,B,'B10',1500)])
case(5, 'Not a sale', 'Owner transfer $5,000', [(A,I,'G9',0),(A,B,'B8',5350)])
case(6, 'Input-taxed purchase', 'Bank fee $10', [(A,E,'J9',0)])
case(7, 'Unregistered supplier', 'Mulch $300', [(A,E,'J10',0)])
case(8, 'Mixed supply', '$330 taxable + $70 GST-free', [(A,I,'G10',30),(A,I,'G11',0)])
case(9, 'Whole-invoice rounding', '$30.15 invoice total', [(A,I,'G12',2.74)])
case(10, 'Rounding', '$0.06 and $12.34', [(A,I,'G13',0.01),(A,I,'G14',1.12)])
case(11, 'Mixed purchase', 'Insurance $1,139.05, Q=$95', [(A,E,'J12',95)])
case(13, 'Cash basis', 'Invoiced 28 Sep, paid 6 Oct', [(A,I,'I15','Q2'),(A,I,'G15',40)])
case(14, 'Accrual basis', 'Invoice 28 Sep', [('D_accrual',I,'I5','Q1'),('D_accrual',I,'G5',40)])
case(15, 'Part payments', '$1,650 Dec; $3,300 Jan', [(A,I,'I17','Q2'),(A,I,'G17',150),(A,I,'I18','Q3'),(A,I,'G18',300)])
case(16, 'Late tax invoice', 'Q1 purchase $440, invoice 5 Nov', [(A,E,'P16','Q2'),(A,E,'J16',40)])
case(17, 'Tax invoice rule', 'Fuel $110 80% no invoice', [(A,E,'J8',8),(A,E,'M8','Need tax invoice (over $82.50)')])
case(18, 'Tax invoice rule', '$82.50 no invoice', [(A,E,'J21',7.5),(A,E,'M21','OK')])
case(19, 'Tax invoice rule', '$82.51 no invoice', [(A,E,'M22','Need tax invoice (over $82.50)')])
case(20, 'Private use', 'Fuel 98.45@80%; phone 65@70%', [(A,E,'J6',7.16),(A,E,'K6',71.60),(A,E,'J7',4.14),(A,E,'K7',41.36)])
case(21, 'Bad input', 'Business use 150%; 0%', [(A,E,'J18',''),(A,E,'M18','Business use must be 0% to 100%'),(A,E,'J19',0)])
case(22, 'Bad input', 'Invoice GST $15 on $110', [(A,E,'M20','Invoice GST is more than 1/11 of the amount'),(A,B,'B34',30.5)])
case(23, 'Car limit', 'Car $77,000 100%, no Q', [(A,E,'J14',6353),(A,E,'M14','OK: car limit applied')])
case(24, 'Car limit (E1)', 'Car $91,242.80 50%, Q $8,075.91; also 100%', [(A,E,'J15',3176.5),(A,E,'M15','OK: car limit applied'),('C_car100',E,'J5',6353),('C_car100',E,'M5','OK: car limit applied')])
case(25, 'G10 (E2)', 'Car $77,000 100%', [(A,B,'C15',69883),(A,E,'R14',69883)])
case(26, 'G10 (E2)', 'Car $91,242.80 50%', [(A,B,'D15',34941.5),(A,E,'R15',34941.5),('C_car100',B,'D15',69883)])
case(27, 'G10', 'Capital tool $5,500', [(A,B,'B15',5500)])
# v3.14 (T&C audit fix 2): G10/G11 now sit in the claim quarter (Expenses P), like 1B. The E12 late-tax-invoice row
# ($440, 20 Sep 2026, invoice received 5 Nov 2026) moves from Q1 to Q2, so Q1 G11 = 3,405.36 - 440 = 2,965.36 (was 3,405.36).
# v3.16 (Athena QA of v3.15, Fix 92): G10/G11 leave out held-back purchases as 1B does. The case 17 fuel row ($110 at
# 80%, no tax invoice, 20 Aug 2026) is held back, so Q1 G11 = 2,965.36 - 88 = 2,877.36 (was 2,965.36).
case(28, 'G11', 'Q1 non-capital purchases (business share since v3.5; tracker test log: 2,877.36)', [(A,B,'B16',2877.36)])
case(29, 'Q1 BAS', 'All Q1 rows', [(A,B,'B8',5350),(A,B,'B11',100),(A,B,'B12',716.30),(A,B,'B39',5350),(A,B,'B40',100),(A,B,'B41',716)])
case(30, 'Q2 BAS (E3)', 'Refund -$220 of a Q1 sale', [(A,B,'C8',2532.55),(A,B,'C11',223.87),(A,B,'C12',6413.00),(A,B,'C13',-6189.13)])
case(31, 'Q3 BAS (E1+E3)', 'Credit note -$110 + car', [(A,B,'D11',310.00),(A,B,'D12',3184.00),(A,B,'D13',-2874.00)])
case(32, 'Q4 BAS (E3)', 'Q4 sales 3,630, -$3,300 refund of Q3 sale', [(A,B,'E8',3630),(A,B,'E11',330),(A,B,'E12',330),(A,B,'E13',0)])
case(33, 'Whole dollars', 'Q2 2,532.55/223.87/6,413.00; -150.40', [(A,B,'C39',2532),(A,B,'C40',223),(A,B,'C41',6413),('N_negative',B,'B8',-150.40),('N_negative',B,'B39',-150)])
case(34, 'Year-end', '30 Jun 2027 23:30; 1 Jul 2027; 30 Jun 2026', [(A,I,'I19','Q4'),(A,I,'J20','Date outside FY'),(A,I,'J21','Date outside FY'),(A,E,'L23','Q4'),(A,E,'M24','Date outside FY')])
case(35, 'Blank / bad rows', 'Blank, no date, text amount, no treatment', [(A,I,'J25',''),(A,I,'J22','Add a date'),(A,I,'J23','Amount is not a number'),(A,I,'J24','Pick GST treatment'),(A,B,'B33',11)])   # v3.23: 10 row issues + 1 Q1 BAS past due, not lodged (Q1 has entries, no Lodged on, today 2 Dec 2026)
case(36, 'Due dates', 'Q1 to Q4', [(A,B,'B7',D(2026,10,28)),(A,B,'C7',D(2027,3,2)),(A,B,'D7',D(2027,4,28)),(A,B,'E7',D(2027,7,28))])  # v3.24: Q2 due Tue 2 Mar 2027 (Sun 28 Feb, then Mon 1 Mar WA Labour Day; Tax & Compliance check 17 Dec 2026)
case(37, 'Online concession', 'Self-lodger online dates', [(A,'Settings','F16',D(2026,11,11)),(A,'Settings','F17','No extra time (already extended)'),(A,'Settings','F18',D(2027,5,12)),(A,'Settings','F19',D(2027,8,11))])
case(38, 'Status', 'As at 2 Dec 2026', [(A,B,'B19','Due date passed'),(A,B,'C19','Upcoming')])
case(39, 'PAYG (out of scope)', 'Disclosed, not calculated', [(A,B,'C22',('contains','PAYG')),(A,'Start Here','B46',('startswith','PAYG instalments'))])
# v3.17 (licence): Start Here rows 4-45 moved down 3 for the "Licensed to" field, so the out-of-scope list is B46 (was B43).
case(40, 'Not registered', 'Taxable sales; $1,210 purchase no invoice', [('B1_unreg_under',I,'G5',0),('B1_unreg_under',I,'H5',6000),('B1_unreg_under',E,'J5',0),('B1_unreg_under',E,'M5','OK'),('B1_unreg_under',B,'B19','Not GST-registered: no GST to report')])
case(41, '$75k test', 'Current 74,999.99', [('B1_unreg_under',B,'B25',74999.99),('B1_unreg_under',B,'D25','At or over 80% of $75,000')])  # v3.20 (Athena QA of v3.19, obs 1): the test is >=, so the text now reads "At or over 80%"
case(42, '$75k test', '+$0.01 = 75,000.00', [('B2_unreg_at75k',B,'B25',75000),('B2_unreg_at75k',B,'D25',('startswith','At or over $75,000'))])
case(43, '$75k test', 'Projected 80,000', [('B3_unreg_projected',B,'D25',('startswith','At or over $75,000'))])
n44 = [('B1_unreg_under',B,f'{c}{r}','n/a') for r in (39,40,41) for c in 'BCDE']
case(44, 'Not registered (E4)', 'Enter on BAS rows 39-41', n44 + [('B1_unreg_under',B,'A38',('startswith','Not registered: no BAS GST labels'))])
case(45, 'Turnover (registered)', 'Scenario A window', [(A,B,'B25',5858.68)])
case(46, 'Keep aside', 'Accrual owes 40; A all refunds', [('D_accrual',B,'B22',40),(A,B,'B22',0)])
case(47, 'Example tab', 'Saltbush Q2', [(A,'Example','B29',7645),(A,'Example','B30',695),(A,'Example','B31',721.30),(A,'Example','B32',-26.30)])

# ---------- independent Decimal model for fuzz (cases 12 + extended) ----------
def r2(x): return x.quantize(Dm('0.01'), ROUND_HALF_UP)
FYS, FYE = D(2026,7,1), D(2027,6,30)
def qtr(d):
    if d is None or d < FYS or d > FYE: return None
    return 'Q%d' % (((d.month - 7) % 12) // 3 + 1)
def model(inp):
    tot = {q: dict(G1=Dm(0), A1=Dm(0), B1=Dm(0), G10=Dm(0), G11=Dm(0)) for q in ['Q1','Q2','Q3','Q4']}
    rows_i, rows_e = [], []
    for r in inp['fi']:
        E = Dm(str(r['E'])); q = qtr(D.fromisoformat(r['A'])); F = r['F']
        g = r2(E / 11) if F == 'Taxable (GST)' else Dm(0)
        rows_i.append(g)
        if q is None: continue
        if r.get('L') == 'Yes':
            tot[q]['B1'] -= g
        else:
            if F != 'Not reportable': tot[q]['G1'] += E
            tot[q]['A1'] += g
    LIM = Dm(69883); CAP = Dm(6353)
    for r in inp['fe']:
        E = Dm(str(r['E'])); q = qtr(D.fromisoformat(r['A'])); bu = Dm(str(r['G'])) if 'G' in r else Dm(1)
        car = r.get('D') == 'Vehicle: car purchase'
        Q = Dm(str(r['Q'])) if 'Q' in r else None
        if r['F'] == 'GST included':
            base = Q if Q is not None else E / 11
            if car: base = min(base, CAP)
            j = r2(base * bu)
        else:
            j = Dm(0)
        rows_e.append(j)
        held = (j > 0 and E > Dm('82.5') and r.get('I') != 'Yes') or (Q is not None and abs(Q) > abs(E) / 11 + Dm('0.01'))
        if q is None: continue
        # v3.5 rule (tracker log: 'G10/G11 = business share of each purchase; a car counts at no more than
        # the car limit, then x business use'). An out-of-range business use counts at 100% (Athena N1).
        bu_ok = bu if Dm(0) <= bu <= Dm(1) else Dm(1)
        g10 = r2((min(E, LIM) if car else E) * bu_ok)
        # v3.16 (Athena QA of v3.15, Fix 92): a held-back purchase is left out of G10/G11 as it is out of 1B, so a
        # purchase whose invoice arrives after its quarter was lodged is counted once (was: counted here before the
        # held-back test).
        if held: continue
        tot[q]['G10' if r.get('H') == 'Yes' else 'G11'] += g10
        if r.get('S') == 'Yes': tot[q]['A1'] -= j
        else: tot[q]['B1'] += j
    return tot, rows_i, rows_e

def fuzz(scen, jf):
    inp = json.load(open(f'{BASE}/out/{jf}'))
    tot, ri, re_ = model(inp)
    w = wb(scen); mism = 0
    for k, g in enumerate(ri):
        a = w['Income'][f'G{5+k}'].value
        if a is None or abs(Dm(str(a)) - g) > Dm('0.001'): mism += 1
    for k, j in enumerate(re_):
        a = w['Expenses'][f'J{5+k}'].value
        if a is None or abs(Dm(str(a)) - j) > Dm('0.001'): mism += 1
    bad = []
    for ci, q in zip('BCDE', ['Q1','Q2','Q3','Q4']):
        for lab, row in [('G1',8),('A1',11),('B1',12),('G10',15),('G11',16)]:
            a = Dm(str(w['BAS Summary'][f'{ci}{row}'].value))
            if abs(a - tot[q][lab]) > Dm('0.001'): bad.append((q, lab, str(a), str(tot[q][lab])))
        # whole-dollar rows
        for lab, row, src in [('G1',39,'G1'),('A1',40,'A1'),('B1',41,'B1')]:
            a = w['BAS Summary'][f'{ci}{row}'].value
            if Dm(str(a)) != tot[q][src].quantize(Dm(1), ROUND_DOWN): bad.append((q, lab+'$', a))
    return mism, bad, len(ri) + len(re_)

m1, b1, n1 = fuzz('F_fuzz', 'fuzz_inputs.json')
results.append((12, 'Fuzz', f'{n1} random rows (audit seed): rows + G1/1A/1B/G10/G11 x 4 quarters + whole dollars', m1 == 0 and not b1, [f'row mismatches {m1}', f'total mismatches {b1}']))
m2, b2, n2 = fuzz('F2_fuzz_ext', 'fuzz2_inputs.json')
results.sort(key=lambda x: x[0])

# ---------- error scan across all recalculated files ----------
import glob, os
errs = []
for f in sorted(glob.glob(f'{BASE}/calc/*.xlsx')):
    w = openpyxl.load_workbook(f, data_only=True)
    for ws in w:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and (c.value.startswith('#') or c.value.startswith('Err:')):
                    errs.append((os.path.basename(f), ws.title, c.coordinate, c.value))

npass = sum(1 for r in results if r[3])
for no, area, desc, ok, act in results:
    print(f'{no:>2} {"PASS" if ok else "FAIL"} {area} | {desc} | ' + '; '.join(act)[:400])
print(f'\nRESULT {npass}/{len(results)} pass')
print(f'Extended fuzz F2 ({n2} rows incl. flags, cars, invoice GST): row mismatches {m2}, total mismatches {b2}')
print('Formula errors in recalculated files:', errs[:20], len(errs))
json.dump([(r[0], r[1], r[2], r[3], r[4]) for r in results], open(f'{BASE}/results.json', 'w'), indent=1, default=str)
