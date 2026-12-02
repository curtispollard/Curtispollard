import openpyxl, datetime as dt, sys, os, random, json
D = dt.datetime
BASE = '/tmp/claude-0/-home-user/c4d0ab43-6fbf-568d-a19e-3d9b1cb766a6/scratchpad/gst-v34'
SRC = '/tmp/claude-0/-home-user/c4d0ab43-6fbf-568d-a19e-3d9b1cb766a6/scratchpad/store-assets/for-curtis/Sole-Trader GST & BAS Tracker FY2026-27 v3.4.xlsx'

INC_COLS = 'A B C D E F K'.split()  # date, ref, cust, desc, amount, treatment, notes
EXP_COLS = {'A': 0, 'B': 1, 'C': 2, 'D': 3, 'E': 4, 'F': 5, 'G': 6, 'H': 7, 'I': 8, 'O': 9, 'Q': 10}

def fill(wb, income, expenses, settings=None, bas=None):
    wi = wb['Income']; we = wb['Expenses']; ws = wb['Settings']; wbas = wb['BAS Summary']
    for i, row in enumerate(income):
        r = 5 + i
        for k, v in row.items():
            wi[f'{k}{r}'] = v
    for i, row in enumerate(expenses):
        r = 5 + i
        for k, v in row.items():
            we[f'{k}{r}'] = v
    for k, v in (settings or {}).items():
        ws[k] = v
    for k, v in (bas or {}).items():
        wbas[k] = v

# ---------- Scenario A: registered, cash ----------
incA = [
 dict(A=D(2026,8,3),  B='I1', D='Taxable sale', E=1100, F='Taxable (GST)'),
 dict(A=D(2026,8,10), B='I2', D='GST-free sale (basic food)', E=550, F='GST-free'),
 dict(A=D(2026,9,12), B='I3', D='Export', E=2200, F='Export (GST-free)'),
 dict(A=D(2026,9,15), B='I4', D='Residential rent (input-taxed)', E=1500, F='Input-taxed'),
 dict(A=D(2026,9,20), B='I5', D='Owner transfer', E=5000, F='Not reportable'),
 dict(A=D(2026,10,5), B='I6a', D='Mixed invoice: taxable part', E=330, F='Taxable (GST)'),
 dict(A=D(2026,10,5), B='I6b', D='Mixed invoice: GST-free part', E=70, F='GST-free'),
 dict(A=D(2026,10,7), B='I7', D='3 taxable lines 10.05 entered as invoice total', E=30.15, F='Taxable (GST)'),
 dict(A=D(2026,10,12), B='I8', D='Rounding small', E=0.06, F='Taxable (GST)'),
 dict(A=D(2026,10,13), B='I8b', D='Rounding', E=12.34, F='Taxable (GST)'),
 dict(A=D(2026,10,6), B='I10', D='Cash basis: invoiced 28 Sep, paid 6 Oct', E=440, F='Taxable (GST)'),
 dict(A=D(2026,11,20), B='I9', D='Refund of Q1 sale I1 (adjustment)', E=-220, F='Taxable (GST)', L='Yes'),
 dict(A=D(2026,12,15), B='I11a', D='Deposit', E=1650, F='Taxable (GST)'),
 dict(A=D(2027,1,10), B='I11b', D='Balance', E=3300, F='Taxable (GST)'),
 dict(A=D(2027,6,30,23,30), B='I12', D='Year-end sale', E=880, F='Taxable (GST)'),
 dict(A=D(2027,7,1), B='I13', D='After FY', E=330, F='Taxable (GST)'),
 dict(A=D(2026,6,30), B='I14', D='Before FY', E=110, F='Taxable (GST)'),
 dict(B='I15', D='No date', E=220, F='Taxable (GST)'),
 dict(A=D(2027,2,1), B='I16', D='Text amount', E='100', F='Taxable (GST)'),
 dict(A=D(2027,2,2), B='I17', D='No treatment', E=330),
 dict(),  # I18 blank row (row 25)
 dict(A=D(2027,4,10), B='I19', D='Q4 sale', E=2750, F='Taxable (GST)'),
 dict(A=D(2027,5,10), B='I20', D='Refund > Q4 sales (refund of Q3 sale)', E=-3300, F='Taxable (GST)', L='Yes'),
]
expA = [
 dict(A=D(2026,8,2), B='S', C='E1 materials', D='Materials & stock', E=1210, F='GST included', I='Yes'),
 dict(A=D(2026,8,8), B='S', C='E2 fuel 80%', D='Vehicle: fuel', E=98.45, F='GST included', G=0.8, I='Yes'),
 dict(A=D(2026,8,15), B='S', C='E3 phone 70% no invoice', D='Phone & internet', E=65, F='GST included', G=0.7, I='No'),
 dict(A=D(2026,8,20), B='S', C='E4 fuel 110 no invoice', D='Vehicle: fuel', E=110, F='GST included', G=0.8, I='No'),
 dict(A=D(2026,9,1), B='S', C='E5 bank fee', D='Bank & merchant fees', E=10, F='Input-taxed (e.g. account fees, interest)'),
 dict(A=D(2026,9,2), B='S', C='E6 unregistered supplier', D='Materials & stock', E=300, F='No GST (supplier not registered)'),
 dict(A=D(2026,9,3), B='S', C='E7 GST-free', D='Other', E=94.05, F='GST-free'),
 dict(A=D(2026,9,4), B='S', C='E8 insurance mixed, invoice GST 95', D='Business insurance', E=1139.05, F='GST included', I='Yes', Q=95),
 dict(A=D(2026,9,5), B='S', C='E9 capital tool', D='Tools & equipment', E=5500, F='GST included', H='Yes', I='Yes'),
 dict(A=D(2026,10,9), B='S', C='E10 car 77,000 100% no Q', D='Vehicle: car purchase', E=77000, F='GST included', H='Yes', I='Yes'),
 dict(A=D(2027,1,12), B='S', C='E11 car 91,242.80 50% invoice GST typed', D='Vehicle: car purchase', E=91242.80, F='GST included', G=0.5, H='Yes', I='Yes', Q=8075.91),
 dict(A=D(2026,9,20), B='S', C='E12 late tax invoice', D='Materials & stock', E=440, F='GST included', I='Yes', O=D(2026,11,5)),
 dict(A=D(2027,2,10), B='S', C='E13 supplier credit note', D='Materials & stock', E=-110, F='GST included', I='Yes', S='Yes'),
 dict(A=D(2027,2,11), B='S', C='E14 business use 150%', D='Other', E=220, F='GST included', G=1.5, I='Yes'),
 dict(A=D(2027,2,12), B='S', C='E15 business use 0%', D='Other', E=220, F='GST included', G=0, I='Yes'),
 dict(A=D(2027,2,13), B='S', C='E16 invoice GST > 1/11', D='Other', E=110, F='GST included', I='Yes', Q=15),
 dict(A=D(2027,2,14), B='S', C='E17 exactly 82.50 no invoice', D='Other', E=82.50, F='GST included', I='No'),
 dict(A=D(2027,2,15), B='S', C='E18 82.51 no invoice', D='Other', E=82.51, F='GST included', I='No'),
 dict(A=D(2027,6,30), B='S', C='E19 year-end', D='Other', E=330, F='GST included', I='Yes'),
 dict(A=D(2027,7,1), B='S', C='E20 after FY', D='Other', E=330, F='GST included', I='Yes'),
]

def save(name, inc, exp, settings=None, bas=None):
    wb = openpyxl.load_workbook(SRC)
    fill(wb, inc, exp, settings, bas)
    p = f'{BASE}/out/{name}.xlsx'
    wb.save(p)
    return p

save('A_registered_cash', incA, expA, {'C6': 'Yes', 'C7': 'Cash'})

# ---------- Scenario D: accrual, same invoice dated by invoice date ----------
save('D_accrual', [dict(A=D(2026,9,28), B='I10acc', E=440, F='Taxable (GST)')], [], {'C6': 'Yes', 'C7': 'Accrual'})

# ---------- Scenario B: NOT registered (Curtis-style) ----------
pre = {f'C{46+i}': 9999 for i in range(6)}            # Jul-Dec 2025: outside window
pre.update({f'C{52+i}': 6000 for i in range(6)})       # Jan-Jun 2026: 36,000 in window
incB = [dict(A=D(2026,m,15), B=f'B{m}', E=6000, F='Taxable (GST)') for m in (7,8,9,10,11)]  # 30,000
incB += [
 dict(A=D(2026,12,1), B='Bdec', E=8999.99, F='Taxable (GST)'),
 dict(A=D(2026,10,2), B='Bit', E=5000, F='Input-taxed'),
 dict(A=D(2026,10,3), B='Bnr', E=10000, F='Not reportable'),
 dict(A=D(2027,1,5), B='Bfut', E=20000, F='Taxable (GST)'),
]
expB = [dict(A=D(2026,8,2), C='purchase while unregistered', D='Other', E=1210, F='GST included', I='No')]
save('B1_unreg_under', incB, expB, dict(pre, C6='No'))
incB2 = incB + [dict(A=D(2026,11,30), B='Bcent', E=0.01, F='GST-free')]
save('B2_unreg_at75k', incB2, expB, dict(pre, C6='No'))
save('B3_unreg_projected', incB, expB, dict(pre, C6='No'), {'B26': 80000})

# ---------- Fuzz: 300 random rows registered ----------
random.seed(20261201)
fi, fe = [], []
for i in range(300):
    d = D(2026,7,1) + dt.timedelta(days=random.randint(0,364))
    amt = round(random.uniform(-500, 5000), 2)
    fi.append(dict(A=d, E=amt, F=random.choice(['Taxable (GST)','Taxable (GST)','GST-free','Export (GST-free)','Input-taxed','Not reportable'])))
    d2 = D(2026,7,1) + dt.timedelta(days=random.randint(0,364))
    a2 = round(random.uniform(-200, 3000), 2)
    bu = random.choice([None, 1, 0.5, 0.333, 0.805, 0.25])
    row = dict(A=d2, D='Other', E=a2, F=random.choice(['GST included','GST included','GST-free','No GST (supplier not registered)','Input-taxed (e.g. account fees, interest)']), I='Yes')
    if bu is not None: row['G'] = bu
    fe.append(row)
save('F_fuzz', fi, fe, {'C6': 'Yes'})
json.dump({'fi': [{k: (v.isoformat() if isinstance(v, D) else v) for k, v in r.items()} for r in fi],
           'fe': [{k: (v.isoformat() if isinstance(v, D) else v) for k, v in r.items()} for r in fe]},
          open(f'{BASE}/out/fuzz_inputs.json', 'w'))

# ---------- v3.4 extra scenarios ----------
# C100: case-24 car at 100% business use with invoice GST typed -> 6,353.00; G10 69,883
save('C_car100', [], [dict(A=D(2027,1,12), C='car 100% Q typed', D='Vehicle: car purchase', E=91242.80, F='GST included', H='Yes', I='Yes', Q=8075.91)], {'C6':'Yes'})
# N: negative whole-dollar check (same-quarter credit, not flagged) -> G1 -150.40 -> -150
save('N_negative', [dict(A=D(2026,8,1), E=-150.40, F='GST-free')], [], {'C6':'Yes'})
# F2: extended fuzz with earlier-quarter flags, cars and invoice GST
random.seed(34)
gi, ge = [], []
for i in range(300):
    d = D(2026,7,1) + dt.timedelta(days=random.randint(0,364))
    amt = round(random.uniform(-800, 5000), 2)
    row = dict(A=d, E=amt, F=random.choice(['Taxable (GST)','Taxable (GST)','GST-free','Export (GST-free)','Input-taxed','Not reportable']))
    if amt < 0 and random.random() < 0.6: row['L'] = 'Yes'
    elif random.random() < 0.1: row['L'] = 'No'
    gi.append(row)
    d2 = D(2026,7,1) + dt.timedelta(days=random.randint(0,364))
    car = random.random() < 0.08
    a2 = round(random.uniform(40000, 120000), 2) if car else round(random.uniform(-300, 3000), 2)
    bu = random.choice([None, 1, 0.5, 0.333, 0.805, 0.25])
    row = dict(A=d2, D='Vehicle: car purchase' if car else random.choice(['Other','Materials & stock']), E=a2,
               F=random.choice(['GST included','GST included','GST included','GST-free','No GST (supplier not registered)']),
               H='Yes' if (car or random.random()<0.15) else None, I=random.choice(['Yes','Yes','Yes','No']))
    if random.random() < 0.35: row['Q'] = round(a2/11*random.choice([1, 0.9, 0.5, 0.97]), 2)
    if a2 < 0 and random.random() < 0.6: row['S'] = 'Yes'
    if bu is not None: row['G'] = bu
    ge.append({k:v for k,v in row.items() if v is not None})
save('F2_fuzz_ext', gi, ge, {'C6': 'Yes'})
json.dump({'fi': [{k: (v.isoformat() if isinstance(v, D) else v) for k, v in r.items()} for r in gi],
           'fe': [{k: (v.isoformat() if isinstance(v, D) else v) for k, v in r.items()} for r in ge]},
          open(f'{BASE}/out/fuzz2_inputs.json', 'w'))
print('ok')
