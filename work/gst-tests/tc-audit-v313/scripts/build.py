import openpyxl, datetime as dt, sys
SRC='/home/user/Curtispollard/work/store-assets/for-curtis/Sole-Trader GST & BAS Tracker FY2026-27 v3.13.xlsx'
OUT='/tmp/claude-0/-home-user-Curtispollard/93663a23-cf1a-592f-acc8-b5915f163005/scratchpad/tc/in/'
D=dt.datetime
def mk(name, inc=(), exp=(), settings=None, bas=None):
    wb=openpyxl.load_workbook(SRC)
    I,E,S,B=wb['Income'],wb['Expenses'],wb['Settings'],wb['BAS Summary']
    for r,row in enumerate(inc,5):
        for k,v in row.items(): I[f'{k}{r}']=v
    for r,row in enumerate(exp,5):
        for k,v in row.items(): E[f'{k}{r}']=v
    for k,v in (settings or {}).items(): S[k]=v
    for k,v in (bas or {}).items(): B[k]=v
    wb.save(OUT+name+'.xlsx')
T='Taxable (GST)'; G='GST included'
# C1 normal mixed quarter, $82.50 boundary, private use, input-taxed
mk('C1', inc=[dict(A=D(2026,7,15),E=3300,F=T),dict(A=D(2026,8,20),E=550,F='GST-free'),dict(A=D(2026,9,5),E=1000,F='Input-taxed')],
   exp=[dict(A=D(2026,7,10),D='Office supplies',E=82.50,F=G,I='No'),
        dict(A=D(2026,8,12),D='Office supplies',E=82.51,F=G,I='No'),
        dict(A=D(2026,9,1),D='Phone & internet',E=440,F=G,G=0.7,I='Yes'),
        dict(A=D(2026,9,9),D='Bank & merchant fees',E=1210,F='Input-taxed (e.g. account fees, interest)')])
# C2 rounding
mk('C2', inc=[dict(A=D(2026,10,2),E=100.01,F=T),dict(A=D(2026,10,3),E=0.05,F=T),dict(A=D(2026,10,4),E=1.05,F=T)],
   exp=[dict(A=D(2026,10,5),D='Software & subscriptions',E=33.33,F=G,G=0.33)])
# C3 car just over the limit, Q3, refund quarter
mk('C3', exp=[dict(A=D(2027,1,20),D='Vehicle: car purchase',E=69883.01,F=G,H='Yes',I='Yes')])
# C4 quarter boundaries + part payments
mk('C4', inc=[dict(A=D(2026,9,30,23,59),E=110,F=T),dict(A=D(2026,10,1),E=110,F=T),dict(A=D(2027,6,30),E=110,F=T),
              dict(A=D(2027,7,1),E=110,F=T),dict(A=D(2026,9,25),E=550,F=T),dict(A=D(2026,10,3),E=550,F=T)])
# C5 late tax invoice, and invoice received next FY
mk('C5', exp=[dict(A=D(2026,9,20),D='Tools & equipment',E=1100,F=G,I='Yes',O=D(2026,11,15)),
              dict(A=D(2027,6,20),D='Tools & equipment',E=2200,F=G,I='Yes',O=D(2027,7,10))])
# C6 not registered turnover test, exactly $75,000 at 7 Dec 2026
setm={f'C{r}':8000 for r in range(52,58)}; setm['C51']=10000; setm['C6']='No'
inc=[dict(A=D(2026,m,10),E=4500,F=T) for m in range(7,13)]+[dict(A=D(2026,11,11),E=5000,F='Input-taxed'),dict(A=D(2027,1,5),E=1000,F=T)]
mk('C6', inc=inc, settings=setm)
inc2=list(inc); inc2[5]=dict(A=D(2026,12,10),E=4499.99,F=T)
mk('C6b', inc=inc2, settings=setm)
# C7 bad inputs
mk('C7', inc=[dict(A=D(2026,7,15),E='1,100',F=T),dict(A=D(2026,7,16),E=220,F=T)],
   exp=[dict(A=D(2026,7,10),D='Tools & equipment',E=550,F=G,G=1.5,I='Yes'),
        dict(A=D(2026,7,11),D='Tools & equipment',E=110,F=G,I='Yes',Q=20),
        dict(D='Tools & equipment',E=55,F=G,I='Yes'),
        dict(A=D(2026,7,12),D='Tools & equipment',E=110,F=G,I='Yes',Q=10)])
print('ok')
