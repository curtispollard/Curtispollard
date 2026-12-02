import openpyxl, datetime as dt
D=dt.datetime
SP='/tmp/claude-0/-home-user/c4d0ab43-6fbf-568d-a19e-3d9b1cb766a6/scratchpad/'
B=SP+'e39/'
SRC=SP+'store-assets/for-curtis/Sole-Trader GST & BAS Tracker FY2026-27 v3.9.xlsx'
T='Taxable (GST)'; GI='GST included'; MS='Materials & stock'
def load(): return openpyxl.load_workbook(SRC)
def irow(ws,r,date,amt,treat,L=None):
    ws.cell(r,1,date); ws.cell(r,5,amt); ws.cell(r,6,treat)
    if L is not None: ws.cell(r,12,L)
def erow(ws,r,date,amt,status,cat=None,bu=None,cap=None,inv=None,S=None):
    ws.cell(r,1,date); ws.cell(r,5,amt); ws.cell(r,6,status)
    if cat: ws.cell(r,4,cat)
    if bu is not None: ws.cell(r,7,bu)
    if cap: ws.cell(r,8,cap)
    if inv: ws.cell(r,9,inv)
    if S: ws.cell(r,19,S)
# ---- E12 (unchanged from v3.8 run)
wb=load(); i,e=wb['Income'],wb['Expenses']
irow(i,5,D(2026,7,1),1100,'Taxable'); irow(i,6,D(2026,7,2),1100,'taxable (gst)'); irow(i,7,D(2026,7,3),1100,'Taxable (GST) ')
irow(i,8,D(2026,7,4),1100,T,L='Y'); irow(i,9,D(2026,7,5),1100,'Tax*')
erow(e,5,D(2026,7,1),85000,GI,'Car',bu=1,cap='Yes',inv='Yes'); erow(e,6,D(2026,7,2),110,'GST incl',cat=MS,inv='Yes')
erow(e,7,D(2026,7,3),85000,GI,'Vehicle: car purchase',bu=1,cap='Yes',inv='Yes'); erow(e,8,D(2026,7,4),220,GI,MS,inv='Y')
erow(e,9,D(2026,7,5),110,GI,MS,inv='Yes',S='y'); erow(e,10,D(2026,7,6),110,GI,'materials & stock',inv='yes'); erow(e,11,D(2026,7,7),220,GI,'Materials*',inv='Yes')
wb.save(B+'in/E12a.xlsx')
wb=load(); wb['Settings']['C6']='Y'; irow(wb['Income'],5,D(2026,7,1),1100,T); wb.save(B+'in/E12b.xlsx')
wb=load(); wb['Settings']['C6']='yes'; irow(wb['Income'],5,D(2026,7,1),1100,T); wb.save(B+'in/E12c.xlsx')
# ---- E13 / R-a lodged-state files
def lodged(name, qs, reg='Yes', inc=(), exp=(), paid=()):
    wb=load(); b=wb['BAS Summary']; wb['Settings']['C6']=reg
    for c,d in qs: b[f'{c}17']=d
    for c,d in paid: b[f'{c}18']=d
    for n,(d,a) in enumerate(inc): irow(wb['Income'],5+n,d,a,T)
    for n,(d,a) in enumerate(exp): erow(wb['Expenses'],5+n,d,a,GI,MS,inv='Yes')
    wb.save(B+f'in/{name}.xlsx')
L1=D(2026,10,20); L2=D(2026,11,30)
lodged('L0',[]); lodged('L1',[('B',L1)]); lodged('L12',[('B',L1),('C',L2)])
lodged('Lall',[('B',L1),('C',L2),('D',L2),('E',L2)]); lodged('Lunreg',[],reg='No')
lodged('RA0',[],inc=[(D(2026,7,10),1100)])                                   # Q1 GST to pay, not lodged
lodged('RA1',[('B',L1)],inc=[(D(2026,7,10),1100)])                           # lodged, not paid
lodged('RA2',[('B',L1)],inc=[(D(2026,7,10),1100)],paid=[('B',D(2026,10,25))]) # lodged and paid
lodged('RA3',[('B',L1)],exp=[(D(2026,7,10),220)])                            # refund quarter lodged, Paid on blank
lodged('RA4',[('B',L1),('C',L2)],inc=[(D(2026,7,10),1100),(D(2026,10,10),2200)],paid=[('B',D(2026,10,25))])  # Q2 lodged early, unpaid
lodged('RA5',[('B',L1)],inc=[(D(2026,7,10),1100)],paid=[('B',D(2026,10,25))]) # preview state: Q1 lodged + paid
# ---- E14: an error value in every input column (both sheets) + lodged/paid
ERR=['#N/A','#VALUE!','#REF!','#DIV/0!','#NUM!','#NAME?','#NULL!']
wb=load(); i,e,b=wb['Income'],wb['Expenses'],wb['BAS Summary']
irow(i,5,D(2026,10,5),1100,T); erow(e,5,D(2026,10,5),220,GI,MS,inv='Yes')
for n,col in enumerate('ABCDEFKL'):
    r=6+n; irow(i,r,D(2026,10,6),1100,T); i[f'B{r}']='INV'; i[f'C{r}']='Cust'; i[f'D{r}']='Sale'
    i[f'{col}{r}']=ERR[n%7]
for n,col in enumerate('ABCDEFGHINOQS'):
    r=6+n; erow(e,r,D(2026,10,6),220,GI,MS,inv='Yes'); e[f'B{r}']='Supp'; e[f'C{r}']='Stuff'
    e[f'{col}{r}']=ERR[n%7]
b['E17']='#N/A'; b['E18']='#VALUE!'
wb.save(B+'in/E14all.xlsx')
wb=load(); irow(wb['Income'],5,'#VALUE!',1100,T); wb.save(B+'in/E14r1.xlsx')            # Athena repro 1
wb=load(); erow(wb['Expenses'],5,D(2026,10,5),110,GI,MS); wb['Expenses']['I5']='#N/A'; wb.save(B+'in/E14r2.xlsx')  # repro 2
wb=load(); wb['BAS Summary']['B17']='#N/A'; wb.save(B+'in/E14lodged.xlsx')
# ---- lower/upper-case list values vs dropdown values on the 600-row extended fuzz input
F2=SP+'gst-v39/out/F2_fuzz_ext.xlsx'
for name,fn in (('LC',str.lower),('UC',str.upper)):
    wb=openpyxl.load_workbook(F2)
    for ws,cols in ((wb['Income'],'FL'),(wb['Expenses'],'DFHIS')):
        for r in range(5,505):
            for c in cols:
                v=ws[f'{c}{r}'].value
                if isinstance(v,str): ws[f'{c}{r}']=fn(v)
    v=wb['Settings']['C6'].value; wb['Settings']['C6']=fn(v)
    wb.save(B+f'in/F2_{name}.xlsx')
print('ok')
