import openpyxl, glob, zipfile, re
SP='/tmp/claude-0/-home-user/c4d0ab43-6fbf-568d-a19e-3d9b1cb766a6/scratchpad/'
PROD=SP+'store-assets/for-curtis/Sole-Trader GST & BAS Tracker FY2026-27 v3.9.xlsx'
C={}
def wbk(p):
    if p not in C: C[p]=openpyxl.load_workbook(SP+p,data_only=True)
    return C[p]
def v(p,s,c): return wbk(p)[s][c].value
res=[]
def case(tag,desc,checks):
    bad=[]
    for p,s,c,exp in checks:
        got=v(p,s,c)
        ok = abs(got-exp)<0.005 if isinstance(exp,(int,float)) and isinstance(got,(int,float)) else got==exp
        if not ok: bad.append(f'{p.split("/")[-1]}!{s}!{c} got {got!r} exp {exp!r}')
    res.append((tag,not bad)); print('PASS' if not bad else 'FAIL',tag,desc,bad)
def flag(tag,desc,ok,info=''):
    res.append((tag,ok)); print('PASS' if ok else 'FAIL',tag,desc,info)
B='BAS Summary'; S1='ath39/calc/s1.xlsx'; S2='ath39/calc/s2.xlsx'
MSG='Error value in this row (#N/A, #VALUE!…): retype it. Left out of the BAS'
# ---------- Athena
case('QA1-Q1','Athena cold use Q1',[(S1,B,'B8',11453.33),(S1,B,'B11',723.03),(S1,B,'B12',4796.86),(S1,B,'B13',-4073.83),(S1,B,'B15',50980.60),(S1,B,'B16',4331.89),(S1,B,'B39',11453),(S1,B,'B40',723),(S1,B,'B41',4796),(S1,B,'B14','Refund due')])
case('QA1-Q2','Athena Q2 carry-over (status wording now "Due date passed")',[(S1,B,'C8',5800),(S1,B,'C11',518.75),(S1,B,'C12',184.80),(S1,B,'C13',333.95),(S1,B,'C14','Pay ATO'),(S1,B,'B22',603.95),(S1,B,'B25',14030.30),(S1,B,'B19','Due date passed'),(S1,B,'C19','Upcoming'),(S1,B,'B33',4),(S1,B,'B29',0)])
case('QA2','Athena E12 inputs',[(S2,'Income','J5','Pick GST treatment from the list'),(S2,'Income','J6','OK'),(S2,'Income','G6',100),(S2,'Income','J7','Pick GST treatment from the list'),
  (S2,'Income','J9','Pick Yes or No in column L'),(S2,'Income','J11','Pick GST treatment from the list'),(S2,'Expenses','M5','Pick a category from the list'),(S2,'Expenses','M6','Pick GST status from the list'),
  (S2,B,'B11',100),(S2,B,'B12',0),(S2,B,'C12',2272727.27),(S2,B,'D12',0.1),(S2,B,'B31',6)])
# ---------- E12
E='e39/calc/E12a.xlsx'
case('E12-1','"Taxable" flagged',[(E,'Income','J5','Pick GST treatment from the list'),(E,'Income','G5',0)])
case('E12-2','"taxable (gst)" accepted',[(E,'Income','J6','OK'),(E,'Income','G6',100)])
case('E12-3','trailing space flagged',[(E,'Income','J7','Pick GST treatment from the list')])
case('E12-4','L = "Y" flagged',[(E,'Income','J8','Pick Yes or No in column L')])
case('E12-5','"Tax*" flagged',[(E,'Income','J9','Pick GST treatment from the list')])
case('E12-6','"Car" flagged, out of 1B',[(E,'Expenses','M5','Pick a category from the list'),(E,'Expenses','M7','OK: car limit applied'),(E,'Expenses','J7',6353)])
case('E12-7','"GST incl" flagged',[(E,'Expenses','M6','Pick GST status from the list')])
case('E12-8','invoice "Y" / S "y" flagged',[(E,'Expenses','M8','Pick Yes or No in columns H, I and S'),(E,'Expenses','M9','Pick Yes or No in columns H, I and S')])
case('E12-9','lowercase category accepted; "Materials*" flagged',[(E,'Expenses','M10','OK'),(E,'Expenses','J10',10),(E,'Expenses','M11','Pick a category from the list')])
case('E12-10','Q1 totals and Checks',[(E,B,'B8',5500),(E,B,'B11',200),(E,B,'B12',6363),(E,B,'B31',9),(E,B,'B33',9),(E,B,'C33','Rows need attention: see the tabs')])
case('E12-11','Registered = "Y" flagged',[('e39/calc/E12b.xlsx',B,'B33',1),('e39/calc/E12b.xlsx',B,'C33','Settings: Registered for GST? must be Yes or No')])
case('E12-12','Registered = "yes" accepted',[('e39/calc/E12c.xlsx',B,'B33',0),('e39/calc/E12c.xlsx',B,'C33','All clear'),('e39/calc/E12c.xlsx','Income','G5',100)])
w=openpyxl.load_workbook(PROD)
lst=[(ws.title,str(d.sqref),d.showErrorMessage,d.errorStyle) for ws in w for d in ws.data_validations.dataValidation if d.type=='list' and ws.title!='BAS Summary']
flag('E12-13','Stop alert on all 9 list ranges',len(lst)==9 and all(x[2] and x[3]=='stop' for x in lst))
# ---------- E13 (faketime), new calm wording
Q1='Wed 28 Oct 2026'; Q2='Mon 1 Mar 2027'; Q3='Wed 28 Apr 2027'; P=' · due date passed – lodge when ready'
exp={('2026-12-02','L0'):'Q1 BAS · '+Q1+P, ('2026-12-02','L1'):'Q2 BAS · '+Q2, ('2026-12-02','L12'):'Q3 BAS · '+Q3,
     ('2027-03-01','L1'):'Q2 BAS · '+Q2, ('2027-03-02','L1'):'Q2 BAS · '+Q2+P, ('2027-03-02','L12'):'Q3 BAS · '+Q3,
     ('2026-12-02','Lunreg'):'Not GST-registered', ('2027-03-02','Lall'):'All FY2026-27 BAS lodged'}
for n,((d,f),e) in enumerate(exp.items(),1): case(f'E13-{n}',f'{d} {f}',[(f'e39/calc_{d}/{f}.xlsx','Cover','F12',e)])
# ---------- E14
A='e39/calc/E14all.xlsx'
inc_rows=[(f'Income',f'J{r}',MSG) for r in range(6,14)]+[('Income',f'{c}{r}',None) for r in range(6,14) for c in 'GHI']
exp_rows=[('Expenses',f'M{r}',MSG) for r in range(6,19)]+[('Expenses',f'{c}{r}',None) for r in range(6,19) for c in 'JKLPR']
for n,col in enumerate('ABCDEFKL'):
    case(f'E14-I{col}',f'Income error in column {col}: row flagged, auto columns blank',[(A,'Income',f'J{6+n}',MSG),(A,'Income',f'G{6+n}',None),(A,'Income',f'I{6+n}',None)])
for n,col in enumerate('ABCDEFGHINOQS'):
    case(f'E14-E{col}',f'Expenses error in column {col}: row flagged, auto columns blank',[(A,'Expenses',f'M{6+n}',MSG),(A,'Expenses',f'J{6+n}',None),(A,'Expenses',f'P{6+n}',None),(A,'Expenses',f'R{6+n}',None)])
case('E14-tot','Only the clean rows reach the BAS; 23 error cells counted',[(A,B,'C8',1100),(A,B,'C11',100),(A,B,'C12',20),(A,B,'C13',80),(A,B,'B8',0),(A,B,'D8',0),(A,B,'E8',0),(A,B,'C16',220),(A,'Income','E3',1100),(A,'Expenses','E3',220),
   (A,B,'B29',23),(A,B,'B33',23),(A,B,'C33','Rows need attention: see the tabs'),(A,B,'E19','Retype the Lodged on / Paid on date'),(A,B,'B22','Retype the Paid on dates')])
R1='e39/calc/E14r1.xlsx'; R2='e39/calc/E14r2.xlsx'
case('E14-r1','Athena repro 1: #VALUE! date',[(R1,'Income','J5',MSG),(R1,B,'B8',0),(R1,B,'B11',0),(R1,B,'B29',1),(R1,B,'B33',1),(R1,B,'C33','Rows need attention: see the tabs')])
case('E14-r2','Athena repro 2: invoice #N/A',[(R2,'Expenses','M5',MSG),(R2,B,'C12',0),(R2,B,'B29',1),(R2,B,'B33',1)])
case('E14-lodged','Lodged on = #N/A',[('e39/calc/E14lodged.xlsx',B,'B29',1),('e39/calc/E14lodged.xlsx',B,'B19','Retype the Lodged on / Paid on date'),('e39/calc/E14lodged.xlsx','Cover','F12','Check the Lodged on and Paid on dates on BAS Summary')])
# no error value in any formula cell of BAS Summary / Cover in the E14 files
errs=[(f.split('/')[-1],s,c.coordinate) for f in ('E14all','E14r1','E14r2','E14lodged') for s in ('BAS Summary','Cover') for row in wbk(f'e39/calc/{f}.xlsx')[s].iter_rows() for c in row
      if isinstance(c.value,str) and (c.value[:1]=='#' or c.value.startswith('Err:')) and not (s=='BAS Summary' and c.row in (17,18))]
flag('E14-noerr','No error value reaches BAS Summary or the cover',not errs,errs[:5])
# ---------- R-a
case('Ra-1','Q1 lodged, GST to pay, not paid',[('e39/calc/RA1.xlsx','Cover','F12','Q1 BAS lodged – payment due '+Q1),('e39/calc/RA1.xlsx',B,'B19','Lodged, not paid')])
case('Ra-2','Q1 lodged and paid',[('e39/calc/RA2.xlsx','Cover','F12','Q2 BAS · '+Q2)])
case('Ra-3','Q1 refund lodged, Paid on blank: no payment to show',[('e39/calc/RA3.xlsx','Cover','F12','Q2 BAS · '+Q2),('e39/calc/RA3.xlsx',B,'B13',-20)])
case('Ra-4','Q2 lodged early, unpaid',[('e39/calc/RA4.xlsx','Cover','F12','Q2 BAS lodged – payment due '+Q2)])
case('Ra-5','Q1 not lodged, GST to pay',[('e39/calc/RA0.xlsx','Cover','F12','Q1 BAS · '+Q1+P),('e39/calc/RA0.xlsx',B,'B19','Due date passed')])
case('Ra-6','faketime 2 Mar 2027: Q1 still unpaid shows first',[('e39/calc_2027-03-02/RA1.xlsx','Cover','F12','Q1 BAS lodged – payment due '+Q1)])
# ---------- R-c: wording + colours in the product file
cv=w['Cover']; cfs=[(str(k.sqref),r.formula,r.dxf.font.color.rgb) for k,v in cv.conditional_formatting._cf_rules.items() for r in v]
bcf=[(r.formula,r.dxf.font.color.rgb) for k,v in w['BAS Summary'].conditional_formatting._cf_rules.items() for r in v if str(k.sqref)=='B19:E19']
over=[(ws.title,c.coordinate) for ws in w if ws.title!='Rules & Sources' for row in ws.iter_rows() for c in row if isinstance(c.value,str) and 'OVERDUE' in c.value.upper()]
flag('Rc-1','No "overdue" wording outside the Rules & Sources history',not over,over[:5])
flag('Rc-2','Cover card style amber (8A5B0C), not red',cfs==[('F12:G13',['ISNUMBER(SEARCH("passed",$F$12))'],'008A5B0C')],cfs)
flag('Rc-3','BAS status "Due date passed" amber',(['"Due date passed"'],'008A5B0C') in bcf and not any('B3261E' in str(x[1]) for x in bcf),bcf)
case('Rc-4','Preview state (Q1 lodged and paid) shows a normal next-due',[('e39/calc/RA5.xlsx','Cover','F12','Q2 BAS · '+Q2)])
# ---------- R-b
ren=[(ws.title,c.coordinate) for ws in w for row in ws.iter_rows() for c in row if isinstance(c.value,str) and 'renam' in c.value.lower()]
flag('Rb-1','No "rename" wording anywhere',not ren,ren)
st=w['Settings']
lists=[f'{c}{r}' for c,a,b in (('G',5,9),('H',5,8),('I',5,6),('G',25,43)) for r in range(a,b+1)]
inputs=[f'C{r}' for r in list(range(4,8))+list(range(46,58))]
flag('Rb-2','Settings protected; list cells locked; 16 input cells open',st.protection.sheet and all(st[c].protection.locked for c in lists) and not any(st[c].protection.locked for c in inputs))
rt=openpyxl.load_workbook(SP+'brand371/rt39/out/v39.xlsx')
flag('Rb-3','Protection kept after LibreOffice round-trip',rt['Settings'].protection.sheet and all(rt['Settings'][c].protection.locked for c in lists) and not any(rt['Settings'][c].protection.locked for c in inputs))
# ---------- lower/upper-case list values == dropdown values
base='gst-v39/calc/F2_fuzz_ext.xlsx'
for name in ('LC','UC'):
    d=[]
    for s,cols in (('Income','GHIJ'),('Expenses','JKLMPR')):
        for r in range(5,505):
            for c in cols:
                if v(base,s,f'{c}{r}')!=v(f'e39/calc/F2_{name}.xlsx',s,f'{c}{r}'): d.append((s,c,r))
    for r in range(5,42):
        for c in 'BCDEF':
            if v(base,B,f'{c}{r}')!=v(f'e39/calc/F2_{name}.xlsx',B,f'{c}{r}'): d.append((B,c,r))
    flag(f'LC-{name}',f'600-row fuzz with list values in {"lower" if name=="LC" else "upper"} case: every auto cell and BAS figure identical',not d,d[:5])
# ---------- error scan (excluding the deliberate input errors)
errs=[]
for f in glob.glob(SP+'e39/calc*/*.xlsx')+glob.glob(SP+'ath39/calc/*.xlsx'):
    wb=openpyxl.load_workbook(f,data_only=True); wf=openpyxl.load_workbook(f)
    for ws in wb:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value,str) and (c.value[:1]=='#' and c.value[1:4] in ('VAL','REF','NAM','DIV','N/A','NUM','NUL') or c.value.startswith('Err:')):
                    fv=wf[ws.title][c.coordinate].value
                    if isinstance(fv,str) and fv.startswith('=') and not fv.startswith('=#'): errs.append((f.split('/')[-1],ws.title,c.coordinate,c.value))
print('formula errors',len(errs),errs[:5])
print('RESULT',sum(ok for _,ok in res),'/',len(res))
