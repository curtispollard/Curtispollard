import openpyxl, glob, zipfile, re, os
SP=os.environ['GST_RUN']+'/'   # set by work/gst-tests/run_all.sh
PROD=os.environ['GST_TRACKER']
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
# ---------- Athena v3.7/v3.8 QA1/QA2 scenarios (ath39/s1, s2) were never committed, so they cannot be rebuilt.
# They are replaced by Athena's fully specified v3.9 hand-worked baseline S1 in work/gst-tests/scripts/check_v310.py.
B='BAS Summary'
MSG='Error value in this row (#N/A, #VALUE!…): retype it. Left out of the BAS'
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
case('E12-10','Q1 totals and Checks',[(E,B,'B8',5500),(E,B,'B11',200),(E,B,'B12',6363),(E,B,'B31',9),(E,B,'B33',10),(E,B,'C33','Rows need attention: see the tabs. Also BAS past due, not lodged: Q1')])   # v3.23: 9 rows + Q1 not lodged past due
case('E12-11','Registered = "Y" flagged',[('e39/calc/E12b.xlsx',B,'B33',2),   # v3.23: Settings + Q1 not lodged past due
     ('e39/calc/E12b.xlsx',B,'C33','Settings: Registered for GST? must be Yes or No')])
case('E12-12','Registered = "yes" accepted',[('e39/calc/E12c.xlsx',B,'B33',1),('e39/calc/E12c.xlsx',B,'C33','BAS past due, not lodged: Q1 (see row 19)')   # v3.23: Q1 not lodged past due
     ,('e39/calc/E12c.xlsx','Income','G5',100)])
w=openpyxl.load_workbook(PROD)
lst=[(ws.title,str(d.sqref),d.showErrorMessage,d.errorStyle) for ws in w for d in ws.data_validations.dataValidation if d.type=='list' and ws.title!='BAS Summary']
# v3.18 adds a 10th list (Settings C23, BAS reporting method), also with a Stop alert
NL=10 if any(c.value=='BAS reporting method' for row in w['Settings'].iter_rows() for c in row) else 9
flag('E12-13',f'Stop alert on all {NL} list ranges',len(lst)==NL and all(x[2] and x[3]=='stop' for x in lst))
# ---------- E13 (faketime), new calm wording
Q1='Wed 28 Oct 2026'; Q2='Tue 2 Mar 2027'; Q3='Wed 28 Apr 2027'; P=' · due date passed – lodge when ready'
# v3.19 (Athena QA of v3.18, polish 2): L0 is a blank file (no entries, nothing lodged), so the Cover now reads the
# neutral blank text instead of 'Q1 BAS · '+Q1+P; only this expected string changed. Q1 overdue with data is check_v319 N3-N5
# and Ra-5 below.
BLANK='No entries yet – add your first sale or purchase to start'
exp={('2026-12-02','L0'):BLANK, ('2026-12-02','L1'):'Q2 BAS · '+Q2, ('2026-12-02','L12'):'Q3 BAS · '+Q3,
     ('2027-03-02','L1'):'Q2 BAS · '+Q2, ('2027-03-03','L1'):'Q2 BAS · '+Q2+P, ('2027-03-03','L12'):'Q3 BAS · '+Q3,
     ('2026-12-02','Lunreg'):'Not GST-registered', ('2027-03-03','Lall'):'All FY2026-27 BAS lodged'}
# v3.24 (Tax & Compliance 17 Dec, fix 6): Q2 is due Tue 2 Mar 2027, so the Cover is retested at 2 Dec 2026, 2 Mar 2027
# (Q2 shown on its due day, was 1 Mar) and 3 Mar 2027 (Q2 due date passed, was 2 Mar); L12 and Lall moved to 3 Mar with
# it. Only the dates and Q2's text changed; 1 Mar 2027 is covered by check_v324.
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
case('E14-lodged','Lodged on = #N/A',[('e39/calc/E14lodged.xlsx',B,'B29',1),('e39/calc/E14lodged.xlsx',B,'B19','Retype the Lodged on / Paid on date'),('e39/calc/E14lodged.xlsx','Cover','F12','Check Settings and the Lodged on / Paid on dates')])  # v3.11 N9: wording only (Athena QA v3.10 N9), no tax figure changes, so no ATO rule applies; the message must also cover a Settings error
# no error value in any formula cell of BAS Summary / Cover in the E14 files
errs=[(f.split('/')[-1],s,c.coordinate) for f in ('E14all','E14r1','E14r2','E14lodged') for s in ('BAS Summary','Cover') for row in wbk(f'e39/calc/{f}.xlsx')[s].iter_rows() for c in row
      if isinstance(c.value,str) and (c.value[:1]=='#' or c.value.startswith('Err:')) and not (s=='BAS Summary' and c.row in (17,18))]
flag('E14-noerr','No error value reaches BAS Summary or the cover',not errs,errs[:5])
# ---------- R-a
case('Ra-1','Q1 lodged, GST to pay, not paid',[('e39/calc/RA1.xlsx','Cover','F12','Q1 BAS lodged – payment due '+Q1+' · due date passed – pay when ready'),('e39/calc/RA1.xlsx',B,'B19','Lodged, not paid')])  # v3.20 (Athena QA of v3.19, obs 3): lodged, unpaid and past the due date now says so
case('Ra-2','Q1 lodged and paid',[('e39/calc/RA2.xlsx','Cover','F12','Q2 BAS · '+Q2)])
case('Ra-3','Q1 refund lodged, Paid on blank: no payment to show',[('e39/calc/RA3.xlsx','Cover','F12','Q2 BAS · '+Q2),('e39/calc/RA3.xlsx',B,'B13',-20)])
case('Ra-4','Q2 lodged early, unpaid',[('e39/calc/RA4.xlsx','Cover','F12','Q2 BAS lodged – payment due '+Q2)])
case('Ra-5','Q1 not lodged, GST to pay',[('e39/calc/RA0.xlsx','Cover','F12','Q1 BAS · '+Q1+P),('e39/calc/RA0.xlsx',B,'B19','Due date passed')])
case('Ra-6','faketime 2 Mar 2027: Q1 still unpaid shows first',[('e39/calc_2027-03-02/RA1.xlsx','Cover','F12','Q1 BAS lodged – payment due '+Q1+' · due date passed – pay when ready')])  # v3.20 (Athena QA of v3.19, obs 3): lodged, unpaid and past the due date now says so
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
rt=openpyxl.load_workbook(SP+'rt/out/tracker.xlsx')
flag('Rb-3','Protection kept after LibreOffice round-trip',rt['Settings'].protection.sheet and all(rt['Settings'][c].protection.locked for c in lists) and not any(rt['Settings'][c].protection.locked for c in inputs))
# ---------- lower/upper-case list values == dropdown values
base='gst-v34/calc/F2_fuzz_ext.xlsx'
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
for f in glob.glob(SP+'e39/calc*/*.xlsx')+glob.glob(SP+'ath/calc/*.xlsx'):
    wb=openpyxl.load_workbook(f,data_only=True); wf=openpyxl.load_workbook(f)
    for ws in wb:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value,str) and (c.value[:1]=='#' and c.value[1:4] in ('VAL','REF','NAM','DIV','N/A','NUM','NUL') or c.value.startswith('Err:')):
                    fv=wf[ws.title][c.coordinate].value
                    # D1 files: the turnover total (B25/C25) and the header (A3) show the deliberately pasted error; Checks counts it
                    if f.split('/')[-1].startswith('d1_') and (ws.title,c.coordinate) in (('BAS Summary','B25'),('BAS Summary','C25'),('BAS Summary','A3')): continue
                    # v11 files (v3.11 suite): the deliberately pasted Settings error shows in the cells that read it. Header A3 reads the
                    # name/ABN/basis; the turnover total reads C46:C57; with "Registered for GST?" = #N/A the whole-dollar block (A38, rows
                    # 39-41, G8, G39) reads GST_REG. Checks counts the pasted cell once and C33 names it (check_v311.py N12-2).
                    fn=f.split('/')[-1]; cc=(ws.title,c.coordinate)
                    if fn in ('v11_c5_err.xlsx','v11_c7_err.xlsx') and cc==('BAS Summary','A3'): continue
                    if fn=='v11_err_and_text.xlsx' and cc in (('BAS Summary','B25'),('BAS Summary','C25')): continue
                    if fn=='v11_c6_err.xlsx' and ws.title=='BAS Summary' and (c.coordinate in ('A3','G8','A38','G39') or (c.row in (39,40,41) and c.column_letter in 'BCDE')): continue
                    if isinstance(fv,str) and fv.startswith('=') and not fv.startswith('=#'): errs.append((f.split('/')[-1],ws.title,c.coordinate,c.value))
print('formula errors',len(errs),errs[:5])
print('RESULT',sum(ok for _,ok in res),'/',len(res))
