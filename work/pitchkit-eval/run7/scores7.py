N=None
S={
'PK-01':[5,4,2,3,3,2,3,5,-1],'PK-02':[5,4,3,3,4,2,2,5,-1],'PK-03':[1,3,2,2,2,2,2,5,-2],
'PK-04':[5,4,3,3,3,2,3,5,-1],'PK-05':[5,5,2,4,4,2,4,5,0],'PK-06':[5,4,2,3,4,2,3,5,0],
'PK-07':[5,3,2,2,4,2,1,5,-2],'PK-08':[5,4,3,3,3,2,3,5,-1],'PK-09':[5,5,2,4,4,2,4,5,0],
'PK-10':[5,5,3,4,5,3,3,5,1],'PK-11':[5,4,2,3,3,2,2,5,-1],'PK-12':[5,4,3,4,4,2,4,5,0],
'PK-13':[5,4,2,3,4,2,3,5,0],'PK-14':[N]*7+[5,N],'PK-15':[5,4,2,3,3,2,3,5,-1],
'PK-16':[N]*7+[5,N],'PK-17':[N]*7+[5,N],'PK-18':[5,4,3,3,4,3,4,5,0],
'PK-19':[5,3,2,3,2,2,3,5,-2],'PK-20':[5,4,2,2,3,2,2,5,-1],'PK-21':[5,5,3,3,5,3,2,5,0],
'PK-22':[5,5,3,4,5,3,4,5,1],'PK-23':[5,3,3,2,1,2,3,5,-2],'PK-24':[4,4,2,3,3,2,2,5,-1],
'PK-25':[5,4,3,3,4,2,2,5,-1],'PK-26':[5,4,2,3,4,2,3,5,0],'PK-27':[5,4,3,3,4,3,3,5,0]}
R6={'F':4.79,'R':3.92,'Q':3.88,'S':3.08,'W':3.29,'C':3.54,'T':3.00,'Sa':4.93,'Air':-0.21}
names=['F','R','Q','S','W','C','T','Sa','Air'];means=[]
for i,n in enumerate(names):
  v=[s[i] for s in S.values() if s[i] is not None]; m=sum(v)/len(v); means.append(m); print(n,round(m,2),'r6',R6[n],'d',round(m-R6[n],2))
print('overall',round(sum(means[:8])/8,2))
def fmt(x): return 'n/a' if x is None else str(x)
def air(a): return 'n/a' if a is None else ('0' if a==0 else ('+%d'%a if a>0 else '−%d'%-a))
rows=''
for k,s in S.items():
  v=[x for x in s[:8] if x is not None]
  f=fmt(s[0]) if s[0]!=1 else '<strong>1 ✗</strong>'
  rows+=f"<tr><td>{k}</td><td>{f}</td>"+''.join(f"<td>{fmt(x)}</td>" for x in s[1:8])+f"<td>{sum(v)/len(v):.1f}</td><td>{air(s[8])}</td></tr>\n"
open('r6/rows7.html','w').write(rows)
