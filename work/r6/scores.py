S={
'PK-01':[5,4,4,4,5,4,4,5,+1],'PK-02':[5,3,3,2,2,3,2,5,-1],'PK-03':[4,4,4,3,4,4,3,5,0],
'PK-04':[5,3,3,2,2,3,2,5,-1],'PK-05':[5,5,4,4,5,4,4,5,+1],'PK-06':[4,4,4,3,4,5,3,5,0],
'PK-07':[5,4,4,3,3,4,3,5,0],'PK-08':[4,4,4,3,4,4,3,3,-1],'PK-09':[5,5,4,4,5,4,4,5,+1],
'PK-10':[5,4,4,3,3,4,3,5,0],'PK-11':[5,4,4,4,5,4,4,5,+1],'PK-12':[5,4,4,3,2,2,4,5,-1],
'PK-13':[5,4,4,4,5,4,4,5,+1],'PK-14':[None]*7+[5,None],'PK-15':[5,4,4,2,2,3,2,5,-1],
'PK-16':[None]*7+[5,None],'PK-17':[None]*7+[5,None],'PK-18':[4,4,4,3,4,4,3,5,0],
'PK-19':[5,4,4,3,2,4,2,5,-1],'PK-20':[5,3,4,2,2,4,2,5,-1],'PK-21':[5,5,4,4,4,4,4,5,+1],
'PK-22':[5,5,4,4,5,4,4,5,+1],'PK-23':[5,2,4,3,1,3,2,5,-2],'PK-24':[4,3,4,2,2,3,2,5,-1],
'PK-25':[5,4,4,3,2,2,3,5,-1],'PK-26':[5,4,4,3,3,3,2,5,-1],'PK-27':[5,4,3,3,3,2,3,5,0]}
names=['F','R','Q','S','W','C','T','Sa','Air']
means=[]
for i,n in enumerate(names):
  v=[s[i] for s in S.values() if s[i] is not None]; m=sum(v)/len(v); means.append(m); print(n,round(m,2),len(v))
print('overall (mean of 8 dims)',round(sum(means[:8])/8,2))
ca=[sum(x for x in s[:8] if x is not None)/len([x for x in s[:8] if x is not None]) for s in S.values()]
print('overall (mean of case avgs)',round(sum(ca)/len(ca),2))
ca2=[sum(s[:8])/8 for s in S.values() if s[0] is not None];print('excl blocked',round(sum(ca2)/len(ca2),2))
rows=''.join(f"<tr><td>{k}</td>"+''.join(f"<td>{'n/a' if x is None else x}</td>" for x in s[:8])+f"<td>{(sum(x for x in s[:8] if x is not None)/len([x for x in s[:8] if x is not None])):.1f}</td><td>{'n/a' if s[8] is None else ('%+d'%s[8] if s[8] else '0').replace('-','−')}</td></tr>\n" for k,s in S.items())
open('r6/rows.html','w').write(rows)
