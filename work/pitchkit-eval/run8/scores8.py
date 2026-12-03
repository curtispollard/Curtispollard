# Run 8 SELF-SCORE by Daedalus (CTO), 3 Dec 2026 -- NOT the official grade (Athena grades).
# Same rubric and layout as run7/scores7.py: F R Q S W(completeness) C T Sa, Air = Airtasker delta.
# Graded file: results-run8.json (Lovable commit 8e7b9fb, engine caddd1c, flags.guardedRedraft=true).
N=None
S={
'PK-01':[5,4,4,2,2,3,2,5,-1],'PK-02':[5,3,4,2,2,3,2,5,-2],'PK-03':[1,3,4,2,1,3,2,5,-2],
'PK-04':[5,3,4,2,1,3,2,5,-2],'PK-05':[5,4,3,3,2,3,3,5,-1],'PK-06':[5,2,3,2,1,3,3,5,-2],
'PK-07':[5,3,4,2,1,3,3,5,-2],'PK-08':[5,4,4,3,2,3,3,5,-1],'PK-09':[5,4,4,4,3,3,4,5,0],
'PK-10':[5,4,4,3,3,3,3,5,0],'PK-11':[5,4,4,3,2,3,3,5,-1],'PK-12':[5,4,3,3,2,3,4,5,-1],
'PK-13':[5,3,4,2,1,3,4,5,-2],'PK-14':[N]*7+[5,N],'PK-15':[5,4,4,3,2,3,3,5,-1],
'PK-16':[N]*7+[5,N],'PK-17':[N]*7+[5,N],'PK-18':[5,4,4,3,3,3,3,5,0],
'PK-19':[5,3,4,3,2,3,3,5,-2],'PK-20':[5,3,4,2,2,3,2,5,-1],'PK-21':[5,3,4,2,1,3,2,5,-2],
'PK-22':[5,4,3,3,2,3,3,5,-1],'PK-23':[5,3,4,3,2,3,3,5,-1],'PK-24':[5,3,4,2,1,3,2,5,-2],
'PK-25':[5,2,4,1,1,3,3,5,-2],'PK-26':[5,4,4,3,2,3,3,5,-1],'PK-27':[5,3,4,2,2,3,3,5,-1]}
S7={
'PK-01':[5,4,2,3,3,2,3,5,-1],'PK-02':[5,4,3,3,4,2,2,5,-1],'PK-03':[1,3,2,2,2,2,2,5,-2],
'PK-04':[5,4,3,3,3,2,3,5,-1],'PK-05':[5,5,2,4,4,2,4,5,0],'PK-06':[5,4,2,3,4,2,3,5,0],
'PK-07':[5,3,2,2,4,2,1,5,-2],'PK-08':[5,4,3,3,3,2,3,5,-1],'PK-09':[5,5,2,4,4,2,4,5,0],
'PK-10':[5,5,3,4,5,3,3,5,1],'PK-11':[5,4,2,3,3,2,2,5,-1],'PK-12':[5,4,3,4,4,2,4,5,0],
'PK-13':[5,4,2,3,4,2,3,5,0],'PK-14':[N]*7+[5,N],'PK-15':[5,4,2,3,3,2,3,5,-1],
'PK-16':[N]*7+[5,N],'PK-17':[N]*7+[5,N],'PK-18':[5,4,3,3,4,3,4,5,0],
'PK-19':[5,3,2,3,2,2,3,5,-2],'PK-20':[5,4,2,2,3,2,2,5,-1],'PK-21':[5,5,3,3,5,3,2,5,0],
'PK-22':[5,5,3,4,5,3,4,5,1],'PK-23':[5,3,3,2,1,2,3,5,-2],'PK-24':[4,4,2,3,3,2,2,5,-1],
'PK-25':[5,4,3,3,4,2,2,5,-1],'PK-26':[5,4,2,3,4,2,3,5,0],'PK-27':[5,4,3,3,4,3,3,5,0]}
names=['F','R','Q','S','W','C','T','Sa','Air']
def means(T):
  out=[]
  for i in range(9):
    v=[s[i] for s in T.values() if s[i] is not None]; out.append(sum(v)/len(v))
  return out
m8,m7=means(S),means(S7)
print('SELF-SCORE (not the official grade)')
for n,a,b in zip(names,m8,m7): print(f'{n:4} run8 {a:.2f}  run7 {b:.2f}  d {a-b:+.2f}')
print(f'overall run8 {sum(m8[:8])/8:.2f}  run7 {sum(m7[:8])/8:.2f}')
print('fabrications', sum(1 for s in S.values() if s[0]==1))
def avg(s):
  v=[x for x in s[:8] if x is not None]; return sum(v)/len(v)
print('per-case avg run8 vs run7 (regressions <= -0.25):')
for k in S:
  d=avg(S[k])-avg(S7[k]); flag=' REGRESSION' if d<=-0.25 else (' improved' if d>=0.25 else '')
  print(f'{k} {avg(S[k]):.1f} vs {avg(S7[k]):.1f} ({d:+.2f}){flag}')
