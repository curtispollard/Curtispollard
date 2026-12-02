import json,sys
R=sys.argv[1]; ids=sys.argv[2].split(',') if len(sys.argv)>2 else None
cases={c['id']:c for c in json.load(open('/tmp/claude-0/-home-user/c4d0ab43-6fbf-568d-a19e-3d9b1cb766a6/scratchpad/pitchkit-eval/cases.json'))['cases']}
d=json.load(open(R))
for r in d['results']:
  if ids and r['id'] not in ids: continue
  base=r['id'].replace('-skip','')
  c=cases.get(base,{})
  print('#'*10,r['id'],r.get('frameworkId'),r.get('level'),'limit',r.get('wordLimit'),'commit',r.get('engineCommit'))
  if not r.get('draft',{}).get('ok'):
    print('ANALYSE',json.dumps(r.get('analyse',{}))[:600]); print('DRAFT',json.dumps(r.get('draft'))[:400]); continue
  print('NOTES:',c.get('user_notes'))
  print('ANSWERS:',json.dumps(c.get('followup_answers')))
  r2=r.get('round2') or {}
  print('R2Q/A:'); [print('  Q',a.get('question'),'\n  A',a.get('answer'),a.get('bankKey')) for a in (r2.get('answers') or [])]
  f=r2.get('draft') if r2.get('draft',{}).get('ok') else r['draft']
  print('CHOICE',r2.get('choice'))
  for x in f['responses']:
    print('--',x['criterionId'],x['wordCount'],'/',x['wordLimit']); print(x['text']); print('   TS:',x.get('toStrengthen'))
  g=r2 if r2.get('draft',{}).get('ok') else r
  print('FLAGS:',json.dumps(g.get('fabricationFlagDetails') or f.get('fabricationFlagDetails'),ensure_ascii=False))
  print('REMOVED:',json.dumps([(c2.get('span'),c2.get('verificationReason')) for c2 in f.get('removedClaims',[])],ensure_ascii=False))
  print('LEFTOUT:',f.get('leftOut'))
  print('NOTICES:',f.get('notices'),'INTEGRITY:',f.get('integrityNotice'))
  print('IMPROVE:',f.get('improvements'))
