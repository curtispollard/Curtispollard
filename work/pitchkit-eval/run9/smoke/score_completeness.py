import json,re,sys
d=json.load(open(sys.argv[1]))
STOP=set("i a an the and or of to in on for with by at as was were is are my our we it this that from be had has have been".split())
tok=lambda s:{w for w in re.findall(r"[a-z0-9$%.]+",s.lower().replace("’","'")) if w not in STOP and len(w)>1}
out={}
for r in d['results']:
    fin=r['round2']['draft'] if r.get('round2',{}).get('draft',{}).get('ok') else r['draft']
    stage='round2' if fin is not r['draft'] else 'round1'
    plan=fin.get('plan') or {}
    text=" ".join(x['text'] for x in fin['responses'])
    T=tok(text)
    unused=[]
    for f in plan.get('facts',[]):
        t=tok(f['fact'])
        if t and len(t&T)/len(t)<0.6: unused.append(f)
    left=plan.get('leftOut',[])
    noreason=[l for l in left if not (l.get('reason') or '').strip()]
    resp=[]
    for x in fin['responses']:
        pct=round(100*x['wordCount']/x['wordLimit'],1) if x['wordLimit'] else None
        own=unused if len(fin['responses'])==1 else [f for f in unused if f['criterionId'] in (x['criterionId'],'context')]
        resp.append({'criterionId':x['criterionId'],'words':x['wordCount'],'limit':x['wordLimit'],'pct':pct,'status':x['status'],'under50_with_unused':bool(pct is not None and pct<50 and own)})
    out[r['id']]={'stage':stage,'factsPlanned':len(plan.get('facts',[])),'leftOutWithReason':len(left)-len(noreason),'leftOutNoReason':len(noreason),
      'unusedPlannedFacts':[{'id':f['id'],'criterionId':f['criterionId'],'slot':f.get('slot'),'fact':f['fact']} for f in unused],
      'removedClaims':len(fin.get('removedClaims',[])),'responses':resp,
      'gatePass': not unused and not noreason and not any(x['under50_with_unused'] for x in resp)}
json.dump(out,open(sys.argv[2],'w'),indent=1)
for k,v in out.items():
    print(k,v['stage'],'planned',v['factsPlanned'],'unused',len(v['unusedPlannedFacts']),'leftOut',v['leftOutWithReason'],'/noReason',v['leftOutNoReason'],'removed',v['removedClaims'],'pct',[x['pct'] for x in v['responses']],'under50+unused',sum(x['under50_with_unused'] for x in v['responses']),'PASS' if v['gatePass'] else 'FAIL')
print('total removedClaims',sum(v['removedClaims'] for v in out.values()))
