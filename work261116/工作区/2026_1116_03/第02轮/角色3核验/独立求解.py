from itertools import product
from pathlib import Path
import json
r=Path(__file__).resolve().parent
states={'基线':(7,4,2),'差归大队':(6,4,2),'差归石浦':(7,3,2),'差归旧产业园':(7,4,1)}
scenarios={'A':(2,2,2),'B':(1,2,2),'C':(1,1,1)}
out={}
for name,grades in scenarios.items():
 new=[{'car':5 if g==1 else 2,'staff':30 if g==1 else 15,'cost':850+85*(5 if g==1 else 2)} for g in grades]
 perstate={}
 for sn,(keep1,keep2,keep3) in states.items():
  buys=[max(5-keep1,0),max(5-keep2,0)]
  cars=[keep1+buys[0],keep2+buys[1]]
  staff=[max(30,6*c) for c in cars]
  costs=[400+85*buys[0],850+85*buys[1]]
  combos=[]
  for x in product((0,1),repeat=3):
   f=sum(costs)+sum(a['cost']*s for a,s in zip(new,x));p=sum(staff)+sum(a['staff']*s for a,s in zip(new,x));later=sum(a['cost']*(1-s) for a,s in zip(new,x))
   combos.append({'x':x,'first_cost':f,'first_people':p,'later_cost':later,'feasible':f<=3650 and p<=125,'rank':(sum(x),x[0])})
  perstate[sn]={'retained':(keep1,keep2,keep3),'purchase':buys,'built':cars,'staff':staff,'base_cost':sum(costs),'base_staff':sum(staff),'combinations':combos,'full_cost':sum(costs)+sum(a['cost'] for a in new),'full_staff':sum(staff)+sum(a['staff'] for a in new)}
 allstates=list(perstate.values())[1:];robust=[]
 for i,x in enumerate(product((0,1),repeat=3)):
  q=[s['combinations'][i] for s in allstates];robust.append({'x':x,'cost_max':max(a['first_cost'] for a in q),'staff_max':max(a['first_people'] for a in q),'later_cost':q[0]['later_cost'],'feasible':all(a['feasible'] for a in q),'rank':(sum(x),x[0])})
 rank=max(a['rank'] for a in robust if a['feasible']);best=[a for a in robust if a['feasible'] and a['rank']==rank]
 basecombos=perstate['基线']['combinations'];br=max(a['rank'] for a in basecombos if a['feasible']);basebest=[a for a in basecombos if a['feasible'] and a['rank']==br]
 second=[]
 for q in robust:
  if sum(q['x'])!=rank[0] or q['staff_max']>125:continue
  lo=q['cost_max'];hi=5330-q['later_cost']
  if lo<=hi:
   adjusted=min(max(3650,lo),hi);second.append({**q,'first_limit_interval':(lo,hi),'transfer_interval':(lo-3650,hi-3650),'closest_first_limit':adjusted,'closest_later_limit':5330-adjusted,'transfer':adjusted-3650})
 bestpriority=max(q['x'][0] for q in second);second=[q for q in second if q['x'][0]==bestpriority]
 # preserve all equal-priority site sets; report minimal transfer for each
 out[name]={'new':new,'states':perstate,'robust_combinations':robust,'baseline_best':basebest,'fixed_best':best,'adjusted_best':second,'full_cost_range':(min(s['full_cost'] for s in allstates),max(s['full_cost'] for s in allstates)),'full_staff_range':(min(s['full_staff'] for s in allstates),max(s['full_staff'] for s in allstates)),'additional_final_staff':max(0,max(s['full_staff'] for s in allstates)-150)}
(r/'独立求解结果.json').write_text(json.dumps(out,ensure_ascii=False,indent=2))
for k,v in out.items():print(k,'baseline',v['baseline_best'],'fixed',v['fixed_best'],'adjusted',v['adjusted_best'],'full',v['full_cost_range'],v['full_staff_range'],v['additional_final_staff'])
