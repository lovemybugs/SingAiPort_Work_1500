import math, json
from pathlib import Path
P=Path(__file__).parent
log=lambda x:10*math.log10(x)
energy=lambda x:10**(x/10)
initial=[5,10,12,12,10,10,10,10,10,10,10,10,12,12,10,8,8,6]
recent=[6,12,16,16,14,12,12,12,12,12,12,14,16,16,14,10,9,7]
big=[8,15,8,8,20,14,14,14,14,14,14,18,8,8,16,12,10,8]
small=[0,0,16,16,0,0,0,0,0,0,0,0,16,16,0,0,0,0]
remote=[a+b for a,b in zip(big,small)]
for name,nums in [('初期',initial),('近期',recent),('远期大',big),('远期小',small),('远期合计',remote)]:
 print(name,'全日',sum(nums),'昼',sum(nums[1:-1]),'夜',nums[0]+nums[-1])
ratios=[sum(remote[1:-1])/sum(recent[1:-1]),(remote[0]+remote[-1])/(recent[0]+recent[-1])]
print('ratios',ratios,'deltas',[log(r) for r in ratios], 'increment_ceiling',log(energy(1)-1))
# Inputs transcribed and visually checked against PDF pages 87 and 103-105.
rows=[
 ('N15-1',68.3,61.5,56.9,55.2),('N15-2',66.5,59.8,54.6,52.9),('N15-3',67.2,61.2,54.7,52.9),
 ('N16-1',60.9,53.3,51.5,49.7),('N16-2',61.5,55.4,52.3,50.5),('N16-3',63.4,57.2,53.1,51.3),
 ('N16-4',63.2,57.9,53.9,52.1),('N16-5',63.7,57.6,54.6,52.8),('N16-6',65.2,59.1,55.3,53.5),
 ('N16-7',65.4,59.9,55.9,54.1),('N16-8',64.7,58.8,56.5,54.7),
 ('N17-1',58.9,51.6,50.9,49.1),('N17-2',63.6,58.0,52.1,50.3),
 ('N18-1',62.2,57.5,51.1,49.3),('N18-2',63.1,58.4,51.9,50.1),
 ('N18-3',64.0,59.3,52.8,51.0),('N18-4',65.6,60.8,53.9,52.1)]
result=[]
for ID,bd,bn,cd,cn in rows:
 ss=[70,55] if ID=='N15-1' else [60,50]
 out={'id':ID,'B':[bd,bn],'C':[cd,cn], 'periods':[]}
 for b,c,s,r in zip([bd,bn],[cd,cn],ss,ratios):
  a=log(energy(s)-energy(b)) if b<=s else b+log(energy(1)-1)
  vmax=118*energy(a-c)/r
  worst_a=log(energy(s)-energy(b+.05)) if b<=s else b-.05+log(energy(1)-1)
  robust=118*energy(worst_a-(c+.05))/r
  # Independent check: direct event-energy scaling v^2 * exposure-time 1/v, bisection.
  def total(v, bb=b,cc=c): return log(energy(bb)+energy(cc)*r*(v/118)**2*(118/v))
  lo,hi=1e-8,10000
  target=s if b<=s else b+1
  for _ in range(100):
   mid=(lo+hi)/2
   if total(mid)<=target:lo=mid
   else:hi=mid
  assert abs(lo-vmax)<1e-7
  out['periods'].append({'C_remote':c+log(r),'L118':total(118),'L44':total(44),'L43':total(43),'limit':vmax,'robust':robust})
 result.append(out)
 print(ID,'B',bd,bn,'C',cd,cn,'远期118',*(round(x['L118'],4) for x in out['periods']), '44',*(round(x['L44'],4) for x in out['periods']), '速度上限',*(round(x['limit'],4) for x in out['periods']),'稳健',*(round(x['robust'],4) for x in out['periods']))
nom=min((d['limit'],o['id'],t) for o in result for t,d in enumerate(o['periods']))
rob=min((d['robust'],o['id'],t) for o in result for t,d in enumerate(o['periods']))
print('CONTROL',nom,rob)
for v in [43,44,nom[0],rob[0]]:
 worstinc=log(energy(51.55)+energy(49.15)*ratios[1]*(v/118))-51.55
 print('v',v,'worstincrement',worstinc)
print('N18-2近期修正',log(energy(63.1)+energy(51.9)),log(energy(58.4)+energy(50.1)))
half=[400,1100,140,1860,440]; full=[1270,740]; track=[2540,800,2200,5480,880]
assert sum(half)+sum(full)==5950 and sum(track)==2*5950
assert 19381+7140==26521
print('工程量',sum(half),sum(full),sum(track),'投资',19381+7140)
(P/'复算结果.json').write_text(json.dumps({'ratios':ratios,'rows':result,'nominal':nom,'robust':rob},ensure_ascii=False,indent=2))
