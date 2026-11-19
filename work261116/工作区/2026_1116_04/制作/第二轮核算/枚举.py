import itertools, math, json
from pathlib import Path
out=Path(__file__).parent
B=[150,250,308,447,132,12];N=[150,191,277,402,4,3];S=[17,29,42,72,2,2]
R=[max(s,math.ceil(n/5)) for n,s in zip(N,S)];base=[r-s for r,s in zip(R,S)]
def area(x):return 10 if x==1 else 16 if x==2 else 6*x
spaces=[]
for group,room,live,dine in [(1,132,44,36),(2,132,44,36),(2,138,46,40)]:
 feasible=[]
 for beds in itertools.product(range(1,7),repeat=4):
  units=[sum(beds)] if group==1 else [sum(beds[:2]),sum(beds[2:])]
  seats=[math.ceil(.4*x) for x in units]
  if max(units)<=20 and sum(area(b) for b in beds)<=room and 2*sum(beds)<=live and 4*sum(seats)<=dine:feasible.append({'rooms':beds,'units':units,'beds':sum(beds),'room_area':sum(area(b) for b in beds),'living':2*sum(beds),'seats':seats,'dining':4*sum(seats)})
 m=max(x['beds'] for x in feasible);spaces.append({'units':group,'area_budget':[room,live,dine],'max':m,'witnesses':[x for x in feasible if x['beds']==m]})
def comps(n,k):
 if k==1:yield(n,);return
 for x in range(n+1):
  for rest in comps(n-x,k-1):yield (x,)+rest
results=[]
for budget,space in [(49,spaces[0]),(49,spaces[1]),(50,spaces[1]),(50,spaces[2])]:
 opts=[]
 for xs in comps(budget-sum(base),6):
  workers=[r+x for r,x in zip(R,xs)];cap=[min(b,5*w)-n for b,w,n in zip(B,workers,N)]
  for site in range(6):
   cogn=min(23,space['max'],cap[site]);ordinary=min(20,sum(cap)-cogn);opts.append({'objective':(cogn,cogn+ordinary),'site':site+1,'addstaff':[b+x for b,x in zip(base,xs)],'cap':cap})
 best=max(x['objective'] for x in opts);results.append({'budget':budget,'modulecap':space['max'],'best':best,'witnesses':[x for x in opts if x['objective']==best]})
(out/'结果.json').write_text(json.dumps({'spaces':spaces,'stages':results},ensure_ascii=False,indent=2))
print('space',[(x['units'],x['max'],len(x['witnesses'])) for x in spaces]);print('stages',[(x['budget'],x['modulecap'],x['best'],len(x['witnesses'])) for x in results])
