from decimal import Decimal as D, getcontext
from pathlib import Path
import json
getcontext().prec=30
rows=[('朗悦嘉园','30031.62','28466.50','35','.9321','.29','.93','.98','11249829.69'),('光机电','29420.81','26691.27','35','.9447','.28','.93','.96','11646958.41'),('盛悦家园','15143.86','13564.59','44','1','.17','.90','.99','6863244.78'),('温泉凯盛家园','54117.38','51270.63','42','.9822','.17','.91','.98','23342363.86')]
data=[]
for row in rows:
 n,*vals=row;A,O,r,c,f,h,k,F=map(D,vals);data.append(dict(name=n,A=A,O=O,r=r,c=c,f=f,h=h,k=k,F=F,T=F*(1-f)))
def calc(d,e,l,action):
 c=d['k'] if action else d['c'];p=D(e*3500+l*2000+action*15000)
 R=d['r']*(12*d['O']+100*(9*e+3*l));C=R*c;B=C*d['f'];N=C-B-p;avg=(d['O']+D(100)*(9*e+3*l)/12)/d['A'];end=(d['O']+100*(e+l))/d['A'];g=avg>=d['h'] and c>=d['k'];delta=(N-d['T'])*D('.2');cap=d['T']*D('.02')
 I=min(max(delta,0),cap) if g else max(min(delta,0),-cap)
 return dict(e=e,l=l,action=action,spend=p,R=R,C=C,B=B,N=N,I=I,retained=N-I,avg=avg,end=end,collection=c,passgate=g,T=d['T'])
base=[calc(d,0,0,0) for d in data]
opts=[]
for i,d in enumerate(data):
 action=int(i<2); a=[]
 for e in range(11):
  for l in range(11):
   if 100*(e+l)>d['A']-d['O']:continue
   z=calc(d,e,l,action)
   if z['passgate']:a.append(z)
 opts.append(a)
dp={(0,0):(D(0),[])}
for a in opts:
 new={}
 for (E,L),(v,path) in dp.items():
  for z in a:
   e=E+z['e'];l=L+z['l']
   if e>10 or l>10:continue
   cand=(v+z['retained'],path+[z])
   if (e,l) not in new or cand[0]>new[e,l][0]:new[e,l]=cand
 dp=new
result={'parameters':data,'baseline':base,'baseline_total':sum(x['retained'] for x in base),'solutions':{}}
for budget in [85000,70000]:
 feasible=[(v,-(30000+e*3500+l*2000),e,l,path) for (e,l),(v,path) in dp.items() if 30000+e*3500+l*2000<=budget]
 best=max(feasible,key=lambda z:z[:2]);v,negcost,e,l,path=best
 result['solutions'][budget]=dict(total=v,increment=v-result['baseline_total'],cost=-negcost,remaining=budget+negcost,early=e,late=l,details=path)
mincost=min(30000+e*3500+l*2000 for e,l in dp)
result['minimum_cost']=mincost
result['minimum_solutions']=[dict(early=e,late=l,details=p) for (e,l),(v,p) in dp.items() if 30000+e*3500+l*2000==mincost]
Path('.work/new04_housing/calculation/results.json').write_text(json.dumps(result,ensure_ascii=False,indent=2,default=str))
for k in ['baseline_total','minimum_cost']:print(k,result[k])
for k,z in result['solutions'].items():
 print(k,{a:v for a,v in z.items() if a!='details'})
 for d,r in zip(data,z['details']): print(d['name'],r)
print('minimum',[(s['early'],s['late'],[(r['e'],r['l']) for r in s['details']]) for s in result['minimum_solutions']])
