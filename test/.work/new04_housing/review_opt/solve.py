from fractions import Fraction as F
from decimal import Decimal, ROUND_HALF_UP
import json
from pathlib import Path
out=Path(__file__).parent
names=['朗悦嘉园','光机电','盛悦家园','温泉凯盛家园']
A=list(map(F,['30031.62','29420.81','15143.86','54117.38']))
a=list(map(F,['28466.50','26691.27','13564.59','51270.63']))
r=list(map(F,['35','35','44','42']))
c0=list(map(F,['.9321','.9447','1','.9822']))
cmin=list(map(F,['.98','.96','.99','.98']))
o=list(map(F,['.93','.93','.90','.91']))
f=list(map(F,['.29','.28','.17','.17']))
targ=list(map(F,['11249829.69','11646958.41','6863244.78','23342363.86']))
T=[v*(1-u) for v,u in zip(targ,f)]
cap=[int((v-u)/100) for v,u in zip(A,a)]
def calc(i,e,l,k):
 c=cmin[i] if k else c0[i]
 R=r[i]*(12*a[i]+100*(9*e+3*l));C=R*c;B=C*f[i];P=3500*e+2000*l+15000*k
 N=R-(R-C)-B-P;d=(N-T[i])/5;lim=T[i]/50
 avg=(12*a[i]+100*(9*e+3*l))/(12*A[i]);gate=avg>=o[i] and c>=cmin[i]
 I=min(d,lim) if d>0 and gate else (-min(-d,lim) if d<0 and not gate else F(0))
 return dict(e=e,l=l,k=k,R=R,C=C,B=B,P=F(P),N=N,I=I,V=C-B-P-I,avg=avg,c=c,gate=gate,end=(a[i]+100*(e+l))/A[i])
opts=[]
for i in range(4):
 v=[]
 for k in ([0,1] if i<2 else [0]):
  for e in range(15-2*k):
   for l in range(11):
    if e+l>cap[i]:continue
    x=calc(i,e,l,k)
    if x['gate']: v.append(x)
 opts.append(v)
# DP resource frontier. For same early,late,expense retain highest cash; all combinations present recursively.
dp={(0,0,0):(F(0),[])};statecounts=[]
for i,vs in enumerate(opts):
 nd={}
 for (e,l,p),(v,plan) in dp.items():
  for x in vs:
   ee=e+x['e']+2*x['k'];ll=l+x['l'];pp=p+int(x['P'])
   if ee>14 or ll>10 or pp>85000:continue
   key=(ee,ll,pp);score=v+x['V']
   if key not in nd or score>nd[key][0]:nd[key]=(score,plan+[x])
 dp=nd;statecounts.append(len(dp))
def formatted(x):
 if isinstance(x,F):return str(Decimal(x.numerator)/Decimal(x.denominator))
 if isinstance(x,dict):return {k:formatted(v) for k,v in x.items()}
 if isinstance(x,list):return list(map(formatted,x))
 return x
res={'T':T,'cap':cap,'baseline':[calc(i,0,0,0) for i in range(4)],'optioncounts':list(map(len,opts)),'statecounts':statecounts}
for budget in [85000,70000]:
 cand=[(s,plan,key) for key,(s,plan) in dp.items() if key[2]<=budget]
 best=max(cand,key=lambda x:(x[0],-x[2][2]));res[str(budget)]={'value':best[0],'plan':best[1],'resource':best[2],'count':len(cand)}
 if cand: print(budget,formatted(res[str(budget)]))
minp=min(k[2] for k in dp);res['minbudget']=minp
res['minplans']=[{'value':v,'plan':plan,'resource':key} for key,(v,plan) in dp.items() if key[2]==minp]
print('minimum',minp,formatted(res['minplans']))
(out/'results.json').write_text(json.dumps(formatted(res),ensure_ascii=False,indent=2))
