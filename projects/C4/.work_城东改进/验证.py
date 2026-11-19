from fractions import Fraction as F
from pathlib import Path
import json,itertools
J=json.loads(Path('.work_城东复核/验证结果.json').read_text())
rows=J['rows']; M=F('679.63'); D=F('382.80'); A=21*M; B=16*D; H=F(J['net'])-F(J['debt'])
a29=1-F('755.485')/(5*M)
b_min=1-H/B
b_switch=1-(H-A*(1-a29))/B
# a >= intercept + slope*b for each cumulative constraint and full coverage.
lines=[('全期覆盖',1-(H-B)/A,-B/A)]
for row in rows:
 y=row['year']; n=y-2024; m=max(y-2029,0)
 lines.append((str(y),1-(F(row['newcum'])-m*D)/(n*M),-m*D/(n*M)))
# Enumerate all pairwise intersections in [0,1], and all interval midpoints.
xs={F(0),F(1)}
for (_,i,s),(_,j,t) in itertools.combinations(lines,2):
 if s!=t:
  x=(j-i)/(s-t)
  if 0<=x<=1:xs.add(x)
xsort=sorted(xs); probes=xsort+[(x+y)/2 for x,y in zip(xsort,xsort[1:])]
for b in probes:
 actual=max(i+s*b for _,i,s in lines)
 expected=max(a29,1-(H-B*(1-b))/A)
 assert actual==expected,(b,actual,expected)
vertices=[(F(1),b_min),(a29,b_switch),(a29,F(1)),(F(1),F(1))]
for a,b in vertices:
 assert F(J['net'])-A*(1-a)-B*(1-b)>=F(J['debt'])
 for row in rows:
  n=row['year']-2024;m=max(row['year']-2029,0)
  assert F(row['newcum'])-n*M*(1-a)-m*D*(1-b)>=0
report={
 'parameters':{'M':float(M),'D':float(D),'A':float(A),'B':float(B),'H':float(H)},
 'baseline':{'net':J['net'],'debt':J['debt'],'interest':1395.4,'coverage':float(F(J['net'])/F(J['debt'])),'endcash':5843.87},
 'no_cost_drop':{'net':float(F(J['net'])-B),'coverage':float((F(J['net'])-B)/F(J['debt'])),'debt_gap':float(B-H),'endcash':float(F('5843.87')-B)},
 'frontier':{'a29':float(a29),'b_min_when_a1':float(b_min),'b_switch':float(b_switch),'a_min_when_b0':float(1-(H-B)/A),'annual_cost_drop_min':float(D*b_min),'annual_cost_drop_switch':float(D*b_switch),'annual_reclaimed_min_when_b1':float(M*a29),'b_min_for_endcash_only':float(F('280.93')/B)},
 'no_reclaimed':{'net':float(F(J['net'])-A),'2025cash':float(F('197.665')-M),'endcash':float(F('5843.87')-A)},
 'vertices':[{'a':float(a),'b':float(b)} for a,b in vertices],
 'probe_count':len(probes),'rows':[]}
for row in rows:
 y=row['year'];m=max(y-2029,0)
 x={'year':y,'n':y-2024,'m':m,'net':row['net'],'interest':row['interest_new'],'principal':row['principal'],'baseline_annual':row['newannual'],'baseline_cum':row['newcum'],'no_drop_annual':float(F(row['newannual'])-(D if m else 0)),'no_drop_cum':float(F(row['newcum'])-m*D)}
 report['rows'].append(x)
Path('.work_城东改进/计算复核.json').write_text(json.dumps(report,ensure_ascii=False,indent=2))
print(json.dumps({k:v for k,v in report.items() if k!='rows'},ensure_ascii=False,indent=2))
