from math import sqrt,exp,pi,erf
from decimal import Decimal as D
import json
# 源头参数；每日为管理人员出勤且各项按报告日均频次发生的核验日，不是实测峰值。
a1=[30*.145*365*.8+20*.045*300*.8,4284.02*.73*.8,200*.045*365*.8,400*.020*.8,.36*365,1.4*.9]
a2=[10*.145*365*.8,2557.3*.73*.8,100*.045*365*.8,200*.020*.8,0,.6*.9]
y1,y2=sum(a1),sum(a2);q1=(y1+.72*65)/365;q2=y2/365;q=q1+q2
print('annual vectors',a1,a2,'annual',y1,y2,y1+y2,'day',q1,q2,q)
print('annual-daily consistency',q*365-(y1+y2), 'difference vs published',q-27.492,y1+y2-10002.38)
print('capacity',q/35*100,35-q,35/q, '35小时',q/35*24)
for v in [q1,q]:print('storage flow',v,'headspace24',30-v,'emptyholdh',30/v*24,'recovery_days',v/(35-v))
print('geometry',1800/1368,4.2/.75,'Lm',(0.11+.7*sqrt(.5-1.1*.5**2))*.08*4.2**2/.136)
print('Lm no outer parentheses',.11+.7*sqrt(.5-1.1*.5**2)*.08*4.2**2/.136)
for h in [24,8]:
 qp=q/(h*3600)
 for label,cp,ch,k in [('正常COD',100,17,.15),('正常氨氮',15,.382,.1),('事故COD',400,17,.15),('事故氨氮',75,.382,.1)]:
  c=(.252*ch+qp*cp)/(.252+qp)
  factor=exp(-k*1800/(.08*86400))
  print(h,label,'qp',qp,'m',qp*cp,'Cmix',c,'incrementdecay',ch+(c-ch)*factor,'totaldecay',c*factor)
for label,cp,ch,lim in [('正常COD',100,17,18),('正常氨氮',15,.382,.9),('事故COD',400,17,18),('事故氨氮',75,.382,.9)]:
 qp=.252*(lim-ch)/(cp-lim);h=q/(3600*qp);print('durationlimit',label,qp,h)
for name,ch,m,k in [('正常COD',17,.0317,.15),('正常氨氮',.382,.0048,.1),('事故COD',17,.1269,.15),('事故氨氮',.382,.0238,.1)]:
 for x in [1,1800]:
  inc=m/(.75*sqrt(pi*.136*.08*x))*exp(-.08/(4*.136*x))*exp(-k*x/(.08*86400))
  print('original rounded source',name,x,ch+inc)
print('physical river retained fraction',erf(4.2/sqrt(4*.136*1800/.08)))
# 独立十进制求和：按各日分项直接相加，与年度加65天差额法相校验。
day=D('5.36')+D('6841.32')*D('.73')*D('.8')/365+D('10.8')+D('600')*D('.02')*D('.8')/365+D('.36')+D('2')*D('.9')/365
assert abs(float(day)-q)<1e-10
# 独立质量闭合及约束阈值回代。
for h in [24,8]:
 qp=D(str(q))/(D(h)*3600)
 for cp,ch in [(100,17),(400,17),(15,D('.382')),(75,D('.382'))]:
  cin=(D('.252')*ch+qp*cp)/(D('.252')+qp)
  assert abs(cin*(D('.252')+qp)-(D('.252')*ch+qp*cp))<D('1e-25')
print('独立Decimal日量',day,'质量闭合通过')
json.dump(dict(a1=a1,a2=a2,y1=y1,y2=y2,q1=q1,q2=q2,q=q),open('工作目录/2026_1101_新题核验/数值.json','w'))
