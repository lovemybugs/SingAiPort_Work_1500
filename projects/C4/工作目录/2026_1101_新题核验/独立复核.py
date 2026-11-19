from decimal import Decimal as D, getcontext
getcontext().prec=35
# 与主脚本按年量加工作日差额的路径不同：直接按运行日分项及单位换算。
q=D('40')*D('145')/1000*D('.8')+D('20')*D('45')/1000*D('.8')+D('6841.32')*D('.73')*D('.8')/365+D('300')*D('45')/1000*D('.8')+D('600')*D('20')/1000*D('.8')/365+D('.36')+D('2')*D('.9')/365
expected=[D('2.48543020270107'),D('.8250439273492111'),D('11.578467529656205'),D('4.335869150111811')]
for (cp,ch,target),e in zip([(100,17,18),(15,D('.382'),D('.9')),(400,17,18),(75,D('.382'),D('.9'))],expected):
 lo,hi=D('.00001'),D(24)
 for _ in range(140):
  mid=(lo+hi)/2
  # 按“排放时段内总来水体积×浓度”核算而非速率，二分找临界时段。
  rv=D('.252')*3600*mid
  conc=(rv*ch+q*cp)/(rv+q)
  if conc>target:lo=mid
  else:hi=mid
 assert abs(hi-e)<D('1e-10')
 print('二分阈值',cp,ch,hi)
# 逐小时净水量更新，与闭式的积存/(能力-进水)对照。
remaining=q;hours=D(0)
while remaining>0:
 dt=min(D(1),remaining/(D(35)-q)*24)
 remaining+=q*dt/24-D(35)*dt/24
 hours+=dt
 if abs(remaining)<D('1e-25'):break
assert abs(hours/24-D('3.665015174609674'))<D('1e-10')
print('全厂逐小时消化天数',hours/24,'核验日水量',q)
# 承前分支保持质量守恒，安全余量结论不变。
for amount in [q,q+D('.04')]:
 for h in [8,24]:
  river=D('.252')*3600*h
  c=(river*17+amount*400)/(river+amount)
  assert (c>D(18))==(h==8)
print('独立复核通过')
