from pathlib import Path
from openpyxl import load_workbook
from datetime import datetime
import json,math
b=Path('/root/Work/work261116/工作区/2026_1116_05')
f=b/'制作与复核/重算/D包粮食抽检执行附表.xlsx'
w=load_workbook(f,data_only=True);wf=load_workbook(f,data_only=False)
errors=[(s.title,c.coordinate,c.value) for s in w for row in s for c in row if c.data_type=='e'];assert not errors,errors[:10]
cases={r[0]:r for r in list(w['样品属性'].values)[1:]}
def tri_all(terms):
 if False in terms:return '不适用'
 if None in terms:return '待补属性'
 return '执行'
def bv(v):return True if v=='是' else False if v=='否' else None
def dt(v,limit):return v>=limit if isinstance(v,datetime) else None
def calc(a,it,cond):
 f,g,h,i,j,k,l,m,n,o=a[5:15]
 mode=False if o=='无包装' or o=='大包分装' and n in ['流通','餐饮'] else None if o in ['未知',None] or o=='大包分装' and n in ['未知',None] else True
 if cond.startswith('本表'):return '执行'
 if cond.startswith('含玉米'):return tri_all([bv(f)])
 if cond.startswith('抽样日'):
  ts=[dt(a[4],datetime(2024,3,6))]
  if '色泽' in cond:ts+=[bv(g)]
  return tri_all(ts)
 if cond.startswith('生产日'):return tri_all([dt(a[3],datetime(2023,6,30)),bv(h)])
 if cond.startswith('限燕麦片'):return tri_all([None if i in ['未知',None] else i in ['燕麦片','豆粉']])
 if cond.startswith('明示菌落'):return tri_all([bv(j),mode])
 if cond.startswith('明示大肠'):return tri_all([bv(k),mode])
 if cond.startswith('非定量'):return tri_all([bv(l),bv(m),None if n in ['未知',None] else n!='餐饮',mode])
 raise ValueError(cond)
for r in list(w['检项判定'].values)[1:]:
 expected=calc(cases[r[0]],r[2],r[4]);assert expected==r[3],(r,expected)
expected=json.loads((b/'制作与复核/独立计算.json').read_text())
for row in list(w['情景汇总'].values)[1:]:
 assert all(abs(a-b)<1e-7 for a,b in zip(row[1:5],expected[row[0]])),row
# 整数枚举复核55逐类模型，用实际输出量阈值及每类硬下界。
for row in list(w['情景测算'].values)[1:]:
 if row[4]!='完整包装':continue
 label,c,bs,corn,form,sp,mn,n0,ratio,n,total,ins,backup=row[:13]
 hard=1 if c in ['小麦粉','大米','谷物加工品','玉米粉（片、渣）'] or corn=='是' and c in ['挂面','其他谷物粉类制成品'] else .6 if c in ['生湿面制品','米粉制品'] else 0
 feasible=[]
 for candidate in range(1,101):
  br=.25 if n0==8 and candidate==8 else .5
  if candidate<n0 or abs(candidate*br-round(candidate*br))>1e-9:continue
  if candidate*sp+1e-9<mn or candidate*sp*br+1e-9<hard:continue
  feasible.append(candidate)
 assert n==min(feasible),(row,min(feasible))
 assert abs(ins+backup-total)<1e-7
print('PASS: 578条件项目、55逐类情景、五汇总、零公式错误。')
print('formula count',sum(c.data_type=='f' for s in wf for row in s for c in row))
print('actual cell font families',set(c.font.name for s in wf for row in s for c in row if c.value is not None))
# 动态修改副本，不改交付基准。
mut=load_workbook(b/'第01轮/标准答案附件/D包粮食抽检执行附表.xlsx')
s=mut['情景测算'];s['F10']=.15;s['F11']=.2;s['F34']=.2
# 样量模型: 发酵年度行Y09规格.15；米粉制品Y10规格.2；玉米路由R05规格.2
for row in mut['样品属性']:
 if row[0].value=='Y09':row[15].value=.15
 if row[0].value=='Y10':row[15].value=.2
 if row[0].value=='R05':row[15].value=.2
 # 独立验证日期与来源修改即传递
 if row[0].value=='G01':row[4].value=datetime(2024,3,6)
 if row[0].value=='RMS4':row[17].value=5
mut.save(b/'制作与复核/变更输入验证.xlsx')
