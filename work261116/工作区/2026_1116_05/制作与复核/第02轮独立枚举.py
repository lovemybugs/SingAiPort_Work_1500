"""角色4：由第二轮候选表独立构造目标—路径—配额；每类穷举所有候选/路径组合。单位g。"""
from copy import deepcopy
from itertools import product
from datetime import date
from pathlib import Path
import json
B=Path('/root/Work/work261116/工作区/2026_1116_05/制作与复核')
CATS=['小麦粉','大米','挂面','谷物加工品','玉米粉（片、渣）','米粉','其他谷物碾磨加工品','生湿面制品','发酵面制品','米粉制品','其他谷物粉类制成品']
QUOTA=dict(zip(CATS,[6,6,5,5,5,5,5,5,3,2,2])) # 独立核采购PDF8
MIN_N=dict(zip(CATS,[2,2,2,2,2,2,2,4,8,8,8]))
MIN_M=dict(zip(CATS,[3000,3000,500,3000,3000,1000,1000,1200,1600,2400,1600]))
MICRO=['菌落总数','大肠菌群','沙门氏菌','金黄色葡萄球菌']
BASE={
'小麦粉':['镉','苯并[a]芘','玉米赤霉烯酮','脱氧雪腐镰刀菌烯醇','赭曲霉毒素A','黄曲霉毒素B1','偶氮甲酰胺','过氧化苯甲酰'],
'大米':['铅','镉','无机砷','苯并[a]芘','黄曲霉毒素B1','赭曲霉毒素A'],
'挂面':['铅','脱氢乙酸及其钠盐'],
'谷物加工品':['铅','镉','黄曲霉毒素B1','赭曲霉毒素A'],
'玉米粉（片、渣）':['苯并[a]芘','黄曲霉毒素B1','赭曲霉毒素A','玉米赤霉烯酮','脱氧雪腐镰刀菌烯醇'],
'米粉':['铅'],'其他谷物碾磨加工品':['铅','铬'],
'生湿面制品':['铅','苯甲酸及其钠盐','山梨酸及其钾盐','脱氢乙酸及其钠盐','二氧化硫残留量'],
'发酵面制品':['苯甲酸及其钠盐','山梨酸及其钾盐','脱氢乙酸及其钠盐','糖精钠'],
'米粉制品':['苯甲酸及其钠盐','山梨酸及其钾盐','脱氢乙酸及其钠盐','二氧化硫残留量'],
'其他谷物粉类制成品':['苯甲酸及其钠盐','山梨酸及其钾盐','脱氢乙酸及其钠盐']}
GROUPS=[]
def full(g,cap=100):return dict(mode='完整包装',g=g,cap=cap)
def prod(src,parts,g):return dict(mode='生产大包分装',source=src,parts=parts,g=g)
def flow(av):return dict(mode='流通大包分装',source=1,available=av)
def unpack(av):return dict(mode='无包装',available=av)
def group(id,n,cat,paths,**props):GROUPS.append(dict(id=id,n=n,cat=cat,paths=paths,**props))
group('P01',6,'小麦粉',[full(1500)])
group('P02',6,'谷物加工品',[full(2000)],name='黑米',registered='大米')
group('P03',4,'大米',[full(1500)],name='糙米')
group('P04',4,'谷物加工品',[full(1500)],name='小米')
group('P05',5,'挂面',[full(250,7),unpack(3000)],corn=True,sample='2024-03-06',color=True)
group('P06',5,'玉米粉（片、渣）',[full(1500)])
group('P07',5,'米粉',[full(500)],name='汤圆粉',produced='2023-06-29',rice=None,sample='2024-03-06')
group('P08',5,'其他谷物碾磨加工品',[full(400),flow(2000)],variety='燕麦片',ready=None)
group('P09a',3,'生湿面制品',[full(300)],sample='2024-03-06',color=True)
group('P09b',2,'生湿面制品',[full(300)],sample=None,color=True,produced='2024-03-01')
group('P10a',1,'发酵面制品',[prod(5,8,200),flow(1000)],nonquant=True,ready=True,limits=True,sample='2024-03-06',color=False,micro_sampling=5)
group('P10b',2,'发酵面制品',[prod(4,8,200),flow(1000)],nonquant=True,ready=True,limits=True,sample=None,color=False,micro_sampling=5)
group('P10c',2,'发酵面制品',[flow(1000)],nonquant=False,ready=True,limits=False,sample='2024-03-06',color=False)
group('P11',2,'米粉制品',[full(150,8),prod(5,8,300),flow(1200)],nonquant=True,ready=True,limits=True,micro_sampling=5)
group('P12',2,'其他谷物粉类制成品',[full(500,8),prod(5,8,500),flow(2000)],corn=True,nonquant=True,ready=True,limits=True,micro_sampling=5)
def AND(*args):return False if False in args else None if None in args else True
def after(s,d):return s>=d if s is not None else None
def targets(g):
 c=g['cat'];states={it:True for it in BASE[c]}
 if c in ['挂面','其他谷物粉类制成品']:states['黄曲霉毒素B1']=g.get('corn')
 if c in ['挂面','生湿面制品','发酵面制品']:states['合成着色剂' if c!='生湿面制品' else '柠檬黄']=AND(after(g.get('sample'),'2024-03-06'),g.get('color'))
 if c=='米粉':
  for it in ['镉','总汞','无机砷','苯并[a]芘']:states[it]=AND(after(g.get('produced'),'2023-06-30'),g.get('rice'))
 if c=='其他谷物碾磨加工品':states['赭曲霉毒素A']=g.get('variety') in ['燕麦片','豆粉'] if g.get('variety') is not None else None
 if c=='发酵面制品':
  for it in ['甜蜜素','安赛蜜']:states[it]=after(g.get('sample'),'2024-03-06')
 if c in CATS[-3:]:
  for it in MICRO[:2]:states[it]=g.get('limits')
  # 本候选提供的环节为生产/流通，并无餐饮途径；完整包装参考目标按非餐饮处理。
  for it in MICRO[2:]:states[it]=AND(g.get('nonquant'),g.get('ready'))
 return states
def minimum(g,p):
 c=g['cat'];mn=MIN_N[c];mm=MIN_M[c]
 if g.get('corn') and c=='挂面':mm=2000
 if g.get('corn') and c==CATS[-1]:mm=4000
 hard=1000 if c in [CATS[0],CATS[1],CATS[3],CATS[4]] or g.get('corn') and c in ['挂面',CATS[-1]] else 600 if c in ['生湿面制品','米粉制品'] else 0
 mode=p['mode'];states=targets(g);needmicro=any(states.get(it) is True for it in MICRO)
 # 先计算路径自身的量，不用路径排除改写目标。
 failures=[];route=[]
 if mode=='完整包装':
  for n in range(1,p['cap']+1):
   if n<mn:continue
   den=4 if c in CATS[-3:] and n==8 else 2
   if n%den:continue
   m=n*p['g'];back=m//den
   if m>=mm and back>=hard:route=[dict(n=n,mass=m,test=m-back,backup=back)];break
  if not route:failures.append('可用完整包装不足以满足包数/总量/备量及整包分配')
 elif mode=='生产大包分装':
  m=p['parts']*p['g'];den=4 if c in CATS[-3:] and p['parts']==8 else 2;back=m//den
  if p['parts']<8 or p['g']<(300 if c=='米粉制品' else 500 if c==CATS[-1] and g.get('corn') else 200) or m<mm or back<hard:failures.append('生产分装份数/份量/备量不足')
  if needmicro and p['source']<5:failures.append('目标微生物二级/三级采样原大包来源少于5')
  route=[dict(n=p['parts'],mass=m,test=m-back,backup=back)]
 else:
  m=mm
  if c in ['发酵面制品',CATS[-1]]:m=2000 if c==CATS[-1] and g.get('corn') else 500
  if c=='米粉制品':m=1200
  if p['available']<m or m//2<hard:failures.append('可用连续样量不足')
  if needmicro:failures.append('该途径排除微生物，不能覆盖预定目标')
  route=[dict(n=None,mass=m,test=m//2,backup=m//2)]
 unresolved=[it for it,x in states.items() if x is None]
 # 保留已知不合规及待补两维，不因待补覆盖已知失败。
 status='不符合路径条件' if failures else '待补目标属性' if unresolved else '可签发'
 return dict(mode=mode,status=status,failures=failures,unresolved=unresolved,measurement=route[0] if route else None)
def solve(label):
 groups=deepcopy(GROUPS)
 for g in groups:
  if label=='S1' and g['id']=='P09b':g['sample']='2024-03-06'
  if label in ['S2','S2+S3'] and g['id']=='P10b':g['sample']='2024-03-06';g['paths'][0]['source']=5
  if label in ['S3','S2+S3'] and g['id']=='P10c':g['nonquant']=True;g['limits']=True
 path_reports={};bycat={c:[] for c in CATS};elig=0
 for g in groups:
  reports=[minimum(g,p) for p in g['paths']];path_reports[g['id']]=dict(category=g['cat'],targets=targets(g),paths=reports)
  choices=[r for r in reports if r['status']=='可签发'];elig+=g['n']*bool(choices)
  for k in range(1,g['n']+1):
   opts=[None]+[dict(candidate=f'{g["id"]}-{k}',group=g['id'],mode=r['mode'],**r['measurement']) for r in choices]
   bycat[g['cat']].append(opts)
 results={};globalplans=[[]]
 for c,rows in bycat.items():
  bestkey=None;best=[];feasible_count=0
  for combination in product(*rows):
   selected=[x for x in combination if x];n=len(selected)
   if n>QUOTA[c]:continue
   feasible_count+=1;m=sum(x['mass'] for x in selected);key=(-n,m)
   if bestkey is None or key<bestkey:bestkey=key;best=[selected]
   elif key==bestkey:best.append(selected)
  n=-bestkey[0];m=bestkey[1]
  # 同质量并列方案的检备是否唯一，独立计算集合。
  tests=sorted({sum(x['test'] for x in xs) for xs in best});backs=sorted({sum(x['backup'] for x in xs) for xs in best})
  results[c]=dict(quota=QUOTA[c],eligible=sum(len(x)>1 for x in rows),selected=n,gap=QUOTA[c]-n,mass_g=m,test_g=tests,backup_g=backs,optimal_assignments=best,optimal_count=len(best),enumerated_feasible=feasible_count)
  globalplans=[old+new for old in globalplans for new in best]
 summary=dict(label=label,candidate_total=sum(g['n'] for g in groups),eligible_candidates=elig,selected=sum(v['selected'] for v in results.values()),gap=sum(v['gap'] for v in results.values()),mass_g=sum(v['mass_g'] for v in results.values()),test_g=sorted({sum(x['test'] for x in xs) for xs in globalplans}),backup_g=sorted({sum(x['backup'] for x in xs) for xs in globalplans}),optimal_count=len(globalplans))
 assert all(sum(x['mass'] for x in xs)==summary['mass_g'] for xs in globalplans)
 assert all(len(xs)==summary['selected'] for xs in globalplans)
 assert all(sum(x['test']+x['backup'] for x in xs)==summary['mass_g'] for xs in globalplans)
 return dict(summary=summary,path_reports=path_reports,categories=results,all_global_optimal_assignments=globalplans)
out={s:solve(s) for s in ['原候选','S1','S2','S3','S2+S3']}
(B/'第02轮独立枚举结果.json').write_text(json.dumps(out,ensure_ascii=False,indent=2))
for s,v in out.items():print(v['summary'])
