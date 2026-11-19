import itertools
STATES=[('基线',0,0,0),('差归大队',1,0,0),('差归石浦',0,1,0),('差归产业园',0,0,1)]
MASKS=list(itertools.product([0,1],repeat=3))
DEFAULT={'p1_money':3650,'p2_money':1680,'p1_people':125,'full_people':150,'old_fixed':400,'other_fixed':850,'price':85,'per_car':6,'retained_d':7,'retained_s':4,'retained_i':2,'gap':1}
GRADES=[['二级','二级','二级'],['一级','二级','二级'],['一级','一级','一级']]
def solve(p=None,grades=None):
 p={**DEFAULT,**(p or {})};grades=grades or GRADES
 out={'old':[],'new':[],'full':[],'combinations':[],'robust':[],'rearrange':[],'summary':[]}
 for h,(name,dd,ds,di) in enumerate(STATES):
  old=[]
  for j,(raw,dec,fix) in enumerate([(p['retained_d'],dd,p['old_fixed']),(p['retained_s'],ds,p['other_fixed'])]):
   retain=raw-dec*p['gap'];buy=max(5-retain,0);total=retain+buy;people=max(30,total*p['per_car']);cost=fix+buy*p['price']
   x={'state':name,'station':j,'retain':retain,'buy':buy,'total':total,'people':people,'fixed':fix,'cost':cost};old.append(x);out['old'].append(x)
 for k,gs in enumerate(grades):
  news=[]
  for j,g in enumerate(gs):
   cars=5 if g=='一级' else 2;lo=30 if g=='一级' else 15;people=max(lo,cars*p['per_car']);cost=p['other_fixed']+cars*p['price'];x={'scenario':k,'station':j,'grade':g,'cars':cars,'lower':lo,'people':people,'fixed':p['other_fixed'],'cost':cost};news.append(x);out['new'].append(x)
  for h,(name,*_) in enumerate(STATES):
   olds=out['old'][h*2:h*2+2];bc=sum(x['cost'] for x in olds);bp=sum(x['people'] for x in olds);fv=sum(x['total'] for x in olds)+sum(x['cars'] for x in news);fb=sum(x['buy'] for x in olds)+sum(x['cars'] for x in news);fc=bc+sum(x['cost'] for x in news);fp=bp+sum(x['people'] for x in news)
   out['full'].append({'scenario':k,'state':h,'old_cost':bc,'old_people':bp,'new_buy':sum(x['cars'] for x in news),'all_buy':fb,'all_cars':fv,'all_cost':fc,'all_people':fp,'extra_people':max(0,fp-p['full_people'])})
   rows=[]
   for m,bits in enumerate(MASKS):
    cost=bc+sum(bits[j]*news[j]['cost'] for j in range(3));people=bp+sum(bits[j]*news[j]['people'] for j in range(3));back=sum((1-bits[j])*news[j]['cost'] for j in range(3));feasible=cost<=p['p1_money'] and people<=p['p1_people'];score=2*sum(bits)+bits[0] if feasible else -1
    x={'scenario':k,'state':h,'mask':m,'bits':bits,'count':sum(bits),'cost':cost,'people':people,'back':back,'feasible':int(feasible),'score':score};rows.append(x);out['combinations'].append(x)
   best=max(x['score'] for x in rows)
   for x in rows:x['best']=x['feasible']==1 and x['score']==best
  rr=[]
  for m,bits in enumerate(MASKS):
   rows=[x for x in out['combinations'] if x['scenario']==k and x['mask']==m];cost=max(x['cost'] for x in rows);people=max(x['people'] for x in rows);back=rows[0]['back'];feasible=cost<=p['p1_money'] and people<=p['p1_people'];x={'scenario':k,'mask':m,'bits':bits,'count':sum(bits),'cost':cost,'people':people,'back':back,'full_cost':cost+back,'full_people':max(x['all_people'] for x in out['full'] if x['scenario']==k),'feasible':int(feasible),'score':2*sum(bits)+bits[0] if feasible else -1};rr.append(x);out['robust'].append(x)
  best=max(x['score'] for x in rr);n=best//2
  for x in rr:x['best']=x['feasible']==1 and x['score']==best
  ar=[]
  for x in rr:
   L=x['cost'];U=p['p1_money']+p['p2_money']-x['back'];feas=x['count']==n and x['people']<=p['p1_people'] and L<=U
   adjusted=max(L,min(p['p1_money'],U));delta=adjusted-p['p1_money'];y={'scenario':k,'mask':x['mask'],'bits':x['bits'],'count':x['count'],'L':L,'U':U,'people':x['people'],'back':x['back'],'feasible':int(feas),'priority':x['bits'][0] if feas else -1,'delta':delta if feas else 0,'abs':abs(delta) if feas else 10**12,'first_allowance':adjusted if feas else 0,'second_allowance':p['p1_money']+p['p2_money']-adjusted if feas else 0};ar.append(y);out['rearrange'].append(y)
  preferred=max(x['priority'] for x in ar);small=min(x['abs'] for x in ar if x['priority']==preferred)
  for x in ar:x['eligible_abs']=x['abs'] if x['feasible'] and x['priority']==preferred else 10**12;x['best']=x['feasible']==1 and x['priority']==preferred and x['abs']==small
  first=[x for x in rr if x['best']];second=[x for x in ar if x['best']]
  out['summary'].append({'scenario':k,'count':n,'first_masks':[x['mask'] for x in first],'second_masks':[x['mask'] for x in second],'delta':second[0]['delta'] if second else None,'first_allowance':second[0]['first_allowance'] if second else None,'second_allowance':second[0]['second_allowance'] if second else None,'full_cost':rr[0]['full_cost'],'full_people':rr[0]['full_people'],'extra_people':max(0,rr[0]['full_people']-p['full_people'])})
 return out
if __name__=='__main__':
 import json
 from pathlib import Path
 d=solve();Path(__file__).with_name('角色4独立计算.json').write_text(json.dumps(d,ensure_ascii=False,indent=2));print(json.dumps(d['summary'],ensure_ascii=False,indent=2))
