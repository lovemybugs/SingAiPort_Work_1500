from decimal import Decimal as D
import json
Ai=list(map(D,['70.20','13.46','5.46']));Ao=list(map(D,['46.80','8.97','3.64']));ui=list(map(D,['2','2.5','3']));uo=list(map(D,['1.5','2','2.5']));target=list(map(D,['65','9.75','3.25']))
I=[a/u for a,u in zip(Ai,ui)];O=[a/u for a,u in zip(Ao,uo)];T=[a+b for a,b in zip(I,O)]
# 公顷除以平方米/人，数值结果单位为万人
r={'I万人':I,'O万人':O,'T万人':T,'余量万人':[n-t for n,t in zip(T,target)],'I合计万人':sum(I),'T合计万人':sum(T),'室内全计比例%':100*sum(I)/sum(T),'p临界%':45*sum(T)/sum(I),'p趋30室内比%':30*sum(I)/sum(T),'逐类比例%':[100*i/n for i,n in zip(I,T)]}
# 独立守恒与整数人数复核
ints=[int((a*10000/u)) for a,u in zip(Ai,ui)];outints=[int(a*10000/u) for a,u in zip(Ao,uo)]
assert sum(ints)==423040 and sum(outints)==371410
assert sum(T)*10000==sum(ints)+sum(outints)
assert abs((D('45')*sum(T)/sum(I))/100*sum(I)/sum(T)-D('.45'))<D('1e-25')
for k,v in r.items():print(k,v)
json.dump(r,open('工作目录/本轮避难规划核验/复算结果.json','w'),default=str,ensure_ascii=False,indent=2)
