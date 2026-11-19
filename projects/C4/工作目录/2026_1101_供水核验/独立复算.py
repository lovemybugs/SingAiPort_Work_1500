from math import isclose
from decimal import Decimal as D
from pathlib import Path
import json
w=Path(__file__).parent
A=167530444.67;C=18807262.69;T=37288.99;Q=9522098.10;b=.7297;g=.03058;rd=.038;design=5.97
# 与首轮Decimal闭式计算独立：浮点逐项求和；二分搜索边界；反向回代。
def rev(n):return sum([C,A*g*(1-b),A*n*(1-b),A*rd*b,T])
def price(n,x):return rev(n)/Q*1.03*min(1,x/(design*.65))
def bisect(fn,target,lo,hi):
 for _ in range(90):
  mid=(lo+hi)/2
  if fn(mid)<target:lo=mid
  else:hi=mid
 return (lo+hi)/2
out={'returns':{},'prices':{},'n_thresholds':{},'x_thresholds':{}}
for n in [0,.04]:
 out['returns'][str(n)]=rev(n)
 out['prices'][str(n)]=price(n,2.9)
 for p in [2.06,2.12]:
  x=bisect(lambda x:price(n,x),p,0,design);assert abs(price(n,x)-p)<1e-10
  out['x_thresholds'][str((n,p))]=x
for p in [2.06,2.12]:
 n=bisect(lambda n:price(n,2.9),p,0,.04);assert abs(price(n,2.9)-p)<1e-10
 out['n_thresholds'][str(p)]=n*100
assert isclose(A,163590477.68+2412645.34+1527321.65,abs_tol=.01)
assert isclose(T,16546.33+10561.32+10181.34,abs_tol=.01)
for p in [2.06,2.12]:
 retail=p/1.03*703.84;oldretail=1274.28/1.03;other=1352.44-oldretail;total=retail+other
 deficit=1470+440+385-total
 assert isclose(deficit,942.56-(retail-oldretail),abs_tol=1e-9)
 out[str(p)]={'retail':retail,'other':other,'total':total,'delta':retail-oldretail,'deficit':deficit}
print(json.dumps(out,ensure_ascii=False,indent=2))
for Y,P in [(24874764.09,2.56),(26685785.60,2.75)]:
 print('表列隐含计价量',Y/P,'分母舍入区间',Y/(P+.005),Y/(P-.005))
print('分镇方案居民增支',[(q,p0,q*(p1-p0),q*(p2-p0)) for q,p0,p1,p2 in [(7,1.67,1.88,1.92),(8,1.2,1.68,1.72)]])
print('175统一诊断户月量',.175*4*365/12,'两镇增支',.175*4*365/12*.21,.175*4*365/12*.48)
(w/'独立复算.json').write_text(json.dumps(out,ensure_ascii=False,indent=2))
