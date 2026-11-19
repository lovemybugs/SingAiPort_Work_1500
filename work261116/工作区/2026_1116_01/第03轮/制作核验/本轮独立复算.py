import math,json
from pathlib import Path
m=8000*2500/86400;B=238;u=.058335;h=3.7;E=.335;x=6000;bg=90;Q=51.37
A=m/(h*math.sqrt(math.pi*E*u*x));s=math.sqrt(u/(4*E*x))
def img(y,N):return bg+A*sum(math.exp(-(s*(y-2*n*B))**2) for n in range(-N,N+1))
def cosine(y):return bg+m/(u*h*B)*(1+2*sum(math.exp(-E*x*(n*math.pi/B)**2/u)*math.cos(n*math.pi*y/B) for n in range(1,21)))
r={'近场':[bg+m/2/(h*math.sqrt(math.pi*E*u*500)),bg+m/(h*math.sqrt(math.pi*E*u*500))], '混合长度':(.11+.7*math.sqrt(.5-1.1*.5**2))*u*B*B/E,'原式远场':[img(0,0),img(B,0)],'闭合':{},'有限宽':{}}
for N in [0,1,3,4,5]:
 r['闭合'][str(N)]=sum(math.erf((B-2*n*B)*s)-math.erf(-2*n*B*s) for n in range(-N,N+1))
 r['有限宽'][str(N)]=[img(0,N),img(B,N)]
r['余弦独立解']=[cosine(0),cosine(B)];r['余弦与镜像最大差']=max(abs(cosine(y)-img(y,5)) for y in range(239))
r['完全混合']=[{'Q厂':flow,'忽略出水':bg+flow*2500/86400/Q,'计共同水量':(bg*Q+flow*2500/86400)/(Q+(flow+2000)/86400)} for flow in [4000,8000]]
r['日量']=[{'因子':p,'削减':2000*(cb-ca)/1000,'新增':4000*ca/1000,'净增':4000*ca/1000-2000*(cb-ca)/1000,'接纳':2000*(cb-ca)/ca} for p,cb,ca in [('COD',60,50),('氨氮',8,5),('TP',1,.5)]]
Path(__file__).with_name('角色3复算结果.json').write_text(json.dumps(r,ensure_ascii=False,indent=2));print(json.dumps(r,ensure_ascii=False,indent=2))
