import math,json
from scipy.integrate import quad
Q,B,H,u,Ey,bg=51.37,238,3.7,.058335,.335,90
m=8000*2500/86400
x=6000
K=m/(H*math.sqrt(math.pi*Ey*u*x));d=4*Ey*x/u
base=lambda y:K*math.exp(-y*y/d)
finite=lambda y,n:K*sum(math.exp(-(y+2*j*B)**2/d) for j in range(-n,n+1))
r={"BHu":B*H*u,"远期g_s":m,"Lm_a0":(.11+.7*math.sqrt(.5-1.1*.5**2))*u*B*B/Ey,"近期500岸":bg+m/2/(H*math.sqrt(math.pi*Ey*u*500)),"远期500岸":bg+m/(H*math.sqrt(math.pi*Ey*u*500)),"6000E35":[bg+base(0),bg+base(B)],"E35闭合":H*u*quad(base,0,B)[0]/m}
for n in [1,2,3,4]:r['镜像'+str(n)]={'岸':bg+finite(0,n),'对岸':bg+finite(B,n),'闭合':H*u*quad(lambda y:finite(y,n),0,B)[0]/m}
for flow in [4000,8000]:
 source=flow*2500/86400;water=(flow+2000)/86400
 r[str(flow)+'混合']={'源项近似':bg+source/Q,'计水量':(bg*Q+source)/(Q+water)}
r['日量信用']=[2000*(60-50)/1000,2000*(8-5)/1000,2000*(1-.5)/1000]
r['近期净增']=[4000*.05-r['日量信用'][0],4000*.005-r['日量信用'][1],4000*.0005-r['日量信用'][2]]
r['接纳约束']=[r['日量信用'][i]/[.05,.005,.0005][i] for i in range(3)]
print(json.dumps(r,ensure_ascii=False,indent=2))
