import math
from scipy.integrate import quad
B,h,u,E,Q=238.,3.7,.058335,.335,51.37
m=8000*2500/86400
for x in [500,1500,3270.889,6000]:
 def base(y):return m/(h*math.sqrt(math.pi*E*u*x))*math.exp(-u*y*y/(4*E*x))
 def finite(y):return sum(base(y-2*n*B) for n in [-1,0,1])
 print(x,{'E35近岸':90+base(0),'E37近岸':90+finite(0),'E35对岸':90+base(B),'E37对岸':90+finite(B),'质量保留':quad(base,0,B)[0]*h*u/m,'E37质量保留':quad(finite,0,B)[0]*h*u/m,'E37均值':90+quad(finite,0,B)[0]/B})
print('mean source',90+m/Q,'mean exact', (90*Q+m)/(Q+10000/86400))
