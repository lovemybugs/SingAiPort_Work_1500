from fractions import Fraction
import json

# Money in 0.01 wan yuan. Olympic slots: 15 days x 1 additional hour.
XC = [10,20,10,20]
HC = [240,360,240,360]
CX = [10,8,12,9]
CZ = [18,15,24,21]

def opts(q, hc=None):
    return [(x,z,CX[q]*x+CZ[q]*z+30*(x>0)+20*(z>0))
            for x in range(XC[q]+1) for z in range(19)
            if 8*x+15*z <= (HC[q] if hc is None else hc)]

def solve(cash, prefix=(), caps=None):
    c0=sum(CX[q]*x+CZ[q]*z+30*(x>0)+20*(z>0) for q,(x,z) in enumerate(prefix))
    states={(sum(x for x,z in prefix),sum(z for x,z in prefix)):(c0,tuple(prefix),1)}
    for q in range(len(prefix),4):
        new={}
        choices=opts(q, None if caps is None else caps[q])
        for (sx,sz),(sc,path,count) in states.items():
            for x,z,c in choices:
                nc=sc+c
                if nc>cash[q]: continue
                key=(sx+x,sz+z)
                if key not in new or nc<new[key][0]:
                    new[key]=(nc,path+((x,z),),count)
                elif nc==new[key][0]:
                    oc,op,on=new[key]
                    new[key]=(oc, min(op,path+((x,z),)),on+count)
        states=new
    ranked=[]
    for (x,z),(cost,path,n) in states.items():
        if x<30: continue
        t=min(Fraction(x,60),Fraction(z,72))
        ranked.append(((-t,cost,8*x+15*z),x,z,path,n))
    if not ranked: return None
    ranked.sort()
    best=ranked[0][0]
    matches=[r for r in ranked if r[0]==best]
    return {'objective': [str(-best[0]),best[1],best[2]],'solutions':matches,'states':states}

def report(label,result):
    if result is None: print(label,None); return
    print(label, result['objective'])
    for _,x,z,path,n in result['solutions']:
        print(' totals',x,z,'hours',15*z,'path',path,'ties',n)
        costs=[CX[q]*a+CZ[q]*b+30*(a>0)+20*(b>0) for q,(a,b) in enumerate(path)]
        print('costs',costs,'hours',[8*a+15*b for a,b in path])

if __name__=='__main__':
    base=solve([315,630,945,1260]); report('BASE',base)
    full=solve([981,1296,1611,1926]); report('FULL_EARLY',full)
    for _,x,z,path,n in base['solutions']:
        late=solve([315,630,1611,1926],prefix=path[:2]); report('LATE',late)
    # Capacity-only best, costs retained as second objective
    report('CAPACITY',solve([10000]*4))
