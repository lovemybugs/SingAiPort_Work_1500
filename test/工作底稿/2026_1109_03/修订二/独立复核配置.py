from fractions import Fraction
from functools import lru_cache
XCAP=[10,20,10,20]
RCAP=[240,360,240,360]
CX=[10,8,12,9]
CZ=[18,15,24,21]

def cost(q,x,z): return CX[q]*x+CZ[q]*z+30*(x>0)+20*(z>0)
def options(q):
    return [(x,z,cost(q,x,z)) for x in range(XCAP[q]+1) for z in range(19) if 8*x+15*z<=RCAP[q]]

def solve(funds, prefix=()):
    # For each cumulative (x,z), retaining only minimum cost is valid: future
    # choices depend only on quarter and accumulated spend; a cheaper state
    # always weakly expands future cash feasibility.
    states={(sum(p[0] for p in prefix),sum(p[1] for p in prefix)):(sum(cost(q,*p) for q,p in enumerate(prefix)),1,tuple(prefix))}
    history=[states]
    for q in range(len(prefix),4):
        nxt={}
        for (sx,sz),(spent,count,path) in states.items():
            for x,z,c in options(q):
                nc=spent+c
                if nc>funds[q]: continue
                key=(sx+x,sz+z)
                if key not in nxt or nc<nxt[key][0]: nxt[key]=(nc,count,path+((x,z),))
                elif nc==nxt[key][0]:
                    prev=nxt[key]; nxt[key]=(nc,prev[1]+count,prev[2])
        states=nxt;history.append(states)
    feasible=[(min(Fraction(x,60),Fraction(z,72)),-v[0],-(8*x+15*z),(x,z),v) for (x,z),v in states.items() if x>=30]
    bestkey=max(r[:3] for r in feasible)
    winners=[r for r in feasible if r[:3]==bestkey]
    first_two=[r for r in feasible if r[:2]==bestkey[:2]]
    assert sum(r[4][1] for r in first_two)==1, 'First two criteria not unique'
    def allpaths(q,sx,sz,spent):
        if q==len(prefix):
            if (sx,sz)==(sum(p[0] for p in prefix),sum(p[1] for p in prefix)) and spent==sum(cost(j,*p) for j,p in enumerate(prefix)): yield tuple(prefix)
            return
        old=history[q-1-len(prefix)]
        for x,z,c in options(q-1):
            k=(sx-x,sz-z)
            if k in old and old[k][0]+c==spent:
                for prev in allpaths(q-1,*k,spent-c): yield prev+((x,z),)
    result=[]
    for r in winners:
        result.extend(allpaths(4,*r[3],r[4][0]))
    print('FUNDS',funds,'PREFIX',prefix,'BEST',bestkey,'WINNERS',[(r[3],r[4][:2]) for r in winners], 'PATHCOUNT',len(result))
    for path in result[:30]:
        spent=0; rows=[]
        for q,(x,z) in enumerate(path):
            c=cost(q,x,z);spent+=c
            rows.append((x,z,c,8*x+15*z,funds[q]-spent))
        print(rows)
    # Best achievable score and cost lower bound by score tier, full-year feasibility.
    scores=sorted(set(r[0] for r in feasible),reverse=True)[:5]
    print('TOP_SCORE_TIERS',[(str(s),min(-r[1] for r in feasible if r[0]==s)) for s in scores])
    return result,winners

if __name__=='__main__':
    base,_=solve([315,630,945,1260])
    solve([981,1296,1611,1926])
    prefixes=sorted(set(p[:2] for p in base))
    print('BASE_PREFIXES',prefixes)
    for pre in prefixes: solve([315,630,1611,1926],pre)
    print('FULL',[(XCAP[q],18,cost(q,XCAP[q],18),8*XCAP[q]+270,8*XCAP[q]+270-RCAP[q]) for q in range(4)])

    print('CONTROL_C')
    solve([1260]*4)

    def threshold_min_cost(funds, min_x, min_z):
        states={(0,0):(0,())}
        for q in range(4):
            nxt={}
            for (sx,sz),(spent,path) in states.items():
                for x,z,c in options(q):
                    nc=spent+c
                    if nc>funds[q]:continue
                    k=(sx+x,sz+z)
                    if k not in nxt or nc<nxt[k][0]:nxt[k]=(nc,path+((x,z),))
            states=nxt
        return min((v[0],x,z,v[1]) for (x,z),v in states.items() if x>=min_x and z>=min_z)

    print('BASE_NEXT_THRESHOLD',threshold_min_cost([315,630,945,99999],36,44))
    print('C_NEXT_THRESHOLD',threshold_min_cost([99999]*4,37,45))
