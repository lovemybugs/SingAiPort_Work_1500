from decimal import Decimal as D
BASE = [D(x) for x in ('9586.72','8532.22','6062.87','10252.82','8667.59')]
LOSS = D(1000000)*280*D('.1902')/D('1.13')/10000
SAVING = (D('39515.398254')-D('37836.05'))*D('.65')
for name in ('A','B','C'):
    flow=[]
    for i,v in enumerate(BASE):
        loss = LOSS if name!='A' and i>=3 else D(0)
        saving = (SAVING+loss*D('.65')) if name=='C' and i>=1 else D(0)
        flow.append(v-loss+saving)
    total=D(920);limits=[]
    for i,v in enumerate(flow):
        total+=v;limits.append(total/(i+1))
    threshold=min(limits)
    balance=D(2920);balances=[]
    for v in flow:
        balance+=v-threshold;balances.append(balance)
    print(name,'flow=',flow,'limits=',limits,'D=',threshold,'binding=',2026+limits.index(threshold),'balances=',balances)
print('Loss=',LOSS,'Saving before loss=',SAVING,'Saving after loss=',SAVING+LOSS*D('.65'))
