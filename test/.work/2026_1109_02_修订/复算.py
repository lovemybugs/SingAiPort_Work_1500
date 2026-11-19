from decimal import Decimal as D, ROUND_HALF_UP
from pathlib import Path
import json
out={}
for name,num,den in [('普陀','496.7','91.7'),('青浦','285.7','75.8')]:
 total=D(num)/D(den)*52*40
 fund=total*D('.9')
 bao=[fund,total*D('.05'),total*D('.05'),D(0)]
 low=[fund,total*D('.025'),total*D('.025'),total*D('.05')]
 assert abs(sum(bao)-total)<D('1e-20') and abs(sum(low)-total)<D('1e-20')
 out[name]={'总费':str(total.quantize(D('.01'),rounding=ROUND_HALF_UP)),'低保基金市区个人':[str(x.quantize(D('.01'),rounding=ROUND_HALF_UP)) for x in bao],'低收入基金市区个人':[str(x.quantize(D('.01'),rounding=ROUND_HALF_UP)) for x in low]}
ordinary=183443+57469;special=1812
amount=D(ordinary*160+special*200)/10000
assert ordinary+special==242724
assert amount==D('3890.832')
assert D('4044.820')-amount==D('153.988')
assert amount-D('242724')*160/10000==D('7.248')
out['评估费']={'合计万元':str(amount),'差额万元':'153.988','全按80%少算万元':'7.248'}
Path('.work/2026_1109_02_修订/复算结果.json').write_text(json.dumps(out,ensure_ascii=False,indent=2))
print(json.dumps(out,ensure_ascii=False))
