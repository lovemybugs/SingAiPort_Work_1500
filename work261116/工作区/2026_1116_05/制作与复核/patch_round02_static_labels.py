from pathlib import Path
from zipfile import ZipFile,ZIP_DEFLATED
from hashlib import sha256
import json
b=Path('/root/Work/work261116/工作区/2026_1116_05');p=b/'第02轮/标准答案附件/D包粮食候选方案签发表.xlsx'
old1='签发结果解释';new1='题设原值说明（非实时结果）'
old2='黄色格为主表与变更表输入；其他表自动引用。品名决定实际分类，登记类别仅供纠正比对。非定量属性与给定包重分别记录。更改一次主属性即传导目标、路径、选择与汇总。'
new2='黄色格为主表与变更表输入；计算结果自动引用。品名决定实际分类，登记类别仅供纠正比对。非定量属性与给定包重分别记录。更改主属性即传导目标、路径、选择与数值汇总。签发汇总M列及最优性证明为题设原值说明；改参后以实时结果为准。'
with ZipFile(p) as z: data={n:z.read(n) for n in z.namelist()}
original=data.copy();changes=[]
for n,old,new in [('xl/worksheets/sheet1.xml',old2,new2),('xl/worksheets/sheet13.xml',old1,new1)]:
 s=data[n].decode();assert old in s;s=s.replace(old,new,1);data[n]=s.encode();changes.append(n)
tmp=p.with_suffix('.tmp')
with ZipFile(tmp,'w',ZIP_DEFLATED) as z:
 for n,v in data.items():z.writestr(n,v)
tmp.replace(p)
assert [n for n in data if data[n]!=original[n]]==changes
script=b/'制作与复核/build_round02.py';s=script.read_text();assert old1 in s and old2 in s;script.write_text(s.replace(old1,new1).replace(old2,new2))
d={'sha256':sha256(p.read_bytes()).hexdigest(),'changed_parts':changes,'change':'仅原值说明表头及使用说明澄清；全部公式和缓存原样保留','changed_cells':['签发说明!B3','签发汇总!M1']}
(b/'制作与复核/第02轮原值说明澄清.json').write_text(json.dumps(d,ensure_ascii=False,indent=2));print(json.dumps(d,ensure_ascii=False,indent=2))
