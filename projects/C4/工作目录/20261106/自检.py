from pathlib import Path
from decimal import Decimal as D
import re,hashlib,json
import pymupdf as fitz
p=Path('题目收集/2026_1106_02');s=(p/'题目.md').read_text();lines=s.splitlines()
assert len(lines)==14
assert all(x.startswith('|') and x.endswith('|') and x.count('|')==3 for x in lines)
fields=[x.split('|')[1].strip() for x in lines[2:]]
assert fields==['一级行业','二级行业','L1职业簇','L2职业','任务名称','任务类型','题目-文字','题目-附件','考点rubric','作答思路','标准答案-文本','标准答案-附件']
rubric=lines[10];scores=re.findall(r'考点\d+（(\d+)分）',rubric);assert len(scores)==20 and sum(map(int,scores))==100
assert '是否' not in rubric
pdfs=list((p/'附件').glob('*'));assert len(pdfs)==2
metadata=[]
for q in sorted(pdfs):
 b=q.read_bytes();assert b.startswith(b'%PDF-') and b'%%EOF' in b[-100:]
 d=fitz.open(q);assert not d.is_repaired and not d.is_encrypted
 for page in d:
  pix=page.get_pixmap(matrix=fitz.Matrix(.35,.35));assert pix.width>0 and pix.height>0
  assert page.get_text().strip()
 metadata.append({'文件':q.name,'字节':len(b),'页数':len(d),'SHA256':hashlib.sha256(b).hexdigest(),'全页渲染':'成功'})
# 独立从完整原件抽取金额，使用整数分汇总；与人工转录的Decimal计算路径分离。
t=Path('工作目录/20261106/完整报告.txt').read_text().split('\f')[10]
rows=re.findall(r'(\d+)\s+([\d,]+\.\d{2})\s*$',t,re.M)
assert len(rows)==29
bs=[int(a)*100 for a,b in rows[:-1]];ds=[int(D(b.replace(',',''))*100) for a,b in rows[:-1]]
assert sum(bs)==4460935000 and sum(ds)==4376974051
rem=[a-b for a,b in zip(bs,ds)];assert sum(rem)==sum(bs)-sum(ds)==83960949
assert sum(sorted(rem,reverse=True)[:3])==74243906
# 独立区间及得分勾稽
assert not any(D('94.345')<=D(n)*100/417<D('94.355') for n in range(418))
assert D(10)+D('21.8')+(9+D('13.8')+3+8+5)+23==D('93.6')
assert D('93.8')-(1-D(200)/250)==D('93.6')
print(json.dumps(metadata,ensure_ascii=False,indent=2));print('单表十二字段、二元100分、附件结构、整数分汇总及诊断勾稽通过。')
Path('工作目录/20261106/核验结果.json').write_text(json.dumps(metadata,ensure_ascii=False,indent=2))
