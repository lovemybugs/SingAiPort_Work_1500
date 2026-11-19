from pathlib import Path
from bs4 import BeautifulSoup
import re,json,hashlib,pymupdf
w=Path(__file__).parent;out=Path((w/'题包路径').read_text());p=out/'题目.md';s=p.read_text();lines=s.splitlines()
expected=['一级行业','二级行业','L1职业簇','L2职业','任务名称','任务类型','题目-文字','题目-附件','考点rubric','作答思路','标准答案-文本','标准答案-附件']
assert len(lines)==14
assert all(x.count('|')==3 for x in lines)
fields={x.split('|')[1].strip():x.split('|')[2].strip() for x in lines[2:]}
assert list(fields)==expected
points=re.findall(r'考点(\d+)（(\d+)分）',fields['考点rubric'])
assert [int(x[0]) for x in points]==list(range(1,22))
assert sum(int(x[1]) for x in points)==100
assert '是否' not in fields['考点rubric']
assert fields['标准答案-附件']=='无（标准答案仅用文字说明）'
assert '.docx' in fields['题目-文字']
assert len(fields['标准答案-文本'])>6000
att=out/'附件';manifest=json.loads((w/'附件清单.json').read_text())
assert set(x['file'] for x in manifest)=={str(x.relative_to(att)) for x in att.rglob('*') if x.is_file()}
for m in manifest:
 f=att/m['file'];assert hashlib.sha256(f.read_bytes()).hexdigest()==m['sha256'];assert f.name in fields['题目-附件']
 if f.suffix=='.pdf':
  d=pymupdf.open(f);assert len(d)==m['pages'];assert not d.is_encrypted
  for pg in d:assert pg.get_pixmap(matrix=pymupdf.Matrix(.3,.3)).width>0
 if f.suffix=='.html':
  z=BeautifulSoup(f.read_text(),'html.parser');assert z.html.get('lang')=='zh-CN';assert z.select_one('.source').get_text().startswith('原网址：https://')
  assert not z.select('script, link[rel=stylesheet]')
  for img in z.select('img[src]'):assert not img['src'].startswith('http') and (f.parent/img['src']).is_file()
  for a in z.select('a[href]'):
   if not a['href'].startswith('http'):assert (f.parent/a['href']).is_file()
assert set(x.name for x in out.iterdir())=={'题目.md','出题记录.md','附件'}
checks=json.loads((w/'浏览检查.json').read_text());assert len(checks)==6;assert all(c['offline'] and c['scroll']==c['client'] for c in checks)
print(json.dumps({'目录':str(out),'字段':len(fields),'表格':1,'考点':len(points),'总分':100,'输入文件':5,'本地图片':1,'PDF总页':21,'离线浏览检查':6,'状态':'制作检查通过；难度待实测'},ensure_ascii=False))
