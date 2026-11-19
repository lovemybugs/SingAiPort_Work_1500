from pathlib import Path
from bs4 import BeautifulSoup
import re,json,hashlib
w=Path(__file__).parent;att=Path((w/'题包路径').read_text())/'附件'
norm=lambda t:re.sub(r'\s+','',t)
for fn,raw,selector in [('03_公开征求意见公告.html','公告原网页.html','.tpl-content .view'),('04_广东省城镇供水价格管理实施办法.html','省价格原网页.html','.zw'),('05_广东省城镇供水定价成本监审办法.html','省成本原网页.html','.zw')]:
 f=att/fn;s=BeautifulSoup(f.read_text(),'html.parser');sec=s.section
 source=BeautifulSoup((w/raw).read_text(),'html.parser').select_one(selector);text=norm(source.get_text())
 if fn.startswith(('04','05')):
  ps=sec.select('p')[:3];assert norm(''.join(p.get_text() for p in ps))==norm(s.h1.get_text())
  for p in ps:p.decompose()
  assert norm(s.h1.get_text()+sec.get_text())==text
 else:assert norm(sec.get_text())==text
 for p in list(sec.select('p')):
  if not p.get_text(strip=True) and not p.find('img'):p.decompose()
 f.write_text(str(s))
manifest=json.loads((w/'附件清单.json').read_text())
for m in manifest:
 p=att/m['file'];m['sha256']=hashlib.sha256(p.read_bytes()).hexdigest();m['bytes']=p.stat().st_size
(w/'附件清单.json').write_text(json.dumps(manifest,ensure_ascii=False,indent=2))
print('正文校验通过；仅去除重复标题及空段')
