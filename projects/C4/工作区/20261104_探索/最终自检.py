from pathlib import Path
import re,hashlib
from bs4 import BeautifulSoup
w=Path('/workspace/C4/工作区/20261104_探索');p=Path((w/'本题路径').read_text());s=(p/'题目.md').read_text();lines=s.splitlines()
expected=['一级行业','二级行业','L1职业簇','L2职业','任务名称','任务类型','题目-文字','题目-附件','考点rubric','作答思路','标准答案-文本','标准答案-附件']
assert len(lines)==14
assert all(x.startswith('|') and x.endswith('|') and x.count('|')==3 for x in lines)
fields={}
for line in lines[2:]:
 _,key,value,_=line.split('|');fields[key.strip()]=value.strip()
assert list(fields)==expected
points=list(map(int,re.findall(r'【(\d+)分】',fields['考点rubric'])));assert len(points)==25 and sum(points)==100
assert fields['标准答案-附件']=='无（标准答案仅用文字说明）'
assert '只提交一份Word文档（.docx）'in fields['题目-文字']
assert len(fields['标准答案-文本'])>8000
files=list((p/'附件').iterdir());assert len(files)==2
for f in files:assert f.name in fields['题目-附件'];assert f.suffix in ['.html','.pdf']
assert {f.name for f in p.iterdir()}=={'题目.md','出题记录.md','附件'}
html=BeautifulSoup(next((p/'附件').glob('*.html')).read_text(),'html.parser')
assert len(html.select('.source'))==1 and html.select_one('.source').get_text().startswith('原网址：')
assert not html.select('script,link,img')
assert html.find('html')['lang']=='zh-CN'
record=(p/'出题记录.md').read_text()
for f in [p/'题目.md',*files]:assert hashlib.sha256(f.read_bytes()).hexdigest()in record
assert '待实测'in record and '难度达标' in record
print('PASS: 十二字段、单一Markdown表格、25项二元共100分、Word单文件交付、全文标答、2份附件路径、目录隔离、HTML离线结构、校验值及待实测状态。')
print('本题名称:',fields['任务名称'])
