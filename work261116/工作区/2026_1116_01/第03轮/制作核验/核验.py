from pathlib import Path
import fitz,hashlib,json,math,zipfile
from docx import Document
from openpyxl import load_workbook
b=Path('/root/Work/work261116/工作区/2026_1116_01/第03轮');w=b/'制作核验';old=b.parent/'第02轮'
sha=lambda p:hashlib.sha256(p.read_bytes()).hexdigest()
r={};r['PDF']=[{'文件':p.name,'页数':len(fitz.open(p)),'哈希':sha(p)} for p in sorted((b/'输入/附件').glob('*.pdf'))];r['独立份数']=5;r['总页数']=sum(x['页数'] for x in r['PDF']);r['去重']='规划正文与附表附图同一规划体系合计一份，内容互补无重复实质页；其余四份独立原件。'
r['输入一致']=all(sha(p)==sha(old/'输入/附件'/p.name) for p in (b/'输入/附件').iterdir())
r['标答一致']=all(sha(p)==sha(old/'标准答案附件'/p.name) for p in (b/'标准答案附件').iterdir())
d=Document(b/'标准答案附件/技术审查意见.docx');text='\n'.join(x.text for x in d.paragraphs);(w/'Word正文.txt').write_text(text);r['Word']={'段落':len(d.paragraphs),'字符':len(text),'监测义务已覆盖':'两厂与共同排口分别记录水量' in text,'标准文本一致':[p for p in (b/'标准答案文本.md').read_text().splitlines() if p and p.lstrip('# ') not in text]}
f=load_workbook(b/'标准答案附件/复核工作簿.xlsx',data_only=False);v=load_workbook(b/'标准答案附件/复核工作簿.xlsx',data_only=True)
r['Excel']={'工作表':f.sheetnames,'公式数':0,'空缓存':[],'错误':[],'隐藏表':[s.title for s in f if s.sheet_state!='visible'],'外链数':len(f._external_links)}
for s in f:
 for row in s:
  for c in row:
   val=v[s.title][c.coordinate]
   if c.data_type=='f':
    r['Excel']['公式数']+=1
    if val.value is None:r['Excel']['空缓存'].append(f'{s.title}!{c.coordinate}')
   if val.data_type=='e':r['Excel']['错误'].append(f'{s.title}!{c.coordinate}={val.value}')
r['关键缓存']={name:[[c.value for c in row] for row in v[name].iter_rows()] for name in ['横断面守恒','完全混合','接纳筛查'] if name in v.sheetnames}
(w/'附件检查.json').write_text(json.dumps(r,ensure_ascii=False,indent=2));print(json.dumps({k:v for k,v in r.items() if k!='关键缓存'},ensure_ascii=False,indent=2))
for name,page in [('06_HJ2.3-2018.pdf',38),('04_福建省入河排污口布局规划正文.pdf',100),('05_福建省入河排污口布局规划附表附图.pdf',34),('08_GB18918-2002原版.pdf',6)]:
 doc=fitz.open(b/'输入/附件'/name);doc[page-1].get_pixmap(matrix=fitz.Matrix(1.5,1.5)).save(w/f'{name[:2]}_{page}.png')
# Build source extracts from actual originals for core values
src=[]
for p in sorted((b/'输入/附件').glob('*.docx')):
 d=Document(p);src.append(p.name+'\n'+'\n'.join(x.text for x in d.paragraphs)+'\n'+'\n'.join('\n'.join(' | '.join(c.text for c in row.cells) for row in t.rows) for t in d.tables))
(w/'本轮Word原件核读.txt').write_text('\n\n'.join(src))
