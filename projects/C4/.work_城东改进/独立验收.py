from pathlib import Path
from fractions import Fraction as F
from decimal import Decimal as D
from pypdf import PdfReader
from bs4 import BeautifulSoup
import hashlib,csv,re,json,itertools,fitz
ROOT=Path('/workspace/C4');NEW=ROOT/'题目收集/2026_1024_01';OLD=ROOT/'题目收集/2026_1023_02'
s=(NEW/'题目.md').read_text(); lines=s.splitlines()
expected=['一级行业','二级行业','L1职业簇','L2职业','任务名称','任务类型','题目-文字','题目-附件','考点rubric','作答思路','标准答案-文本','标准答案-附件']
assert len(lines)==14 and all(l.count('|')==3 for l in lines)
fields={l.split('|')[1].strip():l.split('|')[2].strip() for l in lines[2:]}
assert list(fields)==expected and fields['标准答案-附件']=='无（标准答案仅用文字说明）'
points=list(map(int,re.findall(r'【(\d+)分】',fields['考点rubric'])))
assert len(points)==33 and sum(points)==100
assert '是否' not in fields['考点rubric']
assert '.docx' in fields['题目-文字']
assert len(list((NEW/'附件').iterdir()))==7
files=[]
for row in csv.DictReader((NEW/'来源与附件校验清单.tsv').open(),delimiter='\t'):
 p=NEW/'附件'/row['文件名'];raw=p.read_bytes()
 assert len(raw)==int(row['字节数']) and hashlib.sha256(raw).hexdigest()==row['SHA256']
 assert raw==(OLD/'附件'/p.name).read_bytes() and p.name in fields['题目-附件']
 if p.suffix=='.pdf':
  r=PdfReader(p)
  text_pages=sum(bool(pg.extract_text().strip()) for pg in r.pages)
  doc=fitz.open(p)
  for pg in doc:
   pix=pg.get_pixmap(matrix=fitz.Matrix(.03,.03))
   assert pix.width>0 and pix.height>0 and len(pix.samples)>0
  files.append({'name':p.name,'pages':len(r.pages),'text_pages':text_pages,'rendered_pages':len(doc)})
 else:
  soup=BeautifulSoup(raw,'html.parser');assert soup.article and soup.article.get_text(strip=True)
  assert not soup.find('script') and not soup.find('img')
  files.append({'name':p.name,'body_chars':len(soup.article.get_text())})
# Read net cash directly from original PDF, separate from the previous calculation JSON.
p=PdfReader(NEW/'附件/02_2025年1月城东污水项目财务咨询评估报告.pdf')
net=[]
for idx in [10,11,12]:
 text=p.pages[idx].extract_text()
 line=next(l for l in text.splitlines() if l.startswith('6 净收益'))
 nums=[D(v.replace(',','')) for v in re.findall(r'\d[\d,]*\.\d+',line)]
 if idx==12:
  assert nums.pop()==D('10099.51')
 net.extend(nums)
assert len(net)==21 and sum(net)==D('10099.51')
interest=[D('54.485')]+[D('70.57')]*18+[D('51.37'),D('16.085')]
principal=[D(0)]*19+[D(1500),D(1400)]
annual=[];cum=[];cur=D(0)
for i,(n,it,pr) in enumerate(zip(net,interest,principal)):
 x=n-it-pr+(D('36.56') if i==0 else D(0));cur+=x
 annual.append(x);cum.append(cur)
assert sum(interest)+D('3.20')==D('1395.40') and cur==D('5843.870')
no_drop_annual=[x-(D('382.80') if i>=5 else 0) for i,x in enumerate(annual)]
no_drop_cum=list(itertools.accumulate(no_drop_annual))
assert [2025+i for i,x in enumerate(no_drop_cum) if x<0]==[2045]
assert no_drop_cum[-2:]==[D('977.615'),D('-280.930')]
# Independent exact vertex enumeration of all half-planes, rather than assuming two binding conditions.
M=F('679.63');B=F('382.80')
# Each half-plane: x*a+y*b >= z
hp=[(F(1),F(0),F(0)),(F(0),F(1),F(0)),(F(-1),F(0),F(-1)),(F(0),F(-1),F(-1)),(21*M,16*B,F('14592.92'))]
for i,c in enumerate(cum):
 n=i+1;m=max(0,n-5);hp.append((n*M,m*B,n*M+m*B-F(c)))
verts=set()
for (x,y,z),(u,v,w) in itertools.combinations(hp,2):
 det=x*v-u*y
 if not det:continue
 a=(z*v-w*y)/det;b=(x*w-u*z)/det
 if all(xx*a+yy*b>=zz for xx,yy,zz in hp):verts.add((a,b))
a29=1-F('755.485')/(5*M);bmin=F('320.69')/(16*B);bcross=(F('14592.92')-21*M*a29)/(16*B)
assert verts=={(F(1),bmin),(a29,bcross),(a29,F(1)),(F(1),F(1))}
# Displayed coefficient values and numeric checkpoints in the final reference answer.
for v in ['6124.80','3974.71','0.92534','320.69','−280.93','14272.23','14592.92','57.042303','528.533','20.043125','1519.20','504.925','2900.49','3.0264935']:
 assert v in fields['标准答案-文本'],v
report={'table_fields':len(fields),'criteria':len(points),'points':sum(points),'files':files,'pdf_pages':sum(x.get('pages',0) for x in files),'original_pdf_net_rows':len(net),'original_net_total':str(sum(net)),'updated_endcash':str(cum[-1]),'no_drop_endcash':str(no_drop_cum[-1]),'all_halfplane_count':len(hp),'feasible_vertices':[{'a':float(a),'b':float(b)} for a,b in sorted(verts)],'final_question_sha256':hashlib.sha256(s.encode()).hexdigest()}
(ROOT/'.work_城东改进/独立验收结果.json').write_text(json.dumps(report,ensure_ascii=False,indent=2))
print(json.dumps(report,ensure_ascii=False,indent=2))
