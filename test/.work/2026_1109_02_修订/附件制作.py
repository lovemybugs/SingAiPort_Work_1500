from pathlib import Path
from bs4 import BeautifulSoup
from urllib.parse import urljoin
import re,shutil,json
work=Path('.work/2026_1109_02_修订');out=Path('题目收集/2026_1109_02/附件')
items=[('评估细则','上海市老年照护统一需求评估办理流程和协议管理实施细则（2022年）','https://www.shanghai.gov.cn/gwk/search/content/2aec3e4277d6447fab454012a01c0381','#ivs_content','上海市医疗保障局｜沪医保规〔2022〕2号｜2022年5月1日'),('待遇衔接','上海市评估结果和长护险待遇衔接通知（2022年）','https://ybj.sh.gov.cn/qtwj/20221020/a210d582c45647288bc14d7b8ccbe9aa.html','.content-detail','上海市医保局、卫生健康委、民政局｜沪医保待遇发〔2022〕36号｜2022年9月15日'),('困难补贴','上海市长护险个人负担费用补贴通知（2023年）','https://www.shanghai.gov.cn/202309bmgfxwj/20230505/84187402b13646519e7d32d162748982.html','#ivs_content','上海市民政局、市财政局、市医保局｜沪民规〔2023〕1号｜成文2023年1月30日')]
base=next(out.glob('*.html')).read_text();css=re.search(r'<style>(.*?)</style>',base,re.S).group(1)
css+='article{overflow-wrap:anywhere}table{border-collapse:collapse;width:100%;table-layout:fixed}td,th{border:1px solid #ddd;word-break:break-all;padding:3px}img{max-width:100%;height:auto}article p{white-space:normal}'
meta=[]
for key,title,url,selector,header in items:
 soup=BeautifulSoup((work/f'{key}原页.html').read_text(),'html.parser');body=soup.select_one(selector);assert body
 
 for img in body.find_all('img'):
  if img.get('alt')=='办理长护险需求评估申请':img.find_parent('a').decompose()
 text=body.get_text();assert len(text)>100
 assert not body.find_all('img'), '需要嵌入原图'
 before=re.sub(r'\s+','',text)
 for el in body.find_all(True):
  for attr in ['style','class','width','height','align','valign']:el.attrs.pop(attr,None)
  if el.name=='a' and el.get('href'):el['href']=urljoin(url,el['href'])
 after=re.sub(r'\s+','',body.get_text());assert before==after
 content=body.decode_contents()
 result=f'<!doctype html><html lang="zh-CN"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>{title}</title><style>{css}</style></head><body><main><div class="source">原网址：<a href="{url}">{url}</a></div><article><header><h1>{title}</h1><small>{header}</small></header><section>{content}</section></article></main></body></html>'
 name=title+'.html';(out/name).write_text(result);meta.append(dict(name=name,url=url,chars=len(before),paragraphs=len(body.find_all('p'))));print(name,len(before),'字',len(body.find_all('p')),'段')
shutil.copy2(work/'结算办法原页.pdf',out/'上海市长期护理保险结算办法（2022年）.pdf')
(work/'新增附件核验.json').write_text(json.dumps(meta,ensure_ascii=False,indent=2))
print('有效独立材料总数',len(list(out.iterdir())))
