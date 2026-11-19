from pathlib import Path
from bs4 import BeautifulSoup
from urllib.parse import urljoin
import requests,hashlib,json,re,pymupdf
w=Path(__file__).parent
base=Path('/workspace/C4/题目收集')
out=Path((w/'题包路径').read_text());att=out/'附件'
(w/'题包路径').write_text(str(out))
sess=requests.Session();sess.headers['User-Agent']='Mozilla/5.0'
manifest=[]
for file,url,pages in [
 ('01_全域供水价格调整方案_征求意见稿.pdf','https://www.kaiping.gov.cn/attachment/0/377/377858/3497293.pdf',5),
 ('02_全域供水价格调整方案起草说明.pdf','https://www.kaiping.gov.cn/attachment/0/377/377859/3497293.pdf',16)]:
 r=sess.get(url,timeout=30);r.raise_for_status();assert r.content.startswith(b'%PDF');(att/file).write_bytes(r.content)
 d=pymupdf.open(att/file);assert len(d)==pages;assert all(len(p.get_text())>50 for p in d)
 manifest.append(dict(file=file,url=url,bytes=len(r.content),pages=pages,sha256=hashlib.sha256(r.content).hexdigest()))
css='''*{box-sizing:border-box}html{background:#f3f5f7}body{margin:0;color:#263445;font-family:"Microsoft YaHei","Noto Sans CJK SC",sans-serif;font-size:16px;line-height:1.95}.wrap{max-width:920px;margin:26px auto}.source{font-size:12px;color:#74808a;margin:0 8px 12px;overflow-wrap:anywhere}article{background:white;border:1px solid #e4e8ec;border-radius:12px;padding:46px 58px 52px;box-shadow:0 2px 8px #00000003}header{border-bottom:1px solid #e6eaee;margin-bottom:26px;padding-bottom:18px}h1{font-size:26px;line-height:1.65;font-weight:650;color:#18324b;margin:0 0 12px}h2{font-size:20px}h3{font-size:17px}.meta{font-size:13px;color:#62758a}p{margin:0 0 20px;overflow-wrap:anywhere}a{color:#35678b;text-decoration-color:#b9cddd;text-underline-offset:3px}img{max-width:100%;height:auto}table{width:100%;border-collapse:collapse}td,th{border:1px solid #dfe5eb;padding:6px} @media(max-width:600px){.wrap{margin:10px}article{padding:28px 22px}h1{font-size:22px}body{font-size:15px}} @media print{html{background:white}.wrap{max-width:none;margin:0}article{border:0;box-shadow:none;padding:0}}'''
items=[
 ('03_公开征求意见公告.html','公告原网页.html','https://www.kaiping.gov.cn/kpsfzhggj/tzgg/content/post_3497293.html','.tpl-content .view','关于征求《开平市全域供水有限公司供水区域自来水价格调整方案（征求意见稿）》意见的公告','开平市发展和改革局｜发布日期：2026年5月27日'),
 ('04_广东省城镇供水价格管理实施办法.html','省价格原网页.html','https://www.gd.gov.cn/zwgk/gongbao/2022/21/content/post_3988879.html','.zw','广东省发展和改革委员会 广东省住房和城乡建设厅关于印发城镇供水价格管理实施办法的通知','广东省人民政府公报2022年第21期｜2022年8月5日出版｜粤发改规〔2022〕5号'),
 ('05_广东省城镇供水定价成本监审办法.html','省成本原网页.html','https://www.gd.gov.cn/zwgk/gongbao/2022/21/content/post_3988878.html','.zw','广东省发展和改革委员会 广东省住房和城乡建设厅关于印发城镇供水定价成本监审办法的通知','广东省人民政府公报2022年第21期｜2022年8月5日出版｜粤发改规〔2022〕6号')]
for file,raw,url,selector,title,meta in items:
 s=BeautifulSoup((w/raw).read_text(),'html.parser');node=s.select_one(selector);assert node
 originaltext=re.sub(r'\s+','',node.get_text())
 body=BeautifulSoup(str(node),'html.parser')
 for e in body.find_all(True):
  for k in list(e.attrs):
   if k not in ['href','src','alt','colspan','rowspan']:del e[k]
 for a in body.select('a[href]'):
  u=urljoin(url,a['href']).replace('http://','https://',1)
  if '/377858/' in u:a['href']='01_全域供水价格调整方案_征求意见稿.pdf'
  elif '/377859/' in u:a['href']='02_全域供水价格调整方案起草说明.pdf'
  else:a['href']=u
 for img in body.select('img[src]'):
  u=urljoin(url,img['src']).replace('http://','https://',1);res=att/'资源';res.mkdir(exist_ok=True)
  name='固定资产分类折旧年限表.jpg';r=sess.get(u,timeout=30);r.raise_for_status();(res/name).write_bytes(r.content)
  img['src']='资源/'+name
  manifest.append(dict(file='资源/'+name,url=u,bytes=len(r.content),sha256=hashlib.sha256(r.content).hexdigest()))
 assert re.sub(r'\s+','',body.get_text())==originaltext
 html=f'<!DOCTYPE html><html lang="zh-CN"><head><meta charset="UTF-8"><meta name="viewport" content="width=device-width, initial-scale=1"><title>{title}</title><style>{css}</style></head><body><div class="wrap"><div class="source">原网址：<a href="{url}">{url}</a></div><main><article><header><h1>{title}</h1><div class="meta">{meta}</div></header><section>{body}</section></article></main></div></body></html>'
 (att/file).write_text(html)
 manifest.append(dict(file=file,url=url,bytes=len(html.encode()),text_normalized_length=len(originaltext),body_exact_match=True,sha256=hashlib.sha256(html.encode()).hexdigest()))
(w/'附件清单.json').write_text(json.dumps(manifest,ensure_ascii=False,indent=2))
print(out)
for m in manifest:print(m['file'],m['bytes'],m.get('pages',m.get('text_normalized_length','image')))
