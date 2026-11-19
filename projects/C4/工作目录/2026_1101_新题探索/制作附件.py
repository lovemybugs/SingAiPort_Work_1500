from pathlib import Path
from bs4 import BeautifulSoup
from urllib.parse import urljoin
import shutil,json,hashlib
base=Path('/workspace/C4/工作目录/2026_1101_新题探索');root=Path('/workspace/C4/题目收集/2026_1101_02')
root.mkdir(exist_ok=False);att=root/'附件';att.mkdir()
pdf='01_新疆奎屯河引水工程环境影响报告书_2019年8月.pdf'
shutil.copy2(base/'奎屯河.pdf',att/pdf)
css='''*{box-sizing:border-box}html{background:#f4f6f8}body{margin:0;font-family:"Microsoft YaHei","Noto Sans CJK SC",sans-serif;color:#263445;font-size:16px;line-height:1.95}.source{max-width:920px;margin:24px auto 12px;font-size:12px;color:#73808b;overflow-wrap:anywhere}main{max-width:920px;margin:0 auto 32px;padding:46px 58px 52px;background:#fff;border:1px solid #e4e9ed;border-radius:12px;box-shadow:0 2px 8px #18324b06}header{border-bottom:1px solid #e7ebef;padding-bottom:20px;margin-bottom:30px}h1{font-size:26px;line-height:1.65;font-weight:650;color:#18324b;margin:0 0 14px}.meta{font-size:13px;color:#748496}p{margin:0 0 20px}a{color:#326b94;text-decoration-color:#b9cddb;overflow-wrap:anywhere}table{width:100%;border-collapse:collapse;table-layout:fixed;font-size:13px;line-height:1.8;margin:24px 0}td,th{padding:8px;border:1px solid #dfe5eb;overflow-wrap:anywhere;vertical-align:top}th{background:#f6f8fa;font-weight:600}h2{font-size:20px}h3{font-size:17px}@media(max-width:600px){.source{margin:16px 12px 10px}main{margin:0 10px 20px;padding:28px 22px}h1{font-size:22px}body{font-size:15px}table{font-size:11px;line-height:1.7}td,th{padding:5px 3px}}@media print{html{background:white}main{box-shadow:none;border:0;margin:0;padding:20px}.source{margin:0}}'''
items=[('受理','02_环评文件受理公示_2019年9月12日.html','https://www.mee.gov.cn/ywgz/hjyxpj/jsxmhjyxpj/xmslqk/201909/t20190912_733675.shtml','.TRS_Editor','生态环境部关于2019年9月9日—2019年9月12日建设项目环境影响评价文件受理情况的公示','生态环境部｜发布日期：2019年9月12日'),('批复','03_奎屯河引水工程环评批复_环审2019年165号.html','https://www.mee.gov.cn/xxgk2018/xxgk/xxgk11/201912/t20191230_753381.html','.content_body_box','关于新疆奎屯河引水工程环境影响报告书的批复','生态环境部｜环审〔2019〕165号｜成文日期：2019年12月24日｜网页发布日期元数据：2019年12月25日')]
checks=[]
for key,name,url,selector,title,meta in items:
 s=BeautifulSoup((base/(key+'原网页.html')).read_text(),'html.parser');body=s.select_one(selector)
 assert body
 original=''.join(body.get_text().split())
 # Extract the entire relevant original body, retain text and links, remove only presentational markup.
 for bad in body.select('script,style'):bad.decompose()
 for t in body.find_all(True):
  t.attrs={k:v for k,v in t.attrs.items() if k in ['href','src','colspan','rowspan']}
  if t.name=='a':
   u=urljoin(url,t.get('href',''))
   t['href']=pdf if u.endswith('W020190912592389246061.pdf') else u
  if t.name in ['font','span','strong']:t.unwrap()
  elif t.name=='div':t.name='p' if not t.find(['div','p','table']) else 'section'
 body.name='article';body.attrs={}
 final=''.join(body.get_text().split());assert original==final
 out=f'<!doctype html>\n<html lang="zh-CN"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>{title}</title><style>{css}</style></head><body><p class="source">原网址：<a href="{url}">{url}</a></p><main><header><h1>{title}</h1><div class="meta">{meta}</div></header>{body}</main></body></html>'
 (att/name).write_text(out,encoding='utf-8')
 checks.append({'file':name,'text_equal_ignoring_whitespace':True,'body_characters':len(original),'images':len(body.find_all('img')),'links':[a['href'] for a in body.find_all('a',href=True)]})
(base/'正文核对.json').write_text(json.dumps(checks,ensure_ascii=False,indent=2))
print(root);print(json.dumps(checks,ensure_ascii=False,indent=2))
