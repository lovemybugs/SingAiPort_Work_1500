from pathlib import Path
from bs4 import BeautifulSoup
import shutil,re,hashlib,json
w=Path('/workspace/C4/工作目录/本轮避难规划核验'); out=Path('/workspace/C4/题目收集/2026_1106_05')
out.mkdir(exist_ok=False);a=out/'附件';a.mkdir()
for src,dst in [('汕尾规划.pdf','02_汕尾市应急避难场所专项规划说明书_2025年10月.pdf'),('分级分类.pdf','03_应急避难场所分级及分类_GBT44013—2024.pdf'),('编制指南.pdf','04_应急避难场所专项规划编制指南_2023年正式稿.pdf')]:shutil.copyfile(w/src,a/dst)
s=BeautifulSoup((w/'汕尾原页.html').read_text(),'html.parser');node=s.select_one('#zoom'); original=re.sub(r'\s+','',node.get_text())
for t in node.find_all(True):
 for attr in list(t.attrs):
  if attr not in ['href','rowspan','colspan']: del t.attrs[attr]
for t in node.select('a[href]'):
 if '76823/1195019.pdf' in t['href']:t['href']='02_汕尾市应急避难场所专项规划说明书_2025年10月.pdf'
for table in node.find_all('table'):
 wrap=s.new_tag('div',attrs={'class':'table-wrap','tabindex':'0'});table.wrap(wrap)
assert re.sub(r'\s+','',node.get_text())==original
css='''*{box-sizing:border-box}body{margin:0;background:#f4f6f8;color:#263445;font:16px/1.95 "Microsoft YaHei","Noto Sans CJK SC",sans-serif}.source{max-width:920px;margin:24px auto 10px;font-size:12px;color:#6c7783;overflow-wrap:anywhere}main{max-width:920px;margin:0 auto 36px;background:white;padding:46px 58px 52px;border:1px solid #e2e7ec;border-radius:12px}header{border-bottom:1px solid #e5e9ee;padding-bottom:20px;margin-bottom:28px}h1{font-size:26px;line-height:1.65;color:#18324b;font-weight:650;margin:0 0 16px}.meta{font-size:13px;color:#64748b}p{margin:0 0 20px}a{color:#315d86;text-decoration-color:#becfe0;overflow-wrap:anywhere}.table-wrap{max-width:100%;overflow-x:auto;margin:24px 0}table{border-collapse:collapse;min-width:720px;width:100%;font-size:14px}td,th{padding:8px;border:1px solid #d9e1e8;vertical-align:top}table p{margin:0}h2{font-size:20px}h3{font-size:17px}@media(max-width:600px){.source{margin:14px 12px 10px}main{margin:0 10px 24px;padding:28px 22px}h1{font-size:22px}body{font-size:15px}}@media print{body{background:white}main{border:0;box-shadow:none;padding:0;max-width:none}.table-wrap{overflow:visible}table{min-width:0;font-size:9px}}'''
u='https://www.shanwei.gov.cn/shanwei/zwgk/jcxx/zfwj/qt/content/post_1195019.html'
title='汕尾市人民政府办公室关于印发《汕尾市应急避难场所专项规划（2025—2035年）》的通知'
html=f'<!doctype html><html lang="zh-CN"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>{title}</title><style>{css}</style></head><body><div class="source">原网址：<a href="{u}">{u}</a></div><main><header><h1>{title}</h1><div class="meta">来源：汕尾市人民政府办公室　网页发布时间：2025-10-22 10:35<br>汕府办函〔2025〕121号</div></header><article>{node.decode_contents()}</article></main></body></html>'
(a/'01_汕尾市应急避难场所专项规划印发通知及正文.html').write_text(html)
json.dump({'original_normalized_characters':len(original),'tables':len(node.find_all('table')),'images':len(node.find_all('img')),'body_text_sha256':hashlib.sha256(original.encode()).hexdigest()},open(w/'正文核验.json','w'),ensure_ascii=False,indent=2)
print(out, len(html),len(node.find_all('table')))
